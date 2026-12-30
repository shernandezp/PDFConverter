using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;
using SkiaSharp;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

internal readonly record struct InlineOptions(
    double MaxImageWidthPoints = 0,
    Func<WordImage, bool>? SkipImage = null,
    bool ConditionalBold = false,
    string? ConditionalColor = null,
    string? Link = null);

internal static class WordContentRenderer
{
    const int PrivateUseSymbolOffset = 0xF000;

    public static void Render(WordRenderContext ctx, W.Paragraph source, Paragraph target, InlineOptions options = default) =>
        RenderChildren(ctx, source, source, target, options, new FieldState());

    static void RenderChildren(WordRenderContext ctx, OpenXmlElement container, W.Paragraph source,
        Paragraph target, InlineOptions options, FieldState fields)
    {
        foreach (var child in container.ChildElements)
        {
            switch (child)
            {
                case W.Run run:
                    RenderRun(ctx, run, source, target, options, fields);
                    break;
                case W.Hyperlink hyperlink:
                    RenderChildren(ctx, hyperlink, source, target,
                        options with { Link = Destination(ctx, hyperlink) ?? options.Link }, fields);
                    break;
                case W.SdtRun { SdtContentRun: { } content }:
                    RenderChildren(ctx, content, source, target, options, fields);
                    break;
                case W.SimpleField field:
                    RenderSimpleField(ctx, field, source, target, options, fields);
                    break;
                case W.BookmarkStart { Name.Value: { Length: > 0 } name }:
                    target.Add(new BookmarkInline(name));
                    break;
            }
        }
    }

    static void RenderRun(WordRenderContext ctx, W.Run run, W.Paragraph source, Paragraph target,
        InlineOptions options, FieldState fields)
    {
        var format = ResolveFormat(ctx, run, source, options);

        foreach (var child in run.ChildElements)
        {
            if (child is W.FieldChar fieldChar) fields.OnFieldChar(fieldChar, target, format);
            else if (child is W.FieldCode code) fields.OnInstruction(code.Text);
            else if (!fields.SuppressResult && !format.Hidden) RenderContent(ctx, child, target, format, options);
        }
    }

    static void RenderContent(WordRenderContext ctx, OpenXmlElement child, Paragraph target, RunFormat format, InlineOptions options)
    {
        switch (child)
        {
            case W.Text { Text.Length: > 0 } text:
                AddText(target, format.TransformText(text.Text), format, options.Link);
                break;
            case W.NoBreakHyphen:
                AddText(target, "‑", format, options.Link);
                break;
            case W.SymbolChar symbol:
                AddSymbol(target, symbol, format, options.Link);
                break;
            case W.Break { Type.Value: var type } when type == W.BreakValues.Page && target.IsEmpty:
                target.PageBreakBefore = true;
                break;
            case W.Break pageOrLine:
                target.Add(new LineBreakInline(endsPage: pageOrLine.Type?.Value == W.BreakValues.Page));
                break;
            case W.TabChar:
                target.Add(new TabInline());
                break;
            case W.Drawing drawing:
                if (!AddChart(ctx, drawing, target, options.MaxImageWidthPoints)) AddImages(ctx, drawing, target, options);
                break;
            case W.Picture picture:
                AddImages(ctx, picture, target, options);
                break;
        }
    }

    static bool AddChart(WordRenderContext ctx, W.Drawing source, Paragraph target, double maxWidth)
    {
        var id = source.Descendants<C.ChartReference>().FirstOrDefault()?.Id?.Value;
        var extent = source.Find("extent");
        if (id == null || extent == null || !WordImageExtractor.OwnerOf(source, ctx.MainPart).TryGetPartById(id, out var part)
            || part is not ChartPart { ChartSpace: { } space }) return false;

        double Points(string name) => Units.TryParseLong(extent.Attribute(name), out var emu) ? Units.EmuToPoints(emu) : 0;
        var (width, height) = (Points("cx"), Points("cy"));
        if (maxWidth > 0 && width > maxWidth) (width, height) = (maxWidth, height * maxWidth / width);

        var drawing = ChartRenderer.Render(space, width, height,
            ThemeColors.Of(ctx.MainPart.ThemePart?.Theme?.ThemeElements?.ColorScheme),
            space.GetFirstChild<C.Date1904>() is { } date1904 && date1904.Val?.Value != false, ctx.Warn);
        if (drawing == null)
        {
            ctx.Warn?.Invoke(new ConversionWarning("chart-not-drawn", "A chart is of a kind that is not drawn."));
            return false;
        }

        target.Add(new InlineDrawing(drawing));
        return true;
    }

    static RunFormat ResolveFormat(WordRenderContext ctx, W.Run run, W.Paragraph source, InlineOptions options)
    {
        var format = WordHelpers.ResolveRunFormatting(ctx.MainPart, run, source);
        if (!options.ConditionalBold && options.ConditionalColor == null) return format;

        return format with
        {
            Bold = format.BoldSpecified ? format.Bold : format.Bold || options.ConditionalBold,
            Color = format.Color ?? options.ConditionalColor,
        };
    }

    static void AddText(Paragraph target, string text, RunFormat format, string? link)
    {
        var style = format.ToTextStyle(target.DefaultStyle);
        if (link != null)
            style = style with { Underline = LinePattern.Solid, Color = format.Color == null ? SKColors.Blue : style.Color };
        target.Add(new TextRun(text, style, link));
    }

    static void AddSymbol(Paragraph target, W.SymbolChar symbol, RunFormat format, string? link)
    {
        if (!int.TryParse(symbol.Char?.Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var codePoint)) return;

        if (codePoint is >= PrivateUseSymbolOffset and <= PrivateUseSymbolOffset + 0xFF) codePoint -= PrivateUseSymbolOffset;
        AddText(target, char.ConvertFromUtf32(codePoint), format with { FontFamily = null }, link);
    }

    static void AddImages(WordRenderContext ctx, OpenXmlElement scope, Paragraph target, InlineOptions options)
    {
        foreach (var info in ctx.ImagesIn(scope).Where(info => options.SkipImage?.Invoke(info) != true))
        {
            if (ctx.MaterializeImage(info) is not { } image) continue;
            var width = options.MaxImageWidthPoints > 0 ? Math.Min(info.WidthPoints, options.MaxImageWidthPoints) : info.WidthPoints;
            target.Add(new InlineImage(image, width, ScaledHeight(info, width), options.Link ?? info.HyperlinkUrl));
        }
    }

    // Word stretches a picture to the extent its drawing states; the file's own proportions count only without one.
    public static double? ScaledHeight(WordImage info, double width) =>
        info.ExtentCxEmu.HasValue && info.ExtentCyEmu.HasValue
            ? info.HeightPoints * (width / Math.Max(info.WidthPoints, 0.01))
            : null;

    static string? Destination(WordRenderContext ctx, W.Hyperlink hyperlink)
    {
        var target = WordHelpers.HyperlinkTarget(WordImageExtractor.OwnerOf(hyperlink, ctx.MainPart), hyperlink.Id?.Value);
        if (!string.IsNullOrEmpty(target)) return target;
        return hyperlink.Anchor?.Value is { Length: > 0 } anchor ? "#" + anchor : null;
    }

    static void RenderSimpleField(WordRenderContext ctx, W.SimpleField field, W.Paragraph source,
        Paragraph target, InlineOptions options, FieldState fields)
    {
        var firstRun = field.Elements<W.Run>().FirstOrDefault();
        var format = firstRun == null ? null : WordHelpers.ResolveRunFormatting(ctx.MainPart, firstRun, source);

        if (!FieldState.TryEmit(field.Instruction?.Value, target, format))
            RenderChildren(ctx, field, source, target, options, fields);
    }

    // A field spans several runs (begin, instruction, separate, cached result, end); one that is evaluated here hides its cached result.
    sealed class FieldState
    {
        readonly Stack<bool> _suppressed = new();
        string? _instruction;
        bool _readingInstruction;

        public bool SuppressResult => _suppressed.Count > 0 && _suppressed.Peek();

        public void OnInstruction(string? text)
        {
            if (_readingInstruction) _instruction += text;
        }

        public void OnFieldChar(W.FieldChar fieldChar, Paragraph target, RunFormat format)
        {
            var type = fieldChar.FieldCharType?.Value;

            if (type == W.FieldCharValues.Begin)
            {
                _instruction = string.Empty;
                _readingInstruction = true;
                _suppressed.Push(false);
            }
            else if (type == W.FieldCharValues.Separate)
            {
                _readingInstruction = false;
                var emitted = TryEmit(_instruction, target, format);
                if (_suppressed.TryPop(out _)) _suppressed.Push(emitted);
            }
            else if (type == W.FieldCharValues.End)
            {
                _readingInstruction = false;
                _suppressed.TryPop(out _);
            }
        }

        public static bool TryEmit(string? instruction, Paragraph target, RunFormat? format)
        {
            var keyword = instruction?.Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault()?.ToUpperInvariant();
            if (keyword is not ("PAGE" or "NUMPAGES")) return false;

            var style = format?.ToTextStyle(target.DefaultStyle) ?? target.DefaultStyle;
            target.Add(new FieldRun(keyword == "PAGE" ? FieldKind.Page : FieldKind.NumPages, style));
            return true;
        }
    }
}
