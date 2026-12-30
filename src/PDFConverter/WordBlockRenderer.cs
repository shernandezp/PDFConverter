using System.Globalization;
using DocumentFormat.OpenXml;
using PDFConverter.Layout;
using SkiaSharp;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

internal enum ImagePlacement { Inline, Floating, PageArt }

internal sealed record BlockScope(double Width)
{
    public bool TopLevelTables { get; init; }
    public InlineOptions Inline { get; init; }
    public Func<WordImage, ImagePlacement> Place { get; init; } = _ => ImagePlacement.Inline;
    public Action<WordImage, W.Paragraph>? CollectArt { get; init; }
    public SKColor? Fill { get; init; }
}

internal static class WordBlockRenderer
{
    const int NotNumbered = 0;

    public static void Render(WordRenderContext ctx, OpenXmlElement container, List<Block> blocks, BlockScope scope)
    {
        foreach (var element in Flatten(container)) RenderBlock(ctx, element, blocks, scope);
    }

    public static void RenderBlock(WordRenderContext ctx, OpenXmlElement element, List<Block> blocks, BlockScope scope)
    {
        if (element is W.Paragraph paragraph)
            RenderParagraph(ctx, paragraph, blocks, scope);
        else if (element is W.Table table && WordTableRenderer.Build(ctx, table, scope.Width, scope.TopLevelTables) is { } built)
            blocks.Add(built);
    }

    public static IEnumerable<OpenXmlElement> Flatten(OpenXmlElement container)
    {
        foreach (var element in container.Elements())
        {
            if (element is not W.SdtBlock { SdtContentBlock: { } content })
            {
                yield return element;
                continue;
            }
            foreach (var inner in Flatten(content)) yield return inner;
        }
    }

    static void RenderParagraph(WordRenderContext ctx, W.Paragraph source, List<Block> blocks, BlockScope scope)
    {
        foreach (var image in ctx.ImagesIn(source))
        {
            var placement = scope.Place(image);
            if (placement == ImagePlacement.PageArt) scope.CollectArt?.Invoke(image, source);
            else if (placement == ImagePlacement.Floating && FloatingImage(ctx, image) is { } floating) blocks.Add(floating);
        }
        blocks.AddRange(WordLineExtractor.Extract(source).Select(FloatingLine));

        var list = ListOf(ctx, source);
        var target = ctx.Prepare(new Paragraph());
        blocks.Add(target);
        Apply(target, ResolveFormat(ctx, source, list));
        if (scope.Fill is { } fill) target.Shading = fill;
        if (list is { } item) AddListLabel(ctx, source, target, item);

        WordContentRenderer.Render(ctx, source, target,
            scope.Inline with { SkipImage = image => scope.Place(image) != ImagePlacement.Inline });
        VmlTextBoxRenderer.Render(ctx, source, blocks, target, scope);

        if (target.IsEmpty) target.DefaultStyle = MarkStyle(ctx, source, target.DefaultStyle);
    }

    static FloatingImage? FloatingImage(WordRenderContext ctx, WordImage info)
    {
        var image = ctx.MaterializeImage(info);
        if (image == null) return null;

        var width = info.WidthPoints;
        return new FloatingImage
        {
            Image = image,
            Url = info.HyperlinkUrl,
            Left = Units.EmuToPoints(info.OffsetXEmu ?? 0),
            Top = Units.EmuToPoints(info.OffsetYEmu ?? 0),
            Width = width,
            Height = WordContentRenderer.ScaledHeight(info, width) ?? image.HeightFor(width),
            RelativeHorizontal = HorizontalAnchor(info.HorizontalRelativeFrom),
            RelativeVertical = VerticalAnchor(info.VerticalRelativeFrom),
            ReservesSpace = info.Wrap == ImageWrap.TopAndBottom,
            WrapSide = WrapSideOf(info),
            DistanceTop = info.DistanceTop,
            DistanceBottom = info.DistanceBottom,
            DistanceLeft = info.DistanceLeft,
            DistanceRight = info.DistanceRight,
        };
    }

    static FloatingShape FloatingLine(WordLine line) => new()
    {
        Outline = new BorderEdge(
            line.LineWidthEmu is > 0 and var width ? Units.EmuToPoints(width) : LayoutDefaults.BorderWidthPoints,
            ColorUtils.TryParse(line.Color, out var color) ? color : SKColors.Black),
        Height = line.HeightPoints,
        Fill = ColorUtils.TryParse(line.Fill, out var fill) ? fill : null,
        Left = line.LeftPoints,
        Top = line.TopPoints,
        Width = line.LengthPoints,
        RelativeHorizontal = HorizontalAnchor(line.HorizontalRelativeFrom),
        RelativeVertical = VerticalAnchor(line.VerticalRelativeFrom),
    };

    internal static RelativeVertical VerticalAnchor(string? relativeFrom) => relativeFrom switch
    {
        "page" => RelativeVertical.Page,
        "margin" => RelativeVertical.Margin,
        _ => RelativeVertical.Paragraph,
    };

    internal static RelativeHorizontal HorizontalAnchor(string? relativeFrom) =>
        relativeFrom == "page" ? RelativeHorizontal.Page : RelativeHorizontal.Margin;

    static WrapSide WrapSideOf(WordImage info)
    {
        if (info.Wrap is not (ImageWrap.Square or ImageWrap.Tight or ImageWrap.Through)) return WrapSide.None;
        return info.WrapText switch
        {
            "left" => WrapSide.Left,
            "right" => WrapSide.Right,
            _ => WrapSide.Largest,
        };
    }

    readonly record struct ListItem(string NumId, int Level, bool SetOnParagraph);

    static ListItem? ListOf(WordRenderContext ctx, W.Paragraph source)
    {
        var styleId = source.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? ctx.Styles.DefaultParagraphStyleId;
        var own = source.ParagraphProperties?.NumberingProperties;
        var inherited = ctx.Styles.GetStyleParagraphProperties(styleId)?.NumberingProperties;

        var number = own?.NumberingId?.Val?.Value ?? inherited?.NumberingId?.Val?.Value;
        if (number is null or NotNumbered) return null;

        var numId = number.Value.ToString(CultureInfo.InvariantCulture);
        var setOnParagraph = own?.NumberingId != null;
        var level = own?.NumberingLevelReference?.Val?.Value ?? inherited?.NumberingLevelReference?.Val?.Value
            ?? (setOnParagraph ? null : ctx.Styles.LevelLinkedTo(numId, styleId)) ?? 0;
        return new ListItem(numId, level, setOnParagraph);
    }

    static void AddListLabel(WordRenderContext ctx, W.Paragraph source, Paragraph target, ListItem item)
    {
        if (ctx.Numbering.NextLabel(item.NumId, item.Level) is not { } label) return;

        var level = ctx.Styles.GetNumberingLevel(item.NumId, item.Level);
        var style = MarkStyle(ctx, source, target.DefaultStyle);
        style = style with
        {
            FontFamily = level.FontFamily ?? style.FontFamily,
            Size = level.FontSize ?? style.Size,
            Color = ColorUtils.TryParse(level.Color, out var color) ? color : style.Color,
        };

        var hangsInTheMargin = target.FirstLineIndent < 0;
        target.Add(new TextRun(hangsInTheMargin ? label.TrimEnd() : label, style));
        if (hangsInTheMargin) target.Add(new TabInline());
    }

    static ParagraphFormat ResolveFormat(WordRenderContext ctx, W.Paragraph source, ListItem? list)
    {
        var styles = ctx.Styles;
        var properties = source.ParagraphProperties;
        var own = ParagraphFormat.Read(properties);
        var style = ParagraphFormat.Read(styles.GetStyleParagraphProperties(
            properties?.ParagraphStyleId?.Val?.Value ?? styles.DefaultParagraphStyleId));

        if (list is { } item)
        {
            var level = styles.GetNumberingLevel(item.NumId, item.Level);
            var indents = new ParagraphFormat { LeftIndent = level.LeftIndent, FirstLineIndent = level.FirstLineIndent };

            // A list set on the paragraph indents over its style; one that comes with the style does not.
            if (item.SetOnParagraph) own = own.Over(indents);
            else style = style.Over(indents);
        }

        var table = source.Ancestors<W.Table>().FirstOrDefault() is { } owner
            ? ParagraphFormat.Read(styles.GetStyleParagraphProperties(
                owner.GetFirstChild<W.TableProperties>()?.TableStyle?.Val?.Value ?? styles.DefaultTableStyleId))
            : ParagraphFormat.Empty;

        return own.Over(style).Over(table).Over(ParagraphFormat.Read(styles.DocDefaultsParagraphProperties));
    }

    static void Apply(Paragraph target, ParagraphFormat format)
    {
        var alignment = format.Alignment ?? ParagraphAlignment.Left;
        target.RightToLeft = format.RightToLeft == true;
        target.Alignment = target.RightToLeft ? MirrorForRightToLeft(alignment) : alignment;
        if (format.LeftIndent is > 0 and var left) target.LeftIndent = left;
        if (format.RightIndent is > 0 and var right) target.RightIndent = right;
        target.FirstLineIndent = format.FirstLineIndent ?? 0;
        target.SpaceBefore = format.SpaceBefore ?? 0;
        target.SpaceAfter = format.SpaceAfter ?? 0;
        target.PageBreakBefore = format.PageBreakBefore == true;
        target.KeepWithNext = format.KeepNext == true;
        target.KeepTogether = format.KeepLines == true;
        target.WidowControl = format.WidowControl ?? true;
        target.Shading = format.Shading;
        target.Borders = format.Borders;

        if (format.Line is > 0 and var line)
        {
            target.LineSpacingRule = format.LineRule ?? LineSpacingRule.Multiple;
            target.LineSpacing = target.LineSpacingRule == LineSpacingRule.Multiple
                ? line / Units.TwipsPerLine
                : Units.TwipsToPoints(line);
        }

        // A hanging indent gives the first line a tab stop where the rest of the text starts.
        if (target.FirstLineIndent < 0) target.TabStops = [new TabStop(target.LeftIndent)];
        foreach (var tab in format.Tabs?.Elements<W.TabStop>() ?? [])
        {
            if (tab.Position?.HasValue != true) continue;
            var stopAlignment =
                tab.Val?.Value == W.TabStopValues.Center ? TabAlignment.Center :
                tab.Val?.Value == W.TabStopValues.Right ? TabAlignment.Right :
                TabAlignment.Left;
            (target.TabStops ??= []).Add(new TabStop(Units.TwipsToPoints(tab.Position.Value), stopAlignment));
        }
    }

    static ParagraphAlignment MirrorForRightToLeft(ParagraphAlignment alignment) => alignment switch
    {
        ParagraphAlignment.Left => ParagraphAlignment.Right,
        ParagraphAlignment.Right => ParagraphAlignment.Left,
        _ => alignment,
    };

    static TextStyle MarkStyle(WordRenderContext ctx, W.Paragraph source, TextStyle defaults)
    {
        var mark = new W.Run();
        if (source.ParagraphProperties?.ParagraphMarkRunProperties is { } properties)
            mark.RunProperties = new W.RunProperties(properties.ChildElements.Select(child => child.CloneNode(true)));
        var format = WordHelpers.ResolveRunFormatting(ctx.MainPart, mark, source);
        return defaults with
        {
            FontFamily = format.FontFamily ?? defaults.FontFamily,
            Size = format.Size ?? defaults.Size,
        };
    }
}
