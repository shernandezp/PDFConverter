using DocumentFormat.OpenXml;
using PDFConverter.Layout;
using SkiaSharp;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

internal static class VmlStyle
{
    public static Dictionary<string, string> Of(OpenXmlElement? shape) => Parse(shape.Attribute("style"));

    public static Dictionary<string, string> Parse(string? declarations)
    {
        var style = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var declaration in (declarations ?? string.Empty).Split(';', StringSplitOptions.RemoveEmptyEntries))
        {
            var parts = declaration.Split(':', 2);
            if (parts.Length == 2) style[parts[0].Trim()] = parts[1].Trim();
        }
        return style;
    }

    public static double Points(string? value)
    {
        if (string.IsNullOrEmpty(value)) return 0;
        var factor =
            value.EndsWith("pt", StringComparison.Ordinal) ? 1 :
            value.EndsWith("in", StringComparison.Ordinal) ? 72 :
            value.EndsWith("cm", StringComparison.Ordinal) ? Units.CentimetersToPoints(1) :
            value.EndsWith("mm", StringComparison.Ordinal) ? Units.CentimetersToPoints(0.1) :
            0;
        var number = factor == 0 ? value : value[..^2];
        return Units.TryParseDouble(number, out var parsed) ? parsed * (factor == 0 ? 1 : factor) : 0;
    }

    public static (double X, double Y) Pair(string? value)
    {
        var parts = (value ?? string.Empty).Split(',');
        return parts.Length == 2 ? (Points(parts[0]), Points(parts[1])) : (0, 0);
    }
}

internal static class VmlTextBoxRenderer
{
    const double DefaultBoxWidth = 200;
    const double DefaultStrokeWeight = 0.75;
    const double DefaultSideInset = 7.2;
    const double DefaultEdgeInset = 3.6;

    public static void Render(WordRenderContext ctx, W.Paragraph source, List<Block> blocks, Paragraph anchor, BlockScope scope)
    {
        var pictures = source.Elements<W.Run>()
            .Select(run => run.GetFirstChild<W.Picture>())
            .OfType<W.Picture>()
            .Where(picture => picture.Find("txbxContent") != null)
            .ToList();
        if (pictures.Count == 0) return;

        if (pictures.All(picture => VmlStyle.Of(Outer(picture)).GetValueOrDefault("position") == "absolute"))
        {
            blocks.InsertRange(blocks.IndexOf(anchor), pictures.SelectMany(picture => Frames(ctx, picture)));
        }
        else if (pictures.Count == 1)
        {
            RenderContent(ctx, pictures[0], blocks, scope.Width, scope.TopLevelTables);
        }
        else
        {
            blocks.Add(SideBySide(ctx, pictures, scope.Width));
        }
    }

    // Word places several boxes of one paragraph beside each other; a one-row table without borders does the same.
    static Table SideBySide(WordRenderContext ctx, List<W.Picture> pictures, double width)
    {
        var boxes = pictures
            .Select(picture => (Picture: picture, Style: VmlStyle.Of(Outer(picture))))
            .OrderBy(box => VmlStyle.Points(box.Style.GetValueOrDefault("margin-left")))
            .ToList();

        var table = new Table();
        table.ColumnWidths.AddRange(boxes.Select(box => Math.Min(
            box.Style.TryGetValue("width", out var stated) ? VmlStyle.Points(stated) : DefaultBoxWidth, width / boxes.Count)));

        var row = table.AddRow();
        for (var i = 0; i < boxes.Count; i++)
            RenderContent(ctx, boxes[i].Picture, row.Cell(i).Blocks, table.ColumnWidths[i], topLevelTables: false);
        return table;
    }

    static void RenderContent(WordRenderContext ctx, W.Picture picture, List<Block> blocks, double width, bool topLevelTables)
    {
        foreach (var content in picture.Descendants().Where(d => d.LocalName == "txbxContent"))
        {
            var shape = content.Ancestors().FirstOrDefault(a => a.LocalName == "shape");
            WordBlockRenderer.Render(ctx, content, blocks,
                new BlockScope(width) { TopLevelTables = topLevelTables, Fill = shape == null ? null : Fill(shape) });
        }
    }

    static OpenXmlElement? Outer(W.Picture picture) =>
        picture.ChildElements.FirstOrDefault(c => c.LocalName is "group" or "shape" or "rect");

    static SKColor? Fill(OpenXmlElement shape) =>
        shape.Attribute("filled") is "f" or "false" || !ColorUtils.TryParse(shape.Attribute("fillcolor"), out var fill)
            ? null
            : fill;

    static IEnumerable<FloatingFrame> Frames(WordRenderContext ctx, W.Picture picture)
    {
        var outer = Outer(picture)!;
        var style = VmlStyle.Of(outer);
        var box = new Box(
            VmlStyle.Points(style.GetValueOrDefault("margin-left")), VmlStyle.Points(style.GetValueOrDefault("margin-top")),
            VmlStyle.Points(style.GetValueOrDefault("width")), VmlStyle.Points(style.GetValueOrDefault("height")));
        var placement = new Placement(
            style.GetValueOrDefault("mso-position-horizontal-relative") == "page" ? RelativeHorizontal.Page : RelativeHorizontal.Margin,
            WordBlockRenderer.VerticalAnchor(style.GetValueOrDefault("mso-position-vertical-relative")),
            outer.Find("wrap").Attribute("type"));

        if (outer.LocalName != "group") return [Frame(ctx, outer, box, placement)];

        // Shapes in a group are placed in the group's own units, which map onto the box the group takes.
        var (origin, size) = (VmlStyle.Pair(outer.Attribute("coordorigin")), VmlStyle.Pair(outer.Attribute("coordsize")));
        if (size.X <= 0 || size.Y <= 0) return [];

        var (scaleX, scaleY) = (box.Width / size.X, box.Height / size.Y);
        return outer.ChildElements.Where(c => c.LocalName is "shape" or "rect").Select(shape =>
        {
            var inner = VmlStyle.Of(shape);
            return Frame(ctx, shape, new Box(
                box.Left + (VmlStyle.Points(inner.GetValueOrDefault("left")) - origin.X) * scaleX,
                box.Top + (VmlStyle.Points(inner.GetValueOrDefault("top")) - origin.Y) * scaleY,
                VmlStyle.Points(inner.GetValueOrDefault("width")) * scaleX,
                VmlStyle.Points(inner.GetValueOrDefault("height")) * scaleY), placement);
        });
    }

    readonly record struct Box(double Left, double Top, double Width, double Height);

    readonly record struct Placement(RelativeHorizontal Horizontal, RelativeVertical Vertical, string? Wrap);

    static FloatingFrame Frame(WordRenderContext ctx, OpenXmlElement shape, Box box, Placement placement)
    {
        var inset = shape.Find("textbox").Attribute("inset")?.Split(',').Select(VmlStyle.Points).ToArray() ?? [];
        var frame = new FloatingFrame
        {
            Left = box.Left,
            Top = box.Top,
            Width = Math.Max(box.Width, 1),
            Height = box.Height,
            RelativeHorizontal = placement.Horizontal,
            RelativeVertical = placement.Vertical,
            ReservesSpace = placement.Wrap == "topAndBottom",
            WrapSide = placement.Wrap is "square" or "tight" or "through" ? WrapSide.Largest : WrapSide.None,
            InsetLeft = inset.Length > 0 ? inset[0] : DefaultSideInset,
            InsetTop = inset.Length > 1 ? inset[1] : DefaultEdgeInset,
            InsetRight = inset.Length > 2 ? inset[2] : DefaultSideInset,
            Fill = Fill(shape),
            Outline = shape.Attribute("stroked") is "f" or "false" ? null : new BorderEdge(
                VmlStyle.Points(shape.Attribute("strokeweight")) is > 0 and var weight ? weight : DefaultStrokeWeight,
                ColorUtils.TryParse(shape.Attribute("strokecolor"), out var stroke) ? stroke : SKColors.Black),
        };

        var scope = new BlockScope(Math.Max(frame.Width - frame.InsetLeft - frame.InsetRight, 1));
        foreach (var content in shape.Descendants().Where(d => d.LocalName == "txbxContent"))
            WordBlockRenderer.Render(ctx, content, frame.Blocks, scope);
        return frame;
    }
}
