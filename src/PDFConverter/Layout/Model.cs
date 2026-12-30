using SkiaSharp;

namespace PDFConverter.Layout;

internal enum ParagraphAlignment { Left, Center, Right, Justify }

internal enum VerticalAlignment { Top, Center, Bottom }

internal enum LinePattern { Solid, Dotted, Dash, DotDash, DotDotDash }

internal enum StrikeStyle { None, Single, Double }

internal enum TabAlignment { Left, Center, Right }

internal enum LineSpacingRule { Multiple, Exactly, AtLeast }

internal enum RelativeHorizontal { Page, Margin }

internal enum RelativeVertical { Page, Margin, Paragraph }

internal enum FieldKind { Page, NumPages }

internal enum WrapSide { None, Left, Right, Largest }

internal sealed record TextStyle(
    string? FontFamily,
    double Size,
    bool Bold = false,
    bool Italic = false,
    SKColor? Color = null,
    LinePattern? Underline = null,
    RunVerticalAlignment VerticalAlignment = RunVerticalAlignment.Baseline)
{
    public StrikeStyle Strike { get; init; }
    public SKColor? Highlight { get; init; }
    public double LetterSpacing { get; init; }
    public double WidthScale { get; init; } = 1;
    public bool UnderlineSkipsSpaces { get; init; }

    /// <summary>Pair kerning and ligatures: Word applies each only where the document asks, Excel never.</summary>
    public bool Kerning { get; init; }
    public bool Ligatures { get; init; }

    public static TextStyle Default { get; } = new(null, LayoutDefaults.FontSizePoints);
}

internal readonly record struct TabStop(double Position, TabAlignment Alignment = TabAlignment.Left);

internal readonly record struct BorderEdge(double Width, SKColor Color, LinePattern Pattern = LinePattern.Solid)
{
    public static BorderEdge None { get; } = new(0, SKColors.Black);
    public bool IsVisible => Width > 0;

    /// <summary>Dash and gap lengths in points, used in place of <see cref="Pattern"/>.</summary>
    public double[]? Dashes { get; init; }

    /// <summary>Two lines a third of the width each, with the same gap between them.</summary>
    public bool Double { get; init; }
}

internal sealed class Borders
{
    public BorderEdge? Top, Bottom, Left, Right;

    /// <summary>Runs the side edges through the corners, so wide edges meet without a notch.</summary>
    public bool Joined { get; set; }

}

internal abstract class Inline;

internal sealed class TextRun(string text, TextStyle style, string? url = null) : Inline
{
    public string Text { get; } = text;
    public TextStyle Style { get; } = style;
    public string? Url { get; } = url;
}

internal sealed class FieldRun(FieldKind kind, TextStyle style) : Inline
{
    public FieldKind Kind { get; } = kind;
    public TextStyle Style { get; } = style;

    /// <summary>Added to the number the field shows, as in a page number counted from another start.</summary>
    public int Offset { get; init; }
}

internal sealed class TabInline : Inline;

internal sealed class LineBreakInline(bool endsPage = false) : Inline
{
    public bool EndsPage { get; } = endsPage;
}

internal sealed class BookmarkInline(string name) : Inline
{
    public string Name { get; } = name;
}

internal sealed class InlineImage(ImageSource image, double width, double? height, string? url = null) : Inline
{
    public ImageSource Image { get; } = image;
    public double Width { get; } = width;
    public double? Height { get; } = height;
    public string? Url { get; } = url;

    public double ResolvedHeight => Height ?? Image.HeightFor(Width);
}

internal abstract class Block;

internal sealed class Paragraph : Block
{
    public List<Inline> Inlines { get; } = [];
    public ParagraphAlignment Alignment { get; set; }
    public double LeftIndent { get; set; }
    public double RightIndent { get; set; }
    public double FirstLineIndent { get; set; }
    public double SpaceBefore { get; set; }
    public double SpaceAfter { get; set; }
    public double? LineSpacing { get; set; }
    public LineSpacingRule LineSpacingRule { get; set; } = LineSpacingRule.Multiple;

    /// <summary>Spreadsheet line box: the font's leading goes above the text and this gap below it.</summary>
    public double? LineGapBelow { get; set; }
    public bool PageBreakBefore { get; set; }
    public SKColor? Shading { get; set; }
    public List<TabStop>? TabStops { get; set; }
    public bool TabsFromMargin { get; set; }
    public TextStyle DefaultStyle { get; set; } = TextStyle.Default;
    public bool NoWrap { get; set; }

    /// <summary>Word 2013 and later narrow the spaces of a justified line when that lets one more word fit.</summary>
    public bool NarrowsSpacesToFit { get; set; }

    /// <summary>Stretches a justified line that ends in a manual line break, as Word does unless told otherwise.</summary>
    public bool JustifiesLineBreaks { get; set; }
    public Borders? Borders { get; set; }
    public bool KeepWithNext { get; set; }
    public bool KeepTogether { get; set; }
    public bool WidowControl { get; set; } = true;
    public bool RightToLeft { get; set; }

    public bool IsEmpty => Inlines.All(inline => inline is BookmarkInline);

    public Paragraph Add(Inline inline)
    {
        Inlines.Add(inline);
        return this;
    }
}

internal sealed class Table : Block
{
    public List<double> ColumnWidths { get; } = [];
    public List<TableRow> Rows { get; } = [];
    public double LeftIndent { get; set; }
    public double SpaceBefore { get; set; }
    public double SpaceAfter { get; set; }
    public bool Centered { get; set; }
    public double Scale { get; set; } = 1;

    /// <summary>Shrinks the table until it is no taller than this many pages; 0 leaves the height alone.</summary>
    public int FitPagesTall { get; set; }

    /// <summary>The scales tried in turn, largest first, when fitting to <see cref="FitPagesTall"/>.</summary>
    public IReadOnlyList<double> FitScales { get; set; } = [];

    /// <summary>Index of the first header row; the header rows that follow it are repeated on later pages.</summary>
    public int HeaderStart { get; set; }
    public List<TableFloat> Floats { get; } = [];
    public double PaddingLeft { get; set; }
    public double PaddingRight { get; set; }
    public double PaddingTop { get; set; }
    public double PaddingBottom { get; set; }

    /// <summary>The room a cell keeps round its content, with what its borders take added at the top and bottom.</summary>
    public (double Left, double Right, double Top, double Bottom) PaddingOf(TableCell cell) =>
        (cell.PaddingLeft ?? PaddingLeft, cell.PaddingRight ?? PaddingRight,
            (cell.PaddingTop ?? PaddingTop) + cell.ExtraPaddingTop, (cell.PaddingBottom ?? PaddingBottom) + cell.ExtraPaddingBottom);

    public double Width => ColumnWidths.Sum();

    public double WidthOf(int column, int span)
    {
        double width = 0;
        for (var i = column; i < Math.Min(column + span, ColumnWidths.Count); i++) width += ColumnWidths[i];
        return width;
    }

    public TableRow AddRow()
    {
        var row = new TableRow(ColumnWidths.Count);
        Rows.Add(row);
        return row;
    }
}

internal sealed class TableRow(int columnCount)
{
    public TableCell?[] Cells { get; } = new TableCell?[columnCount];
    public double? MinHeight { get; set; }
    public bool ExactHeight { get; set; }

    /// <summary>How far content may run past <see cref="MinHeight"/> before the row grows to hold it.</summary>
    public double HeightSlack { get; set; }
    public bool IsHeader { get; set; }
    public bool PageBreakBefore { get; set; }
    public List<RowLine> Lines { get; } = [];
    public List<RowBox> Boxes { get; } = [];

    public TableCell Cell(int column) => Cells[column] ??= new TableCell();
}

internal interface IDrawingItem;

/// <summary>Items drawn over the cells, placed from the top of the row they start in.</summary>
internal sealed record TableFloat(int Row, double Top, double Height, List<IDrawingItem> Items)
{
    public double? MinX { get; init; }
    public double? MaxX { get; init; }
    public int? ClipTopRow { get; init; }
}

internal sealed record RowDrawing(double X, double Y, Drawing Drawing) : IDrawingItem;

internal readonly record struct RowLine(double StartX, double EndX, double OffsetY, SKColor Color, double Width,
    double? EndOffsetY = null) : IDrawingItem;

/// <summary>A rounded rectangle drawn whole from the row it starts in; radii of half its size make an ellipse.</summary>
internal sealed record RowShape(double X, double Y, double Width, double Height, double RadiusX, double RadiusY,
    SKColor? Fill, BorderEdge? Outline) : IDrawingItem;

internal sealed record RowText(double X, double Y, double Width, double Height, VerticalAlignment Anchor, List<Block> Blocks,
    double Degrees = 0)
    : IDrawingItem;

/// <summary>A slice of a circle; angles run clockwise from twelve o'clock.</summary>
internal sealed record RowPie(double CenterX, double CenterY, double Radius, double StartDegrees, double SweepDegrees,
    SKColor Fill, BorderEdge? Outline) : IDrawingItem;

internal sealed record RowPolygon(IReadOnlyList<(double X, double Y)> Points, SKColor? Fill, BorderEdge? Outline) : IDrawingItem;

internal sealed class Drawing(double width, double height) : Block
{
    public double Width { get; } = width;
    public double Height { get; } = height;
    public List<IDrawingItem> Items { get; } = [];
}

internal sealed class InlineDrawing(Drawing drawing) : Inline
{
    public Drawing Drawing { get; } = drawing;
}

internal sealed record RowImage(ImageSource Image, double OffsetX, double OffsetY, double Width, double Height) : IDrawingItem;

/// <summary>The part of a rectangle that crosses one row. A null edge offset means the rectangle continues past that side of the row.</summary>
internal sealed record RowBox(double StartX, double EndX, double? Top, double? Bottom, SKColor? Fill, BorderEdge? Outline);

internal sealed class TableCell
{
    public List<Block> Blocks { get; } = [];
    public int ColumnSpan { get; set; } = 1;
    public int RowSpan { get; set; } = 1;
    public SKColor? Shading { get; set; }
    public Borders Borders { get; } = new();
    public VerticalAlignment VerticalAlignment { get; set; }
    public double ExtraPaddingTop { get; set; }
    public double ExtraPaddingBottom { get; set; }

    /// <summary>Paddings that replace the table's own for this cell, edge by edge.</summary>
    public double? PaddingLeft, PaddingRight, PaddingTop, PaddingBottom;
    public bool BordersSpanColumns { get; set; } = true;
    public double OverflowLeft { get; set; }
    public double OverflowRight { get; set; }
    public bool ClipContent { get; set; }

    /// <summary>Keeps bottom or centre alignment when the content is taller than the cell, so the overflow is cut at the top.</summary>
    public bool AlignsOverflow { get; set; }
    public (SKColor Color, double Fraction)? Bar { get; set; }

    public Paragraph AddParagraph()
    {
        var paragraph = new Paragraph();
        Blocks.Add(paragraph);
        return paragraph;
    }
}

/// <summary>Something placed at an offset from its anchor, over the flow of the page.</summary>
internal abstract class Floating : Block
{
    public required double Left { get; init; }
    public required double Top { get; init; }
    public required double Width { get; init; }
    public double Height { get; init; }
    public RelativeHorizontal RelativeHorizontal { get; init; } = RelativeHorizontal.Margin;
    public RelativeVertical RelativeVertical { get; init; } = RelativeVertical.Paragraph;

    /// <summary>Text does not run beside it: what overlaps it, and what follows its paragraph, starts below it.</summary>
    public bool ReservesSpace { get; init; }
    public WrapSide WrapSide { get; init; }
    public double DistanceTop { get; init; }
    public double DistanceBottom { get; init; }
    public double DistanceLeft { get; init; }
    public double DistanceRight { get; init; }
}

internal sealed class FloatingImage : Floating
{
    public required ImageSource Image { get; init; }
    public string? Url { get; init; }
}

/// <summary>A rectangle, or with no height a level line.</summary>
internal sealed class FloatingShape : Floating
{
    public SKColor? Fill { get; init; }
    public BorderEdge? Outline { get; init; }
}

internal sealed class FloatingFrame : Floating
{
    public List<Block> Blocks { get; } = [];
    public SKColor? Fill { get; init; }
    public BorderEdge? Outline { get; init; }
    public double InsetLeft { get; init; }
    public double InsetTop { get; init; }
    public double InsetRight { get; init; }
}

internal sealed class HeaderFooter
{
    public List<Block> Blocks { get; } = [];
    public bool IsEmpty => Blocks.Count == 0;
}

internal sealed record PageArt(ImageSource Image, double Width, double Height, double Left = 0, double Top = 0);

internal sealed class Section
{
    public double PageWidth { get; set; } = 595.276;
    public double PageHeight { get; set; } = 841.89;
    public double LeftMargin { get; set; } = 72;
    public double RightMargin { get; set; } = 72;
    public double TopMargin { get; set; } = 72;
    public double BottomMargin { get; set; } = 72;
    public double HeaderDistance { get; set; } = 36;
    public double FooterDistance { get; set; } = 36;
    public bool DifferentFirstPage { get; set; }
    public bool OddAndEvenPages { get; set; }
    public bool CenterVertically { get; set; }

    /// <summary>Starts the body below a header taller than the top margin, and ends it above such a footer.</summary>
    public bool BodyClearsHeaders { get; set; }

    /// <summary>Number shown on the section's first page; null continues from the page before.</summary>
    public int? FirstPageNumber { get; set; }

    public HeaderFooter PrimaryHeader { get; } = new();
    public HeaderFooter FirstPageHeader { get; } = new();
    public HeaderFooter EvenPageHeader { get; } = new();
    public HeaderFooter PrimaryFooter { get; } = new();
    public HeaderFooter FirstPageFooter { get; } = new();
    public HeaderFooter EvenPageFooter { get; } = new();

    public List<PageArt> Backgrounds { get; } = [];
    public List<Block> Blocks { get; } = [];

    public double ContentWidth => PageWidth - LeftMargin - RightMargin;

    public Paragraph AddParagraph()
    {
        var paragraph = new Paragraph();
        Blocks.Add(paragraph);
        return paragraph;
    }

    public Table AddTable()
    {
        var table = new Table();
        Blocks.Add(table);
        return table;
    }
}

internal sealed class Document
{
    public List<Section> Sections { get; } = [];
    public string? Title { get; set; }
    public string? Author { get; set; }
    public string? Subject { get; set; }
    public string? Keywords { get; set; }

    public Section AddSection()
    {
        var section = new Section();
        Sections.Add(section);
        return section;
    }
}

