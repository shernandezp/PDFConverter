using DocumentFormat.OpenXml;
using PDFConverter.Layout;
using SkiaSharp;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

internal static class WordTableRenderer
{
    const double CellImageWidthShare = 0.9;
    const string DrawingMlNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string WordprocessingMlNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    readonly record struct GridCell(W.TableCell Source, int Column, int Span)
    {
        public W.TableCellProperties? Properties => Source.GetFirstChild<W.TableCellProperties>();

        public bool ContinuesMerge => Properties?.GetFirstChild<W.VerticalMerge>() is { } merge
            && (merge.Val == null || merge.Val.Value == W.MergedCellValues.Continue);

        public bool StartsMerge =>
            Properties?.GetFirstChild<W.VerticalMerge>()?.Val?.Value == W.MergedCellValues.Restart;
    }

    public static Table? Build(WordRenderContext ctx, W.Table table, double availableWidth, bool topLevel)
    {
        var sourceRows = table.Elements<W.TableRow>().ToList();
        if (sourceRows.Count == 0) return null;

        var grid = sourceRows.Select(GridCells).ToList();
        var properties = table.GetFirstChild<W.TableProperties>();
        var widths = ColumnWidths(table, grid, availableWidth);
        var margins = WordHelpers.GetTableCellMargins(ctx.MainPart, properties);

        var target = new Table
        {
            PaddingLeft = margins.Left, PaddingRight = margins.Right, PaddingTop = margins.Top, PaddingBottom = margins.Bottom,
        };
        target.ColumnWidths.AddRange(widths);
        if (topLevel)
            target.LeftIndent = Indent(properties, availableWidth - widths.Sum(), ctx.Styles.LaysOutAsWord2013 ? 0 : margins.Left);

        var borders = WordHelpers.ResolveTableBorders(ctx.MainPart, properties);
        var firstRowStyle = topLevel ? ConditionalStyle(ctx, properties, W.TableStyleOverrideValues.FirstRow) : null;
        var firstColumnStyle = topLevel ? ConditionalStyle(ctx, properties, W.TableStyleOverrideValues.FirstColumn) : null;
        var mergesBelow = MeasureVerticalMerges(grid);

        for (var r = 0; r < grid.Count; r++)
        {
            var row = target.AddRow();
            ApplyRowProperties(row, sourceRows[r]);
            var inFirstRow = WordHelpers.IsFirstRow(sourceRows[r], properties, r);

            foreach (var source in grid[r].Where(cell => !cell.ContinuesMerge))
            {
                var cell = row.Cell(source.Column);
                cell.ColumnSpan = source.Span;
                cell.RowSpan = 1 + mergesBelow.GetValueOrDefault((r, source.Column));

                var style = inFirstRow ? firstRowStyle
                    : WordHelpers.IsFirstColumn(source.Source, properties, source.Column) ? firstColumnStyle
                    : null;
                var cellProperties = source.Properties;
                ApplyShading(cell, cellProperties, style);
                ApplyMargins(cell, cellProperties);
                ApplyVerticalAlignment(cell, cellProperties);
                WordBorders.Apply(cell.Borders, cellProperties?.GetFirstChild<W.TableCellBorders>(), borders,
                    (r == 0, r + cell.RowSpan == grid.Count, source.Column == 0, source.Column + source.Span == widths.Count));

                var textWidth = widths.Skip(source.Column).Take(source.Span).Sum()
                    - (cell.PaddingLeft ?? margins.Left) - (cell.PaddingRight ?? margins.Right);
                RenderCellContent(ctx, cell, source.Source, textWidth, style);
            }

            if (grid[r].Count == 0) RenderDrawingMlRow(ctx, sourceRows[r], row, borders, (r == 0, r == grid.Count - 1));
        }

        ReserveBorderRoom(target);
        return target;
    }

    static List<GridCell> GridCells(W.TableRow row)
    {
        var cells = new List<GridCell>();
        var column = 0;
        foreach (var cell in row.Elements<W.TableCell>())
        {
            var span = Math.Max(1, (int)(cell.GetFirstChild<W.TableCellProperties>()?.GetFirstChild<W.GridSpan>()?.Val?.Value ?? 1));
            cells.Add(new GridCell(cell, column, span));
            column += span;
        }
        return cells;
    }

    static List<double> ColumnWidths(W.Table table, List<List<GridCell>> grid, double availableWidth)
    {
        var columnCount = Math.Max(1, grid.Max(cells => cells.Sum(cell => cell.Span)));

        var widths = WordHelpers.GetTableGridColumnWidths(table, availableWidth);
        if (widths.Count > columnCount) widths.RemoveRange(columnCount, widths.Count - columnCount);
        var fallback = availableWidth > 0 ? availableWidth / columnCount : LayoutDefaults.TableColumnWidthPoints;
        while (widths.Count < columnCount) widths.Add(fallback);

        var total = widths.Sum();
        var stated = WordHelpers.GetTableWidth(table.GetFirstChild<W.TableProperties>(), availableWidth);
        if (stated is > 0 && total > 0) total = Rescale(widths, stated.Value / total);
        if (availableWidth > 0 && total > availableWidth) Rescale(widths, availableWidth / total);
        return widths;
    }

    static double Rescale(List<double> widths, double factor)
    {
        for (var i = 0; i < widths.Count; i++) widths[i] *= factor;
        return widths.Sum();
    }

    static Dictionary<(int Row, int Column), int> MeasureVerticalMerges(List<List<GridCell>> grid)
    {
        var mergesBelow = new Dictionary<(int, int), int>();
        for (var r = 0; r < grid.Count; r++)
        {
            foreach (var start in grid[r].Where(cell => cell.StartsMerge))
            {
                var continued = Enumerable.Range(r + 1, grid.Count - r - 1)
                    .TakeWhile(row => grid[row].Any(cell => cell.Column == start.Column && cell.ContinuesMerge))
                    .Count();
                if (continued > 0) mergesBelow[(r, start.Column)] = continued;
            }
        }
        return mergesBelow;
    }

    static double Indent(W.TableProperties? properties, double slack, double firstCellTextOffset)
    {
        var justification = properties?.TableJustification?.Val?.Value;
        if (slack > 0 && justification == W.TableRowAlignmentValues.Center) return slack / 2;
        if (slack > 0 && justification == W.TableRowAlignmentValues.Right) return slack;
        return Units.TwipsToPoints(properties?.TableIndentation?.Width?.Value ?? 0) - firstCellTextOffset;
    }

    static W.TableStyleProperties? ConditionalStyle(WordRenderContext ctx, W.TableProperties? properties,
        W.TableStyleOverrideValues kind) =>
        WordHelpers.GetTableStyleConditionalFormatting(ctx.MainPart, properties, kind);

    static void RenderCellContent(WordRenderContext ctx, TableCell cell, W.TableCell source, double width,
        W.TableStyleProperties? style)
    {
        var run = style?.RunPropertiesBaseStyle;
        WordBlockRenderer.Render(ctx, source, cell.Blocks, new BlockScope(width)
        {
            Inline = new InlineOptions(
                MaxImageWidthPoints: width * CellImageWidthShare,
                ConditionalBold: WordHelpers.IsOn(run?.Bold) == true,
                ConditionalColor: run?.Color?.Val?.Value),
            Place = image => image.IsPositionedAnchor && !image.IsBackground ? ImagePlacement.Floating : ImagePlacement.Inline,
        });
        if (cell.Blocks.Count == 0) ctx.Prepare(cell.AddParagraph());
    }

    static void ApplyRowProperties(TableRow row, W.TableRow sourceRow)
    {
        var rowProperties = sourceRow.GetFirstChild<W.TableRowProperties>();
        if (rowProperties?.GetFirstChild<W.TableRowHeight>() is { Val.HasValue: true } height)
        {
            row.MinHeight = Units.TwipsToPoints(height.Val.Value);
            row.ExactHeight = height.HeightType?.Value == W.HeightRuleValues.Exact;
        }
        row.IsHeader = rowProperties?.GetFirstChild<W.TableHeader>() != null;
    }

    static void ApplyShading(TableCell cell, W.TableCellProperties? properties, W.TableStyleProperties? style)
    {
        if (ColorUtils.TryParse(properties?.GetFirstChild<W.Shading>()?.Fill?.Value, out var color)
            || ColorUtils.TryParse(style?.TableStyleConditionalFormattingTableCellProperties
                ?.GetFirstChild<W.Shading>()?.Fill?.Value, out color))
            cell.Shading = color;
    }

    static void ApplyMargins(TableCell cell, W.TableCellProperties? properties)
    {
        if (properties?.GetFirstChild<W.TableCellMargin>() is not { } own) return;
        cell.PaddingTop = Units.TwipsToPoints(own.TopMargin?.Width?.Value);
        cell.PaddingBottom = Units.TwipsToPoints(own.BottomMargin?.Width?.Value);
        cell.PaddingLeft = Units.TwipsToPoints(own.LeftMargin?.Width?.Value ?? own.StartMargin?.Width?.Value);
        cell.PaddingRight = Units.TwipsToPoints(own.RightMargin?.Width?.Value ?? own.EndMargin?.Width?.Value);
    }

    static void ApplyVerticalAlignment(TableCell cell, W.TableCellProperties? properties)
    {
        var alignment = properties?.GetFirstChild<W.TableCellVerticalAlignment>()?.Val?.Value;
        if (alignment == null) return;
        cell.VerticalAlignment =
            alignment == W.TableVerticalAlignmentValues.Center ? VerticalAlignment.Center :
            alignment == W.TableVerticalAlignmentValues.Bottom ? VerticalAlignment.Bottom :
            VerticalAlignment.Top;
    }

    // Word gives every horizontal border its own room: half of its width comes out of the cells on each side.
    static void ReserveBorderRoom(Table table)
    {
        var count = table.Rows.Count;
        var edges = new double[count + 1];
        for (var r = 0; r < count; r++)
        {
            foreach (var cell in table.Rows[r].Cells.OfType<TableCell>())
            {
                edges[r] = Math.Max(edges[r], Width(cell.Borders.Top));
                edges[r + cell.RowSpan] = Math.Max(edges[r + cell.RowSpan], Width(cell.Borders.Bottom));
            }
        }

        for (var r = 0; r < count; r++)
        {
            var row = table.Rows[r];
            foreach (var cell in row.Cells.OfType<TableCell>())
            {
                cell.ExtraPaddingTop += edges[r] / 2;
                cell.ExtraPaddingBottom += edges[r + cell.RowSpan] / 2;
            }
            if (row.MinHeight is { } height && !row.ExactHeight) row.MinHeight = height + (edges[r] + edges[r + 1]) / 2;
        }
        (table.SpaceBefore, table.SpaceAfter) = (edges[0] / 2, edges[count] / 2);

        static double Width(BorderEdge? edge) => edge is { IsVisible: true } visible ? visible.Width : 0;
    }

    // Word sometimes writes DrawingML cells (a:tc) in an ordinary row; they hold text and links, nothing else.
    static void RenderDrawingMlRow(WordRenderContext ctx, W.TableRow sourceRow, TableRow row, W.TableBorders? borders,
        (bool Top, bool Bottom) onEdge)
    {
        var cells = sourceRow.ChildElements
            .Where(cell => cell.LocalName == "tc" && cell.NamespaceUri == DrawingMlNamespace)
            .Take(row.Cells.Length)
            .ToList();

        for (var column = 0; column < cells.Count; column++)
        {
            var cell = row.Cell(column);
            WordBorders.Apply(cell.Borders, null, borders, (onEdge.Top, onEdge.Bottom, column == 0, column == row.Cells.Length - 1));

            var target = ctx.Prepare(cell.AddParagraph());
            foreach (var child in cells[column].ChildElements.Where(c => c.LocalName == "p").SelectMany(p => p.ChildElements))
            {
                if (child.LocalName == "hyperlink" && child.NamespaceUri == WordprocessingMlNamespace)
                    AddDrawingMlHyperlink(ctx, child, target);
                else if (child.LocalName == "r" && child.NamespaceUri == DrawingMlNamespace)
                    target.Add(new TextRun(DrawingMlText(child), target.DefaultStyle));
            }
        }
    }

    static void AddDrawingMlHyperlink(WordRenderContext ctx, OpenXmlElement source, Paragraph target)
    {
        var relationshipId = source.GetAttributes()
            .FirstOrDefault(a => a.LocalName == "id" && a.NamespaceUri == RelationshipsNamespace).Value;
        var url = WordHelpers.HyperlinkTarget(ctx.MainPart, relationshipId);

        var text = DrawingMlText(source);
        if (string.IsNullOrEmpty(text)) text = url ?? string.Empty;
        if (string.IsNullOrEmpty(text)) return;

        var style = target.DefaultStyle with { Color = SKColors.Blue, Underline = LinePattern.Solid };
        target.Add(new TextRun(text, style, url));
    }

    static string DrawingMlText(OpenXmlElement source) =>
        string.Concat(source.Descendants().Where(d => d.LocalName == "t").Select(d => d.InnerText));
}
