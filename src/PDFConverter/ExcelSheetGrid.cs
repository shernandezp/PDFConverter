using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace PDFConverter;

internal sealed class ExcelSheet
{
    const int EstimatedColumns = 256;
    const double RowScaleTolerance = 0.1;

    public required S.Worksheet Worksheet { get; init; }
    public required ExcelStyles Styles { get; init; }
    public required List<(S.Row Row, int Index, List<(S.Cell Cell, int Column)> Cells)> Rows { get; init; }
    public required List<(int startRow, int startCol, int endRow, int endCol)> Merges { get; init; }
    public required List<ExcelHelpers.ConnectorLineInfo> Connectors { get; init; }
    public required List<ExcelHelpers.RectangleInfo> Rectangles { get; init; }
    public required List<ExcelHelpers.ShapeInfo> Shapes { get; init; }
    public required List<(int Row, int Column, string Url)> Links { get; init; }
    public required List<string> DrawingsNotDrawn { get; init; }
    public required double RowScale { get; init; }
    public required double DefaultRowHeight { get; init; }
    public required bool HidesRowsByDefault { get; init; }
    public (int Row, int Column)? LastUsed { get; private set; }

    List<double> _columnWidths = [];

    public static ExcelSheet Read(WorksheetPart part, S.Worksheet worksheet, ExcelStyles styles)
    {
        var format = worksheet.SheetFormatProperties;
        var rowScale = PrintRowScale(format, styles);
        var drawings = ExcelHelpers.ReadDrawings(part, styles);
        var sheet = new ExcelSheet
        {
            Worksheet = worksheet,
            Styles = styles,
            Rows = ExcelHelpers.ReadRows(worksheet),
            Merges = ExcelHelpers.GetMergeCellRanges(worksheet),
            Connectors = drawings.Connectors,
            Rectangles = drawings.Rectangles,
            Shapes = drawings.Shapes,
            DrawingsNotDrawn = drawings.NotDrawn,
            Links = ExcelHelpers.GetHyperlinks(part, worksheet).ToList(),
            RowScale = rowScale,
            DefaultRowHeight = (format?.DefaultRowHeight?.Value is > 0 and var given ? given : LayoutDefaults.ExcelRowHeightPoints) * rowScale,
            HidesRowsByDefault = format?.ZeroHeight?.Value == true,
        };
        sheet.LastUsed = sheet.FindLastUsed();
        return sheet;
    }

    public List<double> WidthsThrough(int column)
    {
        if (column >= _columnWidths.Count)
            _columnWidths = ExcelHelpers.GetWorksheetColumnWidths(Worksheet, Styles.DefaultFont.Digit, Math.Max(column + 1, EstimatedColumns));
        return _columnWidths;
    }

    public (int Row, int Column) EndOf(ExcelHelpers.ShapeInfo shape)
    {
        if (shape.HasEndCell)
            return (ExcelSheetGrid.LastIndex(shape.FromRow, shape.ToRow, shape.ToRowOffsetPoints),
                ExcelSheetGrid.LastIndex(shape.FromCol, shape.ToCol, shape.ToColumnOffsetPoints));

        var widths = WidthsThrough(0);
        var column = shape.FromCol;
        for (var left = shape.FromColumnOffsetPoints + (shape.WidthPoints ?? 0); column < widths.Count - 1 && left > widths[column]; column++)
            left -= widths[column];
        return (shape.FromRow + (int)((shape.FromRowOffsetPoints + (shape.HeightPoints ?? 0)) * RowScale / DefaultRowHeight), column);
    }

    (int Row, int Column)? FindLastUsed()
    {
        var (found, lastRow, lastColumn) = (false, 0, 0);
        void Use(int row, int column) => (found, lastRow, lastColumn) = (true, Math.Max(lastRow, row), Math.Max(lastColumn, column));

        foreach (var (_, rowIndex, cells) in Rows)
            foreach (var (_, column) in cells.Where(entry => Occupies(entry.Cell))) Use(rowIndex, column);

        // A merge that runs to the edge of the sheet says nothing about how far the sheet is used.
        foreach (var merge in Merges)
            Use(merge.endRow >= CellRange.LastSheetRow ? merge.startRow : merge.endRow,
                merge.endCol >= CellRange.LastSheetColumn ? merge.startCol : merge.endCol);

        foreach (var line in Connectors) Use(line.Row, line.ToCol);
        foreach (var shape in Rectangles)
            Use(ExcelSheetGrid.LastRow(shape), shape.ToColumnOffsetPoints > 0 ? shape.ToCol : shape.ToCol - 1);
        foreach (var end in Shapes.Select(EndOf)) Use(end.Row, end.Column);
        return found ? (lastRow, lastColumn) : null;
    }

    bool Occupies(S.Cell cell)
    {
        if (!string.IsNullOrEmpty(cell.CellValue?.Text) || cell.CellFormula != null || cell.InlineString != null) return true;

        var style = Styles.GetCellStyle(cell.StyleIndex?.Value);
        var borders = style.Borders;
        return style.FillColor != null
            || borders.TopWidth > 0 || borders.BottomWidth > 0 || borders.LeftWidth > 0 || borders.RightWidth > 0;
    }

    static double PrintRowScale(S.SheetFormatProperties? format, ExcelStyles styles)
    {
        if (format?.DefaultRowHeight?.Value is not > 0 || format.CustomHeight?.Value == true) return 1;
        var scale = styles.DefaultFont.RowHeight / format.DefaultRowHeight.Value;
        return Math.Abs(scale - 1) < RowScaleTolerance ? scale : 1;
    }
}

internal readonly record struct MergeRange(int StartRow, int StartColumn, int EndRow, int EndColumn);

internal readonly record struct RowConnector(double StartPoints, double EndPoints, double OffsetPoints, string? LineColor, double LineWidthPoints);

internal readonly record struct RectangleSlice(double StartPoints, double EndPoints, double? Top, double? Bottom,
    ExcelHelpers.RectangleInfo Shape);

internal sealed class ExcelSheetGrid
{
    public required int MinRow { get; init; }
    public required int MinColumn { get; init; }
    public required int RowCount { get; init; }
    public required int ColumnCount { get; init; }
    public required S.Cell?[,] Cells { get; init; }
    public required double?[] RowHeights { get; init; }
    public required bool[] ClipsToHeight { get; init; }
    public required bool[] HiddenRows { get; init; }
    public required uint?[] RowStyles { get; init; }
    public required Dictionary<int, uint> ColumnStyles { get; init; }
    public required (int Start, int End)? TitleRows { get; init; }
    public required double DefaultRowHeight { get; init; }
    public required double RowScale { get; init; }
    public required bool ShowZeros { get; init; }
    public required Dictionary<int, double> SheetRowHeights { get; init; }
    public required List<double> ColumnWidths { get; init; }
    public required List<double> SheetColumnWidths { get; init; }
    public required List<double> PrintedColumnWidths { get; init; }
    public required int FirstPrintedRow { get; init; }
    public required int FirstPrintedColumn { get; init; }
    public required int LastTitleColumn { get; init; }
    public required bool IsPartial { get; init; }
    public required Dictionary<int, List<RowConnector>> Connectors { get; init; }
    public required Dictionary<int, List<RectangleSlice>> Rectangles { get; init; }
    public required List<ExcelHelpers.ShapeInfo> Shapes { get; init; }
    public required ExcelStyles Styles { get; init; }
    public required Dictionary<(int Row, int Column), S.Cell> MergeAnchors { get; init; }
    public Dictionary<(int Row, int Column), MergeRange> MergeOf { get; } = [];
    public HashSet<(int Row, int Column)> CoveredByMerge { get; } = [];
    public Dictionary<(int Row, int Column), string> Links { get; } = [];
    public Dictionary<(int Row, int Column), ConditionalFormat> Conditional { get; set; } = [];

    public double TableWidth => ColumnWidths.Sum();

    public double TotalHeight => Enumerable.Range(0, RowCount).Sum(RowHeight);

    public double RowHeight(int row) => RowHeights[row] ?? DefaultRowHeight;

    static double SheetOffset(List<double> widths, int column)
    {
        double offset = 0;
        for (var i = 0; i < column && i < widths.Count; i++) offset += widths[i];
        return offset;
    }

    /// <summary>Where the printed columns start in the table, after any title columns repeated before them.</summary>
    public double PrintedStart => SheetOffset(PrintedColumnWidths, FirstPrintedColumn) - SheetOffset(PrintedColumnWidths, MinColumn);

    public bool IsTitleColumn(int sheetColumn) => sheetColumn <= LastTitleColumn;

    // A column before the printed ones, on an earlier column page, lands left of the table by its true distance.
    public double SheetStart(int sheetColumn, double offsetPoints) => IsTitleColumn(sheetColumn)
        ? SheetOffset(SheetColumnWidths, sheetColumn) - SheetOffset(SheetColumnWidths, MinColumn) + offsetPoints
        : PrintedStart + SheetOffset(SheetColumnWidths, sheetColumn) - SheetOffset(SheetColumnWidths, FirstPrintedColumn)
            + offsetPoints;

    public double SheetRowHeight(int sheetRow) => SheetRowHeights.GetValueOrDefault(sheetRow, DefaultRowHeight);

    public double SheetHeight(int fromSheetRow, int toSheetRow)
    {
        double height = 0;
        for (var row = fromSheetRow; row < toSheetRow; row++) height += SheetRowHeight(row);
        return height;
    }

    public S.Cell? CellAt(int row, int column) =>
        row >= 0 && row < RowCount && column >= 0 && column < ColumnCount ? Cells[row, column] : null;

    /// <summary>A cell that names no style uses the first one; where there is no cell, the row's or column's style applies.</summary>
    public uint StyleIndexAt(int row, int column) => Cells[row, column] is { } cell
        ? cell.StyleIndex?.Value ?? 0
        : RowStyles[row] ?? ColumnStyles.GetValueOrDefault(MinColumn + column);

    bool IsFree(int row, int column)
    {
        if (column < 0 || column >= ColumnCount || CoveredByMerge.Contains((row, column))) return false;
        var cell = CellAt(row, column);
        return cell == null || ExcelTableRenderer.ReadCellValue(cell, Styles).Length == 0;
    }

    public double FreeWidthRight(int row, int column)
    {
        double width = 0;
        var c = column;
        for (; IsFree(row, c); c++) width += ColumnWidths[c];
        return c >= ColumnCount && !IsPartial ? width + PastLastColumn : width;
    }

    // Past the last column in use the sheet is empty, so text there runs on towards the edge of the page.
    const double PastLastColumn = 5000;

    public double ContinuousWidth(int row, int column)
    {
        double width = 0;
        for (var c = column; IsFree(row, c) && string.Equals(Styles.GetCellStyle(StyleIndexAt(row, c)).HorizontalAlignment,
                 "centerContinuous", StringComparison.OrdinalIgnoreCase); c++)
            width += ColumnWidths[c];
        return width;
    }

    public double FreeWidthLeft(int row, int column)
    {
        double width = 0;
        for (var c = column; IsFree(row, c); c--) width += ColumnWidths[c];
        return width;
    }

    public bool IsHidden(int row, int column) => HiddenRows[row] || ColumnWidths[column] <= 0;

    public bool IsSplit(MergeRange merge) => IsPartial && (merge.StartColumn < 0 || merge.EndColumn >= ColumnCount);

    // Excel clips text to a fixed row height. A line none of whose ink falls inside the cell is left out,
    // so it does not sit unseen in the page's text.
    public bool HidesText(int row, int rowSpan, VerticalAlignment alignment, ExcelFontMeasure font, double inkTop, double inkBottom)
    {
        double height = 0;
        for (var r = row; r < row + rowSpan && r < RowCount; r++)
        {
            if (!ClipsToHeight[r]) return false;
            height += RowHeight(r);
        }

        var line = font.Ascent + font.Descent + ExcelFontMetrics.LineGap;
        var baseline = alignment switch
        {
            VerticalAlignment.Bottom => height - RowDescent(row) - ExcelFontMetrics.LineGap,
            VerticalAlignment.Center => (height - line) / 2 + ExcelFontMetrics.EdgeInset + font.Ascent,
            _ => ExcelFontMetrics.EdgeInset + font.Ascent,
        };
        return baseline + inkBottom <= 0 || baseline + inkTop >= height;
    }

    readonly Dictionary<int, double> _rowDescents = [];

    public double RowDescent(int row)
    {
        if (_rowDescents.TryGetValue(row, out var known)) return known;

        var deepest = Styles.DefaultFont.Descent;
        for (var column = 0; column < ColumnCount; column++)
        {
            if (Cells[row, column] is not { } cell || cell.CellValue == null && cell.InlineString == null) continue;
            var style = Styles.GetCellStyle(cell.StyleIndex?.Value);
            deepest = Math.Max(deepest, Styles.Fonts.For(style.FontFamily,
                style.FontSize ?? LayoutDefaults.ExcelFontSizePoints, style.Bold, style.Italic).Descent);
        }
        return _rowDescents[row] = deepest;
    }

    public IEnumerable<string> FormulasWithoutValue()
    {
        for (var row = 0; row < RowCount; row++)
            for (var column = 0; column < ColumnCount; column++)
                if (Cells[row, column] is { CellFormula: not null } cell
                    && (cell.CellValue == null || cell.CellValue.Text.Length == 0 && cell.DataType?.Value != S.CellValues.String)
                    && !IsHidden(row, column))
                    yield return ExcelHelpers.CellName(MinRow + row, MinColumn + column);
    }

    public bool HasVisibleMerge(int row, int column)
    {
        if (MergeAnchoredAt(row, column) is not { } merge) return false;

        var visibleRow = false;
        for (var r = merge.StartRow; r <= merge.EndRow && r < RowCount; r++) visibleRow |= !HiddenRows[r];
        var visibleColumn = false;
        for (var c = merge.StartColumn; c <= merge.EndColumn && c < ColumnCount; c++) visibleColumn |= ColumnWidths[c] > 0;
        return visibleRow && visibleColumn;
    }

    const long MaxPrintedCells = 20_000_000;

    readonly record struct Bounds(int MinRow, int MinColumn, int MaxRow, int MaxColumn, int FirstPrintedRow, int FirstPrintedColumn,
        (int Start, int End)? Titles, (int Start, int End)? TitleColumns)
    {
        public int RowCount => MaxRow - MinRow + 1;
        public int ColumnCount => MaxColumn - MinColumn + 1;

        public bool Shows(CellRange print, int fromRow, int toRow, int fromColumn, int toColumn) =>
            (toRow >= print.StartRow && fromRow <= print.EndRow || Titles is { } rows && toRow >= rows.Start && fromRow <= rows.End)
            && (toColumn >= print.StartColumn && fromColumn <= print.EndColumn
                || TitleColumns is { } columns && toColumn >= columns.Start && fromColumn <= columns.End);
    }

    sealed class RowData(int rowCount, int columnCount)
    {
        public S.Cell?[,] Cells { get; } = new S.Cell?[rowCount, columnCount];
        public double?[] Heights { get; } = new double?[rowCount];
        public bool[] ClipsToHeight { get; } = new bool[rowCount];
        public bool[] Hidden { get; } = new bool[rowCount];
        public uint?[] Styles { get; } = new uint?[rowCount];
        public Dictionary<int, double> SheetHeights { get; } = [];
        public Dictionary<(int Row, int Column), S.Cell> MergeAnchors { get; } = [];
    }

    public static ExcelSheetGrid? Build(ExcelSheet source, CellRange? area,
        (int Start, int End)? titles, (int Start, int End)? titleColumns)
    {
        if (BoundsOf(source, area, titles, titleColumns) is not { } bounds) return null;
        if ((long)bounds.RowCount * bounds.ColumnCount > MaxPrintedCells)
            throw new InvalidOperationException(
                $"The sheet's printed range of {bounds.RowCount} rows by {bounds.ColumnCount} columns is too large to convert.");

        var rows = LoadRows(source, bounds);
        bool Printed(int fromRow, int toRow, int fromColumn, int toColumn) =>
            area is not { } print || bounds.Shows(print, fromRow, toRow, fromColumn, toColumn);
        bool Collapsed(ExcelHelpers.ShapeInfo shape) => shape.SizesWithCells
            && Enumerable.Range(shape.FromRow, Math.Max(source.EndOf(shape).Row - shape.FromRow, 0) + 1)
                .All(sheetRow => rows.SheetHeights.GetValueOrDefault(sheetRow, 1) == 0);

        var sheetColumnWidths = source.WidthsThrough(bounds.MaxColumn);
        var printedColumnWidths = sheetColumnWidths.ToList();
        if (bounds.TitleColumns is { } beside)
            for (var column = beside.End + 1; column < bounds.FirstPrintedColumn; column++) printedColumnWidths[column] = 0;

        var grid = new ExcelSheetGrid
        {
            MinRow = bounds.MinRow,
            MinColumn = bounds.MinColumn,
            RowCount = bounds.RowCount,
            ColumnCount = bounds.ColumnCount,
            Cells = rows.Cells,
            RowHeights = rows.Heights,
            ClipsToHeight = rows.ClipsToHeight,
            HiddenRows = rows.Hidden,
            RowStyles = rows.Styles,
            ColumnStyles = ColumnStylesOf(source.Worksheet, bounds),
            FirstPrintedRow = bounds.FirstPrintedRow - bounds.MinRow,
            FirstPrintedColumn = bounds.FirstPrintedColumn,
            LastTitleColumn = bounds.TitleColumns is { } titled && titled.End < bounds.FirstPrintedColumn ? titled.End : bounds.MinColumn - 1,
            IsPartial = area != null,
            TitleRows = bounds.Titles is { } kept ? (kept.Start - bounds.MinRow, Math.Min(kept.End, bounds.MaxRow) - bounds.MinRow) : null,
            DefaultRowHeight = source.HidesRowsByDefault ? 0 : source.DefaultRowHeight,
            RowScale = source.RowScale,
            ShowZeros = source.Worksheet.SheetViews?.Elements<S.SheetView>().FirstOrDefault()?.ShowZeros?.Value != false,
            SheetRowHeights = rows.SheetHeights,
            ColumnWidths = printedColumnWidths.GetRange(bounds.MinColumn, bounds.ColumnCount),
            SheetColumnWidths = sheetColumnWidths,
            PrintedColumnWidths = printedColumnWidths,
            Connectors = PlaceConnectors(source, bounds, rows.Hidden, printedColumnWidths,
                source.Connectors.Where(line => Printed(line.Row, line.Row, line.FromCol, line.ToCol))),
            Rectangles = SliceRectangles(source, bounds, rows.Hidden, printedColumnWidths,
                source.Rectangles.Where(shape => Printed(shape.FromRow, LastRow(shape), shape.FromCol, shape.ToCol))),
            Shapes = source.Shapes.Where(shape => source.EndOf(shape) is var end
                && Printed(shape.FromRow, end.Row, shape.FromCol, end.Column) && !Collapsed(shape)).ToList(),
            Styles = source.Styles,
            MergeAnchors = rows.MergeAnchors,
        };

        foreach (var link in source.Links)
            grid.Links[(link.Row - bounds.MinRow, link.Column - bounds.MinColumn)] = link.Url;
        grid.IndexMerges(source.Merges);
        return grid;
    }

    // Excel prints from the first cell of the sheet, whether or not anything is in it, and a print area whole.
    static Bounds? BoundsOf(ExcelSheet source, CellRange? area, (int Start, int End)? titles, (int Start, int End)? titleColumns)
    {
        if (source.LastUsed is not { } last) return null;

        static (int Start, int End)? Within((int Start, int End)? range, int last) =>
            range is { } stated ? (stated.Start, Math.Min(stated.End, last)) : null;
        (titles, titleColumns) = (Within(titles, last.Row), Within(titleColumns, last.Column));

        var (minRow, minColumn, maxRow, maxColumn) = (0, 0, last.Row, last.Column);
        if (area is { } print)
        {
            (minRow, minColumn) = (print.StartRow, print.StartColumn);
            if (print.EndRow < CellRange.LastSheetRow) maxRow = print.EndRow;
            if (print.EndColumn < CellRange.LastSheetColumn) maxColumn = print.EndColumn;
            if (minRow > maxRow || minColumn > maxColumn) return null;
        }

        // Title rows and columns before the printed ones are printed too; what lies in between is left out.
        if (titles is not { } above || above.Start > above.End || above.Start > maxRow) titles = null;
        if (titleColumns is not { } beside || beside.Start > beside.End || beside.Start > maxColumn) titleColumns = null;
        return new Bounds(Math.Min(minRow, titles?.Start ?? minRow), Math.Min(minColumn, titleColumns?.Start ?? minColumn),
            maxRow, maxColumn, minRow, minColumn, titles, titleColumns);
    }

    static RowData LoadRows(ExcelSheet source, Bounds bounds)
    {
        var data = new RowData(bounds.RowCount, bounds.ColumnCount);
        var stored = new bool[bounds.RowCount];
        var anchorPositions = source.Merges.Select(merge => (merge.startRow, merge.startCol)).ToHashSet();
        var hiddenByDefault = source.HidesRowsByDefault;
        if (bounds.Titles is { } above)
            for (var row = above.End + 1; row < bounds.FirstPrintedRow; row++) data.Hidden[row - bounds.MinRow] = true;

        foreach (var (row, sheetRow, rowCells) in source.Rows)
        {
            if (row.Hidden?.Value == true) data.SheetHeights[sheetRow] = 0;
            else if (row.Height?.Value is { } stated) data.SheetHeights[sheetRow] = stated * source.RowScale;
            else if (hiddenByDefault) data.SheetHeights[sheetRow] = source.DefaultRowHeight;
            foreach (var (cell, column) in rowCells.Where(entry => anchorPositions.Contains((sheetRow, entry.Column))))
                data.MergeAnchors[(sheetRow, column)] = cell;

            var rowIndex = sheetRow - bounds.MinRow;
            if (rowIndex < 0 || rowIndex >= bounds.RowCount) continue;
            stored[rowIndex] = true;
            data.Heights[rowIndex] = row.Height?.Value * source.RowScale ?? (hiddenByDefault ? source.DefaultRowHeight : null);
            data.ClipsToHeight[rowIndex] = row.CustomHeight?.Value == true;
            data.Hidden[rowIndex] |= row.Hidden?.Value == true;
            if (row.CustomFormat?.Value == true) data.Styles[rowIndex] = row.StyleIndex?.Value;

            foreach (var (cell, sheetColumn) in rowCells)
            {
                var column = sheetColumn - bounds.MinColumn;
                if (column >= 0 && column < bounds.ColumnCount) data.Cells[rowIndex, column] = cell;
            }
        }

        for (var row = 0; row < bounds.RowCount; row++)
        {
            data.Hidden[row] |= hiddenByDefault && !stored[row];
            if (!data.Hidden[row]) continue;
            data.Heights[row] = 0;
            data.ClipsToHeight[row] = true;
        }
        return data;
    }

    static Dictionary<int, uint> ColumnStylesOf(S.Worksheet worksheet, Bounds bounds)
    {
        var styles = new Dictionary<int, uint>();
        foreach (var column in worksheet.Elements<S.Columns>().SelectMany(list => list.Elements<S.Column>()))
        {
            if (column.Style?.Value is not { } style) continue;
            var last = Math.Min((int)(column.Max?.Value ?? column.Min?.Value ?? 1) - 1, bounds.MaxColumn);
            for (var i = Math.Max((int)(column.Min?.Value ?? 1) - 1, bounds.MinColumn); i <= last; i++) styles[i] = style;
        }
        return styles;
    }

    static Dictionary<int, List<RowConnector>> PlaceConnectors(ExcelSheet source, Bounds bounds, bool[] hiddenRows,
        List<double> printedColumnWidths, IEnumerable<ExcelHelpers.ConnectorLineInfo> lines)
    {
        var connectors = new Dictionary<int, List<RowConnector>>();
        var origin = SheetOffset(printedColumnWidths, bounds.MinColumn);
        foreach (var line in lines)
        {
            var row = line.Row - bounds.MinRow;
            if (row < 0 || row >= bounds.RowCount || hiddenRows[row]) continue;
            if (!connectors.TryGetValue(row, out var list)) connectors[row] = list = [];
            list.Add(new RowConnector(
                SheetOffset(printedColumnWidths, line.FromCol) + line.FromOffsetPoints - origin,
                SheetOffset(printedColumnWidths, line.ToCol) + line.ToOffsetPoints - origin,
                line.RowOffsetPoints * source.RowScale, line.LineColor, line.LineWidthPoints));
        }
        return connectors;
    }

    static Dictionary<int, List<RectangleSlice>> SliceRectangles(ExcelSheet source, Bounds bounds, bool[] hiddenRows,
        List<double> printedColumnWidths, IEnumerable<ExcelHelpers.RectangleInfo> shapes)
    {
        var rectangles = new Dictionary<int, List<RectangleSlice>>();
        var origin = SheetOffset(printedColumnWidths, bounds.MinColumn);
        double Edge(int column, double offset) => SheetOffset(printedColumnWidths, column) - origin
            + (column < printedColumnWidths.Count ? Math.Min(offset, printedColumnWidths[column]) : offset);

        foreach (var shape in shapes)
        {
            var (start, end) = (Edge(shape.FromCol, shape.FromColumnOffsetPoints), Edge(shape.ToCol, shape.ToColumnOffsetPoints));
            var lastRow = LastRow(shape);
            var visible = Enumerable.Range(shape.FromRow, Math.Max(lastRow - shape.FromRow + 1, 0))
                .Where(sheetRow => sheetRow >= bounds.MinRow && sheetRow <= bounds.MaxRow && !hiddenRows[sheetRow - bounds.MinRow]).ToList();
            foreach (var sheetRow in visible)
            {
                var row = sheetRow - bounds.MinRow;
                if (!rectangles.TryGetValue(row, out var list)) rectangles[row] = list = [];
                double? top = sheetRow != visible[0] ? null : sheetRow == shape.FromRow ? shape.FromRowOffsetPoints * source.RowScale : 0;
                double? bottom = sheetRow != visible[^1] ? null
                    : sheetRow == lastRow && (shape.ToRowOffsetPoints > 0 || shape.ToRow == shape.FromRow)
                        ? shape.ToRowOffsetPoints * source.RowScale : double.MaxValue;
                list.Add(new RectangleSlice(start, end, top, bottom, shape));
            }
        }
        return rectangles;
    }

    // An end marker with no offset sits on the top edge of its row, so the shape stops in the row before.
    public static int LastRow(ExcelHelpers.RectangleInfo shape) => LastIndex(shape.FromRow, shape.ToRow, shape.ToRowOffsetPoints);

    public static int LastIndex(int from, int to, double toOffset) => toOffset > 0 ? to : Math.Max(to - 1, from);

    void IndexMerges(List<(int startRow, int startCol, int endRow, int endCol)> ranges)
    {
        foreach (var range in ranges)
        {
            var merge = new MergeRange(range.startRow - MinRow, range.startCol - MinColumn,
                range.endRow - MinRow, range.endCol - MinColumn);

            for (var row = Math.Max(merge.StartRow, 0); row <= merge.EndRow && row < RowCount; row++)
            {
                for (var column = Math.Max(merge.StartColumn, 0); column <= merge.EndColumn && column < ColumnCount; column++)
                {
                    MergeOf[(row, column)] = merge;
                    if (row != merge.StartRow || column != merge.StartColumn) CoveredByMerge.Add((row, column));
                }
            }
        }
    }

    public MergeRange? MergeAnchoredAt(int row, int column) =>
        MergeOf.TryGetValue((row, column), out var merge) && merge.StartRow == row && merge.StartColumn == column ? merge : null;
}
