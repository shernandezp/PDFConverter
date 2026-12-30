using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;
using SkiaSharp;
using A = DocumentFormat.OpenXml.Drawing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace PDFConverter;

internal static class ExcelTableRenderer
{
    public const string DefaultFontFamily = "Calibri";

    public static void RenderSheet(Section section, WorkbookPart workbookPart, WorksheetPart part, S.Worksheet worksheet,
        ImageStore images, ExcelPrintSetup setup, ConversionOptions options, string? sheetName) =>
        new SheetPrinter(section, ExcelSheet.Read(part, worksheet, ExcelStyles.For(workbookPart)),
            ThemeColors.Of(workbookPart.ThemePart?.Theme?.ThemeElements?.ColorScheme), images, setup, options, sheetName).Print();

    sealed class SheetPrinter(Section section, ExcelSheet source, IReadOnlyList<string> themeColors, ImageStore images,
        ExcelPrintSetup setup, ConversionOptions options, string? sheetName)
    {
        readonly Dictionary<(int Row, int Column), ConditionalFormat> _conditional =
            ExcelConditionalFormats.Read(source.Worksheet, source.Rows, source.Styles);
        readonly HashSet<(object Chart, string Code)> _reportedCharts = [];
        readonly HashSet<string> _reportedCells = [];

        ExcelSheetGrid? Grid(CellRange? area) => ExcelSheetGrid.Build(source, area, setup.TitleRows, setup.TitleColumns);

        public void Print()
        {
            IEnumerable<CellRange?> areas = setup.Areas.Count > 0 ? setup.Areas.Cast<CellRange?>() : [null];
            var grids = areas.Select(area => (Area: area, Grid: Grid(area))).Where(entry => entry.Grid != null).ToList();

            // The sheet's own fit-to-page setting comes before the caller's limits.
            var minimum = setup.FitToPage ? 0 : options.SplitWideSheets ? 1 : options.MinimumScale ?? 0;
            if (options.AutoLandscape && section.PageHeight > section.PageWidth && !setup.SplitsColumns
                && grids.Any(entry => section.ContentWidth / entry.Grid!.TableWidth < (options.SplitWideSheets ? 1 : options.MinimumScale ?? 1)))
                (section.PageWidth, section.PageHeight) = (section.PageHeight, section.PageWidth);
            var contentWidth = section.ContentWidth;
            var contentHeight = section.PageHeight - section.TopMargin - section.BottomMargin;

            foreach (var (area, whole) in grids)
            {
                var fit = contentWidth / whole!.TableWidth;
                if (!setup.SplitsColumns && fit >= minimum)
                {
                    AddTable(whole, fit >= 1 ? 1 : ZoomToFit(source.Styles, step => whole.TableWidth * step.Columns <= contentWidth));
                    continue;
                }

                // Past the smallest allowed factor the sheet keeps that factor and goes on to further pages.
                var (scale, ranges) = setup.SplitsColumns
                    ? SplitColumns(whole, area, setup, contentWidth, contentHeight)
                    : (minimum, ColumnRanges(whole, area, setup, contentWidth / minimum));
                foreach (var page in ranges.Select(range => Grid(range)).OfType<ExcelSheetGrid>()) AddTable(page, scale);
            }

            foreach (var name in source.DrawingsNotDrawn)
                options.Warning?.Invoke(new ConversionWarning("drawing-not-drawn", $"The drawing '{name}' is not drawn.", sheetName));
        }

        void AddTable(ExcelSheetGrid sheet, double scale)
        {
            if (sheet.TableWidth > 0) scale = Math.Min(scale, section.ContentWidth / sheet.TableWidth);
            sheet.Conditional = _conditional;

            var startsPage = section.Blocks.Count > 0;
            var table = section.AddTable();
            table.ColumnWidths.AddRange(sheet.ColumnWidths);
            table.Centered = setup.CenterHorizontally;
            table.Scale = scale;
            table.FitPagesTall = setup.FitPagesTall;
            if (setup.FitPagesTall > 0)
                table.FitScales = Enumerable.Range(0, 101 - MinZoomPercent)
                    .Select(i => i == 0 ? 1 : Zoom(ZoomStep(source.Styles, 100 - i))).ToList();
            table.HeaderStart = sheet.TitleRows?.Start ?? 0;

            for (var row = 0; row < sheet.RowCount; row++)
            {
                var target = RenderRow(table, sheet, source.Styles, row, setup.GridLines);
                target.IsHeader = sheet.TitleRows is { } titles && row >= titles.Start && row <= titles.End;
                // A break at or above the first printed row would leave a page holding only the title rows.
                target.PageBreakBefore = row == 0 ? startsPage
                    : row > sheet.FirstPrintedRow && setup.PageStartRows.Contains(sheet.MinRow + row);
            }

            foreach (var shape in sheet.Shapes) AddShape(sheet, table, shape, DrawChart, images);
            foreach (var merge in sheet.MergeOf.Values.Distinct().Where(sheet.IsSplit)) AddSplitMergeText(sheet, table, merge);
            foreach (var cell in sheet.FormulasWithoutValue().Where(_reportedCells.Add))
                options.Warning?.Invoke(new ConversionWarning("formula-without-value",
                    "The formula has no saved result, so the cell is left blank.", $"{sheetName}!{cell}"));
        }

        Drawing? DrawChart(ExcelHelpers.ShapeInfo shape, double width, double height)
        {
            void Warn(ConversionWarning warning)
            {
                if (_reportedCharts.Add((shape.Chart!, warning.Code))) options.Warning?.Invoke(warning with { Location = sheetName });
            }

            var drawing = ChartRenderer.Render(shape.Chart!, width, height, themeColors, source.Styles.Date1904, Warn);
            if (drawing == null)
                Warn(new ConversionWarning("chart-not-drawn", $"The chart '{shape.Name}' is of a kind that is not drawn."));
            return drawing;
        }
    }

    const double RoundRectangleCornerRatio = 1.0 / 6;

    readonly record struct ShapeBox(int Row, double Left, double Top, double Width, double Height, bool StartsAbove);

    static void AddShape(ExcelSheetGrid sheet, Table table, ExcelHelpers.ShapeInfo shape,
        Func<ExcelHelpers.ShapeInfo, double, double, Drawing?> drawChart, ImageStore images)
    {
        if (Place(sheet, shape) is not { } box) return;

        var items = new List<IDrawingItem>();
        if (shape.Kind == ExcelHelpers.ShapeKind.Picture) box = AddPicture(shape, box, images, items);
        else if (Outline(shape, box, drawChart) is { } outline) items.Add(outline);

        var holdsText = shape.Kind is not (ExcelHelpers.ShapeKind.Line or ExcelHelpers.ShapeKind.Picture) && box is { Width: > 0, Height: > 0 };
        if (holdsText && shape.Text?.BodyProperties is { } body) items.Add(TextOf(shape, body, box, sheet.Styles));
        if (items.Count == 0) return;

        table.Floats.Add(new TableFloat(box.Row, Math.Min(box.Top, box.Top + box.Height), Math.Abs(box.Height), items)
        {
            MinX = !sheet.IsPartial ? null : sheet.IsTitleColumn(shape.FromCol) ? 0 : sheet.PrintedStart,
            MaxX = sheet.IsPartial ? sheet.TableWidth : null,
            ClipTopRow = box.StartsAbove ? box.Row : null,
        });
    }

    static ShapeBox? Place(ExcelSheetGrid sheet, ExcelHelpers.ShapeInfo shape)
    {
        var row = shape.FromRow - sheet.MinRow;
        var startsAbove = row < sheet.FirstPrintedRow && !(sheet.TitleRows is { } titles && row >= titles.Start && row <= titles.End);
        var (fromX, fromY, toX, toY) = (shape.FromColumnOffsetPoints, shape.FromRowOffsetPoints * sheet.RowScale,
            shape.ToColumnOffsetPoints, shape.ToRowOffsetPoints * sheet.RowScale);
        if (shape.HasEndCell)
        {
            // Excel keeps a corner inside its cell, so an offset into a hidden row or column counts for nothing.
            double Width(int column) => column < sheet.SheetColumnWidths.Count ? sheet.SheetColumnWidths[column] : double.MaxValue;
            (fromX, toX) = (Math.Min(fromX, Width(shape.FromCol)), Math.Min(toX, Width(shape.ToCol)));
            (fromY, toY) = (Math.Min(fromY, sheet.SheetRowHeight(shape.FromRow)), Math.Min(toY, sheet.SheetRowHeight(shape.ToRow)));
        }

        // A drawing that starts above the printed rows hangs from the first of them by its true distance.
        var top = startsAbove ? fromY - sheet.SheetHeight(shape.FromRow, sheet.MinRow + sheet.FirstPrintedRow) : fromY;
        if (startsAbove) row = sheet.FirstPrintedRow;
        if (row >= sheet.RowCount) return null;

        var left = sheet.SheetStart(shape.FromCol, fromX);
        return new ShapeBox(row, left, top,
            shape.WidthPoints ?? sheet.SheetStart(shape.ToCol, toX) - left,
            shape.HeightPoints * sheet.RowScale ?? toY + sheet.SheetHeight(shape.FromRow, shape.ToRow) - fromY,
            startsAbove);
    }

    static ShapeBox AddPicture(ExcelHelpers.ShapeInfo shape, ShapeBox box, ImageStore images, List<IDrawingItem> items)
    {
        var picture = shape.Picture!;
        if (shape.HasEndCell && (box.Width <= 0 || box.Height <= 0)) return box;
        if (images.Get(picture.Bytes, picture.CropLeft, picture.CropTop, picture.CropRight, picture.CropBottom) is not { } image) return box;

        var width = box.Width > 0 ? box.Width : Units.CentimetersToPoints(LayoutDefaults.ExcelImageWidthCentimeters);
        box = box with { Width = width, Height = box.Height > 0 ? box.Height : image.HeightFor(width) };
        items.Add(new RowImage(image, box.Left, box.Top, box.Width, box.Height));
        return box;
    }

    static IDrawingItem? Outline(ExcelHelpers.ShapeInfo shape, ShapeBox box, Func<ExcelHelpers.ShapeInfo, double, double, Drawing?> drawChart)
    {
        var (left, top, width, height) = (box.Left, box.Top, box.Width, box.Height);
        SKColor? lineColor = ColorUtils.TryParse(shape.LineColor, out var parsedLine) ? parsedLine : null;
        if (shape.Kind == ExcelHelpers.ShapeKind.Line)
        {
            var (right, bottom) = (left + width, top + height);
            return new RowLine(shape.FlipHorizontal ? right : left, shape.FlipHorizontal ? left : right,
                shape.FlipVertical ? bottom : top, lineColor ?? SKColors.Black, shape.LineWidthPoints,
                shape.FlipVertical ? top : bottom);
        }
        if (width <= 0 || height <= 0 || shape.Kind == ExcelHelpers.ShapeKind.TextOnly) return null;

        SKColor? fill = ColorUtils.TryParse(shape.FillColor, out var parsedFill) ? parsedFill : null;
        BorderEdge? edge = lineColor is { } stroke ? new BorderEdge(shape.LineWidthPoints, stroke) : null;
        switch (shape.Kind)
        {
            case ExcelHelpers.ShapeKind.Chart:
                return drawChart(shape, width, height) is { } drawing ? new RowDrawing(left, top, drawing) : null;
            case ExcelHelpers.ShapeKind.Outline:
                return new RowPolygon(ExcelShapeOutlines.For(shape.Geometry!, width, height)!.Select(point => (
                    left + (shape.FlipHorizontal ? width - point.X : point.X),
                    top + (shape.FlipVertical ? height - point.Y : point.Y))).ToList(), fill, edge);
            case ExcelHelpers.ShapeKind.Ellipse:
                return new RowShape(left, top, width, height, width / 2, height / 2, fill, edge);
            case ExcelHelpers.ShapeKind.RoundRectangle:
                var radius = Math.Min(width, height) * RoundRectangleCornerRatio;
                return new RowShape(left, top, width, height, radius, radius, fill, edge);
            default:
                return new RowShape(left, top, width, height, 0, 0, fill, edge);
        }
    }

    static RowText TextOf(ExcelHelpers.ShapeInfo shape, A.BodyProperties body, ShapeBox box, ExcelStyles styles)
    {
        var (insetLeft, insetTop) = (Inset(body.LeftInset, DefaultSideInsetEmu), Inset(body.TopInset, DefaultEdgeInsetEmu));
        var anchor = body.Anchor?.Value;
        return new RowText(box.Left + insetLeft, box.Top + insetTop,
            Math.Max(box.Width - insetLeft - Inset(body.RightInset, DefaultSideInsetEmu), 1),
            Math.Max(box.Height - insetTop - Inset(body.BottomInset, DefaultEdgeInsetEmu), 0),
            anchor == A.TextAnchoringTypeValues.Center ? VerticalAlignment.Center
                : anchor == A.TextAnchoringTypeValues.Bottom ? VerticalAlignment.Bottom : VerticalAlignment.Top,
            ShapeText(shape, styles));
    }

    const int DefaultSideInsetEmu = 91440;
    const int DefaultEdgeInsetEmu = 45720;
    const int ShapeFontSizeHundredths = 1100;

    static double Inset(DocumentFormat.OpenXml.Int32Value? value, int fallback) => Units.EmuToPoints(value?.Value ?? fallback);

    static List<Block> ShapeText(ExcelHelpers.ShapeInfo shape, ExcelStyles styles)
    {
        var blocks = new List<Block>();
        foreach (var source in shape.Text!.Elements<A.Paragraph>())
        {
            var alignment = source.ParagraphProperties?.Alignment?.Value;
            var paragraph = new Paragraph
            {
                DefaultStyle = ShapeTextStyle(null, shape.TextColor, styles),
                Alignment = alignment == A.TextAlignmentTypeValues.Center ? ParagraphAlignment.Center
                    : alignment == A.TextAlignmentTypeValues.Right ? ParagraphAlignment.Right
                    : alignment == A.TextAlignmentTypeValues.Justified ? ParagraphAlignment.Justify : ParagraphAlignment.Left,
            };
            foreach (var child in source.ChildElements)
            {
                if (child is A.Run run)
                    paragraph.Add(new TextRun(run.Text?.Text ?? string.Empty, ShapeTextStyle(run.RunProperties, shape.TextColor, styles)));
                else if (child is A.Field field)
                    paragraph.Add(new TextRun(field.Text?.Text ?? string.Empty, ShapeTextStyle(field.RunProperties, shape.TextColor, styles)));
                else if (child is A.Break)
                    paragraph.Add(new LineBreakInline());
            }
            blocks.Add(paragraph);
        }
        return blocks;
    }

    static TextStyle ShapeTextStyle(A.RunProperties? properties, string? defaultColor, ExcelStyles styles)
    {
        var typeface = properties?.GetFirstChild<A.LatinFont>()?.Typeface?.Value;
        var colorValue = properties?.GetFirstChild<A.SolidFill>() is { } fill ? styles.GetDrawingColor(fill) : defaultColor;
        return new TextStyle(
            string.IsNullOrEmpty(typeface) || typeface.StartsWith('+') ? DefaultFontFamily : typeface,
            (properties?.FontSize?.Value ?? ShapeFontSizeHundredths) / 100.0,
            properties?.Bold?.Value == true,
            properties?.Italic?.Value == true,
            ColorUtils.TryParse(colorValue, out var color) ? color : null,
            properties?.Underline is { } underline && underline.Value != A.TextUnderlineValues.None ? LinePattern.Solid : null);
    }

    const double MinFitScale = 0.1;
    const double FitScaleStep = 0.01;
    const int MinZoomPercent = 10;

    // Excel zooms in whole per cent and measures the default font afresh at each size, so rows and columns
    // shrink in steps that are not quite in proportion.
    static (double Rows, double Columns) ZoomStep(ExcelStyles styles, int percent)
    {
        var style = styles.GetCellStyle(0);
        var size = style.FontSize ?? LayoutDefaults.ExcelFontSizePoints;
        var (full, zoomed) = (styles.DefaultFont, styles.Fonts.For(style.FontFamily, size * percent / 100));
        var gap = Math.Round(ExcelFontMetrics.LineGap / ExcelFontMetrics.DeviceUnit * percent / 100) * ExcelFontMetrics.DeviceUnit;
        return ((zoomed.RowHeight - ExcelFontMetrics.LineGap + gap) / full.RowHeight, zoomed.Digit / full.Digit);
    }

    static double Zoom((double Rows, double Columns) step) => Math.Min(step.Rows, step.Columns);

    static double ZoomToFit(ExcelStyles styles, Func<(double Rows, double Columns), bool> fits)
    {
        for (var percent = 99; percent > MinZoomPercent; percent--)
            if (ZoomStep(styles, percent) is var step && fits(step)) return Zoom(step);
        return Zoom(ZoomStep(styles, MinZoomPercent));
    }

    static (double Scale, List<CellRange> Ranges) SplitColumns(ExcelSheetGrid sheet, CellRange? area, ExcelPrintSetup setup,
        double contentWidth, double contentHeight)
    {
        var scale = StartingScale(sheet, setup, contentWidth, contentHeight);

        // Columns are not split, so a page can end short of its width and push the last columns past the page count.
        var ranges = ColumnRanges(sheet, area, setup, contentWidth / scale);
        while (setup.FitPagesWide > 0 && ranges.Count > setup.FitPagesWide && scale > MinFitScale)
        {
            scale -= FitScaleStep;
            ranges = ColumnRanges(sheet, area, setup, contentWidth / scale);
        }
        return (scale, ranges);
    }

    static double StartingScale(ExcelSheetGrid sheet, ExcelPrintSetup setup, double contentWidth, double contentHeight)
    {
        var styles = sheet.Styles;
        if (setup.FitPagesWide > 0)
            return sheet.TableWidth <= setup.FitPagesWide * contentWidth ? 1
                : ZoomToFit(styles, step => sheet.TableWidth * step.Columns <= setup.FitPagesWide * contentWidth);

        // With the width left free, the height alone sets the scale the columns are split at.
        if (setup.FitPagesTall > 0)
            return sheet.TotalHeight <= setup.FitPagesTall * contentHeight ? 1
                : ZoomToFit(styles, step => sheet.TotalHeight * step.Rows <= setup.FitPagesTall * contentHeight);

        var percent = (int)Math.Round(setup.Scale * 100);
        return percent == 100 ? 1 : Zoom(ZoomStep(styles, percent));
    }

    static List<CellRange> ColumnRanges(ExcelSheetGrid sheet, CellRange? area, ExcelPrintSetup setup, double pageWidth)
    {
        var starts = PageStartColumns(sheet, setup, pageWidth);
        return starts.Select((start, i) => new CellRange(area?.StartRow ?? 0,
            Math.Max(sheet.MinColumn + start, sheet.FirstPrintedColumn), area?.EndRow ?? int.MaxValue,
            sheet.MinColumn + (i + 1 < starts.Count ? starts[i + 1] - 1 : sheet.ColumnCount - 1))).ToList();
    }

    static List<int> PageStartColumns(ExcelSheetGrid sheet, ExcelPrintSetup setup, double pageWidth)
    {
        double TitleWidth(int before)
        {
            if (setup.TitleColumns is not { } titles) return 0;
            double width = 0;
            for (var c = titles.Start; c <= titles.End && c < sheet.MinColumn + before && c < sheet.SheetColumnWidths.Count; c++)
                width += sheet.SheetColumnWidths[c];
            return width;
        }

        var starts = new List<int> { 0 };
        var used = TitleWidth(0);
        for (var column = 0; column < sheet.ColumnCount; column++)
        {
            var width = sheet.ColumnWidths[column];
            if (column > starts[^1]
                && (setup.PageStartColumns.Contains(sheet.MinColumn + column) || used + width > pageWidth + 0.01))
            {
                starts.Add(column);
                used = TitleWidth(column);
            }
            used += width;
        }
        return starts;
    }

    static TableRow RenderRow(Table table, ExcelSheetGrid sheet, ExcelStyles styles, int rowIndex,
        bool gridLines)
    {
        var row = table.AddRow();
        row.MinHeight = sheet.RowHeight(rowIndex);
        row.ExactHeight = sheet.ClipsToHeight[rowIndex];
        row.HeightSlack = RowSlackPoints + sheet.RowHeight(rowIndex) * RowSlackRatio;

        if (sheet.Connectors.TryGetValue(rowIndex, out var connectors))
            foreach (var connector in connectors)
                AddConnectorLine(sheet, row, connector, rowIndex);

        for (var column = 0; column < sheet.ColumnCount; column++)
        {
            var cell = sheet.CellAt(rowIndex, column);
            var style = styles.GetCellStyle(sheet.StyleIndexAt(rowIndex, column));
            var format = sheet.Conditional.GetValueOrDefault((sheet.MinRow + rowIndex, sheet.MinColumn + column));
            style = Formatted(style, format);

            var hidden = sheet.IsHidden(rowIndex, column);

            if (sheet.CoveredByMerge.Contains((rowIndex, column)))
            {
                if (hidden) continue;
                // A merge that starts before this page's rows or columns still shows its fill in the part that is left.
                var merge = sheet.MergeOf[(rowIndex, column)];
                if (cell != null && (merge.StartRow < 0 || merge.StartColumn < 0)) ApplyCellStyle(row.Cell(column), style);
                else if (cell != null) ApplyCellBorders(row.Cell(column), style.Borders);
                KeepMergeOutline(sheet, row.Cell(column), rowIndex, column);
                if (gridLines) AddGridLines(sheet, row.Cell(column), rowIndex, column);
                continue;
            }

            // A merge that starts in a hidden row or column still shows in the cells that are left.
            if (hidden && !sheet.HasVisibleMerge(rowIndex, column)) continue;

            var target = row.Cell(column);
            target.BordersSpanColumns = false;
            target.AlignsOverflow = true;
            ApplyCellStyle(target, style);
            KeepMergeOutline(sheet, target, rowIndex, column);
            if (gridLines) AddGridLines(sheet, target, rowIndex, column);
            ApplyHorizontalMerge(sheet, target, rowIndex, column);
            if (format?.Bar is { } bar && ColorUtils.TryParse(bar.Color, out var barColor))
                target.Bar = (barColor, bar.Fraction);

            var splitMerge = sheet.MergeAnchoredAt(rowIndex, column) is { } own && sheet.IsSplit(own);
            if (!splitMerge) AddCellText(sheet, target, style, cell, DisplayText(sheet, cell, format), rowIndex, column, format);
        }

        if (sheet.Rectangles.TryGetValue(rowIndex, out var rectangles))
            foreach (var slice in rectangles)
                AddRectangleSlice(sheet, row, slice);

        return row;
    }

    static void KeepMergeOutline(ExcelSheetGrid sheet, TableCell target, int row, int column)
    {
        if (!sheet.MergeOf.TryGetValue((row, column), out var merge)) return;
        if (row != merge.StartRow) target.Borders.Top = null;
        if (row != merge.EndRow) target.Borders.Bottom = null;
        if (column != merge.StartColumn) target.Borders.Left = null;
        if (column != merge.EndColumn) target.Borders.Right = null;
    }

    // Inside a merge only the edges on its outline are grid lines.
    static void AddGridLines(ExcelSheetGrid sheet, TableCell target, int row, int column)
    {
        MergeRange? merge = sheet.MergeOf.TryGetValue((row, column), out var found) ? found : null;
        // Excel prints its grid lines as hairlines inside a thin frame round the printed cells.
        BorderEdge Line(bool outer) =>
            new(outer ? LayoutDefaults.ExcelGridFrameWidthPoints : LayoutDefaults.ExcelGridLineWidthPoints, SKColors.Black);

        if (merge == null || row == merge.Value.StartRow) target.Borders.Top ??= Line(row == 0);
        if (merge == null || row == merge.Value.EndRow) target.Borders.Bottom ??= Line(row == sheet.RowCount - 1);
        if (merge == null || column == merge.Value.StartColumn) target.Borders.Left ??= Line(column == 0);
        if (merge == null || column == merge.Value.EndColumn) target.Borders.Right ??= Line(column == sheet.ColumnCount - 1);
    }

    static void AddRectangleSlice(ExcelSheetGrid sheet, TableRow row, RectangleSlice slice)
    {
        var start = Math.Max(slice.StartPoints, 0);
        var end = Math.Min(slice.EndPoints, sheet.TableWidth);
        if (end < start) return;

        SKColor? fill = ColorUtils.TryParse(slice.Shape.FillColor, out var fillColor) ? fillColor : null;
        BorderEdge? outline = ColorUtils.TryParse(slice.Shape.LineColor, out var lineColor)
            ? new BorderEdge(slice.Shape.LineWidthPoints, lineColor)
            : null;
        row.Boxes.Add(new RowBox(start, end, slice.Top, slice.Bottom, fill, outline));
    }

    static void AddConnectorLine(ExcelSheetGrid sheet, TableRow row, RowConnector connector, int rowIndex)
    {
        var start = Math.Max(connector.StartPoints, 0);
        var end = Math.Min(connector.EndPoints, sheet.TableWidth);
        if (end <= start) return;

        var offset = Math.Clamp(connector.OffsetPoints, 0, sheet.RowHeight(rowIndex));
        row.Lines.Add(new RowLine(start, end, offset,
            ColorUtils.TryParse(connector.LineColor, out var color) ? color : SKColors.Black,
            connector.LineWidthPoints));
    }

    static void ApplyCellStyle(TableCell target, ExcelCellStyleInfo style)
    {
        if (ColorUtils.TryParse(style.FillColor, out var fill)) target.Shading = fill;

        target.VerticalAlignment = Vertical(style);

        ApplyCellBorders(target, style.Borders);
    }

    // Left to itself, Excel puts numbers on the right, logical and error values in the middle and text on the left.
    static ParagraphAlignment Alignment(ExcelCellStyleInfo style, S.Cell? cell) =>
        style.HorizontalAlignment?.ToLowerInvariant() switch
        {
            "center" or "centercontinuous" => ParagraphAlignment.Center,
            "right" => ParagraphAlignment.Right,
            "justify" or "distributed" => ParagraphAlignment.Justify,
            "left" or "fill" => ParagraphAlignment.Left,
            _ => ExcelHelpers.NumericValue(cell) != null ? ParagraphAlignment.Right
                : cell?.DataType?.Value is { } type && (type == S.CellValues.Boolean || type == S.CellValues.Error) ? ParagraphAlignment.Center
                : ParagraphAlignment.Left,
        };


    static void ApplyHorizontalMerge(ExcelSheetGrid sheet, TableCell target, int row, int column)
    {
        if (sheet.MergeAnchoredAt(row, column) is not { } merge) return;

        var span = Math.Min(merge.EndColumn - merge.StartColumn, sheet.ColumnCount - 1 - column);
        if (span > 0) target.ColumnSpan = span + 1;
        var rowSpan = Math.Min(merge.EndRow - merge.StartRow, sheet.RowCount - 1 - row);
        if (rowSpan > 0) target.RowSpan = rowSpan + 1;
    }

    readonly record struct CellText(string Text, double FontSize, ExcelFontMeasure Font, ParagraphAlignment Alignment,
        double Padding, double Indent, double Inner, bool Numeric, bool Plain);

    static string DisplayText(ExcelSheetGrid sheet, S.Cell? cell, ConditionalFormat? format)
    {
        if (cell == null || format?.HidesValue == true) return string.Empty;
        if (!sheet.ShowZeros && ExcelHelpers.NumericValue(cell) == 0) return string.Empty;
        return ReadCellValue(cell, sheet.Styles);
    }

    static CellText Fit(ExcelSheetGrid sheet, ExcelCellStyleInfo style, S.Cell? cell, string text, ConditionalFormat? format, double width)
    {
        var fonts = sheet.Styles.Fonts;
        var fontSize = style.FontSize ?? LayoutDefaults.ExcelFontSizePoints;
        var padding = ExcelFontMetrics.EdgeInset + fonts.For(style.FontFamily, fontSize, style.Bold, style.Italic).Digit / 4;
        var indent = style.Indent * IndentSpaces * sheet.Styles.DefaultFont.Space;
        var inner = width - 2 * padding - indent;
        double Measure(string value) => fonts.Width(value, style.FontFamily, fontSize, style.Bold, style.Italic);

        var numeric = ExcelHelpers.NumericValue(cell) != null;
        var rich = IsRich(cell, sheet.Styles);
        var plain = format?.Icon == null && !rich;
        if (style.ShrinkToFit && !style.WrapText && plain && inner > 0 && Measure(text) is var natural && natural > inner)
            fontSize *= inner / natural;
        else if (numeric && !rich && !style.Rotated)
            text = FitNumber(text, cell!, sheet.Styles, inner - (format?.Icon is { } mark ? Measure(mark.Glyph + " ") : 0), Measure);

        return new CellText(text, fontSize, fonts.For(style.FontFamily, fontSize, style.Bold, style.Italic),
            Alignment(style, cell), padding, indent, inner, numeric, plain);
    }

    static bool IsClippedOutOfSight(ExcelSheetGrid sheet, ExcelCellStyleInfo style, CellText fit, int row, int rowSpan,
        VerticalAlignment anchor) =>
        fit.Plain && sheet.ClipsToHeight[row] && !fit.Text.Contains('\n', StringComparison.Ordinal)
        && sheet.Styles.Fonts.Ink(fit.Text, style.FontFamily, fit.FontSize, style.Bold, style.Italic) is var ink
        && sheet.HidesText(row, rowSpan, anchor, fit.Font, ink.Top, ink.Bottom);

    static Paragraph CellParagraph(ExcelSheetGrid sheet, ExcelCellStyleInfo style, S.Cell? cell, CellText fit,
        ConditionalFormat? format, string? url)
    {
        var shift = fit.Alignment == ParagraphAlignment.Center ? ExcelFontMetrics.EdgeInset : 0;
        var indentsRight = fit.Alignment == ParagraphAlignment.Right;
        var paragraph = new Paragraph
        {
            Alignment = fit.Alignment,
            LineGapBelow = ExcelFontMetrics.LineGap,
            DefaultStyle = new TextStyle(DefaultFontFamily, fit.FontSize),
            LeftIndent = fit.Padding + shift + (indentsRight ? 0 : fit.Indent),
            RightIndent = fit.Padding - shift + (indentsRight ? fit.Indent : 0),
        };

        var cellFont = new ExcelFontInfo(style.FontFamily, fit.FontSize, style.FontColor, style.Bold, style.Italic,
            style.Underline, style.Strike);
        if (format?.Icon is { } icon) AddIconAtTheLeftEdge(paragraph, icon, cellFont, fit.Inner);
        AddRuns(paragraph, sheet.Styles, cell, fit.Text, cellFont, url);
        return paragraph;
    }

    static void AddIconAtTheLeftEdge(Paragraph paragraph, (string Glyph, string Color) icon, ExcelFontInfo cellFont, double innerWidth)
    {
        var style = TextStyleOf(ExcelFontInfo.Empty with { Family = cellFont.Family, Size = cellFont.Size, Color = icon.Color });
        paragraph.Add(new TextRun(icon.Glyph, style));
        if (paragraph.Alignment != ParagraphAlignment.Right)
        {
            paragraph.Add(new TextRun(" ", style));
            return;
        }

        paragraph.Alignment = ParagraphAlignment.Left;
        paragraph.TabStops = [new TabStop(innerWidth, TabAlignment.Right)];
        paragraph.Add(new TabInline());
    }

    static (double Above, double Below) VerticalInsets(ExcelSheetGrid sheet, VerticalAlignment anchor, int sharedBaselineRow,
        ExcelFontMeasure font) =>
        anchor == VerticalAlignment.Bottom
            ? (0, Math.Max(sheet.RowDescent(sharedBaselineRow) - font.Descent, 0))
            : (ExcelFontMetrics.EdgeInset * (anchor == VerticalAlignment.Center ? 2 : 1), 0);

    static void AddCellText(ExcelSheetGrid sheet, TableCell target, ExcelCellStyleInfo style, S.Cell? cell, string text,
        int row, int column, ConditionalFormat? format)
    {
        if (text.Length == 0 && format?.Icon == null) return;

        var fit = Fit(sheet, style, cell, text, format, sheet.ColumnWidths.Skip(column).Take(target.ColumnSpan).Sum());
        if (IsClippedOutOfSight(sheet, style, fit, row, target.RowSpan, target.VerticalAlignment)) return;

        var paragraph = CellParagraph(sheet, style, cell, fit, format, sheet.Links.GetValueOrDefault((row, column)));
        target.Blocks.Add(paragraph);
        paragraph.NoWrap = fit.Numeric;
        target.ClipContent = fit.Numeric && !style.Rotated;
        (target.ExtraPaddingTop, target.ExtraPaddingBottom) = VerticalInsets(sheet, target.VerticalAlignment, row, fit.Font);

        if (!style.WrapText) LetOverflow(sheet, target, paragraph, style, fit, row, column);

        var centredAcross = string.Equals(style.HorizontalAlignment, "centerContinuous", StringComparison.OrdinalIgnoreCase);
        if (centredAcross && sheet.ContinuousWidth(row, column + target.ColumnSpan) is > 0 and var across)
        {
            paragraph.RightIndent -= across;
            paragraph.NoWrap = target.ClipContent = true;
            target.OverflowRight = Math.Max(target.OverflowRight, across);
        }
    }

    // Unwrapped text runs into empty neighbours; with no room there Excel cuts it off, and wrapping reads better than that.
    static void LetOverflow(ExcelSheetGrid sheet, TableCell target, Paragraph paragraph, ExcelCellStyleInfo style, CellText fit,
        int row, int column)
    {
        var right = fit.Alignment == ParagraphAlignment.Right ? 0 : sheet.FreeWidthRight(row, column + target.ColumnSpan);
        var left = fit.Alignment is ParagraphAlignment.Right or ParagraphAlignment.Center ? sheet.FreeWidthLeft(row, column - 1) : 0;
        if (left + right > 0)
        {
            paragraph.NoWrap = true;
            target.ClipContent = true;
            target.OverflowLeft = left;
            target.OverflowRight = right;
        }
        else if (sheet.Styles.Fonts.Width(fit.Text, style.FontFamily, fit.FontSize, style.Bold, style.Italic) > fit.Inner)
        {
            paragraph.LeftIndent -= fit.Font.Digit / 4;
            paragraph.RightIndent -= fit.Font.Digit / 4;
        }
    }

    static void AddRuns(Paragraph paragraph, ExcelStyles styles, S.Cell? cell, string text, ExcelFontInfo cellFont, string? url)
    {
        var runs = cell == null ? null : StringItem(cell, styles)?.Elements<S.Run>().ToList();
        if (runs is not { Count: > 0 })
        {
            paragraph.Add(new TextRun(text, TextStyleOf(cellFont), url));
            return;
        }

        foreach (var run in runs)
        {
            var font = run.RunProperties is { } properties ? styles.ReadFont(properties) : cellFont;
            paragraph.Add(new TextRun(run.Text?.Text ?? string.Empty, TextStyleOf(font with
            {
                Family = font.Family ?? cellFont.Family, Size = font.Size ?? cellFont.Size, Color = font.Color ?? cellFont.Color,
            }), url));
        }
    }

    // A merged cell cut by the edge of a column page keeps its text where the whole cell would put it.
    static void AddSplitMergeText(ExcelSheetGrid sheet, Table table, MergeRange merge)
    {
        var anchorColumn = sheet.MinColumn + merge.StartColumn;
        var rows = Enumerable.Range(merge.StartRow, merge.EndRow - merge.StartRow + 1).Where(row => row < sheet.RowCount).ToList();
        if (merge.StartRow < 0 || rows.All(row => sheet.HiddenRows[row])
            || !sheet.MergeAnchors.TryGetValue((sheet.MinRow + merge.StartRow, anchorColumn), out var cell)) return;

        var format = sheet.Conditional.GetValueOrDefault((sheet.MinRow + merge.StartRow, anchorColumn));
        var style = Formatted(sheet.Styles.GetCellStyle(cell.StyleIndex?.Value), format);
        var text = DisplayText(sheet, cell, format);
        if (text.Length == 0 && format?.Icon == null) return;

        var (left, right) = (sheet.SheetStart(anchorColumn, 0), sheet.SheetStart(sheet.MinColumn + merge.EndColumn + 1, 0));
        var anchor = Vertical(style);
        var fit = Fit(sheet, style, cell, text, format, right - left);
        if (IsClippedOutOfSight(sheet, style, fit, merge.StartRow, rows.Count, anchor)) return;

        var paragraph = CellParagraph(sheet, style, cell, fit, format, sheet.Links.GetValueOrDefault((merge.StartRow, merge.StartColumn)));
        paragraph.NoWrap = !style.WrapText;

        var height = rows.Sum(sheet.RowHeight);
        var (above, below) = VerticalInsets(sheet, anchor, rows[^1], fit.Font);
        table.Floats.Add(new TableFloat(merge.StartRow, 0, height,
            [new RowText(left, above, Math.Max(right - left, 1), Math.Max(height - above - below, 0), anchor, [paragraph])])
        {
            MinX = sheet.IsTitleColumn(anchorColumn) ? 0 : sheet.PrintedStart,
            MaxX = sheet.TableWidth,
        });
    }

    static ExcelCellStyleInfo Formatted(ExcelCellStyleInfo style, ConditionalFormat? format) => format == null ? style : style with
    {
        FillColor = format.Fill ?? style.FillColor,
        FontColor = format.FontColor ?? style.FontColor,
        Bold = style.Bold || format.Bold,
        Italic = style.Italic || format.Italic,
        Underline = style.Underline || format.Underline,
        Strike = style.Strike || format.Strike,
    };

    static VerticalAlignment Vertical(ExcelCellStyleInfo style) => style.VerticalAlignment?.ToLowerInvariant() switch
    {
        "center" => VerticalAlignment.Center,
        "top" => VerticalAlignment.Top,
        _ => VerticalAlignment.Bottom,
    };

    static TextStyle TextStyleOf(ExcelFontInfo font) => new(
        string.IsNullOrEmpty(font.Family) ? DefaultFontFamily : font.Family,
        font.Size ?? LayoutDefaults.ExcelFontSizePoints,
        font.Bold,
        font.Italic,
        ColorUtils.TryParse(font.Color, out var color) ? color : null,
        font.Underline ? LinePattern.Solid : null)
    {
        Strike = font.Strike ? StrikeStyle.Single : StrikeStyle.None,
    };

    static bool IsRich(S.Cell? cell, ExcelStyles styles) =>
        cell != null && StringItem(cell, styles)?.Elements<S.Run>().Any() == true;

    static DocumentFormat.OpenXml.OpenXmlElement? StringItem(S.Cell cell, ExcelStyles styles)
    {
        var dataType = cell.DataType?.Value;
        if (dataType == S.CellValues.InlineString) return cell.InlineString;
        if (dataType == S.CellValues.SharedString && Units.TryParseInt(cell.CellValue?.Text, out var index))
            return styles.SharedString(index);
        return null;
    }

    // Phonetic guide text sits beside the runs and is not part of the cell text.
    static string PlainText(DocumentFormat.OpenXml.OpenXmlElement item) => string.Concat(item.ChildElements.Select(
        child => child switch { S.Text text => text.Text, S.Run run => run.Text?.Text, _ => null }));

    static void ApplyCellBorders(TableCell target, BorderInfo borders)
    {
        target.Borders.Top = Edge(borders.TopWidth, borders.TopColor, borders.TopStyle);
        target.Borders.Bottom = Edge(borders.BottomWidth, borders.BottomColor, borders.BottomStyle);
        target.Borders.Left = Edge(borders.LeftWidth, borders.LeftColor, borders.LeftStyle);
        target.Borders.Right = Edge(borders.RightWidth, borders.RightColor, borders.RightStyle);
        target.Borders.Joined = true;
    }

    static readonly double[] ShortDashes = [2.88, 0.96];
    static readonly double[] LongDashes = [8.64, 2.88];
    static readonly double[] Dots = [0.96, 0.96];
    static readonly double[] DashDot = [8.64, 2.88, 2.88, 2.88];
    static readonly double[] DashDotDot = [8.64, 2.88, 2.88, 2.88, 2.88, 2.88];

    static BorderEdge? Edge(double width, string? colorValue, string? style)
    {
        if (width <= 0) return null;
        return new BorderEdge(width, ColorUtils.TryParse(colorValue, out var color) ? color : SKColors.Black)
        {
            Double = style == "double",
            Dashes = style switch
            {
                "dashed" => ShortDashes,
                "mediumDashed" => LongDashes,
                "dotted" => Dots,
                "dashDot" or "mediumDashDot" or "slantDashDot" => DashDot,
                "dashDotDot" or "mediumDashDotDot" => DashDotDot,
                _ => null,
            },
        };
    }

    // Excel keeps a number inside its cell: a General one drops digits until it fits, any other shows as number signs.
    static string FitNumber(string text, S.Cell cell, ExcelStyles styles, double width, Func<string, double> measure)
    {
        if (measure(text) <= width) return text;

        var format = styles.GetNumberFormat(styles.GetCellStyle(cell.StyleIndex?.Value).NumberFormatId);
        if (ExcelNumberFormat.IsGeneral(format) && Units.TryParseDouble(cell.CellValue?.Text, out var value) && value != 0)
        {
            var culture = System.Globalization.CultureInfo.CurrentCulture;
            var magnitude = (int)Math.Floor(Math.Log10(Math.Abs(value)));
            for (var decimals = Math.Min(ExcelNumberFormat.GeneralSignificantDigits - 2 - magnitude, 15); decimals >= Math.Max(-magnitude, 0); decimals--)
            {
                var rounded = Math.Round(value, decimals, MidpointRounding.AwayFromZero).ToString("G15", culture);
                if (measure(rounded) <= width) return rounded;
            }
            for (var digits = ScientificDigits; digits >= 0; digits--)
            {
                var scientific = value.ToString((digits > 0 ? "0." + new string('#', digits) : "0") + "E+00", culture);
                if (measure(scientific) <= width) return scientific;
            }
        }
        return new string('#', Math.Max((int)(width / measure("#")), 1));
    }

    const int ScientificDigits = 5;
    const int IndentSpaces = 3;

    // Excel keeps a row at its stored height; only text that clearly does not fit makes a row taller.
    const double RowSlackPoints = 1.5;
    const double RowSlackRatio = 0.03;

    public static string ReadCellValue(S.Cell cell, ExcelStyles styles)
    {
        // A formula saved without its result has only the formula as inner text.
        if (cell.CellFormula != null && cell.CellValue == null) return string.Empty;

        var dataType = cell.DataType?.Value;
        var format = styles.GetNumberFormat(styles.GetCellStyle(cell.StyleIndex?.Value).NumberFormatId);

        if (dataType == S.CellValues.InlineString || dataType == S.CellValues.SharedString)
            return ExcelNumberFormat.ApplyText(
                StringItem(cell, styles) is { } item ? PlainText(item) : cell.CellValue?.Text ?? cell.InnerText, format);

        if (dataType == S.CellValues.Boolean)
            return (cell.CellValue?.Text ?? cell.InnerText) == "0" ? "FALSE" : "TRUE";

        if (dataType == S.CellValues.Error || dataType == S.CellValues.Date)
            return cell.CellValue?.Text ?? cell.InnerText;

        if (dataType == S.CellValues.String)
            return ExcelNumberFormat.ApplyText(cell.CellValue?.Text ?? cell.InnerText, format);

        var raw = cell.CellValue?.Text;
        if (string.IsNullOrEmpty(raw)) return cell.CellFormula != null ? string.Empty : cell.InnerText;
        if (!string.IsNullOrEmpty(format)) return ExcelNumberFormat.Apply(raw, format, styles.Date1904);

        return Units.TryParseDouble(raw, out var number) ? ExcelNumberFormat.General(number) : raw;
    }
}
