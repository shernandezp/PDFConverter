using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace PDFConverter;

internal static class ExcelHelpers
{
    const long DefaultOutlineWidthEmu = 9525;

    public record PictureInfo(byte[] Bytes, int CropLeft, int CropTop, int CropRight, int CropBottom);

    public record ConnectorLineInfo(int Row, int FromCol, int ToCol,
        double FromOffsetPoints, double ToOffsetPoints, double RowOffsetPoints, string? LineColor, double LineWidthPoints);

    public record RectangleInfo(int FromRow, int FromCol, double FromColumnOffsetPoints, double FromRowOffsetPoints,
        int ToRow, int ToCol, double ToColumnOffsetPoints, double ToRowOffsetPoints,
        string? FillColor, string? LineColor, double LineWidthPoints);

    public enum ShapeKind { TextOnly, RoundRectangle, Ellipse, Line, Chart, Picture, Outline, Rectangle }

    public record ShapeInfo(ShapeKind Kind, int FromRow, int FromCol, double FromColumnOffsetPoints, double FromRowOffsetPoints,
        int ToRow, int ToCol, double ToColumnOffsetPoints, double ToRowOffsetPoints,
        string? FillColor, string? LineColor, double LineWidthPoints, bool FlipHorizontal, bool FlipVertical,
        Xdr.TextBody? Text, string? TextColor, string? Name = null, C.ChartSpace? Chart = null,
        double? WidthPoints = null, double? HeightPoints = null, PictureInfo? Picture = null, bool SizesWithCells = false,
        bool HasEndCell = true, OpenXmlElement? Geometry = null);

    public sealed record Drawings(List<ConnectorLineInfo> Connectors, List<RectangleInfo> Rectangles, List<ShapeInfo> Shapes,
        List<string> NotDrawn);

    /// <summary>What each anchor of the sheet's drawing becomes, and the names of those that nothing here draws.</summary>
    public static Drawings ReadDrawings(WorksheetPart part, ExcelStyles styles)
    {
        var drawings = new Drawings([], [], [], []);
        foreach (var anchor in part.DrawingsPart?.WorksheetDrawing?.Elements() ?? [])
        {
            var connector = LevelConnector(anchor, styles);
            var rectangle = Rectangle(anchor, styles);
            var shape = Shape(anchor, part.DrawingsPart!, styles);

            if (connector != null) drawings.Connectors.Add(connector);
            if (rectangle is { FillColor: not null } or { LineColor: not null }) drawings.Rectangles.Add(rectangle);
            if (shape != null) drawings.Shapes.Add(shape);
            if (connector == null && rectangle == null && shape == null) drawings.NotDrawn.Add(Name(anchor));
        }
        return drawings;
    }

    static ConnectorLineInfo? LevelConnector(OpenXmlElement anchor, ExcelStyles styles)
    {
        if (anchor is not Xdr.TwoCellAnchor two || two.GetFirstChild<Xdr.ConnectionShape>() is not { } connector) return null;

        var (from, to) = (ReadMarker(two.FromMarker), ReadMarker(two.ToMarker));
        if (from.Row == null || from.Row != to.Row || from.Column == null || to.Column == null || from.Column == to.Column)
            return null;

        var (start, end) = from.Column < to.Column ? (from, to) : (to, from);
        var outline = connector.ShapeProperties?.GetFirstChild<A.Outline>();
        return new ConnectorLineInfo(from.Row.Value, start.Column!.Value, end.Column!.Value,
            Units.EmuToPoints(start.Offset), Units.EmuToPoints(end.Offset), Units.EmuToPoints(from.RowOffset),
            SolidColor(outline, connector.ShapeStyle?.LineReference, styles),
            Units.EmuToPoints(outline?.Width?.Value ?? DefaultOutlineWidthEmu));
    }

    static RectangleInfo? Rectangle(OpenXmlElement anchor, ExcelStyles styles)
    {
        if (anchor is not Xdr.TwoCellAnchor two || two.GetFirstChild<Xdr.Shape>() is not { ShapeProperties: { } properties } shape
            || !IsPreset(properties, A.ShapeTypeValues.Rectangle)) return null;

        var (from, to) = (ReadMarker(two.FromMarker), ReadMarker(two.ToMarker));
        if (from.Row is not { } fromRow || from.Column is not { } fromColumn
            || to.Row is not { } toRow || to.Column is not { } toColumn) return null;

        var outline = properties.GetFirstChild<A.Outline>();
        return new RectangleInfo(fromRow, fromColumn, Units.EmuToPoints(from.Offset), Units.EmuToPoints(from.RowOffset),
            toRow, toColumn, Units.EmuToPoints(to.Offset), Units.EmuToPoints(to.RowOffset),
            SolidColor(properties, shape.ShapeStyle?.FillReference, styles),
            SolidColor(outline, shape.ShapeStyle?.LineReference, styles),
            Units.EmuToPoints(outline?.Width?.Value ?? DefaultOutlineWidthEmu));
    }

    static ShapeInfo? Shape(OpenXmlElement anchor, DrawingsPart drawingsPart, ExcelStyles styles)
    {
        if (Place(anchor) is not { } place) return null;

        var chartId = anchor.GetFirstChild<Xdr.GraphicFrame>()?.Descendants<C.ChartReference>().FirstOrDefault()?.Id?.Value;
        if (chartId != null && drawingsPart.TryGetPartById(chartId, out var part) && part is ChartPart { ChartSpace: { } space })
            return place with { Kind = ShapeKind.Chart, Name = Name(anchor), Chart = space };

        var picture = anchor.GetFirstChild<Xdr.Picture>();
        if (WordHelpers.GetImageBytes(drawingsPart, picture?.BlipFill?.Blip?.Embed?.Value) is { Length: > 0 } bytes)
        {
            var crop = picture!.BlipFill!.SourceRectangle;
            return place with
            {
                Kind = ShapeKind.Picture,
                Name = Name(anchor),
                Picture = new PictureInfo(bytes, crop?.Left?.Value ?? 0, crop?.Top?.Value ?? 0, crop?.Right?.Value ?? 0,
                    crop?.Bottom?.Value ?? 0),
                SizesWithCells = anchor is Xdr.TwoCellAnchor two && (two.EditAs == null || two.EditAs.Value == Xdr.EditAsValues.TwoCell),
            };
        }

        var shape = anchor.GetFirstChild<Xdr.Shape>();
        var connector = anchor.GetFirstChild<Xdr.ConnectionShape>();
        var properties = shape?.ShapeProperties ?? connector?.ShapeProperties;
        var text = HasText(shape) ? shape!.TextBody : null;
        if (properties == null || KindOf(properties, place, text != null) is not { } kind) return null;
        if (kind == ShapeKind.Line && connector != null && IsLevel(place)) return null;

        var outline = properties.GetFirstChild<A.Outline>();
        var style = shape?.ShapeStyle ?? connector?.ShapeStyle;
        var transform = properties.Transform2D;
        return place with
        {
            Kind = kind,
            FillColor = kind is ShapeKind.Ellipse or ShapeKind.RoundRectangle or ShapeKind.Outline or ShapeKind.Rectangle
                ? SolidColor(properties, style?.FillReference, styles) : null,
            Geometry = properties,
            LineColor = kind == ShapeKind.TextOnly ? null : SolidColor(outline, style?.LineReference, styles),
            LineWidthPoints = Units.EmuToPoints(outline?.Width?.Value ?? DefaultOutlineWidthEmu),
            FlipHorizontal = transform?.HorizontalFlip?.Value == true,
            FlipVertical = transform?.VerticalFlip?.Value == true,
            Text = text,
            TextColor = style?.FontReference is { } font ? styles.GetDrawingColor(font) : null,
        };
    }

    static ShapeKind? KindOf(OpenXmlElement properties, ShapeInfo place, bool hasText)
    {
        if (IsPreset(properties, A.ShapeTypeValues.Ellipse)) return ShapeKind.Ellipse;
        if (IsPreset(properties, A.ShapeTypeValues.RoundRectangle)) return ShapeKind.RoundRectangle;
        if (IsPreset(properties, A.ShapeTypeValues.Line) || IsPreset(properties, A.ShapeTypeValues.StraightConnector1)) return ShapeKind.Line;
        if (!place.HasEndCell && IsPreset(properties, A.ShapeTypeValues.Rectangle)) return ShapeKind.Rectangle;
        if (ExcelShapeOutlines.Covers(properties)) return ShapeKind.Outline;
        return hasText ? ShapeKind.TextOnly : null;
    }

    /// <summary>Where an anchor of any kind puts its drawing; a one-cell or absolute anchor gives a size instead of an end cell.</summary>
    static ShapeInfo? Place(OpenXmlElement anchor)
    {
        var (two, one, absolute) = (anchor as Xdr.TwoCellAnchor, anchor as Xdr.OneCellAnchor, anchor as Xdr.AbsoluteAnchor);
        if (two == null && one == null && absolute == null) return null;

        var from = ReadMarker(two?.FromMarker ?? one?.FromMarker);
        var to = ReadMarker(two?.ToMarker);
        var extent = one?.Extent ?? absolute?.Extent;
        var (fromRow, fromColumn, x, y) = absolute != null
            ? (0, 0, absolute.Position?.X?.Value ?? 0, absolute.Position?.Y?.Value ?? 0)
            : (from.Row ?? -1, from.Column ?? -1, from.Offset, from.RowOffset);
        if (fromRow < 0 || fromColumn < 0 || (extent == null && (to.Row == null || to.Column == null))) return null;

        return new ShapeInfo(ShapeKind.TextOnly, fromRow, fromColumn, Units.EmuToPoints(x), Units.EmuToPoints(y),
            to.Row ?? fromRow, to.Column ?? fromColumn, Units.EmuToPoints(to.Offset), Units.EmuToPoints(to.RowOffset),
            null, null, 0, false, false, null, null,
            WidthPoints: extent?.Cx?.Value is { } cx ? Units.EmuToPoints(cx) : null,
            HeightPoints: extent?.Cy?.Value is { } cy ? Units.EmuToPoints(cy) : null,
            HasEndCell: two != null);
    }

    static string Name(OpenXmlElement anchor) =>
        anchor.Descendants<Xdr.NonVisualDrawingProperties>().FirstOrDefault()?.Name?.Value
        ?? anchor.Find("cNvPr").Attribute("name")
        ?? string.Empty;

    static bool HasText(Xdr.Shape? shape) =>
        shape?.TextBody?.Descendants<A.Text>().Any(text => text.Text.Length > 0) == true;

    static bool IsPreset(OpenXmlElement properties, A.ShapeTypeValues preset) =>
        properties.GetFirstChild<A.PresetGeometry>()?.Preset?.Value == preset;

    static bool IsLevel(ShapeInfo place) => place.WidthPoints == null && place.FromRow == place.ToRow && place.FromCol != place.ToCol;

    // An explicit fill wins; without one the shape style supplies the colour, and index 0 there means none.
    static string? SolidColor(OpenXmlElement? properties, A.StyleMatrixReferenceType? reference, ExcelStyles styles)
    {
        if (properties?.GetFirstChild<A.SolidFill>() is { } solid) return styles.GetDrawingColor(solid);
        if (properties?.ChildElements.Any(child => child is A.NoFill or A.GradientFill or A.PatternFill or A.BlipFill) == true)
            return null;
        return reference?.Index?.Value > 0 ? styles.GetDrawingColor(reference) : null;
    }

    static (int? Row, int? Column, long Offset, long RowOffset) ReadMarker(Xdr.MarkerType? marker)
    {
        if (marker == null) return (null, null, 0, 0);
        return (Units.TryParseInt(marker.RowId?.Text, out var row) ? row : null,
            Units.TryParseInt(marker.ColumnId?.Text, out var column) ? column : null,
            Units.TryParseLong(marker.ColumnOffset?.Text, out var offset) ? offset : 0,
            Units.TryParseLong(marker.RowOffset?.Text, out var rowOffset) ? rowOffset : 0);
    }

    /// <summary>Rows and cells with their zero-based positions; one that states no reference follows the one before it.</summary>
    public static List<(S.Row Row, int Index, List<(S.Cell Cell, int Column)> Cells)> ReadRows(S.Worksheet worksheet)
    {
        var result = new List<(S.Row, int, List<(S.Cell, int)>)>();
        var nextRow = 0;
        foreach (var row in worksheet.Elements<S.SheetData>().SelectMany(data => data.Elements<S.Row>()))
        {
            var index = row.RowIndex?.Value is { } number ? (int)number - 1 : nextRow;
            nextRow = index + 1;

            var cells = new List<(S.Cell, int)>();
            var nextColumn = 0;
            foreach (var cell in row.Elements<S.Cell>())
            {
                var column = GetColumnIndex(cell.CellReference?.Value);
                if (column < 0) column = nextColumn;
                nextColumn = column + 1;
                cells.Add((cell, column));
            }
            result.Add((row, index, cells));
        }
        return result;
    }

    /// <summary>The number a cell holds, or null when it holds text, a logical value, an error or nothing.</summary>
    public static double? NumericValue(S.Cell? cell)
    {
        var type = cell?.DataType?.Value;
        if (type != null && type != S.CellValues.Number) return null;
        return Units.TryParseDouble(cell?.CellValue?.Text, out var value) ? value : null;
    }

    public static string CellName(int row, int column)
    {
        var name = string.Empty;
        for (var index = column + 1; index > 0; index = (index - 1) / 26) name = (char)('A' + (index - 1) % 26) + name;
        return name + (row + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>The first cell of each external hyperlink.</summary>
    public static IEnumerable<(int Row, int Column, string Url)> GetHyperlinks(WorksheetPart part, S.Worksheet worksheet)
    {
        var targets = part.HyperlinkRelationships.GroupBy(r => r.Id).ToDictionary(group => group.Key, group => group.First().Uri);
        foreach (var link in worksheet.Elements<S.Hyperlinks>().SelectMany(h => h.Elements<S.Hyperlink>()))
        {
            if (link.Id?.Value is { } id && targets.TryGetValue(id, out var uri)
                && CellRange.Parse(link.Reference?.Value ?? string.Empty) is { } range)
                yield return (range.StartRow, range.StartColumn, uri.IsAbsoluteUri ? uri.AbsoluteUri : uri.OriginalString);
        }
    }

    public static List<(int startRow, int startCol, int endRow, int endCol)> GetMergeCellRanges(S.Worksheet ws)
    {
        var ranges = new List<(int, int, int, int)>();
        foreach (var merge in ws.Elements<S.MergeCells>().FirstOrDefault()?.Elements<S.MergeCell>() ?? [])
        {
            var reference = merge.Reference?.Value;
            if (string.IsNullOrEmpty(reference)) continue;

            var parts = reference.Split(':');
            var (startColumn, startRow) = ParseCellReference(parts[0]);
            var (endColumn, endRow) = ParseCellReference(parts.Length > 1 ? parts[1] : parts[0]);
            if (startRow >= 0 && startColumn >= 0) ranges.Add((startRow, startColumn, endRow, endColumn));
        }
        return ranges;
    }

    /// <summary>Column widths in points as Excel prints them, padded to <paramref name="maxColumns"/> with the sheet default.</summary>
    public static List<double> GetWorksheetColumnWidths(S.Worksheet worksheet, double digitWidth, int maxColumns = 0)
    {
        var format = worksheet.SheetFormatProperties;
        var defaultWidth = format?.DefaultColumnWidth?.Value ?? DefaultWidth(format?.BaseColumnWidth?.Value ?? LayoutDefaults.ExcelBaseColumnChars);

        var widthByColumn = new Dictionary<uint, double>();
        foreach (var column in worksheet.Elements<S.Columns>().SelectMany(c => c.Elements<S.Column>()))
        {
            var min = column.Min?.Value ?? 1;
            var max = Math.Min(column.Max?.Value ?? min, min + CellRange.LastSheetColumn);
            var width = column.Hidden?.Value == true ? 0 : column.Width?.Value ?? defaultWidth;
            for (var i = min; i <= max; i++) widthByColumn[i] = width;
        }

        var lastDefined = widthByColumn.Count > 0 ? widthByColumn.Keys.Max() : 0;
        var total = (uint)Math.Max(maxColumns, (int)lastDefined);

        var widths = new List<double>((int)total);
        for (uint i = 1; i <= total; i++)
            widths.Add(Math.Max(widthByColumn.TryGetValue(i, out var width) ? width : defaultWidth, 0) * digitWidth);
        return widths;
    }

    // A width left unstated is so many digits of 7 pixels plus 5 pixels of padding, kept in 256ths of a digit.
    static double DefaultWidth(double characters) => Math.Truncate((characters * 7 + 5) / 7 * 256) / 256;

    public static int GetColumnIndex(string? cellReference)
    {
        if (string.IsNullOrEmpty(cellReference)) return -1;

        var index = 0;
        var seen = false;
        foreach (var c in cellReference)
        {
            if (c == '$') continue;
            var upper = char.ToUpperInvariant(c);
            if (upper is < 'A' or > 'Z') break;
            index = index * 26 + (upper - 'A' + 1);
            seen = true;
        }
        return seen ? index - 1 : -1;
    }

    public static (int Column, int Row) ParseCellReference(string cellReference)
    {
        var column = GetColumnIndex(cellReference);
        var digits = new string(cellReference.Where(char.IsDigit).ToArray());
        return (column, Units.TryParseInt(digits, out var row) ? row - 1 : -1);
    }
}
