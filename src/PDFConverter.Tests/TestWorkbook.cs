using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using PDFConverter.Layout;
using A = DocumentFormat.OpenXml.Drawing;
using Border = DocumentFormat.OpenXml.Spreadsheet.Border;
using Borders = DocumentFormat.OpenXml.Spreadsheet.Borders;
using Drawing = DocumentFormat.OpenXml.Spreadsheet.Drawing;
using Table = PDFConverter.Layout.Table;
using TableCell = PDFConverter.Layout.TableCell;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace PDFConverter.Tests;

internal static class TestWorkbook
{
    public static byte[] Build(Action<WorkbookPart> fill)
    {
        using var ms = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(ms, SpreadsheetDocumentType.Workbook))
            fill(document.AddWorkbookPart());
        return ms.ToArray();
    }

    public static byte[] Create(IEnumerable<Row> rows, Action<Worksheet>? sheet = null, Stylesheet? styles = null,
        Func<DrawingsPart, OpenXmlElement[]>? drawings = null, SharedStringItem[]? strings = null, A.Theme? theme = null,
        string name = "Data", params DefinedName[] names) => Build(workbookPart =>
    {
        workbookPart.Workbook = new Workbook(new Sheets(new Sheet { Id = "rId1", SheetId = 1, Name = name }));
        if (names.Length > 0) workbookPart.Workbook.Append(new DefinedNames(names));
        if (strings != null) workbookPart.AddNewPart<SharedStringTablePart>().SharedStringTable = new SharedStringTable(strings);
        if (styles != null) workbookPart.AddNewPart<WorkbookStylesPart>().Stylesheet = styles;
        if (theme != null) workbookPart.AddNewPart<ThemePart>().Theme = theme;

        var worksheetPart = workbookPart.AddNewPart<WorksheetPart>("rId1");
        worksheetPart.Worksheet = new Worksheet(new SheetData(rows));
        sheet?.Invoke(worksheetPart.Worksheet);
        if (drawings != null)
        {
            var drawingsPart = worksheetPart.AddNewPart<DrawingsPart>("rIdDrawing");
            drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing(drawings(drawingsPart));
            worksheetPart.Worksheet.Append(new Drawing { Id = "rIdDrawing" });
        }
    });

    public static Row Row(int index, params Cell[] cells) => new(cells) { RowIndex = (uint)index };

    public static Row TextRow(int index, params string[] values) => Row(index, values
        .Select((value, column) => Text($"{(char)('A' + column)}{index}", value))
        .Where(cell => cell.CellValue!.Text.Length > 0).ToArray());

    public static Cell Text(string reference, string value, uint? style = null) => new()
    {
        CellReference = reference, DataType = CellValues.String, CellValue = new CellValue(value),
        StyleIndex = style == null ? null : style.Value,
    };

    public static Stylesheet Styles(Font[]? fonts = null, Fill[]? fills = null, Border[]? borders = null, params CellFormat[] formats) => new(
        new Fonts((fonts ?? []).Prepend(new Font())),
        new Fills(new Fill[]
        {
            new(new PatternFill { PatternType = PatternValues.None }), new(new PatternFill { PatternType = PatternValues.Gray125 }),
        }.Concat(fills ?? [])),
        new Borders((borders ?? []).Prepend(new Border())),
        new CellFormats(formats.Prepend(new CellFormat())));

    public static Border Edges(BorderStyleValues? left = null, BorderStyleValues? right = null,
        BorderStyleValues? top = null, BorderStyleValues? bottom = null) =>
        new(Edge<LeftBorder>(left), Edge<RightBorder>(right), Edge<TopBorder>(top), Edge<BottomBorder>(bottom), new DiagonalBorder());

    static T Edge<T>(BorderStyleValues? style) where T : BorderPropertiesType, new() =>
        style == null ? new T() : new T { Style = style.Value, Color = new Color { Indexed = 64 } };

    public static T Marker<T>(int column, int row, long columnOffset = 0, long rowOffset = 0) where T : Xdr.MarkerType, new()
    {
        var marker = new T();
        marker.Append(new Xdr.ColumnId(column.ToString()), new Xdr.ColumnOffset(columnOffset.ToString()),
            new Xdr.RowId(row.ToString()), new Xdr.RowOffset(rowOffset.ToString()));
        return marker;
    }

    public static Xdr.Picture Picture(DrawingsPart part, uint id = 2, string name = "Picture")
    {
        var image = part.AddImagePart(ImagePartType.Png);
        image.FeedData(new MemoryStream(TestImages.Png));
        return new Xdr.Picture(
            new Xdr.NonVisualPictureProperties(
                new Xdr.NonVisualDrawingProperties { Id = id, Name = name }, new Xdr.NonVisualPictureDrawingProperties()),
            new Xdr.BlipFill(new A.Blip { Embed = part.GetIdOfPart(image) }, new A.Stretch(new A.FillRectangle())),
            new Xdr.ShapeProperties(new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));
    }

    public static Xdr.TwoCellAnchor PictureOverB2(DrawingsPart part, string name)
    {
        var picture = Picture(part, name: name);
        picture.ShapeProperties!.PrependChild(
            new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 914400, Cy = 914400 }));
        return new Xdr.TwoCellAnchor(Marker<Xdr.FromMarker>(1, 1), Marker<Xdr.ToMarker>(2, 2), picture, new Xdr.ClientData());
    }

    public static Document Model(byte[] xlsx)
    {
        using var spreadsheet = SpreadsheetDocument.Open(new MemoryStream(xlsx), false);
        return XlsxConverter.BuildDocument(spreadsheet, new ImageStore(), null);
    }

    public static List<Table> Tables(byte[] xlsx) =>
        Model(xlsx).Sections.SelectMany(section => section.Blocks).OfType<Table>().ToList();

    public static List<TextRun> Runs(List<Table> tables) => tables
        .SelectMany(table => table.Rows).SelectMany(row => row.Cells).OfType<TableCell>()
        .SelectMany(cell => cell.Blocks).OfType<Paragraph>()
        .SelectMany(paragraph => paragraph.Inlines).OfType<TextRun>().ToList();
}
