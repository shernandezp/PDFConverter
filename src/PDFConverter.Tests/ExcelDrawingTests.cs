using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace PDFConverter.Tests;

public class ExcelDrawingTests
{
    const double RowHeight = 14.5;
    const long EmuPerPoint = 12700;

    [Fact]
    public void XlsxToPdfBytes_PictureWithOnlyAStartCell_KeepsTheRowsItCovers()
    {
        var pdf = Converters.XlsxToPdfBytes(BuildSheet([1, 6], part => new Xdr.OneCellAnchor(
            Marker<Xdr.FromMarker>(0, 1),
            new Xdr.Extent { Cx = 50 * EmuPerPoint, Cy = 50 * EmuPerPoint },
            Picture(part),
            new Xdr.ClientData())));

        var picture = Assert.Single(PdfProbe.Images(pdf));
        var below = PdfProbe.Texts(pdf).Single(text => text.Content == "row6");
        Assert.True(below.Y < picture.Y, $"text at {below.Y} is drawn over the picture, which ends at {picture.Y}");
    }

    [Fact]
    public void XlsxToPdfBytes_RectangleShape_DrawsItsOutlineAcrossRows()
    {
        var pdf = Converters.XlsxToPdfBytes(BuildSheet([1, 2, 3], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(1, 3),
            Rectangle(new A.NoFill(), new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })) { Width = 12700 }),
            new Xdr.ClientData())));

        var lines = PdfProbe.Lines(pdf).Where(line => Math.Abs(line.Width - 1) < 0.01).ToList();
        var horizontal = lines.Where(line => Math.Abs(line.Y1 - line.Y2) < 0.01).OrderByDescending(line => line.Y1).ToList();
        Assert.Equal(2, horizontal.Count);
        var height = horizontal[0].Y1 - horizontal[1].Y1;
        Assert.Equal(3 * RowHeight, height, 0.5);

        var left = horizontal[0].X1;
        var leftEdge = lines.Where(line => Math.Abs(line.X1 - left) < 0.01 && Math.Abs(line.X2 - left) < 0.01)
            .Sum(line => Math.Abs(line.Y1 - line.Y2));
        Assert.Equal(height, leftEdge, 0.01);
    }

    [Fact]
    public void GetRectangles_ExplicitPaintWinsOverTheShapeStyle()
    {
        var xlsx = BuildSheet([1], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(1, 1),
            Rectangle(new A.SolidFill(new A.RgbColorModelHex { Val = "00FF00" }), null, ThemedStyle()),
            new Xdr.ClientData()),
            _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(1, 1),
            Rectangle(new A.NoFill(), new A.Outline(new A.NoFill()), ThemedStyle()),
            new Xdr.ClientData()));

        using var document = SpreadsheetDocument.Open(new MemoryStream(xlsx), false);
        var workbookPart = document.WorkbookPart!;
        var rectangle = Assert.Single(
            ExcelHelpers.GetRectangles(workbookPart.WorksheetParts.Single(), ExcelStyles.For(workbookPart)));

        Assert.Equal("00FF00", rectangle.FillColor);
        Assert.Equal("112233", rectangle.LineColor);
        Assert.Equal(0.75, rectangle.LineWidthPoints);
    }

    static Xdr.ShapeStyle ThemedStyle() => new(
        new A.LineReference(new A.SchemeColor { Val = A.SchemeColorValues.Text1 }) { Index = 1 },
        new A.FillReference(new A.SchemeColor { Val = A.SchemeColorValues.Text1 }) { Index = 1 },
        new A.EffectReference { Index = 0 },
        new A.FontReference { Index = A.FontCollectionIndexValues.Minor });

    static Xdr.Shape Rectangle(OpenXmlElement fill, A.Outline? outline, Xdr.ShapeStyle? style = null)
    {
        var properties = new Xdr.ShapeProperties(
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }, fill);
        if (outline != null) properties.Append(outline);

        var shape = new Xdr.Shape(
            new Xdr.NonVisualShapeProperties(
                new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Rectangle" },
                new Xdr.NonVisualShapeDrawingProperties()),
            properties);
        if (style != null) shape.Append(style);
        return shape;
    }

    static Xdr.Picture Picture(DrawingsPart part)
    {
        var image = part.AddImagePart(ImagePartType.Png);
        image.FeedData(new MemoryStream(Png));
        return new Xdr.Picture(
            new Xdr.NonVisualPictureProperties(
                new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Picture" },
                new Xdr.NonVisualPictureDrawingProperties()),
            new Xdr.BlipFill(new A.Blip { Embed = part.GetIdOfPart(image) }, new A.Stretch(new A.FillRectangle())),
            new Xdr.ShapeProperties(new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));
    }

    static T Marker<T>(int column, int row) where T : Xdr.MarkerType, new()
    {
        var marker = new T();
        marker.Append(new Xdr.ColumnId(column.ToString()), new Xdr.ColumnOffset("0"),
            new Xdr.RowId(row.ToString()), new Xdr.RowOffset("0"));
        return marker;
    }

    static byte[] BuildSheet(int[] rowsWithText, params Func<DrawingsPart, OpenXmlElement>[] anchors)
    {
        using var ms = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(ms, SpreadsheetDocumentType.Workbook))
        {
            var workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new Workbook(new Sheets(new Sheet { Id = "rId1", SheetId = 1, Name = "Sheet1" }));
            workbookPart.AddNewPart<ThemePart>().Theme = new A.Theme(new A.ThemeElements(new A.ColorScheme(
                new A.Dark1Color(new A.RgbColorModelHex { Val = "112233" }))));

            var worksheetPart = workbookPart.AddNewPart<WorksheetPart>("rId1");
            var sheetData = new SheetData();
            foreach (var row in rowsWithText)
                sheetData.Append(new Row(new Cell
                {
                    CellReference = $"A{row}",
                    DataType = CellValues.String,
                    CellValue = new CellValue($"row{row}"),
                })
                { RowIndex = (uint)row });

            var drawingsPart = worksheetPart.AddNewPart<DrawingsPart>();
            drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing(anchors.Select(anchor => anchor(drawingsPart)));
            worksheetPart.Worksheet = new Worksheet(sheetData, new Drawing { Id = worksheetPart.GetIdOfPart(drawingsPart) });
        }
        return ms.ToArray();
    }

    static readonly byte[] Png =
    [
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D,
        0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x02,
        0x08, 0x06, 0x00, 0x00, 0x00, 0x72, 0xB6, 0x0D, 0x24, 0x00, 0x00, 0x00,
        0x01, 0x73, 0x52, 0x47, 0x42, 0x00, 0xAE, 0xCE, 0x1C, 0xE9, 0x00, 0x00,
        0x00, 0x04, 0x67, 0x41, 0x4D, 0x41, 0x00, 0x00, 0xB1, 0x8F, 0x0B, 0xFC,
        0x61, 0x05, 0x00, 0x00, 0x00, 0x09, 0x70, 0x48, 0x59, 0x73, 0x00, 0x00,
        0x0E, 0xC3, 0x00, 0x00, 0x0E, 0xC3, 0x01, 0xC7, 0x6F, 0xA8, 0x64, 0x00,
        0x00, 0x00, 0x11, 0x49, 0x44, 0x41, 0x54, 0x18, 0x57, 0x63, 0xF8, 0xCF,
        0xC0, 0xF0, 0x1F, 0x84, 0x19, 0x60, 0x0C, 0x00, 0x47, 0xCA, 0x07, 0xF9,
        0x3C, 0xE4, 0x09, 0x0A, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44,
        0xAE, 0x42, 0x60, 0x82
    ];
}
