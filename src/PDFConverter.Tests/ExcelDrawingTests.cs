using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using static PDFConverter.Tests.TestWorkbook;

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
    public void XlsxToPdfBytes_SheetWithOnlyAPicture_IsPrinted()
    {
        var pdf = Converters.XlsxToPdfBytes(BuildSheet([], part => new Xdr.OneCellAnchor(
            Marker<Xdr.FromMarker>(1, 2),
            new Xdr.Extent { Cx = 50 * EmuPerPoint, Cy = 50 * EmuPerPoint },
            Picture(part),
            new Xdr.ClientData())));

        Assert.Single(PdfProbe.Images(pdf));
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

    [Theory]
    [InlineData(0, 2)]
    [InlineData(1, 0)]
    public void XlsxToPdfBytes_RectangleWithNoHeightOrWidth_DrawsALine(int toColumn, int toRow)
    {
        var pdf = Converters.XlsxToPdfBytes(BuildSheet([1, 2, 3], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(toColumn, toRow),
            Rectangle(new A.NoFill(), new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })) { Width = 12700 }),
            new Xdr.ClientData())));

        var lines = PdfProbe.Lines(pdf).Where(line => Math.Abs(line.Width - 1) < 0.01).ToList();
        Assert.NotEmpty(lines);
        Assert.All(lines, line => Assert.True(toRow == 0
            ? Math.Abs(line.Y1 - lines[0].Y1) < 0.01 && Math.Abs(line.Y2 - lines[0].Y1) < 0.01
            : Math.Abs(line.X1 - lines[0].X1) < 0.01 && Math.Abs(line.X2 - lines[0].X1) < 0.01));
    }

    [Fact]
    public void XlsxToPdfBytes_RectangleOverAHiddenRow_ClosesAroundTheRowsThatAreLeft()
    {
        var pdf = Converters.XlsxToPdfBytes(HideRow(2, BuildSheet([1, 2, 3], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(1, 3),
            Rectangle(new A.NoFill(), new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })) { Width = 12700 }),
            new Xdr.ClientData()))));

        var horizontal = PdfProbe.Lines(pdf).Where(line => Math.Abs(line.Width - 1) < 0.01 && Math.Abs(line.Y1 - line.Y2) < 0.01)
            .OrderByDescending(line => line.Y1).ToList();
        Assert.Equal(2, horizontal.Count);
        Assert.Equal(2 * RowHeight, horizontal[0].Y1 - horizontal[1].Y1, 0.5);
    }

    [Theory]
    [InlineData(1, 0)]
    [InlineData(2, 1)]
    public void XlsxToPdfBytes_PictureOverAHiddenRow_IsDrawnOnlyWhenItsEndCornerIsBeyondIt(int endRow, int pictures)
    {
        var pdf = Converters.XlsxToPdfBytes(HideRow(2, BuildSheet([1, 2, 3], part => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 1), Marker<Xdr.ToMarker>(1, endRow, 0, 10 * EmuPerPoint), Picture(part), new Xdr.ClientData()))));

        Assert.Equal(pictures, PdfProbe.Images(pdf).Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void XlsxToPdfBytes_SlantedLine_RunsBetweenItsCorners(bool flipVertical)
    {
        var properties = new Xdr.ShapeProperties(
            new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 1, Cy = 1 }) { VerticalFlip = flipVertical },
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Line },
            new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })) { Width = 12700 });
        var pdf = Converters.XlsxToPdfBytes(BuildSheet([1, 2, 3], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(2, 3),
            new Xdr.ConnectionShape(
                new Xdr.NonVisualConnectionShapeProperties(
                    new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Line" },
                    new Xdr.NonVisualConnectorShapeDrawingProperties()),
                properties),
            new Xdr.ClientData())));

        var line = Assert.Single(PdfProbe.Lines(pdf), line => Math.Abs(line.Width - 1) < 0.01);
        Assert.Equal(3 * RowHeight, Math.Abs(line.Y1 - line.Y2), 0.5);
        Assert.True(Math.Abs(line.X1 - line.X2) > 50, $"line spans {Math.Abs(line.X1 - line.X2)} points across");
        Assert.Equal(flipVertical, (line.X2 - line.X1) * (line.Y2 - line.Y1) > 0);
    }

    [Fact]
    public void XlsxToPdfBytes_LineWithNoStatedWidth_IsThreeQuartersOfAPointThick()
    {
        var pdf = Converters.XlsxToPdfBytes(BuildSheet([1, 2, 3], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 1),
            Marker<Xdr.ToMarker>(2, 1),
            new Xdr.ConnectionShape(
                new Xdr.NonVisualConnectionShapeProperties(
                    new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Line" },
                    new Xdr.NonVisualConnectorShapeDrawingProperties()),
                new Xdr.ShapeProperties(
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Line },
                    new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })))),
            new Xdr.ClientData())));

        Assert.Contains(PdfProbe.Lines(pdf), line => Math.Abs(line.Width - 0.75) < 0.01);
    }

    [Fact]
    public void XlsxToPdfBytes_DrawingOfAKindThatIsNotDrawn_IsReported()
    {
        var warnings = new List<ConversionWarning>();
        var xlsx = BuildSheet([1, 2, 3], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(2, 3),
            new Xdr.GroupShape(new Xdr.NonVisualGroupShapeProperties(
                new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Group" },
                new Xdr.NonVisualGroupShapeDrawingProperties())),
            new Xdr.ClientData()));

        Converters.XlsxToPdfBytes(xlsx, new ConversionOptions { Warning = warnings.Add });

        Assert.Contains(warnings, warning => warning.Code == "drawing-not-drawn" && warning.Message.Contains("Group"));
    }

    [Fact]
    public void BuildDocument_Ellipse_IsARoundedShapeWithRadiiOfHalfItsSize()
    {
        var shape = Assert.Single(FloatItems(BuildSheet([1, 2, 3], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(2, 3),
            Rectangle(new A.SolidFill(new A.RgbColorModelHex { Val = "00FF00" }), null, null, A.ShapeTypeValues.Ellipse),
            new Xdr.ClientData()))).OfType<PDFConverter.Layout.RowShape>());

        Assert.Equal(3 * RowHeight, shape.Height, 0.01);
        Assert.Equal(shape.Width / 2, shape.RadiusX, 0.01);
        Assert.Equal(shape.Height / 2, shape.RadiusY, 0.01);
        Assert.Equal(SkiaSharp.SKColors.Lime, shape.Fill);
    }

    [Fact]
    public void BuildDocument_ShapeReachingPastThePrintArea_IsStillDrawnAtItsSize()
    {
        var xlsx = BuildSheet([1, 2, 3, 4, 5, 6], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0),
            Marker<Xdr.ToMarker>(1, 5),
            Rectangle(new A.SolidFill(new A.RgbColorModelHex { Val = "00FF00" }), null, null, A.ShapeTypeValues.Ellipse),
            new Xdr.ClientData()));
        using (var ms = new MemoryStream())
        {
            ms.Write(xlsx);
            using (var document = SpreadsheetDocument.Open(ms, true))
                document.WorkbookPart!.Workbook!.Append(new DefinedNames(
                    new DefinedName("Sheet1!$A$1:$A$2") { Name = "_xlnm.Print_Area", LocalSheetId = 0 }));
            xlsx = ms.ToArray();
        }

        var shape = Assert.Single(FloatItems(xlsx).OfType<PDFConverter.Layout.RowShape>());
        Assert.Equal(5 * RowHeight, shape.Height, 0.01);
    }

    [Fact]
    public void XlsxToPdfBytes_ShapeText_IsDrawnWithItsFormatting()
    {
        var box = Rectangle(new A.SolidFill(new A.RgbColorModelHex { Val = "FFFF00" }), null);
        box.Append(new Xdr.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(
            new A.Run(new A.RunProperties { Bold = true, FontSize = 1400 }, new A.Text("inside")))));
        var xlsx = BuildSheet([5], _ => new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0), Marker<Xdr.ToMarker>(3, 3), box, new Xdr.ClientData()));

        var text = Assert.Single(FloatItems(xlsx).OfType<PDFConverter.Layout.RowText>());
        var run = Assert.IsType<PDFConverter.Layout.TextRun>(
            Assert.Single(Assert.IsType<PDFConverter.Layout.Paragraph>(Assert.Single(text.Blocks)).Inlines));
        Assert.True(run.Style.Bold);
        Assert.Equal(14, run.Style.Size);
        Assert.Contains("inside", PdfProbe.Words(Converters.XlsxToPdfBytes(xlsx)));
    }

    [Fact]
    public void BuildDocument_CroppedPicture_KeepsItsSourceRectangle()
    {
        var image = Assert.Single(FloatItems(BuildSheet([1], part =>
        {
            var picture = Picture(part);
            picture.BlipFill!.InsertAfter(new A.SourceRectangle { Left = 50000 }, picture.BlipFill.Blip);
            return new Xdr.OneCellAnchor(Marker<Xdr.FromMarker>(0, 0),
                new Xdr.Extent { Cx = 20 * EmuPerPoint, Cy = 20 * EmuPerPoint }, picture, new Xdr.ClientData());
        })).OfType<PDFConverter.Layout.RowImage>());

        Assert.Equal(new SkiaSharp.SKRect(1, 0, 2, 2), image.Image.SourceRect);
    }

    static List<PDFConverter.Layout.IDrawingItem> FloatItems(byte[] xlsx) =>
        Tables(xlsx).SelectMany(table => table.Floats).SelectMany(item => item.Items).ToList();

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
            ExcelHelpers.ReadDrawings(workbookPart.WorksheetParts.Single(), ExcelStyles.For(workbookPart)).Rectangles);

        Assert.Equal("00FF00", rectangle.FillColor);
        Assert.Equal("112233", rectangle.LineColor);
        Assert.Equal(0.75, rectangle.LineWidthPoints);
    }

    static Xdr.ShapeStyle ThemedStyle() => new(
        new A.LineReference(new A.SchemeColor { Val = A.SchemeColorValues.Text1 }) { Index = 1 },
        new A.FillReference(new A.SchemeColor { Val = A.SchemeColorValues.Text1 }) { Index = 1 },
        new A.EffectReference { Index = 0 },
        new A.FontReference { Index = A.FontCollectionIndexValues.Minor });

    static Xdr.Shape Rectangle(OpenXmlElement fill, A.Outline? outline, Xdr.ShapeStyle? style = null,
        A.ShapeTypeValues? preset = null)
    {
        var properties = new Xdr.ShapeProperties(
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = preset ?? A.ShapeTypeValues.Rectangle }, fill);
        if (outline != null) properties.Append(outline);

        var shape = new Xdr.Shape(
            new Xdr.NonVisualShapeProperties(
                new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Rectangle" },
                new Xdr.NonVisualShapeDrawingProperties()),
            properties);
        if (style != null) shape.Append(style);
        return shape;
    }

    static byte[] BuildSheet(int[] rowsWithText, params Func<DrawingsPart, OpenXmlElement>[] anchors) => Create(
        rowsWithText.Select(row => TextRow(row, $"row{row}")),
        drawings: part => anchors.Select(anchor => anchor(part)).ToArray(),
        theme: new A.Theme(new A.ThemeElements(new A.ColorScheme(
            new A.Dark1Color(new A.RgbColorModelHex { Val = "112233" })))),
        name: "Sheet1");

    static byte[] HideRow(uint rowIndex, byte[] xlsx)
    {
        using var ms = new MemoryStream();
        ms.Write(xlsx);
        using (var document = SpreadsheetDocument.Open(ms, true))
            document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>()
                .Single(row => row.RowIndex?.Value == rowIndex).Hidden = true;
        return ms.ToArray();
    }
}
