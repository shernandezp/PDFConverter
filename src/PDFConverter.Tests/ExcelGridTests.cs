using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using PDFConverter.Layout;
using SkiaSharp;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Borders = DocumentFormat.OpenXml.Spreadsheet.Borders;
using HeaderFooter = DocumentFormat.OpenXml.Spreadsheet.HeaderFooter;
using Table = PDFConverter.Layout.Table;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using static PDFConverter.Tests.TestWorkbook;

namespace PDFConverter.Tests;

public class ExcelGridTests
{
    const double RowHeight = 14.5;
    const double ColumnWidth = 8.7109375 * 5.64;

    static Stylesheet Styles() => new(
        new Fonts(new Font(new FontSize { Val = 12 }, new FontName { Val = "Arial" }), new Font(new FontSize { Val = 11 })),
        new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
            new Fill(new PatternFill(new ForegroundColor { Rgb = "FFFFFF00" }) { PatternType = PatternValues.Solid })),
        new Borders(new Border()),
        new CellFormats(new CellFormat { FontId = 0, FillId = 0 }, new CellFormat { FontId = 1, FillId = 1 }));

    [Fact]
    public void CellThatNamesNoStyle_UsesTheWorkbooksFirstStyle()
    {
        var run = Assert.Single(Runs(Tables(Create([Row(1, Text("A1", "plain"))], styles: Styles()))));

        Assert.Equal(("Arial", 12.0), (run.Style.FontFamily, run.Style.Size));
    }

    [Fact]
    public void RowAndColumnStyles_FillTheCellsThatAreNotStored()
    {
        var styled = Row(2, Text("A2", "x"));
        styled.StyleIndex = 1;
        styled.CustomFormat = true;
        var table = Assert.Single(Tables(Create([Row(1, Text("A1", "a"), Text("C1", "c")), styled], sheet =>
            sheet.InsertAt(new Columns(new Column { Min = 2, Max = 2, Width = 9, Style = 1 }), 0), Styles())));

        Assert.Equal(SKColors.Yellow, table.Rows[0].Cells[1]!.Shading);
        Assert.Equal(SKColors.Yellow, table.Rows[1].Cells[2]!.Shading);
        Assert.Null(table.Rows[0].Cells[2]!.Shading);
    }

    [Fact]
    public void RowsAndCellsWithoutAReference_FollowTheOnesBeforeThem()
    {
        Cell Bare(string value) => new() { DataType = CellValues.String, CellValue = new CellValue(value) };
        var pdf = Converters.XlsxToPdfBytes(Create([new Row(Bare("a1"), Bare("b1")), new Row(Bare("a2"), Bare("b2"))]));

        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(["a1 b1", "a2 b2"], texts.Select(text => text.Content));
        Assert.Equal(RowHeight, texts[0].Y - texts[1].Y, 0.01);
    }

    [Fact]
    public void EmptyCellFarAway_DoesNotStretchTheSheet()
    {
        var table = Assert.Single(Tables(Create([Row(1, Text("A1", "a"), new Cell { CellReference = "XFD1" })],
            sheet => sheet.Append(new MergeCells(new MergeCell { Reference = "A2:XFD2" })))));

        Assert.Single(table.ColumnWidths);
    }

    [Theory]
    [InlineData(12, "value", true)]
    [InlineData(3, "value", false)]
    [InlineData(3, "gyp", true)]
    public void TextInARowOfFixedHeight_IsLeftOutOnlyWhenNoneOfItWouldShow(double height, string text, bool shown)
    {
        var row = Row(1, Text("A1", text));
        row.Height = height;
        row.CustomHeight = true;

        Assert.Equal(shown, Runs(Tables(Create([row, Row(2, Text("A2", "next"))]))).Any(run => run.Text == text));
    }

    [Fact]
    public void LevelConnector_KeepsItsColourAndWidth()
    {
        var pdf = Converters.XlsxToPdfBytes(Create([Row(1, Text("A1", "a"), Text("C1", "c"))], drawings: _ => [new Xdr.TwoCellAnchor(
            Marker<Xdr.FromMarker>(0, 0), Marker<Xdr.ToMarker>(2, 0),
            new Xdr.ConnectionShape(
                new Xdr.NonVisualConnectionShapeProperties(
                    new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Line" }, new Xdr.NonVisualConnectorShapeDrawingProperties()),
                new Xdr.ShapeProperties(
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Line },
                    new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })) { Width = 3 * 12700 })),
            new Xdr.ClientData())]));

        Assert.Single(PdfProbe.Lines(pdf), line => Math.Abs(line.Width - 3) < 0.01);
    }

    [Fact]
    public void PictureWithoutAStatedSize_TakesItFromItsCornersAndOffsets()
    {
        var table = Assert.Single(Tables(Create([Row(1, Text("A1", "a")), Row(4, Text("D4", "d"))], drawings: part =>
        [
            new Xdr.TwoCellAnchor(Marker<Xdr.FromMarker>(1, 1, 0, 3 * 12700), Marker<Xdr.ToMarker>(3, 3, 6 * 12700, 5 * 12700),
                Picture(part, 3), new Xdr.ClientData()),
        ])));

        var image = Assert.IsType<RowImage>(Assert.Single(Assert.Single(table.Floats).Items));
        Assert.Equal((ColumnWidth, 3.0), (image.OffsetX, image.OffsetY), (a, b) => Math.Abs(a.Item1 - b.Item1) < 0.01 && a.Item2 == b.Item2);
        Assert.Equal(2 * ColumnWidth + 6, image.Width, 0.01);
        Assert.Equal(2 * RowHeight + 5 - 3, image.Height, 0.01);
    }

    [Fact]
    public void ShapeOverAColumnBreak_ContinuesOnTheNextColumnPage()
    {
        var tables = Tables(Create([Row(1, Text("A1", "a"), Text("B1", "b"), Text("C1", "c"), Text("D1", "d")), Row(3, Text("A3", "x"))],
            sheet => sheet.Append(new ColumnBreaks(new Break { Id = 2, Max = 1048575, ManualPageBreak = true })),
            drawings: _ => [new Xdr.TwoCellAnchor(Marker<Xdr.FromMarker>(1, 0), Marker<Xdr.ToMarker>(3, 2), Ellipse(), new Xdr.ClientData())]));

        Assert.Equal(2, tables.Count);
        var first = Assert.IsType<RowShape>(Assert.Single(Assert.Single(tables[0].Floats).Items));
        var second = Assert.IsType<RowShape>(Assert.Single(Assert.Single(tables[1].Floats).Items));
        Assert.Equal(ColumnWidth, first.X, 0.01);
        Assert.Equal(-ColumnWidth, second.X, 0.01);
        Assert.Equal(first.Width, second.Width, 0.01);
        Assert.Equal((0, 2 * ColumnWidth), (tables[1].Floats[0].MinX!.Value, tables[1].Floats[0].MaxX!.Value),
            (a, b) => Math.Abs(a.Item1 - b.Item1) < 0.01 && Math.Abs(a.Item2 - b.Item2) < 0.01);
    }

    [Fact]
    public void ShapeStartingAboveThePrintArea_HangsFromItsFirstRowAndIsCutThere()
    {
        var rows = Enumerable.Range(1, 6).Select(index => Row(index, Text($"A{index}", $"r{index}"), Text($"B{index}", "x")));
        var item = Assert.Single(Assert.Single(Tables(Create(rows,
            drawings: _ => [new Xdr.TwoCellAnchor(Marker<Xdr.FromMarker>(0, 0), Marker<Xdr.ToMarker>(1, 4), Ellipse(), new Xdr.ClientData())],
            names: [new DefinedName("Data!$A$3:$B$6") { Name = "_xlnm.Print_Area", LocalSheetId = 0 }]))).Floats);

        Assert.Equal((0, 0), (item.Row, item.ClipTopRow));
        Assert.Equal(-2 * RowHeight, Assert.IsType<RowShape>(Assert.Single(item.Items)).Y, 0.01);
    }

    [Fact]
    public void MergedCellOverAColumnBreak_KeepsItsTextWhereTheWholeCellPutsIt()
    {
        var tables = Tables(Create([Row(1, Text("A1", "wide"), Text("B1", ""), Text("C1", ""), Text("D1", "")), Row(2, Text("D2", "d"))],
            sheet => sheet.Append(
                new MergeCells(new MergeCell { Reference = "A1:D1" }),
                new ColumnBreaks(new Break { Id = 2, Max = 1048575, ManualPageBreak = true }))));

        var texts = tables.Select(table => Assert.IsType<RowText>(Assert.Single(Assert.Single(table.Floats).Items))).ToList();
        Assert.Equal([0, -2 * ColumnWidth], texts.Select(text => text.X), (a, b) => Math.Abs(a - b) < 0.01);
        Assert.All(texts, text => Assert.Equal(4 * ColumnWidth, text.Width, 0.01));
        Assert.DoesNotContain(Runs(tables), run => run.Text == "wide");
    }

    [Fact]
    public void PageNumberWithAnOffset_AddsIt()
    {
        var pdf = Converters.XlsxToPdfBytes(Create([Row(1, Text("A1", "cell"))],
            sheet => sheet.Append(new HeaderFooter(new OddFooter("&CPage &P+1 of &N")))));

        Assert.Contains("Page 2 of 1", PdfProbe.Texts(pdf).Select(text => text.Content));
    }

    [Fact]
    public void Sheet_PrintsFromItsFirstCell()
    {
        var table = Assert.Single(Tables(Create([Row(3, Text("C3", "value"))])));

        Assert.Equal((3, 3), (table.Rows.Count, table.ColumnWidths.Count));
    }

    [Fact]
    public void PrintArea_IsPrintedWhole()
    {
        var table = Assert.Single(Tables(Create([Row(3, Text("C3", "value"))],
            names: [new DefinedName("Data!$B$2:$E$6") { Name = "_xlnm.Print_Area", LocalSheetId = 0 }])));

        Assert.Equal((5, 4), (table.Rows.Count, table.ColumnWidths.Count));
    }

    [Fact]
    public void ColumnWidth_CountsDigitsOfTheDefaultFontAsPrinted()
    {
        var table = Assert.Single(Tables(Create([Row(1, Text("B1", "value"))],
            sheet => sheet.InsertAt(new Columns(new Column { Min = 1, Max = 1, Width = 2, CustomWidth = true }), 0))));

        Assert.Equal(2 * 5.64, table.ColumnWidths[0], 0.001);
        Assert.Equal(ColumnWidth, table.ColumnWidths[1], 0.001);
    }

    static Stylesheet Bordered(string style, Alignment? alignment = null, uint numberFormat = 0) => new(
        new Fonts(new Font(new FontSize { Val = 11 }, new FontName { Val = "Calibri" })),
        new Fills(new Fill(new PatternFill { PatternType = PatternValues.None })),
        new Borders(new Border(), new Border(new BottomBorder { Style = new BorderStyleValues(style) })),
        new CellFormats(new CellFormat(), new CellFormat(alignment!) { BorderId = 1, NumberFormatId = numberFormat }));

    static Cell Styled(string reference, string value, bool number = false) => new()
    {
        CellReference = reference, StyleIndex = 1, CellValue = new CellValue(value),
        DataType = number ? null : CellValues.String,
    };

    [Theory]
    [InlineData("hair", 0.12)]
    [InlineData("thin", 0.96)]
    [InlineData("medium", 1.92)]
    [InlineData("thick", 2.88)]
    public void Border_HasTheWidthExcelPrints(string style, double width)
    {
        var table = Assert.Single(Tables(Create([Row(1, Styled("A1", "x"))], styles: Bordered(style))));

        Assert.Equal(width, table.Rows[0].Cells[0]!.Borders.Bottom!.Value.Width, 0.001);
    }

    [Fact]
    public void DoubleAndDashedBorders_KeepTheirPattern()
    {
        BorderEdge Bottom(string style) =>
            Assert.Single(Tables(Create([Row(1, Styled("A1", "x"))], styles: Bordered(style)))).Rows[0].Cells[0]!.Borders.Bottom!.Value;

        Assert.True(Bottom("double").Double);
        Assert.Equal([2.88, 0.96], Bottom("dashed").Dashes!);
        Assert.Null(Bottom("thin").Dashes);
    }

    [Theory]
    [InlineData(0u, "1234.5678", "1235")]
    [InlineData(2u, "123456.78", "####")]
    [InlineData(2u, "1.5", "1.50")]
    public void NumberTooWideForItsCell_LosesDigitsOrShowsNumberSigns(uint format, string value, string shown)
    {
        var run = Assert.Single(Runs(Tables(Create([Row(1, Styled("A1", value, number: true))],
            sheet => sheet.InsertAt(new Columns(new Column { Min = 1, Max = 1, Width = 5, CustomWidth = true }), 0),
            Bordered("thin", numberFormat: format)))));

        Assert.Equal(shown, run.Text.Replace(',', '.'));
    }

    [Fact]
    public void Indent_MovesTheTextInByThreeSpacesALevel()
    {
        var alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Left, Indent = 2 };
        var cell = Assert.Single(Tables(Create([Row(1, Styled("A1", "x"))], styles: Bordered("thin", alignment)))).Rows[0].Cells[0]!;

        Assert.Equal(0.48 + 5.64 / 4 + 2 * 3 * 2.52, Assert.IsType<Paragraph>(cell.Blocks[0]).LeftIndent, 0.01);
    }

    [Fact]
    public void RowWithAStoredHeight_KeepsItWhenTheTextIsOnlySlightlyTaller()
    {
        var row = Row(1, Text("A1", "value"));
        row.Height = 14;
        var pdf = Converters.XlsxToPdfBytes(Create([row, Row(2, Text("A2", "next"))]));

        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(RowHeight, texts[0].Y - texts[1].Y, 0.01);
    }

    [Theory]
    [InlineData("2.5", "3")]
    [InlineData("0.000123456", "1E-04")]
    public void GeneralNumberInANarrowCell_RoundsHalfUpAndTurnsScientific(string value, string shown)
    {
        var run = Assert.Single(Runs(Tables(Create([Row(1, Styled("A1", value, number: true))],
            sheet => sheet.InsertAt(new Columns(new Column { Min = 1, Max = 1, Width = shown.Length + 0.9, CustomWidth = true }), 0),
            Bordered("thin")))));

        Assert.Equal(shown, run.Text);
    }

    [Fact]
    public void ShrinkToFit_MakesTheTextSmallerUntilItFits()
    {
        var run = Assert.Single(Runs(Tables(Create([Row(1, Styled("A1", "1234567890", number: true))],
            sheet => sheet.InsertAt(new Columns(new Column { Min = 1, Max = 1, Width = 5, CustomWidth = true }), 0),
            Bordered("thin", new Alignment { ShrinkToFit = true })))));

        Assert.Equal("1234567890", run.Text);
        Assert.InRange(run.Style.Size, 3, 6);
    }

    [Fact]
    public void RowsHiddenByDefault_ShowOnlyTheRowsTheFileStores()
    {
        var table = Assert.Single(Tables(Create([Row(1, Text("A1", "kept"))],
            sheet => sheet.InsertAt(new SheetFormatProperties { DefaultRowHeight = 0, ZeroHeight = true }, 0),
            names: [new DefinedName("Data!$A$1:$A$4") { Name = "_xlnm.Print_Area", LocalSheetId = 0 }])));

        Assert.Equal([RowHeight, 0, 0, 0], table.Rows.Select(row => row.MinHeight!.Value));
    }

    [Fact]
    public void CellAtTheFarCornerOfTheSheet_IsRefusedWithAClearMessage()
    {
        var error = Assert.Throws<InvalidOperationException>(() => Tables(Create([Row(1048576, Text("XFD1048576", "far"))])));

        Assert.Contains("too large", error.Message);
    }

    [Fact]
    public void HiddenMergedRowCutByAColumnPage_KeepsItsTextHidden()
    {
        var hidden = Row(2, Text("A2", "secret"));
        hidden.Hidden = true;
        var pdf = Converters.XlsxToPdfBytes(Create([Row(1, Text("A1", "shown"), Text("T1", "far")), hidden], sheet =>
        {
            sheet.Append(new MergeCells(new MergeCell { Reference = "A2:T2" }));
            sheet.Append(new PageSetup { Scale = 90 });
        }));

        Assert.DoesNotContain("secret", PdfProbe.Words(pdf));
    }

    [Fact]
    public void TitleColumnsOnColumnPages_DoNotBringInColumnsOutsideThePrintArea()
    {
        var tables = Tables(Create([Row(1, Text("A1", "title"), Text("B1", "skipped"), Text("D1", "printed"))],
            sheet => sheet.Append(new PageSetup { Scale = 90 }),
            names:
            [
                new DefinedName("Data!$D$1:$F$1") { Name = "_xlnm.Print_Area", LocalSheetId = 0 },
                new DefinedName("Data!$A:$A") { Name = "_xlnm.Print_Titles", LocalSheetId = 0 },
            ]));

        Assert.DoesNotContain("skipped", Runs(tables).Select(run => run.Text));
        Assert.Contains("printed", Runs(tables).Select(run => run.Text));
    }

    [Fact]
    public void TriangleShape_IsDrawnAsItsOutline()
    {
        var shape = new Xdr.Shape(
            new Xdr.NonVisualShapeProperties(new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Triangle" }, new Xdr.NonVisualShapeDrawingProperties()),
            new Xdr.ShapeProperties(
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Triangle },
                new A.SolidFill(new A.RgbColorModelHex { Val = "00FF00" })));
        var table = Assert.Single(Tables(Create([Row(1, Text("A1", "a"))], drawings: _ =>
            [new Xdr.TwoCellAnchor(Marker<Xdr.FromMarker>(0, 0), Marker<Xdr.ToMarker>(2, 4), shape, new Xdr.ClientData())])));

        var outline = Assert.Single(table.Floats.SelectMany(item => item.Items).OfType<RowPolygon>());
        Assert.Equal(new SKColor(0, 255, 0), outline.Fill);
        Assert.Equal([(49.13, 0.0), (98.26, 58.0), (0.0, 58.0)],
            outline.Points.Select(point => (Math.Round(point.X, 2), Math.Round(point.Y, 2))));
    }

    [Fact]
    public void RowHeights_FollowTheDefaultRowAsThePrinterMeasuresIt()
    {
        var table = Assert.Single(Tables(Create([Row(1, Text("A1", "a"))],
            sheet => sheet.InsertAt(new SheetFormatProperties { DefaultRowHeight = 15 }, 0), Bordered("thin"))));

        Assert.Equal(14.52, table.Rows[0].MinHeight!.Value, 0.001);
    }

    static Paragraph ParagraphOf(Table table, int row, int column) =>
        Assert.IsType<Paragraph>(table.Rows[row].Cells[column]!.Blocks[0]);

    [Fact]
    public void LogicalValue_IsCentredWhenTheCellStatesNoAlignment()
    {
        var cell = new Cell { CellReference = "A1", DataType = CellValues.Boolean, CellValue = new CellValue("1") };
        var table = Assert.Single(Tables(Create([Row(1, cell)])));

        Assert.Equal(ParagraphAlignment.Center, ParagraphOf(table, 0, 0).Alignment);
    }

    [Fact]
    public void TextInTheLastColumn_RunsOnInsteadOfWrapping()
    {
        var table = Assert.Single(Tables(Create([Row(1, Text("A1", "a"), Text("B1", "A text much wider than its column"))])));

        Assert.True(ParagraphOf(table, 0, 1).NoWrap);
        Assert.True(table.Rows[0].Cells[1]!.OverflowRight > 1000);
    }

    [Fact]
    public void BordersInsideAMergedCell_AreNotDrawn()
    {
        var table = Assert.Single(Tables(Create(
            [Row(1, Styled("A1", "x"), Styled("B1", "")), Row(2, Styled("A2", ""), Styled("B2", ""))],
            sheet => sheet.Append(new MergeCells(new MergeCell { Reference = "A1:B2" })), Bordered("thin"))));

        Assert.All(table.Rows[0].Cells, cell => Assert.Null(cell!.Borders.Bottom));
        Assert.All(table.Rows[1].Cells, cell => Assert.NotNull(cell!.Borders.Bottom));
    }

    [Fact]
    public void ZeroValues_AreLeftOutWhenTheSheetHidesThem()
    {
        var zero = new Cell { CellReference = "A1", CellValue = new CellValue("0") };
        var tables = Tables(Create([Row(1, zero, Text("B1", "kept"))],
            sheet => sheet.InsertAt(new SheetViews(new SheetView { ShowZeros = false, WorkbookViewId = 0 }), 0)));

        Assert.Equal(["kept"], Runs(tables).Select(run => run.Text));
    }

    [Fact]
    public void ZeroInAMergeCutByAColumnPage_IsLeftOutWhenTheSheetHidesZeros()
    {
        var zero = new Cell { CellReference = "A2", CellValue = new CellValue("0") };
        var pdf = Converters.XlsxToPdfBytes(Create([Row(1, Text("A1", "shown"), Text("T1", "far")), Row(2, zero)], sheet =>
        {
            sheet.InsertAt(new SheetViews(new SheetView { ShowZeros = false, WorkbookViewId = 0 }), 0);
            sheet.Append(new MergeCells(new MergeCell { Reference = "A2:T2" }));
            sheet.Append(new PageSetup { Scale = 90 });
        }));

        Assert.Equal(["far", "shown"], PdfProbe.Words(pdf).Order());
    }

    [Fact]
    public void CentreAcrossSelection_CentresOverTheEmptyCellsThatFollow()
    {
        var alignment = new Alignment { Horizontal = HorizontalAlignmentValues.CenterContinuous };
        var table = Assert.Single(Tables(Create(
            [Row(1, Styled("A1", "Title"), new Cell { CellReference = "B1", StyleIndex = 1 }, Text("D1", "end"))],
            styles: Bordered("thin", alignment))));

        Assert.True(table.Rows[0].Cells[0]!.OverflowRight >= ColumnWidth - 0.01);
        Assert.True(ParagraphOf(table, 0, 0).RightIndent < -40);
    }

    [Fact]
    public void RectangleInAOneCellAnchor_IsDrawn()
    {
        var shape = new Xdr.Shape(
            new Xdr.NonVisualShapeProperties(new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Box" }, new Xdr.NonVisualShapeDrawingProperties()),
            new Xdr.ShapeProperties(
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                new A.SolidFill(new A.RgbColorModelHex { Val = "00FF00" })));
        var table = Assert.Single(Tables(Create([Row(1, Text("A1", "a"))], drawings: _ =>
            [new Xdr.OneCellAnchor(Marker<Xdr.FromMarker>(0, 0), new Xdr.Extent { Cx = 30 * 12700, Cy = 20 * 12700 }, shape, new Xdr.ClientData())])));

        var box = Assert.Single(table.Floats.SelectMany(item => item.Items).OfType<RowShape>());
        Assert.Equal((30.0, 20.0, 0.0), (box.Width, box.Height, box.RadiusX));
    }

    static Xdr.Shape Ellipse() => new(
        new Xdr.NonVisualShapeProperties(new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Oval" }, new Xdr.NonVisualShapeDrawingProperties()),
        new Xdr.ShapeProperties(
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Ellipse },
            new A.SolidFill(new A.RgbColorModelHex { Val = "00FF00" })));
}
