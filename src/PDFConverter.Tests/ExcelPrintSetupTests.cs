using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using static PDFConverter.Tests.TestWorkbook;

namespace PDFConverter.Tests;

public class ExcelPrintSetupTests
{
    const double RowHeight = 14.5;

    [Fact]
    public void HiddenRow_DrawsNoTextAndTakesNoHeight()
    {
        var hidden = TextRow(2, "secret");
        hidden.Hidden = true;
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "above"), hidden, TextRow(3, "below")]));

        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(["above", "below"], texts.Select(text => text.Content));
        Assert.Equal(RowHeight, texts[0].Y - texts[1].Y, 0.01);
    }

    [Theory]
    [InlineData("A1:A2", new[] { "merged", "below" })]
    [InlineData("A1:B1", new[] { "below" })]
    public void MergeStartingInAHiddenRow_ShowsOnlyWhenItReachesAVisibleRow(string merge, string[] expected)
    {
        var hidden = TextRow(1, "merged");
        hidden.Hidden = true;
        var pdf = Converters.XlsxToPdfBytes(Workbook([hidden, TextRow(2, "", "below")],
            sheet => sheet.Append(new MergeCells(new MergeCell { Reference = merge }))));

        Assert.Equal(expected, PdfProbe.Words(pdf));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void HiddenColumn_DrawsNoText(bool neighbourHasText)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(
            [TextRow(1, "left", "secret", neighbourHasText ? "right" : "")],
            sheet => sheet.InsertAt(new Columns(new Column { Min = 2, Max = 2, Width = 9, Hidden = true }), 0)));

        Assert.Equal(neighbourHasText ? ["left", "right"] : ["left"], PdfProbe.Words(pdf));
    }

    [Fact]
    public void TypedFormulaWithoutASavedResult_DoesNotPrintTheFormula()
    {
        var formula = new Row(new Cell
        {
            CellReference = "A1", DataType = CellValues.String, CellFormula = new CellFormula("B1&C1"),
        })
        { RowIndex = 1 };
        var pdf = Converters.XlsxToPdfBytes(Workbook([formula, TextRow(2, "shown")]));

        Assert.Equal(["shown"], PdfProbe.Words(pdf));
    }

    [Fact]
    public void ManualRowBreak_StartsANewPage()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(
            [TextRow(1, "r1"), TextRow(2, "r2"), TextRow(3, "r3"), TextRow(4, "r4")],
            sheet => sheet.Append(new RowBreaks(new Break { Id = 2, Max = 16383, ManualPageBreak = true }))));

        Assert.Equal(["r1", "r2"], PdfProbe.Words(pdf, 1));
        Assert.Equal(["r3", "r4"], PdfProbe.Words(pdf, 2));
    }

    [Fact]
    public void PrintTitleRows_RepeatOnEveryPage()
    {
        var rows = Enumerable.Range(2, 120).Select(index => TextRow(index, $"r{index}")).Prepend(TextRow(1, "title"));
        var pdf = Converters.XlsxToPdfBytes(Workbook(rows, null, Name("_xlnm.Print_Titles", "Data!$A:$B,Data!$1:$1")));

        var pages = PdfProbe.PageCount(pdf);
        Assert.True(pages > 1);
        for (var page = 1; page <= pages; page++)
            Assert.Equal("title", PdfProbe.Words(pdf, page)[0]);
    }

    [Fact]
    public void PrintTitleRowsBelowTheFirstRow_RepeatFromTheSecondPage()
    {
        var rows = Enumerable.Range(3, 120).Select(index => TextRow(index, $"r{index}"))
            .Prepend(TextRow(2, "title")).Prepend(TextRow(1, "report"));
        var pdf = Converters.XlsxToPdfBytes(Workbook(rows, null, Name("_xlnm.Print_Titles", "'Data'!$2:$2")));

        Assert.Equal(["report", "title"], PdfProbe.Words(pdf, 1).Take(2));
        Assert.Equal("title", PdfProbe.Words(pdf, 2)[0]);
        Assert.DoesNotContain("report", PdfProbe.Words(pdf, 2));
    }

    [Fact]
    public void PrintArea_LimitsTheRenderedCells()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(3), null, Name("_xlnm.Print_Area", "Data!$B$2:$C$3")));

        Assert.Equal(["b2", "c2", "b3", "c3"], PdfProbe.Words(pdf));
    }

    [Fact]
    public void PrintAreaWithSeveralRanges_StartsAPageForEach()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(3), null,
            Name("_xlnm.Print_Area", "Data!$A$1:$A$1,Data!$C$3:$C$3")));

        Assert.Equal(["a1"], PdfProbe.Words(pdf, 1));
        Assert.Equal(["c3"], PdfProbe.Words(pdf, 2));
    }

    [Fact]
    public void PrintTitleRowsAboveThePrintArea_ArePrintedOverIt()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(3), null,
            Name("_xlnm.Print_Titles", "Data!$1:$1"), Name("_xlnm.Print_Area", "Data!$A$3:$B$3")));

        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(["a1 b1", "a3 b3"], texts.Select(text => text.Content));
        Assert.Equal(RowHeight, texts[0].Y - texts[1].Y, 0.01);
    }

    [Fact]
    public void HeaderAndFooter_DrawTheirSectionsAndFields()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "cell")],
            sheet => sheet.Append(new HeaderFooter(
                new OddHeader("&LLeft&CMiddle&RRight"), new OddFooter("&CPage &P of &N - &A")))));

        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(["Left Middle Right", "cell", "Page 1 of 1 - Data"], texts.Select(text => text.Content));

        var (pageWidth, _) = PdfProbe.PageSize(pdf);
        Assert.True(texts[0].X < pageWidth / 4, $"left section starts at {texts[0].X}");
        Assert.True(texts[2].X > pageWidth / 4, $"centre section starts at {texts[2].X}");
    }

    [Theory]
    [InlineData("&CLoss & gain", "Loss & gain")]
    [InlineData("&CTotal&", "Total&")]
    [InlineData("&C&99999999999999999999Big", "Big")]
    public void HeaderTextThatIsNotACode_IsKept(string header, string expected)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "cell")],
            sheet => sheet.Append(new HeaderFooter(new OddHeader(header)))));

        Assert.Equal(expected.Replace(" ", ""), PdfProbe.Texts(pdf)[0].Content.Replace(" ", ""));
    }

    [Fact]
    public void PageMargins_AreUsedAsStated()
    {
        var xlsx = Workbook([TextRow(1, "cell")], sheet => sheet.Append(
            new PageMargins { Left = 0, Right = 0, Top = 0, Bottom = 0, Header = 0.3, Footer = 0.3 }));
        var section = Model(xlsx).Sections[0];

        Assert.Equal((0.48, 0.48), (section.LeftMargin, section.TopMargin));
    }

    [Fact]
    public void HeaderFormattingCodes_AreNotPrinted()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "cell")],
            sheet => sheet.Append(new HeaderFooter(new OddHeader("&C&14&KFF0000Big && bold&B")))));

        Assert.Equal("Big & bold", PdfProbe.Texts(pdf)[0].Content);
    }

    [Fact]
    public void HeaderFormattingCodes_StyleTheTextThatFollows()
    {
        var xlsx = Workbook([TextRow(1, "cell")], sheet => sheet.Append(
            new HeaderFooter(new OddHeader("&C&\"Arial,Bold\"&14&KFF0000Big&B&U small&Rplain"))));
        var header = Model(xlsx).Sections[0].PrimaryHeader;

        var runs = header.Blocks.OfType<PDFConverter.Layout.Paragraph>().Single().Inlines
            .OfType<PDFConverter.Layout.TextRun>().ToList();
        Assert.Equal(["Big", " small", "plain"], runs.Select(run => run.Text));
        Assert.Equal(("Arial", 14.0, true, SkiaSharp.SKColors.Red),
            (runs[0].Style.FontFamily, runs[0].Style.Size, runs[0].Style.Bold, runs[0].Style.Color!.Value));
        Assert.False(runs[1].Style.Bold);
        Assert.Equal(PDFConverter.Layout.LinePattern.Solid, runs[1].Style.Underline);
        Assert.Equal((false, null, null), (runs[2].Style.Bold, runs[2].Style.Underline, runs[2].Style.Color));
    }

    [Fact]
    public void HeaderPicture_IsDrawnAtItsSize()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "cell")], sheet =>
        {
            var drawing = sheet.WorksheetPart!.AddNewPart<VmlDrawingPart>("rIdVml");
            drawing.AddImagePart(ImagePartType.Png, "rIdImage").FeedData(new MemoryStream(TestImages.Png));
            using (var writer = new StreamWriter(drawing.GetStream(FileMode.Create)))
                writer.Write("""
                    <xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
                      <v:shape id="CH" style="position:absolute;width:40pt;height:20pt">
                        <v:imagedata o:relid="rIdImage"/>
                      </v:shape>
                    </xml>
                    """);
            sheet.Append(new HeaderFooter(new OddHeader("&C&G")), new LegacyDrawingHeaderFooter { Id = "rIdVml" });
        }));

        var picture = Assert.Single(PdfProbe.Images(pdf));
        Assert.Equal(40, picture.Width, 0.01);
        Assert.Equal(20, picture.Height, 0.01);
    }

    [Fact]
    public void FirstPageHeader_ReplacesTheHeaderOnTheFirstPageOnly()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "r1"), TextRow(2, "r2")], sheet => sheet.Append(
            new RowBreaks(new Break { Id = 1, Max = 16383, ManualPageBreak = true }),
            new HeaderFooter(new OddHeader("&Cother"), new FirstHeader("&Ccover")) { DifferentFirst = true })));

        Assert.Equal(["cover", "r1"], PdfProbe.Words(pdf, 1));
        Assert.Equal(["other", "r2"], PdfProbe.Words(pdf, 2));
    }

    [Fact]
    public void HeaderDate_IsTodayInTheCurrentCulture()
    {
        var before = DateTime.Now.ToString("d");
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "cell")],
            sheet => sheet.Append(new HeaderFooter(new OddHeader("&C&D")))));

        Assert.Contains(PdfProbe.Texts(pdf)[0].Content, new[] { before, DateTime.Now.ToString("d") });
    }

    [Fact]
    public void HeaderFileName_ComesFromTheConvertedPath()
    {
        var folder = Directory.CreateTempSubdirectory().FullName;
        try
        {
            var xlsx = Path.Combine(folder, "ledger.xlsx");
            var pdf = Path.Combine(folder, "ledger.pdf");
            File.WriteAllBytes(xlsx, Workbook([TextRow(1, "cell")],
                sheet => sheet.Append(new HeaderFooter(new OddHeader("&C&F")))));

            Converters.XlsxToPdf(xlsx, pdf);

            Assert.Equal("ledger.xlsx", PdfProbe.Words(File.ReadAllBytes(pdf))[0]);
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void Scale_ZoomsTheSheet()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "first"), TextRow(2, "second")],
            sheet => sheet.Append(new PageSetup { Scale = 50 })));

        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(RowHeight * 23 / 47, texts[0].Y - texts[1].Y, 0.01);
    }

    [Theory]
    [InlineData(false, 7.713)]
    [InlineData(true, 7.713)]
    public void WideSheet_IsZoomedToThePageWidth(bool fitToPage, double rowDistance)
    {
        var cells = Enumerable.Range(1, 20).Select(column => $"c{column}").ToArray();
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, cells), TextRow(2, cells)], sheet =>
        {
            if (fitToPage) sheet.InsertAt(new SheetProperties(new PageSetupProperties { FitToPage = true }), 0);
        }));

        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(2, texts.Count);
        Assert.Equal(rowDistance, texts[0].Y - texts[1].Y, 0.01);
    }

    [Theory]
    [InlineData(1, true)]
    [InlineData(0, false)]
    public void FitToHeight_KeepsTheSheetOnOnePage(uint fitToHeight, bool onePage)
    {
        var rows = Enumerable.Range(1, 120).Select(index => TextRow(index, $"r{index}"));
        var pdf = Converters.XlsxToPdfBytes(Workbook(rows, sheet =>
        {
            sheet.InsertAt(new SheetProperties(new PageSetupProperties { FitToPage = true }), 0);
            sheet.Append(new PageSetup { FitToHeight = fitToHeight });
        }));

        Assert.Equal(onePage, PdfProbe.PageCount(pdf) == 1);
    }

    [Theory]
    [InlineData("OFFSET(Data!$A$1,0,0,2,2)")]
    [InlineData("SomeName")]
    public void PrintAreaThatIsNotAListOfReferences_PrintsTheWholeSheet(string definition)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(3), null, Name("_xlnm.Print_Area", definition)));

        Assert.Equal(9, PdfProbe.Words(pdf).Count);
    }

    [Fact]
    public void BreakAboveThePrintArea_DoesNotLeaveAPageWithOnlyTheTitleRows()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(3),
            sheet => sheet.Append(new RowBreaks(new Break { Id = 2, Max = 16383, ManualPageBreak = true })),
            Name("_xlnm.Print_Titles", "Data!$1:$1"), Name("_xlnm.Print_Area", "Data!$A$3:$B$3")));

        Assert.Equal(1, PdfProbe.PageCount(pdf));
    }

    [Fact]
    public void TitleColumnsOutsideThePrintArea_ArePrintedBesideIt()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(3), null,
            Name("_xlnm.Print_Titles", "Data!$A:$A"), Name("_xlnm.Print_Area", "Data!$C$1:$C$2")));

        Assert.Equal(["a1 c1", "a2 c2"], PdfProbe.Texts(pdf).Select(text => text.Content));
    }

    [Fact]
    public void ManualBreaks_AreIgnoredWhenTheSheetFitsToThePage()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(4), sheet =>
        {
            sheet.InsertAt(new SheetProperties(new PageSetupProperties { FitToPage = true }), 0);
            sheet.Append(
                new RowBreaks(new Break { Id = 2, Max = 16383, ManualPageBreak = true }),
                new ColumnBreaks(new Break { Id = 2, Max = 1048575, ManualPageBreak = true }));
        }));

        Assert.Equal(1, PdfProbe.PageCount(pdf));
    }

    [Fact]
    public void ColumnBreak_ContinuesTheSheetOnANewPage()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(4),
            sheet => sheet.Append(new ColumnBreaks(new Break { Id = 2, Max = 1048575, ManualPageBreak = true }))));

        Assert.Equal(2, PdfProbe.PageCount(pdf));
        Assert.Equal(["a1", "b1"], PdfProbe.Words(pdf, 1).Take(2));
        Assert.Equal(["c1", "d1"], PdfProbe.Words(pdf, 2).Take(2));
    }

    [Fact]
    public void TitleColumns_RepeatOnTheLeftOfLaterPages()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(4),
            sheet => sheet.Append(new ColumnBreaks(new Break { Id = 2, Max = 1048575, ManualPageBreak = true })),
            Name("_xlnm.Print_Titles", "Data!$A:$A")));

        Assert.Equal(["a1", "b1"], PdfProbe.Words(pdf, 1).Take(2));
        Assert.Equal(["a1", "c1", "d1"], PdfProbe.Words(pdf, 2).Take(3));
    }

    [Fact]
    public void WideSheetWithItsOwnScale_SpillsOntoFurtherPagesInsteadOfNarrowing()
    {
        var cells = Enumerable.Range(1, 20).Select(column => $"c{column}").ToArray();
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, cells), TextRow(2, cells)],
            sheet => sheet.Append(new PageSetup { Scale = 90 })));

        Assert.Equal(2, PdfProbe.PageCount(pdf));
        Assert.Equal(cells, PdfProbe.Words(pdf).Distinct());
        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(RowHeight * 107 / 121, texts[0].Y - texts[1].Y, 0.01);
    }

    [Theory]
    [InlineData(2u, 2)]
    [InlineData(3u, 3)]
    public void FitToSeveralPagesWide_UsesThatManyPages(uint fitToWidth, int pages)
    {
        var cells = Enumerable.Range(1, 26).Select(column => $"c{column}").ToArray();
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, cells)], sheet =>
        {
            sheet.InsertAt(new SheetProperties(new PageSetupProperties { FitToPage = true }), 0);
            sheet.Append(new PageSetup { FitToWidth = fitToWidth, FitToHeight = 0 });
        }));

        Assert.Equal(pages, PdfProbe.PageCount(pdf));
        Assert.Equal(cells, PdfProbe.Words(pdf));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void Sheet_IsCentredOnlyWhenThePrintOptionsAskForIt(bool horizontally, bool vertically)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "cell")], sheet => sheet.Append(
            new PrintOptions { HorizontalCentered = horizontally, VerticalCentered = vertically })));

        var text = PdfProbe.Texts(pdf).Single();
        var (width, height) = PdfProbe.PageSize(pdf);
        Assert.Equal(horizontally, text.X > width / 3);
        Assert.Equal(vertically, text.Y < height * 2 / 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void GridLines_AreDrawnWhenThePrintOptionsAskForThem(bool gridLines)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(Grid(2),
            sheet => sheet.Append(new PrintOptions { GridLines = gridLines })));

        Assert.Equal(gridLines, PdfProbe.Lines(pdf).Count > 0);
    }

    [Theory]
    [InlineData(3u, 792, 1224)]
    [InlineData(6u, 396, 612)]
    [InlineData(7u, 522, 756)]
    [InlineData(70u, 297.64, 419.53)]
    public void PaperSize_SetsThePageSize(uint paperSize, double width, double height)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "cell")],
            sheet => sheet.Append(new PageSetup { PaperSize = paperSize })));

        var page = PdfProbe.PageSize(pdf);
        Assert.Equal(width, page.Width, 0.5);
        Assert.Equal(height, page.Height, 0.5);
    }

    [Fact]
    public void FirstPageNumber_StartsThePageNumbering()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "r1"), TextRow(2, "r2")], sheet => sheet.Append(
            new PageSetup { FirstPageNumber = 5, UseFirstPageNumber = true },
            new RowBreaks(new Break { Id = 1, Max = 16383, ManualPageBreak = true }),
            new HeaderFooter(new OddFooter("&C&P/&N")))));

        Assert.Equal(["5/2", "r1"], PdfProbe.Words(pdf, 1).Order(StringComparer.Ordinal));
        Assert.Equal(["6/2", "r2"], PdfProbe.Words(pdf, 2).Order(StringComparer.Ordinal));
    }

    [Theory]
    [InlineData(null, 14.5)]
    [InlineData(20.0, 20.0)]
    public void RowsWithoutContent_KeepTheDefaultRowHeight(double? defaultRowHeight, double rowHeight)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook([TextRow(1, "above"), TextRow(5, "below")], sheet =>
        {
            if (defaultRowHeight is { } height)
                sheet.InsertAt(new SheetFormatProperties { DefaultRowHeight = height }, 0);
        }));

        var texts = PdfProbe.Texts(pdf);
        Assert.Equal(4 * rowHeight, texts[0].Y - texts[1].Y, 0.01);
    }

    static IEnumerable<Row> Grid(int size) => Enumerable.Range(1, size).Select(row =>
        TextRow(row, Enumerable.Range(0, size).Select(column => $"{(char)('a' + column)}{row}").ToArray()));

    static DefinedName Name(string name, string value) => new(value) { Name = name, LocalSheetId = 0 };

    static byte[] Workbook(IEnumerable<Row> rows, Action<Worksheet>? sheet = null, params DefinedName[] names) =>
        Create(rows, sheet, names: names);
}
