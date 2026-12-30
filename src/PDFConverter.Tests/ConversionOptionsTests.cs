using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using static PDFConverter.Tests.TestWorkbook;

namespace PDFConverter.Tests;

public class ConversionOptionsTests
{
    static readonly DateTimeOffset Moment = new(2024, 5, 6, 7, 8, 9, TimeSpan.Zero);

    [Fact]
    public void Timestamp_MakesTwoConversionsIdentical()
    {
        var xlsx = Workbook(1, sheet => sheet.Append(new HeaderFooter(new OddHeader("&C&D &T"))));
        var options = new ConversionOptions { Timestamp = Moment };

        Assert.Equal(Converters.XlsxToPdfBytes(xlsx, options), Converters.XlsxToPdfBytes(xlsx, options));
    }

    [Fact]
    public void Timestamp_IsTheDateOfTheHeaderCodes()
    {
        var xlsx = Workbook(1, sheet => sheet.Append(new HeaderFooter(new OddHeader("&C&D"))));
        var pdf = Converters.XlsxToPdfBytes(xlsx, new ConversionOptions { Timestamp = Moment });

        Assert.Equal(Moment.DateTime.ToString("d"), PdfProbe.Texts(pdf)[0].Content);
    }

    [Fact]
    public void Timestamp_IsWrittenToTheFileAsUniversalTime()
    {
        var local = new DateTimeOffset(2024, 5, 6, 9, 8, 9, TimeSpan.FromHours(2));

        var pdf = Converters.XlsxToPdfBytes(Workbook(1), new ConversionOptions { Timestamp = local });

        Assert.Contains("D:20240506070809", System.Text.Encoding.Latin1.GetString(pdf));
    }

    [Fact]
    public void FailedConversion_LeavesAnExistingOutputFileAsItWas()
    {
        var path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid()}.pdf");
        File.WriteAllText(path, "kept");
        try
        {
            Assert.ThrowsAny<Exception>(() => Converters.XlsxToPdf([1, 2, 3], path));
            Assert.ThrowsAny<Exception>(() => Converters.DocxToPdf([1, 2, 3], path));

            Assert.Equal("kept", File.ReadAllText(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Warning_ReportsAFormulaWithoutASavedResult()
    {
        var warnings = new List<ConversionWarning>();
        var xlsx = Workbook(1, sheet => sheet.GetFirstChild<SheetData>()!.Append(
            new Row(new Cell { CellReference = "B2", CellFormula = new CellFormula("SUM(A1:A1)") }) { RowIndex = 2 }));

        Converters.XlsxToPdfBytes(xlsx, new ConversionOptions { Warning = warnings.Add });

        var warning = Assert.Single(warnings, warning => warning.Code == "formula-without-value");
        Assert.Equal("Data!B2", warning.Location);
    }

    [Fact]
    public void Warning_IsNotRaisedForAFormulaThatReturnsAnEmptyText()
    {
        var warnings = new List<ConversionWarning>();
        var xlsx = Workbook(1, sheet => sheet.GetFirstChild<SheetData>()!.Append(new Row(new Cell
        {
            CellReference = "B2", DataType = CellValues.String, CellFormula = new CellFormula("\"\""), CellValue = new CellValue(""),
        })
        { RowIndex = 2 }));

        Converters.XlsxToPdfBytes(xlsx, new ConversionOptions { Warning = warnings.Add });

        Assert.DoesNotContain(warnings, warning => warning.Code == "formula-without-value");
    }

    [Fact]
    public void Warning_ReportsAFontThatIsNotAvailable()
    {
        var warnings = new List<ConversionWarning>();
        var xlsx = Workbook(1, null, new Stylesheet(
            new Fonts(new Font(new FontName { Val = "No Such Font 123" })),
            new CellFormats(new CellFormat { FontId = 0 })));

        Converters.XlsxToPdfBytes(xlsx, new ConversionOptions { Warning = warnings.Add });

        Assert.Contains(warnings, warning => warning.Code == "font-substituted" && warning.Message.Contains("No Such Font 123"));
    }

    [Theory]
    [InlineData(null, 1)]
    [InlineData(0.5, 1)]
    [InlineData(0.8, 2)]
    public void MinimumScale_SendsAWideSheetToFurtherPagesInsteadOfShrinkingItMore(double? minimum, int pages)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(20), new ConversionOptions { MinimumScale = minimum });

        Assert.Equal(pages, PdfProbe.PageCount(pdf));
        Assert.Equal(20, PdfProbe.Words(pdf).Count);
    }

    [Theory]
    [InlineData(20, null, true)]
    [InlineData(20, 0.5, false)]
    [InlineData(3, null, false)]
    public void AutoLandscape_TurnsThePageWhenTheSheetWouldBeShrunkTooFar(int columns, double? minimum, bool landscape)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(columns),
            new ConversionOptions { AutoLandscape = true, MinimumScale = minimum });

        var (width, height) = PdfProbe.PageSize(pdf);
        Assert.Equal(landscape, width > height);
    }

    [Theory]
    [InlineData(false, 1, 20)]
    [InlineData(true, 2, 10)]
    public void SplitWideSheets_CarriesTheExtraColumnsToFurtherPagesAtFullSize(bool split, int pages, int wordsOnFirstPage)
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(20), new ConversionOptions { SplitWideSheets = split });

        Assert.Equal(pages, PdfProbe.PageCount(pdf));
        Assert.Equal(wordsOnFirstPage, PdfProbe.Words(pdf, 1).Count);
        Assert.Equal(20, PdfProbe.Words(pdf).Count);
    }

    [Fact]
    public void SheetFittedToOnePageWide_StaysOnOnePageWhateverTheOptions()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(20, sheet =>
        {
            sheet.InsertAt(new SheetProperties(new PageSetupProperties { FitToPage = true }), 0);
            sheet.Append(new PageSetup { FitToWidth = 1, FitToHeight = 0 });
        }), new ConversionOptions { SplitWideSheets = true });

        Assert.Equal(1, PdfProbe.PageCount(pdf));
    }

    [Theory]
    [InlineData(0.0)]
    [InlineData(2.0)]
    [InlineData(double.NaN)]
    public void MinimumScale_OutsideItsRange_IsRefused(double value)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new ConversionOptions { MinimumScale = value });
    }

    static byte[] Workbook(int columns, Action<Worksheet>? sheet = null, Stylesheet? styles = null) => Create(
        [Row(1, Enumerable.Range(0, columns).Select(column =>
            Text($"{(char)('A' + column)}1", $"c{column + 1}", styles == null ? null : 0u)).ToArray())],
        sheet, styles);
}
