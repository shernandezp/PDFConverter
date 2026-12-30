using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using static PDFConverter.Tests.TestWorkbook;

namespace PDFConverter.Tests;

/// <summary>
/// Integration tests for XLSX → PDF conversion using in-memory OpenXML documents.
/// No external file dependencies — all test documents are built programmatically.
/// </summary>
public class XlsxConverterIntegrationTests : IDisposable
{
    private readonly List<string> _outputFiles = new();

    public void Dispose()
    {
        foreach (var f in _outputFiles)
        {
            try { if (File.Exists(f)) File.Delete(f); } catch { }
        }
    }

    private string GetOutputPath(string name)
    {
        var path = Path.Combine(Path.GetTempPath(), $"PDFConverter_Test_{name}_{Guid.NewGuid():N}.pdf");
        _outputFiles.Add(path);
        return path;
    }

    #region Basic Conversion

    /// <summary>
    /// Converts a simple 3×3 XLSX spreadsheet to PDF and verifies output is valid.
    /// </summary>
    [Fact]
    public void XlsxToPdf_SimpleSheet_ProducesValidPdf()
    {
        var xlsx = BuildSimpleSheet(3, 3);
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);

        PdfProbe.AssertValid(pdfBytes);
        Assert.Equal(1, PdfProbe.PageCount(pdfBytes));
    }

    /// <summary>
    /// Cell content from the spreadsheet should appear in the PDF output.
    /// </summary>
    [Fact]
    public void XlsxToPdf_SimpleSheet_ContainsCellText()
    {
        var xlsx = BuildSimpleSheet(3, 3);
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var texts = PdfProbe.Texts(pdfBytes);

        // Check for cell content — at least one cell should be rendered
        Assert.Contains(texts, t => t.Content.Contains("R1C1"));
        Assert.Contains(texts, t => t.Content.Contains("R3C3"));
    }

    /// <summary>
    /// An empty spreadsheet should still produce valid PDF.
    /// </summary>
    [Fact]
    public void XlsxToPdf_EmptySheet_ProducesValidPdf()
    {
        var xlsx = BuildSimpleSheet(0, 0);
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);

        PdfProbe.AssertValid(pdfBytes);
    }

    #endregion

    #region Styled Cells

    /// <summary>
    /// A spreadsheet with cell borders should produce a PDF containing
    /// line segments (border rendering).
    /// </summary>
    [Fact]
    public void XlsxToPdf_CellBorders_ProducesLinesInPdf()
    {
        var xlsx = BuildBorderedSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var lines = PdfProbe.Lines(pdfBytes);

        PdfProbe.AssertValid(pdfBytes);
        Assert.True(lines.Count > 0, "Expected border lines in PDF output");
    }

    /// <summary>
    /// A spreadsheet with fill colors should convert without errors.
    /// </summary>
    [Fact]
    public void XlsxToPdf_CellFills_ProducesValidPdf()
    {
        var xlsx = BuildFilledSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);

        PdfProbe.AssertValid(pdfBytes);
    }

    /// <summary>
    /// Different font sizes should render text correctly.
    /// </summary>
    [Fact]
    public void XlsxToPdf_MultipleFontSizes_ProducesValidPdf()
    {
        var xlsx = BuildMultiFontSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var texts = PdfProbe.Texts(pdfBytes);

        PdfProbe.AssertValid(pdfBytes);
        Assert.Contains(texts, t => t.Content.Contains("Small"));
        Assert.Contains(texts, t => t.Content.Contains("Large"));
    }

    #endregion

    #region Merged Cells

    /// <summary>
    /// A spreadsheet with horizontally merged cells should render correctly
    /// with the merged text appearing in the PDF.
    /// </summary>
    [Fact]
    public void XlsxToPdf_MergedCells_TextIsPresent()
    {
        var xlsx = BuildMergedSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var texts = PdfProbe.Texts(pdfBytes);

        PdfProbe.AssertValid(pdfBytes);
        // PDF may split multi-word text into separate fragments
        Assert.Contains(texts, t => t.Content.Contains("Merged"));
    }

    /// <summary>
    /// Vertical merge (across rows) should not crash and text should render.
    /// </summary>
    [Fact]
    public void XlsxToPdf_VerticalMerge_ProducesValidPdf()
    {
        var xlsx = BuildVerticalMergeSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var texts = PdfProbe.Texts(pdfBytes);

        PdfProbe.AssertValid(pdfBytes);
        // PDF may split multi-word text into separate fragments
        Assert.Contains(texts, t => t.Content.Contains("Tall"));
    }

    #endregion

    #region Image Handling

    /// <summary>
    /// A spreadsheet with an embedded image should render the image in the PDF.
    /// </summary>
    [Fact]
    public void XlsxToPdf_WithImage_ContainsImageInPdf()
    {
        var xlsx = BuildSheetWithImage();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var images = PdfProbe.Images(pdfBytes);

        PdfProbe.AssertValid(pdfBytes);
        Assert.True(images.Count >= 1,
            $"Expected at least 1 image in PDF, found {images.Count}");
    }

    /// <summary>
    /// Image dimensions in the PDF should be non-zero, confirming the image was rendered.
    /// The actual size depends on cell span calculations, not just EMU extents.
    /// </summary>
    [Fact]
    public void XlsxToPdf_WithImage_ImageHasReasonableDimensions()
    {
        var xlsx = BuildSheetWithImage();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var images = PdfProbe.Images(pdfBytes);

        Assert.True(images.Count >= 1);
        var img = images[0];
        // Image should have non-zero dimensions
        Assert.True(img.Width > 1, $"Image width too small: {img.Width:F1}");
        Assert.True(img.Height > 1, $"Image height too small: {img.Height:F1}");
    }

    #endregion

    #region All Overloads

    /// <summary>
    /// All three overloads (byte[], Stream, file path) should produce
    /// identical page counts from the same in-memory XLSX.
    /// </summary>
    [Fact]
    public void XlsxToPdf_AllOverloads_ProduceSamePageCount()
    {
        var xlsx = BuildSimpleSheet(3, 3);

        // Byte array overload
        var pdfFromBytes = Converters.XlsxToPdfBytes(xlsx);
        int countBytes = PdfProbe.PageCount(pdfFromBytes);

        // Stream overload
        using var stream = new MemoryStream(xlsx);
        var pdfFromStream = Converters.XlsxToPdfBytes(stream);
        int countStream = PdfProbe.PageCount(pdfFromStream);

        // File path overload
        var tempXlsx = Path.GetTempFileName() + ".xlsx";
        var tempPdf = GetOutputPath("AllOverloads_File");
        try
        {
            File.WriteAllBytes(tempXlsx, xlsx);
            XlsxConverter.XlsxToPdf(tempXlsx, tempPdf);
            int countFile = PdfProbe.PageCount(tempPdf);

            Assert.Equal(countBytes, countStream);
            Assert.Equal(countBytes, countFile);
        }
        finally
        {
            try { File.Delete(tempXlsx); } catch { }
        }
    }

    /// <summary>
    /// XlsxToPdfBytes from a Stream should return a valid PDF with %PDF header.
    /// </summary>
    [Fact]
    public void XlsxToPdfBytes_FromStream_ReturnsValidPdf()
    {
        var xlsx = BuildSimpleSheet(2, 2);
        using var stream = new MemoryStream(xlsx);
        var pdfBytes = Converters.XlsxToPdfBytes(stream);

        PdfProbe.AssertValid(pdfBytes);
    }

    /// <summary>
    /// XlsxToPdfBytes from byte[] should return a valid PDF with %PDF header.
    /// </summary>
    [Fact]
    public void XlsxToPdfBytes_FromByteArray_ReturnsValidPdf()
    {
        var xlsx = BuildSimpleSheet(2, 2);
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);

        PdfProbe.AssertValid(pdfBytes);
    }

    #endregion

    #region Error Handling

    [Fact]
    public void XlsxToPdf_NonExistentFile_ThrowsException()
    {
        var output = GetOutputPath("NonExistent");
        Assert.ThrowsAny<Exception>(() =>
            XlsxConverter.XlsxToPdf(@"C:\nonexistent_xlsx_12345.xlsx", output));
    }

    #endregion

    private static byte[] BuildSimpleSheet(int rows, int cols) => Create(
        Enumerable.Range(1, rows).Select(r => TextRow(r, Enumerable.Range(1, cols).Select(c => $"R{r}C{c}").ToArray())),
        styles: Styles(), name: "Sheet1");

    private static byte[] BuildBorderedSheet()
    {
        var thin = BorderStyleValues.Thin;
        return Create(
            Enumerable.Range(1, 3).Select(r =>
                Row(r, Enumerable.Range(0, 3).Select(c => Text($"{(char)('A' + c)}{r}", $"B{r}{c}", 1)).ToArray())),
            styles: Styles(borders: [Edges(thin, thin, thin, thin)], formats: [new CellFormat { BorderId = 1, ApplyBorder = true }]),
            name: "Sheet1");
    }

    private static byte[] BuildFilledSheet() => Create(
        [Row(1, Text("A1", "Header1", 1), Text("B1", "Header2", 1), Text("C1", "Header3", 1)), TextRow(2, "Data1", "Data2", "Data3")],
        styles: Styles(
            fills: [new Fill(new PatternFill(new ForegroundColor { Rgb = "FF4472C4" }) { PatternType = PatternValues.Solid })],
            formats: [new CellFormat { FillId = 2, ApplyFill = true }]),
        name: "Sheet1");

    private static byte[] BuildMultiFontSheet() => Create(
        [Row(1, Text("A1", "Small", 1)), Row(2, Text("A2", "Large", 2))],
        styles: Styles(
            fonts: [new Font(new FontSize { Val = 8 }), new Font(new FontSize { Val = 16 })],
            formats: [new CellFormat { FontId = 1, ApplyFont = true }, new CellFormat { FontId = 2, ApplyFont = true }]),
        name: "Sheet1");

    private static byte[] BuildMergedSheet() => Create(
        [TextRow(1, "Merged Title"), TextRow(2, "D20", "D21", "D22"), TextRow(3, "D30", "D31", "D32")],
        sheet => sheet.Append(new MergeCells(new MergeCell { Reference = "A1:C1" })), Styles(), name: "Sheet1");

    private static byte[] BuildVerticalMergeSheet() => Create(
        [TextRow(1, "Tall Cell", "Right1"), TextRow(2, "", "Right2"), TextRow(3, "", "Right3"), TextRow(4, "Below", "Right4")],
        sheet => sheet.Append(new MergeCells(new MergeCell { Reference = "A1:A3" })), Styles(), name: "Sheet1");

    private static byte[] BuildSheetWithImage() => Create(
        [TextRow(1, "C10", "C11", "C12"), TextRow(2, "C20", "C21", "C22"), TextRow(3, "C30", "C31", "C32")],
        styles: Styles(), drawings: part => [PictureOverB2(part, "TestImg")], name: "Sheet1");
}
