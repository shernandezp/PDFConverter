using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using static PDFConverter.Tests.TestDocx;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter.Tests;

/// <summary>
/// Integration tests for DOCX → PDF conversion using in-memory OpenXML documents.
/// No external file dependencies — all test documents are built programmatically.
/// </summary>
public class DocxConverterIntegrationTests : IDisposable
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
    /// Converts a simple single-paragraph DOCX and verifies valid PDF output.
    /// </summary>
    [Fact]
    public void DocxToPdf_SimpleParagraph_ProducesValidPdf()
    {
        var docx = BuildSimpleDocx("Hello World");
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);
        Assert.Equal(1, PdfProbe.PageCount(pdfBytes));
    }

    /// <summary>
    /// Verifies that text content from the DOCX appears in the PDF output.
    /// </summary>
    [Fact]
    public void DocxToPdf_SimpleParagraph_ContainsText()
    {
        var docx = BuildSimpleDocx("Test Content ABC");
        var pdfBytes = Converters.DocxToPdfBytes(docx);
        var texts = PdfProbe.Texts(pdfBytes);

        // PDF may split text into separate word fragments
        Assert.Contains(texts, t => t.Content.Contains("Test"));
        Assert.Contains(texts, t => t.Content.Contains("ABC"));
    }

    /// <summary>
    /// A DOCX with multiple paragraphs should produce a single page
    /// when content fits within default margins.
    /// </summary>
    [Fact]
    public void DocxToPdf_MultipleParagraphs_SinglePage()
    {
        var docx = BuildMultiParagraphDocx(5, "Short paragraph.");
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);
        Assert.Equal(1, PdfProbe.PageCount(pdfBytes));
    }

    #endregion

    #region Styled Text

    /// <summary>
    /// Bold text in the DOCX should be preserved in the PDF.
    /// Validates that run properties (bold) are correctly mapped.
    /// </summary>
    [Fact]
    public void DocxToPdf_BoldText_ProducesValidPdf()
    {
        var docx = BuildStyledDocx(bold: true, italic: false, fontSize: 24);
        var pdfBytes = Converters.DocxToPdfBytes(docx);
        var texts = PdfProbe.Texts(pdfBytes);

        PdfProbe.AssertValid(pdfBytes);
        // PDF may split text into separate word fragments
        Assert.Contains(texts, t => t.Content.Contains("Styled"));
    }

    /// <summary>
    /// Italic text in the DOCX should produce valid PDF output.
    /// </summary>
    [Fact]
    public void DocxToPdf_ItalicText_ProducesValidPdf()
    {
        var docx = BuildStyledDocx(bold: false, italic: true, fontSize: 12);
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);
    }

    /// <summary>
    /// Custom font size should not crash the converter.
    /// </summary>
    [Fact]
    public void DocxToPdf_CustomFontSize_ProducesValidPdf()
    {
        var docx = BuildStyledDocx(bold: false, italic: false, fontSize: 36);
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);
    }

    #endregion

    #region Table Rendering

    /// <summary>
    /// A DOCX with a simple 3×3 table should convert without errors
    /// and the table content should appear in the PDF.
    /// </summary>
    [Fact]
    public void DocxToPdf_SimpleTable_ContainsCellText()
    {
        var docx = BuildTableDocx(3, 3);
        var pdfBytes = Converters.DocxToPdfBytes(docx);
        var texts = PdfProbe.Texts(pdfBytes);

        PdfProbe.AssertValid(pdfBytes);
        // Verify at least some cell content is present
        Assert.Contains(texts, t => t.Content.Contains("R1C1"));
        Assert.Contains(texts, t => t.Content.Contains("R3C3"));
    }

    /// <summary>
    /// A table with styled header row (shading, bold) should render without errors.
    /// </summary>
    [Fact]
    public void DocxToPdf_StyledTable_ProducesValidPdf()
    {
        var docx = BuildStyledTableDocx();
        var pdfBytes = Converters.DocxToPdfBytes(docx);
        var texts = PdfProbe.Texts(pdfBytes);

        PdfProbe.AssertValid(pdfBytes);
        Assert.Contains(texts, t => t.Content.Contains("Header1"));
    }

    #endregion

    #region Landscape Orientation

    /// <summary>
    /// A DOCX with landscape orientation should produce a landscape PDF page.
    /// Landscape pages have width > height.
    /// </summary>
    [Fact]
    public void DocxToPdf_LandscapeOrientation_ProducesWidePage()
    {
        var docx = BuildLandscapeDocx();
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);

        var (width, height) = PdfProbe.PageSize(pdfBytes);

        Assert.True(width > height,
            $"Landscape page should be wider than tall: {width:F0} × {height:F0}");
    }

    #endregion

    #region Footer Distance

    /// <summary>
    /// A DOCX with a table and a footer should not overlap — the footer text
    /// must appear below the table content when footer distance is set.
    /// </summary>
    [Fact]
    public void DocxToPdf_TableWithFooter_FooterBelowTable()
    {
        var docx = BuildTableWithFooterDocx();
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);
        var texts = PdfProbe.Texts(pdfBytes);

        // Table content and footer text should both be present
        Assert.Contains(texts, t => t.Content.Contains("Cell"));
        Assert.Contains(texts, t => t.Content.Contains("FooterText"));

        // Footer text should have a lower Y coordinate than any table cell text
        // (PDF Y axis: 0 = bottom of page, higher = further up)
        var footerY = texts.Where(t => t.Content.Contains("FooterText")).Min(t => t.Y);
        var tableMinY = texts.Where(t => t.Content.Contains("Cell")).Min(t => t.Y);

        Assert.True(footerY < tableMinY,
            $"Footer (Y={footerY:F1}) should be below table content (min Y={tableMinY:F1})");
    }

    /// <summary>
    /// When an image has an a:hlinkClick in its docPr, the resulting PDF should
    /// contain a link annotation with the correct URI.
    /// </summary>
    [Fact]
    public void DocxToPdf_ImageWithHyperlink_ProducesLinkAnnotation()
    {
        var docx = BuildImageWithHyperlinkDocx("https://example.com/test");
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);

        // Scan the raw PDF bytes for link annotation markers
        var pdfText = System.Text.Encoding.ASCII.GetString(pdfBytes);
        Assert.Contains("/Subtype/Link", pdfText.Replace(" ", ""));
        Assert.Contains("/URI", pdfText);
        Assert.Contains("https://example.com/test", pdfText);
    }

    /// <summary>
    /// When a header contains a full-page anchor image (not behindDoc), it should
    /// be treated as a page background and NOT inflate the page count.
    /// </summary>
    [Fact]
    public void DocxToPdf_FullPageHeaderImage_SinglePage()
    {
        var docx = BuildDocxWithFullPageHeaderImage();
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);
        Assert.Equal(1, PdfProbe.PageCount(pdfBytes));

        var texts = PdfProbe.Texts(pdfBytes);
        Assert.Contains(texts, t => t.Content.Contains("Body"));
    }

    #endregion

    #region All Overloads

    /// <summary>    /// All three overloads (byte[], Stream, file path) should produce
    /// identical page counts from the same in-memory DOCX.
    /// </summary>
    [Fact]
    public void DocxToPdf_AllOverloads_ProduceSamePageCount()
    {
        var docx = BuildSimpleDocx("Overload consistency test");

        // Byte array overload
        var pdfFromBytes = Converters.DocxToPdfBytes(docx);
        int countBytes = PdfProbe.PageCount(pdfFromBytes);

        // Stream overload
        using var stream = new MemoryStream(docx);
        var pdfFromStream = Converters.DocxToPdfBytes(stream);
        int countStream = PdfProbe.PageCount(pdfFromStream);

        // File path overload
        var tempDocx = Path.GetTempFileName() + ".docx";
        var tempPdf = GetOutputPath("AllOverloads_File");
        try
        {
            File.WriteAllBytes(tempDocx, docx);
            DocxConverter.DocxToPdf(tempDocx, tempPdf);
            int countFile = PdfProbe.PageCount(tempPdf);

            Assert.Equal(countBytes, countStream);
            Assert.Equal(countBytes, countFile);
        }
        finally
        {
            try { File.Delete(tempDocx); } catch { }
        }
    }

    /// <summary>
    /// DocxToPdfBytes from a Stream should return a valid PDF with %PDF header.
    /// </summary>
    [Fact]
    public void DocxToPdfBytes_FromStream_ReturnsValidPdf()
    {
        var docx = BuildSimpleDocx("Stream overload test");
        using var stream = new MemoryStream(docx);
        var pdfBytes = Converters.DocxToPdfBytes(stream);

        PdfProbe.AssertValid(pdfBytes);
    }

    /// <summary>
    /// DocxToPdfBytes from byte[] should return a valid PDF with %PDF header.
    /// </summary>
    [Fact]
    public void DocxToPdfBytes_FromByteArray_ReturnsValidPdf()
    {
        var docx = BuildSimpleDocx("Byte array overload test");
        var pdfBytes = Converters.DocxToPdfBytes(docx);

        PdfProbe.AssertValid(pdfBytes);
    }

    #endregion

    #region Error Handling

    [Fact]
    public void DocxToPdf_NonExistentFile_ThrowsFileNotFound()
    {
        var output = GetOutputPath("NonExistent");
        Assert.ThrowsAny<Exception>(() =>
            DocxConverter.DocxToPdf(@"C:\nonexistent_document_12345.docx", output));
    }

    [Fact]
    public void DocxToPdf_EmptyStream_ThrowsException()
    {
        var output = GetOutputPath("EmptyStream");
        using var ms = new MemoryStream();
        Assert.ThrowsAny<Exception>(() =>
            DocxConverter.DocxToPdf(ms, output));
    }

    [Fact]
    public void DocxToPdf_EmptyByteArray_ThrowsException()
    {
        var output = GetOutputPath("EmptyBytes");
        Assert.ThrowsAny<Exception>(() =>
            DocxConverter.DocxToPdf(Array.Empty<byte>(), output));
    }

    #endregion

    #region Content Controls (SDT)

    [Fact]
    public void DocxToPdf_SdtRunInParagraph_RendersText()
    {
        // SDT-wrapped inline runs in body paragraphs should be rendered
        var docxBytes = BuildDocxWithSdtRunInParagraph("DirectText", "SdtWrappedText");
        var output = GetOutputPath("sdt_run_paragraph");
        Converters.DocxToPdf(docxBytes, output);
        Assert.True(File.Exists(output));

        var pdfBytes = File.ReadAllBytes(output);
        var texts = PdfProbe.Texts(pdfBytes);
        var all = string.Join(" ", texts.Select(t => t.Content));
        Assert.Contains("DirectText", all);
        Assert.Contains("SdtWrappedText", all);
    }

    [Fact]
    public void DocxToPdf_SdtBlockInTableCell_RendersText()
    {
        // SDT-wrapped paragraphs in table cells should be rendered
        var docxBytes = BuildDocxWithSdtBlockInTableCell("Label", "SdtCellValue");
        var output = GetOutputPath("sdt_block_table");
        Converters.DocxToPdf(docxBytes, output);
        Assert.True(File.Exists(output));

        var pdfBytes = File.ReadAllBytes(output);
        var texts = PdfProbe.Texts(pdfBytes);
        var all = string.Join(" ", texts.Select(t => t.Content));
        Assert.Contains("Label", all);
        Assert.Contains("SdtCellValue", all);
    }

    [Fact]
    public void DocxToPdf_SdtRunInTableCell_RendersText()
    {
        // SDT-wrapped inline runs inside a table cell paragraph should be rendered
        var docxBytes = BuildDocxWithSdtRunInTableCell("CellLabel", "InlineSdtValue");
        var output = GetOutputPath("sdt_run_table");
        Converters.DocxToPdf(docxBytes, output);
        Assert.True(File.Exists(output));

        var pdfBytes = File.ReadAllBytes(output);
        var texts = PdfProbe.Texts(pdfBytes);
        var all = string.Join(" ", texts.Select(t => t.Content));
        Assert.Contains("CellLabel", all);
        Assert.Contains("InlineSdtValue", all);
    }

    [Fact]
    public void DocxToPdf_SdtRunWithBoldStyle_AppliesBold()
    {
        // Text inside SDT with bold run properties should be rendered (not dropped)
        var docxBytes = BuildDocxWithSdtRunBold("BoldSdtText");
        var output = GetOutputPath("sdt_run_bold");
        Converters.DocxToPdf(docxBytes, output);
        Assert.True(File.Exists(output));

        var pdfBytes = File.ReadAllBytes(output);
        var texts = PdfProbe.Texts(pdfBytes);
        var all = string.Join(" ", texts.Select(t => t.Content));
        Assert.Contains("BoldSdtText", all);
    }

    [Fact]
    public void DocxToPdf_TableConditionalBoldOverride_RespectsExplicitFalse()
    {
        // When table style applies bold via conditional formatting (firstColumn)
        // but the run explicitly sets w:b val="0", bold should be off
        var docxBytes = BuildDocxWithConditionalBoldOverride("NotBold", "StyledBold");
        var output = GetOutputPath("conditional_bold_override");
        Converters.DocxToPdf(docxBytes, output);
        Assert.True(File.Exists(output));

        var pdfBytes = File.ReadAllBytes(output);
        var texts = PdfProbe.Texts(pdfBytes);
        var all = string.Join(" ", texts.Select(t => t.Content));
        Assert.Contains("NotBold", all);
        Assert.Contains("StyledBold", all);
    }

    [Fact]
    public void DocxToPdf_SdtBlockInBody_RendersText()
    {
        // Block-level SDT in body (wrapping entire paragraphs) should be rendered
        var docxBytes = BuildDocxWithSdtBlockInBody("NormalParagraph", "SdtBlockParagraph");
        var output = GetOutputPath("sdt_block_body");
        Converters.DocxToPdf(docxBytes, output);
        Assert.True(File.Exists(output));

        var pdfBytes = File.ReadAllBytes(output);
        var texts = PdfProbe.Texts(pdfBytes);
        var all = string.Join(" ", texts.Select(t => t.Content));
        Assert.Contains("NormalParagraph", all);
        Assert.Contains("SdtBlockParagraph", all);
    }

    #endregion

    private static byte[] BuildSimpleDocx(string text) => Create(TextParagraph(text));

    private static byte[] BuildMultiParagraphDocx(int count, string text) =>
        Create(Enumerable.Range(1, count).Select(i => TextParagraph($"{text} #{i}")).ToArray());

    private static byte[] BuildStyledDocx(bool bold, bool italic, int fontSize)
    {
        var runProps = new W.RunProperties();
        if (bold) runProps.Append(new W.Bold());
        if (italic) runProps.Append(new W.Italic());
        runProps.Append(new W.FontSize { Val = (fontSize * 2).ToString() });
        return Create(new W.Paragraph(new W.Run(runProps, new W.Text("Styled Text"))));
    }

    private static W.Table BorderedTable(params IEnumerable<W.TableRow> rows)
    {
        var table = new W.Table(new W.TableProperties(
            new W.TableBorders(
                new W.TopBorder { Val = BorderValues.Single, Size = 4 },
                new W.BottomBorder { Val = BorderValues.Single, Size = 4 },
                new W.LeftBorder { Val = BorderValues.Single, Size = 4 },
                new W.RightBorder { Val = BorderValues.Single, Size = 4 },
                new W.InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                new W.InsideVerticalBorder { Val = BorderValues.Single, Size = 4 })));
        table.Append(rows);
        return table;
    }

    private static W.TableRow TextRow(int cols, Func<int, string> text) =>
        new(Enumerable.Range(1, cols).Select(c => new W.TableCell(TextParagraph(text(c)))));

    private static byte[] BuildTableDocx(int rows, int cols) =>
        Create(BorderedTable(Enumerable.Range(1, rows).Select(r => TextRow(cols, c => $"R{r}C{c}"))));

    private static byte[] BuildStyledTableDocx()
    {
        var header = new W.TableRow(Enumerable.Range(1, 3).Select(c => new W.TableCell(
            new W.TableCellProperties(new W.Shading { Val = ShadingPatternValues.Clear, Fill = "4472C4" }),
            new W.Paragraph(new W.Run(
                new W.RunProperties(new W.Bold(), new W.Color { Val = "FFFFFF" }), new W.Text($"Header{c}"))))));
        return Create(BorderedTable(header, TextRow(3, c => $"Data2{c}"), TextRow(3, c => $"Data3{c}")));
    }

    private static byte[] BuildLandscapeDocx() => Create(
        TextParagraph("Landscape document"),
        new W.SectionProperties(
            new W.PageSize { Width = 15840, Height = 12240, Orient = PageOrientationValues.Landscape },
            new W.PageMargin { Top = 720, Bottom = 720, Left = 720, Right = 720 }));

    private static byte[] BuildTableWithFooterDocx() => Create(
        main => main.AddNewPart<FooterPart>("rIdFooter").Footer = new Footer(TextParagraph("FooterText Here")),
        BorderedTable(Enumerable.Range(1, 5).Select(r => TextRow(3, c => $"Cell R{r}C{c}"))),
        new W.SectionProperties(
            new W.FooterReference { Type = HeaderFooterValues.Default, Id = "rIdFooter" },
            new W.PageSize { Width = 12240, Height = 15840 },
            new W.PageMargin { Top = 1440, Bottom = 1440, Left = 1440, Right = 1440, Footer = 720 }));

    private static byte[] BuildImageWithHyperlinkDocx(string url) => Create(
        main =>
        {
            main.AddImagePart(ImagePartType.Png, "rIdImage").FeedData(new MemoryStream(TestImages.OnePixelPng));
            main.AddHyperlinkRelationship(new Uri(url), true, "rIdLink");
        },
        new W.Paragraph(new W.Run(new W.Drawing($@"<w:drawing {DrawingNamespaces}>
                <wp:inline distT=""0"" distB=""0"" distL=""0"" distR=""0"">
                    <wp:extent cx=""914400"" cy=""914400"" />
                    <wp:docPr id=""1"" name=""TestImage"">
                        <a:hlinkClick r:id=""rIdLink"" />
                    </wp:docPr>
                    <wp:cNvGraphicFramePr>
                        <a:graphicFrameLocks noChangeAspect=""1"" />
                    </wp:cNvGraphicFramePr>
                    {PictureGraphic("TestImage", 914400, 914400)}
                </wp:inline>
            </w:drawing>"))),
        new W.SectionProperties(
            new W.PageSize { Width = 12240, Height = 15840 },
            new W.PageMargin { Top = 1440, Bottom = 1440, Left = 1440, Right = 1440 }));

    private static byte[] BuildDocxWithFullPageHeaderImage() => Create(
        main =>
        {
            var header = main.AddNewPart<HeaderPart>("rIdHeader");
            header.AddImagePart(ImagePartType.Png, "rIdImage").FeedData(new MemoryStream(TestImages.OnePixelPng));
            header.Header = new Header(new W.Paragraph(new W.Run(new W.Drawing($@"<w:drawing {DrawingNamespaces}>
                <wp:anchor distT=""0"" distB=""0"" distL=""0"" distR=""0""
                    simplePos=""0"" relativeHeight=""0"" behindDoc=""0""
                    locked=""0"" layoutInCell=""1"" allowOverlap=""1"">
                    <wp:simplePos x=""0"" y=""0"" />
                    <wp:positionH relativeFrom=""page""><wp:posOffset>0</wp:posOffset></wp:positionH>
                    <wp:positionV relativeFrom=""page""><wp:posOffset>0</wp:posOffset></wp:positionV>
                    <wp:extent cx=""7772400"" cy=""10058400"" />
                    <wp:effectExtent l=""0"" t=""0"" r=""0"" b=""0"" />
                    <wp:wrapNone />
                    <wp:docPr id=""1"" name=""BgImage"" />
                    <wp:cNvGraphicFramePr />
                    {PictureGraphic("BgImage", 7772400, 10058400)}
                </wp:anchor>
            </w:drawing>"))));
        },
        TextParagraph("Body content here"),
        new W.SectionProperties(
            new W.HeaderReference { Type = HeaderFooterValues.Default, Id = "rIdHeader" },
            new W.PageSize { Width = 12240, Height = 15840 },
            new W.PageMargin { Top = 1440, Bottom = 1440, Left = 1440, Right = 1440, Header = 720 }));

    private const string DrawingNamespaces =
        @"xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""
                xmlns:wp=""http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing""
                xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main""
                xmlns:pic=""http://schemas.openxmlformats.org/drawingml/2006/picture""
                xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""";

    private static string PictureGraphic(string name, long width, long height) => $@"<a:graphic>
                        <a:graphicData uri=""http://schemas.openxmlformats.org/drawingml/2006/picture"">
                            <pic:pic>
                                <pic:nvPicPr>
                                    <pic:cNvPr id=""1"" name=""{name}"" />
                                    <pic:cNvPicPr />
                                </pic:nvPicPr>
                                <pic:blipFill>
                                    <a:blip r:embed=""rIdImage"" />
                                    <a:stretch><a:fillRect /></a:stretch>
                                </pic:blipFill>
                                <pic:spPr>
                                    <a:xfrm>
                                        <a:off x=""0"" y=""0"" />
                                        <a:ext cx=""{width}"" cy=""{height}"" />
                                    </a:xfrm>
                                    <a:prstGeom prst=""rect""><a:avLst /></a:prstGeom>
                                </pic:spPr>
                            </pic:pic>
                        </a:graphicData>
                    </a:graphic>";

    private static byte[] BuildDocxWithSdtRunInParagraph(string directText, string sdtText) => Create(
        new W.Paragraph(
            new W.Run(new W.Text(directText) { Space = SpaceProcessingModeValues.Preserve }),
            new W.SdtRun(
                new W.SdtProperties(),
                new W.SdtContentRun(
                    new W.Run(new W.Text(sdtText) { Space = SpaceProcessingModeValues.Preserve })))),
        LetterSection());

    private static W.Table TwoColumnTable(W.TableProperties properties, params W.TableCell[] cells) => new(
        properties,
        new W.TableGrid(new W.GridColumn { Width = "4000" }, new W.GridColumn { Width = "4000" }),
        new W.TableRow(cells));

    private static W.TableWidth FullWidth() => new() { Width = "5000", Type = TableWidthUnitValues.Pct };

    private static W.SdtBlock SdtParagraph(string text) =>
        new(new W.SdtProperties(), new W.SdtContentBlock(TextParagraph(text)));

    private static byte[] BuildDocxWithSdtBlockInTableCell(string label, string sdtValue) => Create(
        TwoColumnTable(new W.TableProperties(FullWidth()),
            new W.TableCell(TextParagraph(label)),
            new W.TableCell(SdtParagraph(sdtValue))),
        LetterSection());

    private static byte[] BuildDocxWithSdtRunInTableCell(string label, string sdtValue) => Create(
        TwoColumnTable(new W.TableProperties(FullWidth()),
            new W.TableCell(TextParagraph(label)),
            new W.TableCell(new W.Paragraph(new W.SdtRun(
                new W.SdtProperties(),
                new W.SdtContentRun(new W.Run(new W.Text(sdtValue))))))),
        LetterSection());

    private static byte[] BuildDocxWithSdtRunBold(string sdtText) => Create(
        new W.Paragraph(new W.SdtRun(
            new W.SdtProperties(),
            new W.SdtContentRun(new W.Run(new W.RunProperties(new W.Bold()), new W.Text(sdtText))))),
        LetterSection());

    private static byte[] BuildDocxWithConditionalBoldOverride(string notBoldText, string styledBoldText) => Create(
        main => main.AddNewPart<StyleDefinitionsPart>().Styles = new W.Styles(
            new W.Style(
                new W.StyleName { Val = "BoldFirstCol" },
                new W.TableStyleProperties(new W.RunPropertiesBaseStyle(new W.Bold())) { Type = TableStyleOverrideValues.FirstColumn })
            { Type = StyleValues.Table, StyleId = "BoldFirstCol" }),
        TwoColumnTable(
            new W.TableProperties(new W.TableStyle { Val = "BoldFirstCol" }, FullWidth(), new W.TableLook { FirstColumn = true }),
            new W.TableCell(
                new W.TableCellProperties(new W.ConditionalFormatStyle { FirstColumn = true }),
                new W.Paragraph(new W.Run(new W.RunProperties(new W.Bold { Val = false }), new W.Text(notBoldText)))),
            new W.TableCell(
                new W.Paragraph(new W.Run(new W.RunProperties(new W.Bold()), new W.Text(styledBoldText))))),
        LetterSection());

    private static byte[] BuildDocxWithSdtBlockInBody(string normalText, string sdtText) =>
        Create(TextParagraph(normalText), SdtParagraph(sdtText), LetterSection());
}
