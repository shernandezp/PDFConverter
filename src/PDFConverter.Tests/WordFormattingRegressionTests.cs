using DocumentFormat.OpenXml.Packaging;
using Xunit;
using static PDFConverter.Tests.TestDocx;
using W = DocumentFormat.OpenXml.Wordprocessing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace PDFConverter.Tests;

public class WordFormattingRegressionTests
{
    static W.Style BoldStyle(string id) => new(
        new W.StyleName { Val = id },
        new W.StyleRunProperties(new W.Bold()))
    { StyleId = id, Type = W.StyleValues.Paragraph };

    [Fact]
    public void ResolveRunFormatting_ExplicitBoldOff_OverridesBoldStyle()
    {
        using var document = OpenEmpty(new W.Styles(BoldStyle("Strong")));
        var paragraph = new W.Paragraph(
            new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Strong" }));
        var run = new W.Run(new W.RunProperties(new W.Bold { Val = false }), new W.Text("plain"));
        paragraph.AppendChild(run);

        var format = WordHelpers.ResolveRunFormatting(document.MainDocumentPart, run, paragraph);

        Assert.False(format.Bold);
    }

    [Fact]
    public void ResolveRunFormatting_StyleBold_AppliesWhenRunIsSilent()
    {
        using var document = OpenEmpty(new W.Styles(BoldStyle("Strong")));
        var paragraph = new W.Paragraph(
            new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Strong" }));
        var run = new W.Run(new W.Text("bold"));
        paragraph.AppendChild(run);

        Assert.True(WordHelpers.ResolveRunFormatting(document.MainDocumentPart, run, paragraph).Bold);
    }

    [Fact]
    public void ResolveRunFormatting_ReadsSuperscriptAndCaps()
    {
        using var document = OpenEmpty();
        var run = new W.Run(
            new W.RunProperties(
                new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Superscript },
                new W.Caps()),
            new W.Text("ref"));
        var paragraph = new W.Paragraph(run);

        var format = WordHelpers.ResolveRunFormatting(document.MainDocumentPart, run, paragraph);

        Assert.Equal(RunVerticalAlignment.Superscript, format.VerticalAlignment);
        Assert.True(format.AllCaps);
        Assert.Equal("REF", format.TransformText("ref"));
    }

    [Fact]
    public void GetTableGridColumnWidths_PercentageCellWidths_ResolveAgainstAvailableWidth()
    {
        var table = new W.Table(
            new W.TableRow(
                new W.TableCell(
                    new W.TableCellProperties(
                        new W.TableCellWidth { Width = "2500", Type = W.TableWidthUnitValues.Pct }),
                    new W.Paragraph()),
                new W.TableCell(
                    new W.TableCellProperties(
                        new W.TableCellWidth { Width = "2500", Type = W.TableWidthUnitValues.Pct }),
                    new W.Paragraph())));

        var widths = WordHelpers.GetTableGridColumnWidths(table, 400);

        Assert.Equal(200.0, widths[0], 1);
        Assert.Equal(200.0, widths[1], 1);
    }

    [Fact]
    public void GetTableWidth_PercentageTable_ResolvesAgainstAvailableWidth()
    {
        var tblPr = new W.TableProperties(
            new W.TableWidth { Width = "5000", Type = W.TableWidthUnitValues.Pct });

        Assert.Equal(400.0, WordHelpers.GetTableWidth(tblPr, 400)!.Value, 1);
    }

    [Fact]
    public void GetTableWidth_AutoTable_ReturnsNull()
    {
        var tblPr = new W.TableProperties(
            new W.TableWidth { Width = "0", Type = W.TableWidthUnitValues.Auto });

        Assert.Null(WordHelpers.GetTableWidth(tblPr, 400));
    }

    [Fact]
    public void DocxToPdfBytes_PageField_RendersThePageNumber()
    {
        var texts = PdfProbe.Words(Converters.DocxToPdfBytes(BuildDocumentWithFooterPageField()));

        Assert.Contains("1", texts);
    }

    [Fact]
    public void DocxToPdfBytes_ManualPageBreak_StartsASecondPage()
    {
        Assert.Equal(2, PdfProbe.PageCount(Converters.DocxToPdfBytes(BuildDocumentWithPageBreak())));
    }

    [Fact]
    public void GetTableCellMargins_NoOverride_UsesWordDefault()
    {
        var margins = WordHelpers.GetTableCellMargins(null, new W.TableProperties());

        Assert.Equal(5.4, margins.Left, 2);
        Assert.Equal(5.4, margins.Right, 2);
        Assert.Equal(0, margins.Top, 2);
    }

    [Fact]
    public void GetTableCellMargins_ZeroOverride_IsHonoured()
    {
        var tblPr = new W.TableProperties(new W.TableCellMarginDefault(
            new W.TableCellLeftMargin { Width = 0, Type = W.TableWidthValues.Dxa },
            new W.TableCellRightMargin { Width = 0, Type = W.TableWidthValues.Dxa }));

        var margins = WordHelpers.GetTableCellMargins(null, tblPr);

        Assert.Equal(0, margins.Left, 2);
        Assert.Equal(0, margins.Right, 2);
    }

    [Fact]
    public void GetTableCellMargins_ExplicitWidths_AreConvertedFromTwips()
    {
        var tblPr = new W.TableProperties(new W.TableCellMarginDefault(
            new W.TableCellLeftMargin { Width = 240, Type = W.TableWidthValues.Dxa },
            new W.TopMargin { Width = "120", Type = W.TableWidthUnitValues.Dxa }));

        var margins = WordHelpers.GetTableCellMargins(null, tblPr);

        Assert.Equal(12.0, margins.Left, 2);
        Assert.Equal(6.0, margins.Top, 2);
        Assert.Equal(5.4, margins.Right, 2);
    }

    [Fact]
    public void DocxToPdfBytes_ParagraphsWithNoSpacing_DoNotGainAnEightPointGap()
    {
        Assert.Equal(1, PdfProbe.PageCount(Converters.DocxToPdfBytes(BuildDocumentWithEmptyParagraphs(30))));
    }

    [Fact]
    public void DocxToPdfBytes_ImageExtent_OverridesTheFilesAspectRatio()
    {
        var image = Assert.Single(PdfProbe.Images(Converters.DocxToPdfBytes(BuildDocumentWithStretchedImage())));

        var (width, height) = (image.Width, image.Height);
        Assert.Equal(144.0, width, 1);
        Assert.Equal(36.0, height, 1);
    }

    static byte[] BuildDocumentWithEmptyParagraphs(int count) =>
        Create([.. Enumerable.Range(0, count).Select(_ => new W.Paragraph()), LetterSection()]);

    static byte[] BuildDocumentWithStretchedImage()
    {
        const long widthEmu = 1828800;
        const long heightEmu = 457200;

        return Create(
            main => main.AddImagePart(ImagePartType.Png, "rIdImage").FeedData(new MemoryStream(TestImages.OnePixelPng)),
            new W.Paragraph(new W.Run(new W.Drawing(new DW.Inline(
                new DW.Extent { Cx = widthEmu, Cy = heightEmu },
                new DW.DocProperties { Id = 1, Name = "square" },
                new A.Graphic(new A.GraphicData(
                    new PIC.Picture(
                        new PIC.NonVisualPictureProperties(
                            new PIC.NonVisualDrawingProperties { Id = 0, Name = "square" },
                            new PIC.NonVisualPictureDrawingProperties()),
                        new PIC.BlipFill(
                            new A.Blip { Embed = "rIdImage" },
                            new A.Stretch(new A.FillRectangle())),
                        new PIC.ShapeProperties(
                            new A.Transform2D(
                                new A.Offset { X = 0, Y = 0 },
                                new A.Extents { Cx = widthEmu, Cy = heightEmu }),
                            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })))
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))))),
            LetterSection());
    }

    [Fact]
    public void DocDefaults_AsWrittenByWord_AreRead()
    {
        using var document = OpenEmpty(new W.Styles(new W.DocDefaults(
            new W.RunPropertiesDefault(
                new W.RunPropertiesBaseStyle(new W.FontSize { Val = "22" })),
            new W.ParagraphPropertiesDefault(
                new W.ParagraphPropertiesBaseStyle(
                    new W.SpacingBetweenLines { After = "160" })))));
        var mainPart = document.MainDocumentPart!;

        Assert.Equal("22",
            WordStyleCache.For(mainPart).DocDefaultsRunProperties!.FontSize!.Val!.Value);
        Assert.Equal("160",
            WordStyleCache.For(mainPart).DocDefaultsParagraphProperties!.SpacingBetweenLines!.After!.Value);
    }

    static byte[] BuildDocumentWithFooterPageField() => Create(
        main => main.AddNewPart<FooterPart>("rIdFooter").Footer = new W.Footer(new W.Paragraph(
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" PAGE ")),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
            new W.Run(new W.Text("stale")),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }))),
        TextParagraph("body"),
        new W.SectionProperties(
            new W.FooterReference { Type = W.HeaderFooterValues.Default, Id = "rIdFooter" },
            new W.PageSize { Width = 12240, Height = 15840 }));

    static byte[] BuildDocumentWithPageBreak() => Create(
        TextParagraph("first"),
        new W.Paragraph(new W.Run(new W.Break { Type = W.BreakValues.Page })),
        TextParagraph("second"),
        LetterSection());
}
