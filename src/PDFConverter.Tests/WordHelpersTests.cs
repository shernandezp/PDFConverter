using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PDFConverter.Layout;

namespace PDFConverter.Tests;

public class WordHelpersTests
{
    #region GetRunFontFamily

    [Fact]
    public void GetRunFontFamily_NullRunProperties_ReturnsNull()
    {
        Assert.Null(WordHelpers.GetRunFontFamily(null));
    }

    [Fact]
    public void GetRunFontFamily_AsciiFont_ReturnsAscii()
    {
        var rPr = new W.RunProperties(
            new W.RunFonts { Ascii = "Arial" });

        Assert.Equal("Arial", WordHelpers.GetRunFontFamily(rPr));
    }

    [Fact]
    public void GetRunFontFamily_NoAscii_FallsToHighAnsi()
    {
        var rPr = new W.RunProperties(
            new W.RunFonts { HighAnsi = "Verdana" });

        Assert.Equal("Verdana", WordHelpers.GetRunFontFamily(rPr));
    }

    [Fact]
    public void GetRunFontFamily_NoAsciiNoHighAnsi_FallsToComplexScript()
    {
        var rPr = new W.RunProperties(
            new W.RunFonts { ComplexScript = "Tahoma" });

        Assert.Equal("Tahoma", WordHelpers.GetRunFontFamily(rPr));
    }

    #endregion

    #region GetTableGridColumnWidths

    [Fact]
    public void GetTableGridColumnWidths_FromTableGrid_ConvertsTwipsToPoints()
    {
        var table = new W.Table(
            new W.TableGrid(
                new W.GridColumn { Width = "1440" },  // 72pt
                new W.GridColumn { Width = "2880" })); // 144pt

        var widths = WordHelpers.GetTableGridColumnWidths(table);

        Assert.Equal(2, widths.Count);
        Assert.Equal(72.0, widths[0], 1);
        Assert.Equal(144.0, widths[1], 1);
    }

    [Fact]
    public void GetTableGridColumnWidths_NoGrid_FallsToCellWidths()
    {
        var table = new W.Table(
            new W.TableRow(
                new W.TableCell(
                    new W.TableCellProperties(
                        new W.TableCellWidth { Width = "2000", Type = W.TableWidthUnitValues.Dxa }),
                    new W.Paragraph()),
                new W.TableCell(
                    new W.TableCellProperties(
                        new W.TableCellWidth { Width = "3000", Type = W.TableWidthUnitValues.Dxa }),
                    new W.Paragraph())));

        var widths = WordHelpers.GetTableGridColumnWidths(table);

        Assert.Equal(2, widths.Count);
        Assert.Equal(100.0, widths[0], 1);  // 2000/20
        Assert.Equal(150.0, widths[1], 1);  // 3000/20
    }

    [Fact]
    public void GetTableGridColumnWidths_CellWithGridSpan_SplitsEvenly()
    {
        var table = new W.Table(
            new W.TableRow(
                new W.TableCell(
                    new W.TableCellProperties(
                        new W.TableCellWidth { Width = "4000", Type = W.TableWidthUnitValues.Dxa },
                        new W.GridSpan { Val = 2 }),
                    new W.Paragraph())));

        var widths = WordHelpers.GetTableGridColumnWidths(table);

        Assert.Equal(2, widths.Count);
        Assert.Equal(100.0, widths[0], 1);  // 4000/20/2 = 100
        Assert.Equal(100.0, widths[1], 1);
    }

    #endregion

    #region GetStyleParagraphProperties

    [Fact]
    public void GetStyleParagraphProperties_ReturnsNonNull_WhenStyleHasParagraphProps()
    {
        // This validates the critical fix: StyleParagraphProperties → ParagraphProperties conversion
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.Style(
                new W.StyleParagraphProperties(
                    new W.Justification { Val = W.JustificationValues.Center }))
            {
                Type = W.StyleValues.Paragraph,
                StyleId = "TestStyle"
            }));
        var mainPart = doc.MainDocumentPart!;

        var result = WordHelpers.GetStyleParagraphProperties(mainPart, "TestStyle");

        Assert.NotNull(result);
        Assert.NotNull(result!.Justification);
        Assert.Equal(W.JustificationValues.Center, result.Justification!.Val!.Value);
    }

    [Fact]
    public void GetStyleParagraphProperties_ReturnsNull_WhenStyleNotFound()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles());
        var mainPart = doc.MainDocumentPart!;

        var result = WordHelpers.GetStyleParagraphProperties(mainPart, "NonExistent");

        Assert.Null(result);
    }

    [Fact]
    public void GetStyleParagraphProperties_WalksBasedOnChain()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            // Child style — no paragraph properties
            new W.Style(
                new W.BasedOn { Val = "ParentStyle" })
            {
                Type = W.StyleValues.Paragraph,
                StyleId = "ChildStyle"
            },
            // Parent style — has paragraph properties
            new W.Style(
                new W.StyleParagraphProperties(
                    new W.Justification { Val = W.JustificationValues.Right },
                    new W.Indentation { Left = "480" }))
            {
                Type = W.StyleValues.Paragraph,
                StyleId = "ParentStyle"
            }));
        var mainPart = doc.MainDocumentPart!;

        var result = WordHelpers.GetStyleParagraphProperties(mainPart, "ChildStyle");

        Assert.NotNull(result);
        Assert.Equal(W.JustificationValues.Right, result!.Justification!.Val!.Value);
        Assert.Equal("480", result.Indentation!.Left!.Value);
    }

    [Fact]
    public void GetStyleParagraphProperties_ReturnType_IsParagraphProperties_NotStyleParagraphProperties()
    {
        // This is THE critical test — the original bug was that CloneNode(true) as ParagraphProperties
        // returned null because StyleParagraphProperties is a different type
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.Style(
                new W.StyleParagraphProperties(
                    new W.SpacingBetweenLines { Before = "100", After = "200" }))
            {
                Type = W.StyleValues.Paragraph,
                StyleId = "SpacedStyle"
            }));
        var mainPart = doc.MainDocumentPart!;

        var result = WordHelpers.GetStyleParagraphProperties(mainPart, "SpacedStyle");

        // Must return a real ParagraphProperties, not null
        Assert.NotNull(result);
        Assert.IsType<W.ParagraphProperties>(result);

        // Verify children were properly transferred
        var spacing = result!.SpacingBetweenLines;
        Assert.NotNull(spacing);
        Assert.Equal("100", spacing!.Before!.Value);
        Assert.Equal("200", spacing.After!.Value);
    }

    #endregion

    #region GetStyleRunProperties

    [Fact]
    public void GetStyleRunProperties_ReturnsProperties_WhenStyleExists()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.Style(
                new W.StyleRunProperties(
                    new W.Bold(),
                    new W.FontSize { Val = "24" },
                    new W.Color { Val = "112233" }))
            {
                Type = W.StyleValues.Paragraph,
                StyleId = "BoldStyle"
            }));
        var mainPart = doc.MainDocumentPart!;

        var result = WordHelpers.GetStyleRunProperties(mainPart, "BoldStyle");

        Assert.NotNull(result);
        Assert.NotNull(result!.Bold);
        Assert.Equal("24", result.FontSize!.Val!.Value);
        Assert.Equal("112233", result.Color!.Val!.Value);
    }

    #endregion

    #region ResolveRunFormatting

    [Fact]
    public void ResolveRunFormatting_InlineProperties_TakePrecedence()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles());
        var mainPart = doc.MainDocumentPart!;

        var para = new W.Paragraph();
        var run = new W.Run(
            new W.RunProperties(
                new W.Bold(),
                new W.Italic(),
                new W.Underline { Val = W.UnderlineValues.Single },
                new W.FontSize { Val = "28" },    // 14pt
                new W.Color { Val = "FF0000" },
                new W.RunFonts { Ascii = "Courier" }),
            new W.Text("test"));

        var fmt = WordHelpers.ResolveRunFormatting(mainPart, run, para);

        Assert.True(fmt.Bold);
        Assert.True(fmt.Italic);
        Assert.True(fmt.Underline);
        Assert.Equal(14.0, fmt.Size);
        Assert.Equal("FF0000", fmt.Color);
        Assert.Equal("Courier", fmt.FontFamily);
    }

    [Fact]
    public void ResolveRunFormatting_FallsBackToStyle()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.Style(
                new W.StyleRunProperties(
                    new W.RunFonts { Ascii = "Times" },
                    new W.FontSize { Val = "20" }))   // 10pt
            {
                Type = W.StyleValues.Paragraph,
                StyleId = "Normal"
            }));
        var mainPart = doc.MainDocumentPart!;

        var para = new W.Paragraph(
            new W.ParagraphProperties(
                new W.ParagraphStyleId { Val = "Normal" }));
        var run = new W.Run(new W.Text("test"));

        var fmt = WordHelpers.ResolveRunFormatting(mainPart, run, para);

        Assert.Equal("Times", fmt.FontFamily);
        Assert.Equal(10.0, fmt.Size);
    }

    [Fact]
    public void ResolveRunFormatting_FallsBackToDocDefaults()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.DocDefaults(
                new W.RunPropertiesDefault(
                    new W.RunProperties(
                        new W.RunFonts { Ascii = "Calibri" },
                        new W.FontSize { Val = "22" })))));   // 11pt
        var mainPart = doc.MainDocumentPart!;

        var para = new W.Paragraph();
        var run = new W.Run(new W.Text("test"));

        var fmt = WordHelpers.ResolveRunFormatting(mainPart, run, para);

        Assert.Equal("Calibri", fmt.FontFamily);
        Assert.Equal(11.0, fmt.Size);
    }

    #endregion

    #region ResolveTableBorders

    [Fact]
    public void ResolveTableBorders_InlineBordersOverrideStyle()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.Style(
                new W.StyleTableProperties(
                    new W.TableBorders(
                        new W.TopBorder { Val = W.BorderValues.Single, Size = 4 })))
            {
                Type = W.StyleValues.Table,
                StyleId = "TableGrid"
            }));
        var mainPart = doc.MainDocumentPart!;

        var tblPr = new W.TableProperties(
            new W.TableStyle { Val = "TableGrid" },
            new W.TableBorders(
                new W.TopBorder { Val = W.BorderValues.Double, Size = 12 }));

        var result = WordHelpers.ResolveTableBorders(mainPart, tblPr);

        Assert.NotNull(result);
        // Inline should override style
        Assert.Equal(W.BorderValues.Double, result!.TopBorder!.Val!.Value);
    }

    [Fact]
    public void ResolveTableBorders_FallsBackToStyle_WhenNoInline()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.Style(
                new W.StyleTableProperties(
                    new W.TableBorders(
                        new W.BottomBorder { Val = W.BorderValues.Dotted, Size = 8 })))
            {
                Type = W.StyleValues.Table,
                StyleId = "DottedTable"
            }));
        var mainPart = doc.MainDocumentPart!;

        var tblPr = new W.TableProperties(
            new W.TableStyle { Val = "DottedTable" });

        var result = WordHelpers.ResolveTableBorders(mainPart, tblPr);

        Assert.NotNull(result);
        Assert.Equal(W.BorderValues.Dotted, result!.BottomBorder!.Val!.Value);
    }

    #endregion

    #region GetDocDefaults

    [Fact]
    public void GetDocDefaultsParagraphProperties_ReturnsProperties()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.DocDefaults(
                new W.ParagraphPropertiesDefault(
                    new W.ParagraphProperties(
                        new W.SpacingBetweenLines { After = "160" })))));
        var mainPart = doc.MainDocumentPart!;

        var result = WordStyleCache.For(mainPart).DocDefaultsParagraphProperties;

        Assert.NotNull(result);
        Assert.Equal("160", result!.SpacingBetweenLines!.After!.Value);
    }

    [Fact]
    public void GetDocDefaultsRunProperties_ReturnsProperties()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles(
            new W.DocDefaults(
                new W.RunPropertiesDefault(
                    new W.RunProperties(
                        new W.FontSize { Val = "22" })))));
        var mainPart = doc.MainDocumentPart!;

        var result = WordStyleCache.For(mainPart).DocDefaultsRunProperties;

        Assert.NotNull(result);
        Assert.Equal("22", result!.FontSize!.Val!.Value);
    }

    [Fact]
    public void GetDocDefaultsParagraphProperties_ReturnsNull_WhenNoDefaults()
    {
        using var doc = TestDocx.OpenEmpty(new W.Styles());
        var mainPart = doc.MainDocumentPart!;

        Assert.Null(WordStyleCache.For(mainPart).DocDefaultsParagraphProperties);
    }

    #endregion

    #region IsFirstRow / IsFirstColumn

    [Theory]
    [InlineData(0, true)]
    [InlineData(2, false)]
    public void IsFirstRow_FollowsTheTableLook(int rowIndex, bool expected)
    {
        var tblPr = new W.TableProperties(new W.TableLook { FirstRow = true });

        Assert.Equal(expected, WordHelpers.IsFirstRow(new W.TableRow(), tblPr, rowIndex));
    }

    [Fact]
    public void IsFirstRow_MarkedOnTheRow_ReturnsTrue()
    {
        var row = new W.TableRow(new W.TableRowProperties(new W.ConditionalFormatStyle { FirstRow = true }));

        Assert.True(WordHelpers.IsFirstRow(row, null, 3));
    }

    [Theory]
    [InlineData(0, true)]
    [InlineData(2, false)]
    public void IsFirstColumn_FollowsTheTableLook(int column, bool expected)
    {
        var tblPr = new W.TableProperties(new W.TableLook { FirstColumn = true });

        Assert.Equal(expected, WordHelpers.IsFirstColumn(new W.TableCell(new W.Paragraph()), tblPr, column));
    }

    #endregion
}
