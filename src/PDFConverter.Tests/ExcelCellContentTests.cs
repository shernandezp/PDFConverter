using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using PDFConverter.Layout;
using SkiaSharp;
using Xunit;
using Run = DocumentFormat.OpenXml.Spreadsheet.Run;
using Text = DocumentFormat.OpenXml.Spreadsheet.Text;
using Underline = DocumentFormat.OpenXml.Spreadsheet.Underline;
using static PDFConverter.Tests.TestWorkbook;

namespace PDFConverter.Tests;

public class ExcelCellContentTests
{
    [Fact]
    public void RichTextRuns_KeepTheirOwnFormatting()
    {
        var runs = Runs(Tables(Create([Row(1, SharedCell("A1", 0))], strings:
            [new SharedStringItem(
                new Run(new Text("plain ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(
                    new RunProperties(new Bold(), new Strike(), new FontSize { Val = 14 }, new Color { Rgb = "FFFF0000" },
                        new RunFont { Val = "Arial" }),
                    new Text("strong")))])));

        Assert.Equal(["plain ", "strong"], runs.Select(run => run.Text));
        Assert.False(runs[0].Style.Bold);
        Assert.True(runs[1].Style.Bold);
        Assert.Equal(StrikeStyle.Single, runs[1].Style.Strike);
        Assert.Equal(14, runs[1].Style.Size);
        Assert.Equal("Arial", runs[1].Style.FontFamily);
        Assert.Equal(SKColors.Red, runs[1].Style.Color);
    }

    [Fact]
    public void PhoneticGuide_IsNotPartOfTheCellText()
    {
        var runs = Runs(Tables(Create([Row(1, SharedCell("A1", 0))], strings:
            [new SharedStringItem(new Text("base"), new PhoneticRun(new Text("guide")) { BaseTextStartIndex = 0, EndingBaseIndex = 4 })])));

        Assert.Equal(["base"], runs.Select(run => run.Text));
    }

    [Fact]
    public void SharedStrings_AreReadByIndex()
    {
        var runs = Runs(Tables(Create([Row(1, SharedCell("A1", 2)), Row(2, SharedCell("A2", 0)), Row(3, SharedCell("A3", 1))], strings:
            [new SharedStringItem(new Text("zero")), new SharedStringItem(new Text("one")), new SharedStringItem(new Text("two"))])));

        Assert.Equal(["two", "zero", "one"], runs.Select(run => run.Text));
    }

    [Fact]
    public void UnderlineAndStrikeThrough_ComeFromTheCellFont()
    {
        var run = Assert.Single(Runs(Tables(Create([Row(1, SharedCell("A1", 0, 1))],
            styles: new Stylesheet(
                new Fonts(new Font(), new Font(new Underline(), new Strike())),
                new CellFormats(new CellFormat(), new CellFormat { FontId = 1 })),
            strings: [new SharedStringItem(new Text("text"))]))));

        Assert.Equal(LinePattern.Solid, run.Style.Underline);
        Assert.Equal(StrikeStyle.Single, run.Style.Strike);
    }

    [Fact]
    public void Hyperlink_IsCarriedByTheCellText()
    {
        var run = Assert.Single(Runs(Tables(Create([Row(1, SharedCell("A1", 0))], sheet =>
        {
            var relationship = sheet.WorksheetPart!.AddHyperlinkRelationship(new Uri("https://example.com/"), true);
            sheet.Append(new Hyperlinks(new Hyperlink { Reference = "A1", Id = relationship.Id }));
        }, strings: [new SharedStringItem(new Text("site"))]))));

        Assert.Equal("https://example.com/", run.Url);
    }

    [Fact]
    public void Emoji_IsDrawnWithTheEmbeddedEmojiFont()
    {
        var pdf = Converters.XlsxToPdfBytes(Create([Row(1, SharedCell("A1", 0))], strings: [new SharedStringItem(new Text("ok \U0001F600"))]));

        using var document = UglyToad.PdfPig.PdfDocument.Open(pdf);
        Assert.Contains(document.GetPage(1).Letters, letter => letter.FontName?.Contains("Emoji") == true);
    }

    static Cell SharedCell(string reference, int index, uint? style = null)
    {
        var cell = Text(reference, index.ToString(), style);
        cell.DataType = CellValues.SharedString;
        return cell;
    }
}
