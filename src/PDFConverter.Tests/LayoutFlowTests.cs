using PDFConverter.Layout;
using SkiaSharp;
using Xunit;
using static PDFConverter.Tests.TestLayout;

namespace PDFConverter.Tests;

public class LayoutFlowTests
{
    static LayoutFlowTests() => OpenXmlHelpers.EnsureFontResolverInitialized();

    static Paragraph ParagraphOf(params Inline[] inlines)
    {
        var paragraph = new Paragraph { DefaultStyle = Style };
        foreach (var inline in inlines) paragraph.Add(inline);
        return paragraph;
    }

    static Paragraph ParagraphOf(string text) => ParagraphOf(new TextRun(text, Style));

    static List<LaidOutLine> Lines(Paragraph paragraph, double width) =>
        TextLayout.Layout(paragraph, width, Measurer(), _ => string.Empty);

    static string TextOf(LaidOutLine line) => string.Concat(line.Items.Select(item => item.Text));

    static List<string> Texts(Page page) => Flatten(page.Body).OfType<TextOp>().Select(op => op.Text).ToList();

    static (Document Document, Section Section) ShortPages()
    {
        var document = new Document();
        var section = document.AddSection();
        (section.PageHeight, section.TopMargin, section.BottomMargin) = (200, 20, 20);
        return (document, section);
    }

    static List<Page> Layout(Document document)
    {
        using var engine = new LayoutEngine(FontRegistry.Current);
        return engine.Layout(document);
    }

    [Fact]
    public void WordWrittenInTwoRuns_WrapsAsOne()
    {
        var lines = Lines(ParagraphOf(new TextRun("aaaa bbbb cc", Style), new TextRun("dddd", Style)), 70);

        Assert.Contains(lines, line => TextOf(line).StartsWith("ccdddd", StringComparison.Ordinal));
    }

    [Fact]
    public void NoBreakSpace_KeepsItsWordsOnOneLine()
    {
        var lines = Lines(ParagraphOf("aaaa bbbb cccc\u00A0dddd"), 80);

        Assert.Contains(lines, line => TextOf(line).StartsWith("cccc\u00A0dddd", StringComparison.Ordinal));
    }

    [Fact]
    public void PageBreakInsideAParagraph_SendsTheRestToTheNextPage()
    {
        var (document, section) = ShortPages();
        section.Blocks.Add(ParagraphOf(new TextRun("before", Style), new LineBreakInline(endsPage: true), new TextRun("after", Style)));

        var pages = Layout(document);

        Assert.Equal(["before"], Texts(pages[0]));
        Assert.Equal(["after"], Texts(pages[1]));
    }

    [Fact]
    public void ParagraphOfThreeLines_IsNotLeftWithOneLineOnEitherPage()
    {
        var (document, section) = ShortPages();
        var lineHeight = Lines(ParagraphOf("x"), 400)[0].Height;
        section.Blocks.Add(new Paragraph { DefaultStyle = Style, SpaceAfter = 160 - 2.5 * lineHeight });
        section.Blocks.Add(ParagraphOf(new TextRun("one", Style), new LineBreakInline(), new TextRun("two", Style),
            new LineBreakInline(), new TextRun("three", Style)));

        var pages = Layout(document);

        Assert.Equal(["one", "two", "three"], Texts(pages[1]));
    }

    [Fact]
    public void PageNumberInATableCell_IsThatOfThePageTheRowIsOn()
    {
        var (document, section) = ShortPages();
        var table = section.AddTable();
        table.ColumnWidths.Add(100);
        for (var i = 0; i < 20; i++)
            table.AddRow().Cell(0).Blocks.Add(ParagraphOf(new TextRun("page", Style), new FieldRun(FieldKind.Page, Style)));

        var pages = Layout(document);

        Assert.True(pages.Count > 1);
        Assert.All(pages.Select((page, index) => (page, index)), entry =>
            Assert.All(Texts(entry.page).Where(text => text != "page"), text => Assert.Equal((entry.index + 1).ToString(), text)));
    }

    [Fact]
    public void PageCountInAFrame_IsTheFinalCount()
    {
        var (document, section) = ShortPages();
        var frame = new FloatingFrame { Left = 0, Top = 0, Width = 100 };
        frame.Blocks.Add(ParagraphOf(new FieldRun(FieldKind.NumPages, Style)));
        section.Blocks.Add(frame);
        for (var i = 0; i < 40; i++) section.Blocks.Add(ParagraphOf("line"));

        var pages = Layout(document);

        Assert.Contains(pages.Count.ToString(), Texts(pages[0]));
    }

    [Fact]
    public void FloatThatKeepsTextClear_PushesTheTextBelowIt()
    {
        var (document, section) = ShortPages();
        section.Blocks.Add(new FloatingShape
        {
            Left = 0, Top = 0, Width = 50, Height = 60, ReservesSpace = true, Outline = new BorderEdge(1, SKColors.Black),
        });
        section.Blocks.Add(ParagraphOf("below"));

        var text = Flatten(Layout(document)[0].Body).OfType<TextOp>().Single();

        Assert.True(text.Baseline > section.TopMargin + 60);
    }

    [Fact]
    public void ParagraphBesideAPicture_IsLaidOutAfreshOnTheNextPage()
    {
        var (document, section) = ShortPages();
        section.Blocks.Add(new Paragraph { DefaultStyle = Style, SpaceAfter = 120 });
        section.Blocks.Add(new FloatingShape
        {
            Left = 0, Top = 0, Width = 200, Height = 100, WrapSide = WrapSide.Right, Outline = new BorderEdge(1, SKColors.Black),
        });
        section.Blocks.Add(ParagraphOf(string.Join(" ", Enumerable.Repeat("text", 60))));

        var pages = Layout(document);
        var onNextPage = Flatten(pages[1].Body).OfType<TextOp>().Min(op => op.X);

        Assert.Equal(section.LeftMargin, onNextPage, 1);
    }

    static (double Natural, double Space) Measure(string text)
    {
        using var measurer = new TextMeasurer(FontRegistry.Current);
        var face = measurer.Resolve(Style, Style);
        return (measurer.Shape(face, Style.Size, text).Width, measurer.Shape(face, Style.Size, " ").Width);
    }

    [Theory]
    [InlineData("aaaa bbbb cccc dddd eeee", 0.3, true, 1)]
    [InlineData("aaaa bbbb cccc dddd eeee", 0.3, false, 2)]
    [InlineData("aaaa bbbb cccc dddd eeee", 2.0, true, 2)]
    [InlineData("aaaa bbbb cccc dddd i", 0.8, true, 2)]
    public void JustifiedLine_TakesOneMoreWordOnlyWhenItsSpacesNeedLittleNarrowing(
        string text, double overflowInSpaces, bool narrowsSpaces, int lines)
    {
        var (natural, space) = Measure(text);
        var paragraph = ParagraphOf(text);
        paragraph.Alignment = ParagraphAlignment.Justify;
        paragraph.NarrowsSpacesToFit = narrowsSpaces;

        Assert.Equal(lines, Lines(paragraph, natural - overflowInSpaces * space).Count);
    }

    [Theory]
    [InlineData(0.9995, 1)]
    [InlineData(0.997, 2)]
    public void Line_MayRunAThousandthPastItsWidth(double shareOfNaturalWidth, int lines)
    {
        const string text = "aaaa bbbb cccc dddd eeee";

        Assert.Equal(lines, Lines(ParagraphOf(text), Measure(text).Natural * shareOfNaturalWidth).Count);
    }
}
