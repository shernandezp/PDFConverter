using PDFConverter.Layout;
using SkiaSharp;
using Xunit;
using static PDFConverter.Tests.TestLayout;

namespace PDFConverter.Tests;

public class LayoutEngineTests
{
    static LayoutEngineTests() => OpenXmlHelpers.EnsureFontResolverInitialized();

    static string TextOf(IEnumerable<DrawOp> ops) =>
        string.Join(" ", Flatten(ops).OfType<TextOp>().Select(op => op.Text).Where(text => !string.IsNullOrWhiteSpace(text)));

    [Fact]
    public void Layout_LongText_WrapsWithinTheAvailableWidth()
    {
        var text = string.Join(" ", Enumerable.Repeat("lorem ipsum dolor", 20));
        var layout = TextLayout.Layout(ParagraphOf(text), 200, Measurer(), _ => string.Empty);

        Assert.True(layout.Count > 3);
        Assert.All(layout, line => Assert.True(line.Width <= 200.01, $"line width {line.Width}"));
    }

    [Fact]
    public void Layout_WordWiderThanTheLine_IsBrokenAcrossLines()
    {
        var word = new string('x', 80);
        var layout = TextLayout.Layout(ParagraphOf(word), 100, Measurer(), _ => string.Empty);

        Assert.True(layout.Count > 1);
        Assert.Equal(word, string.Concat(layout.SelectMany(l => l.Items).Select(i => i.Text)));
        Assert.All(layout, line => Assert.True(line.Width <= 100.01));
    }

    [Fact]
    public void Layout_Justified_StretchesAllButTheLastLine()
    {
        var text = string.Join(" ", Enumerable.Repeat("word", 60));
        var layout = TextLayout.Layout(ParagraphOf(text, alignment: ParagraphAlignment.Justify), 150, Measurer(), _ => string.Empty);

        Assert.True(layout.Count > 2);
        foreach (var line in layout.Take(layout.Count - 1))
            Assert.Equal(150, line.Width, 0.01);
        Assert.True(layout[^1].Width < 150);
    }

    [Fact]
    public void Layout_TabStop_MovesTheFollowingTextToTheStop()
    {
        var paragraph = new Paragraph { DefaultStyle = Style, TabStops = [new TabStop(100)] };
        paragraph.Add(new TextRun("a", Style)).Add(new TabInline()).Add(new TextRun("b", Style));

        var line = Assert.Single(TextLayout.Layout(paragraph, 300, Measurer(), _ => string.Empty));
        var b = line.Items.Last(i => i.Kind == ItemKind.Text);
        Assert.Equal(100, b.X, 0.01);
    }

    [Fact]
    public void Layout_LeadingSpacesAtParagraphStart_AreKept()
    {
        var layout = TextLayout.Layout(ParagraphOf("   indented"), 300, Measurer(), _ => string.Empty);

        var first = layout[0].Items[0];
        Assert.Equal(ItemKind.Space, first.Kind);
        Assert.True(layout[0].Items[1].X > 0);
    }

    [Fact]
    public void Layout_EmptyParagraph_HasOneLineWithFontHeight()
    {
        var layout = TextLayout.Layout(new Paragraph { DefaultStyle = Style }, 300, Measurer(), _ => string.Empty);

        var line = Assert.Single(layout);
        Assert.InRange(line.Height, 10, 14);
    }

    [Fact]
    public void Engine_ManyParagraphs_PaginateAndNumberPagesInTheFooter()
    {
        var document = new Document();
        var section = document.AddSection();
        section.PageHeight = 300;
        for (var i = 0; i < 40; i++) section.Blocks.Add(ParagraphOf($"Paragraph {i}"));

        var footer = new Paragraph { DefaultStyle = Style };
        footer.Add(new FieldRun(FieldKind.Page, Style)).Add(new TextRun("/", Style)).Add(new FieldRun(FieldKind.NumPages, Style));
        section.PrimaryFooter.Blocks.Add(footer);

        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);

        Assert.True(pages.Count > 2);
        Assert.Equal($"2 / {pages.Count}", TextOf(pages[1].HeadersAndFooters));
        Assert.StartsWith("Paragraph 0 ", TextOf(pages[0].Body));
        Assert.DoesNotContain("Paragraph 0 ", TextOf(pages[1].Body));
    }

    [Fact]
    public void Engine_SpaceBefore_IsDroppedAtANaturalPageTopButKeptAtTheStart()
    {
        var document = new Document();
        var section = document.AddSection();
        section.PageHeight = 200;
        section.TopMargin = section.BottomMargin = 20;
        for (var i = 0; i < 30; i++)
        {
            var paragraph = ParagraphOf($"p{i}");
            paragraph.SpaceBefore = 30;
            section.Blocks.Add(paragraph);
        }

        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);

        var firstOnPage1 = Flatten(pages[0].Body).OfType<TextOp>().First();
        var firstOnPage2 = Flatten(pages[1].Body).OfType<TextOp>().First();
        Assert.True(firstOnPage1.Baseline > 20 + 30, $"baseline {firstOnPage1.Baseline}");
        Assert.True(firstOnPage2.Baseline < 20 + 30, $"baseline {firstOnPage2.Baseline}");
    }

    static Table TallTable(Section section, int rows, double rowHeight)
    {
        var table = section.AddTable();
        table.ColumnWidths.Add(200);
        for (var i = 0; i < rows; i++) table.AddRow().MinHeight = rowHeight;
        return table;
    }

    [Fact]
    public void Engine_FloatOverAPageBreak_ContinuesOnTheNextPageCutToEachPagesRows()
    {
        var document = new Document();
        var section = document.AddSection();
        section.PageHeight = 300;
        section.TopMargin = section.BottomMargin = 50;
        var table = TallTable(section, 20, 20);
        table.Floats.Add(new TableFloat(8, 0, 100, [new RowShape(0, 0, 50, 100, 0, 0, SKColors.Red, null)]));

        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);

        var first = Assert.Single(pages[0].Body.OfType<ClipOp>());
        var second = Assert.Single(pages[1].Body.OfType<ClipOp>());
        Assert.Equal(50 + 8 * 20, Assert.IsType<ShapeOp>(Assert.Single(first.Children)).Y, 0.01);
        Assert.Equal(250, first.Y + first.Height, 0.01);
        Assert.Equal(50 - 2 * 20, Assert.IsType<ShapeOp>(Assert.Single(second.Children)).Y, 0.01);
        Assert.Equal(50, second.Y, 0.01);
    }

    [Theory]
    [InlineData(101, 2)]
    [InlineData(40, 1)]
    public void Engine_FitPagesTall_ShrinksUntilTheRowsTakeNoMorePages(int rows, int pagesTall)
    {
        var document = new Document();
        var section = document.AddSection();
        section.PageHeight = 300;
        var table = TallTable(section, rows, 20);
        table.FitPagesTall = pagesTall;
        table.FitScales = Enumerable.Range(0, 91).Select(i => (100 - i) / 100.0).ToList();

        Assert.Equal(pagesTall, new LayoutEngine(FontRegistry.Current).Layout(document).Count);
    }

    [Fact]
    public void Engine_VeryLargeFirstPageNumber_IsPrintedWithoutBuildingThatManyPages()
    {
        var document = new Document();
        var section = document.AddSection();
        section.FirstPageNumber = 2_000_000_000;
        section.Blocks.Add(ParagraphOf("body"));
        var footer = new Paragraph { DefaultStyle = Style };
        footer.Add(new FieldRun(FieldKind.Page, Style));
        section.PrimaryFooter.Blocks.Add(footer);

        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);

        Assert.Equal("2000000000", TextOf(pages[0].HeadersAndFooters));
    }

    [Fact]
    public void Engine_HeaderRow_IsRepeatedOnEveryPage()
    {
        var document = new Document();
        var section = document.AddSection();
        section.PageHeight = 250;

        var table = section.AddTable();
        table.ColumnWidths.Add(200);
        var header = table.AddRow();
        header.IsHeader = true;
        header.Cell(0).Blocks.Add(ParagraphOf("HEADER"));
        for (var i = 0; i < 30; i++) table.AddRow().Cell(0).Blocks.Add(ParagraphOf($"row {i}"));

        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);

        Assert.True(pages.Count > 1);
        foreach (var page in pages)
            Assert.Equal("HEADER", Flatten(page.Body).OfType<TextOp>().First().Text);
    }

    [Fact]
    public void Engine_ExactRowHeight_ClipsTheCellContent()
    {
        var document = new Document();
        var section = document.AddSection();
        var table = section.AddTable();
        table.ColumnWidths.Add(100);
        var row = table.AddRow();
        row.MinHeight = 8;
        row.ExactHeight = true;
        row.Cell(0).Blocks.Add(ParagraphOf("tall content that does not fit in eight points"));

        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);

        var clip = Assert.Single(pages[0].Body.OfType<ClipOp>());
        Assert.Equal(8, clip.Height, 0.01);
    }

    [Fact]
    public void Engine_RowSpan_GrowsTheLastSpannedRowToFitTheContent()
    {
        var document = new Document();
        var section = document.AddSection();
        var table = section.AddTable();
        table.ColumnWidths.AddRange([100, 100]);
        var first = table.AddRow();
        first.Cell(0).RowSpan = 2;
        first.Cell(0).Blocks.Add(ParagraphOf(string.Join(" ", Enumerable.Repeat("spanning text", 12))));
        first.Cell(1).Blocks.Add(ParagraphOf("a"));
        var second = table.AddRow();
        second.Cell(1).Blocks.Add(ParagraphOf("b"));
        foreach (var cell in table.Rows.SelectMany(row => row.Cells).OfType<TableCell>())
            cell.Borders.Bottom = new BorderEdge(0.5, SKColors.Black);

        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);

        var spanningText = Flatten(pages[0].Body).OfType<TextOp>().Where(op => op.X < section.LeftMargin + 100).ToList();
        var lastBorder = pages[0].Body.OfType<LineOp>().Max(line => Math.Max(line.Y1, line.Y2));
        Assert.True(spanningText.Max(op => op.Baseline) <= lastBorder, "spanning content overflowed the table");
    }

    [Fact]
    public void Engine_BookmarkLink_WritesADestinationAndAnInternalLink()
    {
        var document = new Document();
        var section = document.AddSection();
        var target = new Paragraph { DefaultStyle = Style };
        target.Add(new BookmarkInline("top")).Add(new TextRun("Top", Style));
        section.Blocks.Add(target);
        var link = new Paragraph { DefaultStyle = Style };
        link.Add(new TextRun("go to top", Style, "#top"));
        section.Blocks.Add(link);

        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);
        Assert.Contains(pages[0].Body, op => op is DestinationOp { Name: "top" });
        Assert.Contains(pages[0].Body, op => op is LinkOp { Url: "#top" });

        using var output = new MemoryStream();
        SkiaPdfWriter.Write(pages, output, null);
        Assert.True(output.Length > 0);
    }

    [Fact]
    public void Engine_NoWrapParagraph_OverflowsInsteadOfBreaking()
    {
        var paragraph = ParagraphOf(string.Join(" ", Enumerable.Repeat("overflowing", 10)));
        paragraph.NoWrap = true;

        var layout = TextLayout.Layout(paragraph, 50, Measurer(), _ => string.Empty);

        var line = Assert.Single(layout);
        Assert.True(line.Width > 50);
    }

    [Fact]
    public void Engine_FontFallback_SplitsRunsByFace()
    {
        var paragraph = ParagraphOf("plain 😀 text");
        var line = Assert.Single(TextLayout.Layout(paragraph, 300, Measurer(), _ => string.Empty));

        var faces = line.Items.Where(i => i.Kind == ItemKind.Text).Select(i => i.Source!.Face.Family).Distinct().ToList();
        Assert.True(faces.Count >= 2, string.Join(", ", faces));
    }

    [Fact]
    public void Writer_SubsetsFontsWhenEmbedding()
    {
        var document = new Document();
        var section = document.AddSection();
        section.Blocks.Add(ParagraphOf("Hello"));
        var pages = new LayoutEngine(FontRegistry.Current).Layout(document);

        using var output = new MemoryStream();
        SkiaPdfWriter.Write(pages, output, null);

        Assert.InRange(output.Length, 1, 120_000);
        Assert.Equal(["Hello"], PdfProbe.Words(output.ToArray()));
        Assert.DoesNotMatch(@"/StemV 0(?![\d.])", System.Text.Encoding.Latin1.GetString(output.ToArray()));
    }

    [Fact]
    public void Layout_LetterAfterAJoiner_GoesBackToTheTextFont()
    {
        var layout = TextLayout.Layout(ParagraphOf("\U0001F468\u200DA"), 300, Measurer(), _ => string.Empty);

        var items = Assert.Single(layout).Items.Where(item => item.Kind == ItemKind.Text).ToList();
        Assert.Equal("A", items[^1].Text);
        Assert.DoesNotContain("Emoji", items[^1].Source!.Face.Family);
    }

    [Theory]
    [InlineData("\U0001F468\u200D\U0001F469\u200D\U0001F467")]
    [InlineData("\u2764\uFE0F\u200D\U0001F525")]
    public void Layout_EmojiSequence_StaysInOneRunOfTheEmojiFont(string sequence)
    {
        var layout = TextLayout.Layout(ParagraphOf(sequence), 300, Measurer(), _ => string.Empty);

        var item = Assert.Single(Assert.Single(layout).Items, item => item.Kind == ItemKind.Text);
        Assert.Equal(sequence, item.Text);
        Assert.Contains("Emoji", item.Source!.Face.Family);
    }

    [Fact]
    public void Writer_SubsetsOnlyTheDefaultInstanceOfAVariableFont()
    {
        using var stream = typeof(FontRegistry).Assembly.GetManifestResourceStream("PDFConverter.Fonts.NotoEmoji-Regular.ttf")!;
        using var regular = SKTypeface.FromStream(stream);
        var axis = regular.VariationDesignParameters[0];
        using var heavy = regular.Clone([new SKFontVariationPositionCoordinate { Axis = axis.Tag, Value = axis.Max }]);

        Assert.True(SkiaPdfWriter.AtDefaultInstance(regular));
        Assert.False(SkiaPdfWriter.AtDefaultInstance(heavy));
    }
}
