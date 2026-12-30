using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter.Tests;

public class WordLayoutTests
{
    const string Namespaces =
        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
        + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        + "xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:w10=\"urn:schemas-microsoft-com:office:word\" "
        + "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" "
        + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        + "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" "
        + "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" "
        + "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"";

    const string ModernMode =
        "<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat>";

    const string Borders =
        "<w:tblBorders><w:top w:val=\"single\" w:sz=\"8\"/><w:left w:val=\"single\" w:sz=\"8\"/><w:bottom w:val=\"single\" w:sz=\"8\"/>"
        + "<w:right w:val=\"single\" w:sz=\"8\"/><w:insideH w:val=\"single\" w:sz=\"8\"/><w:insideV w:val=\"single\" w:sz=\"8\"/></w:tblBorders>";

    static byte[] Docx(string body, string? styles = null, string? settings = null, string? numbering = null, string? header = null) =>
        TestDocx.Build(main =>
        {
            main.Document = new W.Document($"<w:document {Namespaces}><w:body>{body}</w:body></w:document>");
            main.AddImagePart(ImagePartType.Png, "rIdImage").FeedData(new MemoryStream(TestImages.Png));
            if (styles != null)
                main.AddNewPart<StyleDefinitionsPart>().Styles = new W.Styles($"<w:styles {Namespaces}>{styles}</w:styles>");
            if (settings != null)
                main.AddNewPart<DocumentSettingsPart>().Settings = new W.Settings($"<w:settings {Namespaces}>{settings}</w:settings>");
            if (numbering != null)
                main.AddNewPart<NumberingDefinitionsPart>().Numbering = new W.Numbering($"<w:numbering {Namespaces}>{numbering}</w:numbering>");
            if (header != null)
            {
                var part = main.AddNewPart<HeaderPart>("rIdHeader");
                part.Header = new W.Header($"<w:hdr {Namespaces}>{header}</w:hdr>");
                part.AddImagePart(ImagePartType.Png, "rIdImage").FeedData(new MemoryStream(TestImages.Png));
            }
        });

    static Section Model(byte[] docx)
    {
        using var word = WordprocessingDocument.Open(new MemoryStream(docx), false);
        using var images = new ImageStore();
        return WordDocumentBuilder.Build(word, images).Sections[0];
    }

    static string P(string text, string properties = "", string runProperties = "") =>
        $"<w:p><w:pPr>{properties}</w:pPr><w:r><w:rPr>{runProperties}</w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    static string Table(string properties, params string[] rows) =>
        $"<w:tbl><w:tblPr>{properties}</w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>{string.Concat(rows)}</w:tbl>";

    static string Row(string cellContent, string rowProperties = "", string cellProperties = "") =>
        $"<w:tr><w:trPr>{rowProperties}</w:trPr><w:tc><w:tcPr>{cellProperties}</w:tcPr>{cellContent}</w:tc></w:tr>";

    static string Picture(string position, string attributes = "", string crop = "") =>
        $"<w:r><w:drawing><wp:anchor {attributes}><wp:simplePos x=\"0\" y=\"0\"/>{position}<wp:extent cx=\"635000\" cy=\"635000\"/>"
        + "<wp:wrapNone/><wp:docPr id=\"1\" name=\"p\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
        + $"<pic:pic><pic:nvPicPr><pic:cNvPr id=\"1\" name=\"p\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rIdImage\"/>{crop}"
        + "<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"635000\" cy=\"635000\"/></a:xfrm>"
        + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";

    static string Offsets(string horizontal, long x, string vertical, long y) =>
        $"<wp:positionH relativeFrom=\"{horizontal}\"><wp:posOffset>{x}</wp:posOffset></wp:positionH>"
        + $"<wp:positionV relativeFrom=\"{vertical}\"><wp:posOffset>{y}</wp:posOffset></wp:positionV>";

    static TextRun FirstRun(Block block) => ((Paragraph)block).Inlines.OfType<TextRun>().First();

    [Fact]
    public void DerivedStyle_KeepsWhatItsBaseStyleSets()
    {
        var section = Model(Docx(P("text", "<w:pStyle w:val=\"Derived\"/>"), styles:
            "<w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:rPr><w:i/><w:sz w:val=\"30\"/></w:rPr></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Derived\"><w:basedOn w:val=\"Base\"/><w:rPr><w:b/></w:rPr></w:style>"));

        var style = FirstRun(section.Blocks[0]).Style;

        Assert.Equal((15.0, true, true), (style.Size, style.Bold, style.Italic));
    }

    [Fact]
    public void ParagraphWithoutAStyle_UsesTheDefaultParagraphStyle()
    {
        var section = Model(Docx(P("text"), styles:
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Standard\"><w:rPr><w:sz w:val=\"30\"/></w:rPr></w:style>"));

        Assert.Equal(15, FirstRun(section.Blocks[0]).Style.Size);
    }

    [Fact]
    public void EmptyParagraph_TakesTheSizeOfItsMark()
    {
        var section = Model(Docx("<w:p><w:pPr><w:rPr><w:sz w:val=\"48\"/></w:rPr></w:pPr></w:p>"));

        Assert.Equal(24, ((Paragraph)section.Blocks[0]).DefaultStyle.Size);
    }

    [Fact]
    public void DirectIndent_KeepsTheHangingIndentOfTheStyle()
    {
        var section = Model(Docx(P("text", "<w:pStyle w:val=\"Hang\"/><w:ind w:left=\"1440\"/>"), styles:
            "<w:style w:type=\"paragraph\" w:styleId=\"Hang\"><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr></w:style>"));

        var paragraph = (Paragraph)section.Blocks[0];

        Assert.Equal((72.0, -18.0), (paragraph.LeftIndent, paragraph.FirstLineIndent));
    }

    [Fact]
    public void ListItem_TakesIndentAndNumberStyleFromItsLevel()
    {
        var section = Model(Docx(P("item", "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>"), numbering:
            "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/>"
            + "<w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr><w:rPr><w:sz w:val=\"16\"/></w:rPr></w:lvl></w:abstractNum>"
            + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>"));

        var paragraph = (Paragraph)section.Blocks[0];

        Assert.Equal((36.0, -18.0), (paragraph.LeftIndent, paragraph.FirstLineIndent));
        Assert.Equal(("1.", 8.0), (FirstRun(paragraph).Text, FirstRun(paragraph).Style.Size));
        Assert.IsType<TabInline>(paragraph.Inlines[1]);
        Assert.Contains(paragraph.TabStops!, stop => stop.Position == 36);
    }

    [Fact]
    public void TabStops_AreMeasuredFromTheMargin()
    {
        var pdf = Converters.DocxToPdfBytes(Docx(
            "<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"2880\"/></w:tabs><w:ind w:left=\"720\"/></w:pPr><w:r><w:tab/><w:t>x</w:t></w:r></w:p>"
            + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\"/></w:sectPr>"));

        Assert.Equal(72 + 144, PdfProbe.Texts(pdf)[0].X, 0);
    }

    [Fact]
    public void JustifiedLineEndingInABreak_IsStretchedUnlessTheDocumentSaysOtherwise()
    {
        var stretched = (Paragraph)Model(Docx(P("text"))).Blocks[0];
        var ragged = (Paragraph)Model(Docx(P("text"), settings: "<w:compat><w:doNotExpandShiftReturn/></w:compat>")).Blocks[0];

        Assert.True(stretched.JustifiesLineBreaks);
        Assert.False(ragged.JustifiesLineBreaks);
    }

    [Theory]
    [InlineData(20, 80)]
    [InlineData(80, 20)]
    public void SpacesAtTheEndOfALine_CountTowardsItsHeight(int textSize, int spaceSize)
    {
        double Gap(int size)
        {
            var texts = PdfProbe.Texts(Converters.DocxToPdfBytes(Docx(
                $"<w:p><w:r><w:rPr><w:sz w:val=\"{textSize}\"/></w:rPr><w:t>first</w:t></w:r>"
                + $"<w:r><w:rPr><w:sz w:val=\"{size}\"/></w:rPr><w:t xml:space=\"preserve\">   </w:t></w:r></w:p>"
                + P("second", runProperties: $"<w:sz w:val=\"{textSize}\"/>"))));
            return texts[0].Y - texts[1].Y;
        }

        Assert.Equal(spaceSize > textSize, Gap(spaceSize) > Gap(textSize) + 5);
    }

    [Fact]
    public void TableBorders_TakeRoomBetweenTheRows()
    {
        var section = Model(Docx(Table(Borders,
            Row(P("a"), "<w:trHeight w:val=\"400\"/>"),
            Row(P("b"), "<w:trHeight w:val=\"400\" w:hRule=\"exact\"/>"))));

        var table = (Table)section.Blocks[0];

        Assert.Equal((0.5, 0.5), (table.SpaceBefore, table.SpaceAfter));
        Assert.Equal((21.0, 20.0), (table.Rows[0].MinHeight!.Value, table.Rows[1].MinHeight!.Value));
        Assert.Equal((0.5, 0.5), (table.Rows[0].Cells[0]!.ExtraPaddingTop, table.Rows[0].Cells[0]!.ExtraPaddingBottom));
    }

    [Fact]
    public void TableWithoutBorders_DrawsNoLines()
    {
        var docx = Docx(Table("", Row(P("a")), Row(P("b"))));

        Assert.Equal(0, ((Table)Model(docx).Blocks[0]).SpaceBefore);
        Assert.Empty(PdfProbe.Lines(Converters.DocxToPdfBytes(docx)));
    }

    [Fact]
    public void CellMargins_ReplaceThoseOfTheTableEdgeByEdge()
    {
        var section = Model(Docx(Table("", Row(P("a"), cellProperties:
            "<w:tcMar><w:top w:w=\"200\" w:type=\"dxa\"/><w:left w:w=\"0\" w:type=\"dxa\"/></w:tcMar>"))));

        var cell = ((Table)section.Blocks[0]).Rows[0].Cells[0]!;

        Assert.Equal((10.0, 0.0, null, null), (cell.PaddingTop, cell.PaddingLeft, cell.PaddingRight, cell.PaddingBottom));
    }

    [Fact]
    public void TableIndent_ReachesTheCellTextInOlderDocuments()
    {
        var table = Table("<w:tblInd w:w=\"400\" w:type=\"dxa\"/>", Row(P("a")));

        var modern = (Table)Model(Docx(table, settings: ModernMode)).Blocks[0];
        var older = (Table)Model(Docx(table)).Blocks[0];

        Assert.Equal(20, modern.LeftIndent, 3);
        Assert.Equal(20 - modern.PaddingLeft, older.LeftIndent, 3);
        Assert.True(modern.PaddingLeft > 0);
    }

    [Fact]
    public void TableStyle_SetsTheSpacingOfParagraphsInItsCells()
    {
        var section = Model(Docx(Table("<w:tblStyle w:val=\"Tight\"/>", Row(P("in"))) + P("out"), styles:
            "<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after=\"200\"/></w:pPr></w:pPrDefault></w:docDefaults>"
            + "<w:style w:type=\"table\" w:styleId=\"Tight\"><w:pPr><w:spacing w:after=\"0\"/></w:pPr></w:style>"));

        var inside = (Paragraph)((Table)section.Blocks[0]).Rows[0].Cells[0]!.Blocks[0];

        Assert.Equal((0.0, 10.0), (inside.SpaceAfter, ((Paragraph)section.Blocks[1]).SpaceAfter));
    }

    [Fact]
    public void AnchoredPictureInACell_FloatsFromTheTopOfItsParagraph()
    {
        var section = Model(Docx(Table("", Row(
            $"<w:p><w:r><w:t>label</w:t></w:r>{Picture(Offsets("column", 127000, "paragraph", 254000))}</w:p>"))));

        var blocks = ((Table)section.Blocks[0]).Rows[0].Cells[0]!.Blocks;

        var picture = Assert.IsType<FloatingImage>(blocks[0]);
        Assert.Equal((10.0, 20.0), (picture.Left, picture.Top));
        Assert.Equal("label", FirstRun(blocks[1]).Text);
    }

    [Fact]
    public void BodyText_StartsBelowAHeaderTallerThanTheTopMargin()
    {
        var pdf = Converters.DocxToPdfBytes(Docx(
            P("body") + "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rIdHeader\"/><w:pgSz w:w=\"12240\" w:h=\"15840\"/>"
            + "<w:pgMar w:top=\"720\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"360\" w:footer=\"360\"/></w:sectPr>",
            header: P("one") + P("two") + P("three") + P("four") + P("five")));

        var texts = PdfProbe.Texts(pdf);

        Assert.True(texts.Single(text => text.Content == "body").Y < texts.Single(text => text.Content == "five").Y);
    }

    [Fact]
    public void HeaderPictureBehindTheText_IsPlacedAtItsAnchor()
    {
        var section = Model(Docx(
            P("body") + "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rIdHeader\"/><w:pgSz w:w=\"12240\" w:h=\"15840\"/>"
            + "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\"/></w:sectPr>",
            header: $"<w:p>{Picture(Offsets("column", -914400, "paragraph", -127000), "behindDoc=\"1\"")}</w:p>"));

        var art = section.Backgrounds.Single();

        Assert.Equal((0.0, 26.0), (art.Left, art.Top));
    }

    [Fact]
    public void CropReachingPastThePicture_KeepsItsFrame()
    {
        using var source = ImageSource.Create(TestImages.Png, cropTop: -50000, cropBottom: 50000)!;

        var rectangle = source.SourceRect!.Value;

        Assert.Equal((-1f, 1f), (rectangle.Top, rectangle.Bottom));
    }

    [Fact]
    public void RectangleShape_IsDrawnAsABox()
    {
        var section = Model(Docx(
            $"<w:p><w:r><w:drawing><wp:anchor><wp:simplePos x=\"0\" y=\"0\"/>{Offsets("page", 127000, "page", 254000)}"
            + "<wp:extent cx=\"1270000\" cy=\"635000\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"r\"/><a:graphic>"
            + "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/><wps:spPr>"
            + "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1270000\" cy=\"635000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>"
            + "<a:noFill/><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln></wps:spPr><wps:bodyPr/></wps:wsp>"
            + "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"));

        var box = section.Blocks.OfType<FloatingShape>().Single();

        Assert.Equal((10.0, 20.0, 100.0, 50.0, 1.0), (box.Left, box.Top, box.Width, box.Height, box.Outline!.Value.Width));
    }

    [Fact]
    public void PositionedTextBox_IsPlacedWhereItSaysAndKeepsTheTextBelowClear()
    {
        var docx = Docx(
            "<w:p><w:r><w:pict><v:shape style=\"position:absolute;margin-left:50pt;margin-top:10pt;width:200pt;height:40pt;"
            + "mso-position-horizontal-relative:page\" filled=\"f\" stroked=\"f\"><v:textbox inset=\"0,0,0,0\"><w:txbxContent>"
            + P("Boxed") + "</w:txbxContent></v:textbox><w10:wrap type=\"topAndBottom\"/></v:shape></w:pict></w:r></w:p>" + P("After"));

        var frame = Assert.IsType<FloatingFrame>(Model(docx).Blocks[0]);
        var texts = PdfProbe.Texts(Converters.DocxToPdfBytes(docx));
        var (boxed, after) = (texts.Single(text => text.Content == "Boxed"), texts.Single(text => text.Content == "After"));

        Assert.Equal((50.0, 10.0, 200.0, 40.0), (frame.Left, frame.Top, frame.Width, frame.Height));
        Assert.Equal((RelativeHorizontal.Page, true, null, null), (frame.RelativeHorizontal, frame.ReservesSpace, frame.Fill, frame.Outline));
        Assert.Equal(50, boxed.X, 0);
        Assert.True(after.Y < boxed.Y - 25);
    }

    [Fact]
    public void TextFlowsBesideAPositionedTextBoxThatLetsIt()
    {
        var texts = PdfProbe.Texts(Converters.DocxToPdfBytes(Docx(
            "<w:p><w:r><w:pict><v:shape style=\"position:absolute;margin-left:0;margin-top:0;width:200pt;height:60pt\" filled=\"f\" "
            + "stroked=\"f\"><v:textbox inset=\"0,0,0,0\"><w:txbxContent>" + P("Boxed") + "</w:txbxContent></v:textbox>"
            + "<w10:wrap type=\"square\"/></v:shape></w:pict></w:r></w:p>" + P("After"))));

        var (boxed, after) = (texts.Single(text => text.Content == "Boxed"), texts.Single(text => text.Content == "After"));

        Assert.True(after.X >= boxed.X + 200);
    }

    [Fact]
    public void GroupedTextBox_IsPlacedThroughTheUnitsOfItsGroup()
    {
        var section = Model(Docx(
            "<w:p><w:r><w:pict><v:group style=\"position:absolute;margin-left:10pt;margin-top:0;width:100pt;height:50pt\" "
            + "coordorigin=\"0,0\" coordsize=\"1000,500\"><v:shape style=\"position:absolute;left:500;top:250;width:500;height:250\" "
            + "fillcolor=\"#404040\"><v:textbox><w:txbxContent>" + P("Boxed") + "</w:txbxContent></v:textbox></v:shape></v:group>"
            + "</w:pict></w:r></w:p>"));

        var frame = section.Blocks.OfType<FloatingFrame>().Single();

        Assert.Equal((60.0, 25.0, 50.0, 25.0), (frame.Left, frame.Top, frame.Width, frame.Height));
        Assert.NotNull(frame.Fill);
        Assert.NotNull(frame.Outline);
    }

    const string DecimalList =
        "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/>"
        + "<w:pStyle w:val=\"Numbered\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>";

    static string Numbered(string text, int list = 1) =>
        P(text, $"<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{list}\"/></w:numPr>");

    static string InlinePicture() =>
        "<w:drawing><wp:inline><wp:extent cx=\"635000\" cy=\"635000\"/><wp:docPr id=\"1\" name=\"p\"/><a:graphic>"
        + "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"1\" name=\"p\"/>"
        + "<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rIdImage\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
        + "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"635000\" cy=\"635000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>"
        + "</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>";

    static string SectionWithHeader(string type, string extra = "") =>
        $"<w:sectPr><w:headerReference w:type=\"{type}\" r:id=\"rIdHeader\"/><w:pgSz w:w=\"12240\" w:h=\"15840\"/>{extra}</w:sectPr>";

    static List<Block> FirstCell(Section section) => ((Table)section.Blocks[0]).Rows[0].Cells[0]!.Blocks;

    [Fact]
    public void TableInsideACell_IsKept()
    {
        var section = Model(Docx(Table("", Row(Table("", Row(P("inner"))) + P("after")))));

        var inner = Assert.IsType<Table>(FirstCell(section)[0]);

        Assert.Equal("inner", FirstRun(inner.Rows[0].Cells[0]!.Blocks[0]).Text);
    }

    [Fact]
    public void ListItemInACell_GetsItsNumber()
    {
        var section = Model(Docx(Table("", Row(Numbered("first") + Numbered("second"))), numbering: DecimalList));

        Assert.Equal(["1.", "2."], FirstCell(section).Select(block => FirstRun(block).Text.Trim()));
    }

    [Fact]
    public void ListZero_MeansNotNumbered()
    {
        var section = Model(Docx(Numbered("plain", list: 0), numbering: DecimalList));

        Assert.Equal("plain", FirstRun(section.Blocks[0]).Text);
    }

    [Fact]
    public void ListSetByTheParagraphStyle_NumbersTheParagraph()
    {
        var section = Model(Docx(P("styled", "<w:pStyle w:val=\"Numbered\"/>"), numbering: DecimalList, styles:
            "<w:style w:type=\"paragraph\" w:styleId=\"Numbered\"><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>"));

        Assert.Equal("1.", FirstRun(section.Blocks[0]).Text.Trim());
    }

    [Fact]
    public void Header_KeepsItsTablesAndContentControls()
    {
        var section = Model(Docx(P("body") + SectionWithHeader("default"),
            header: $"<w:sdt><w:sdtContent>{P("controlled")}</w:sdtContent></w:sdt>" + Table("", Row(P("cell")))));

        var blocks = section.PrimaryHeader.Blocks;

        Assert.Equal("controlled", FirstRun(blocks[0]).Text);
        Assert.Contains(blocks, block => block is Table);
    }

    [Theory]
    [InlineData("", false)]
    [InlineData("<w:titlePg/>", true)]
    public void FirstPageHeader_IsUsedOnlyWhenTheSectionAsksForIt(string titlePage, bool expected)
    {
        var section = Model(Docx(P("body") + SectionWithHeader("first", titlePage), header: P("first page")));

        Assert.Equal(expected, section.DifferentFirstPage);
        Assert.False(section.FirstPageHeader.IsEmpty);
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("<w:evenAndOddHeaders/>", true)]
    public void EvenPageHeader_IsUsedOnlyWhenTheDocumentAsksForIt(string? settings, bool expected)
    {
        var section = Model(Docx(P("body") + SectionWithHeader("even"), settings: settings, header: P("even page")));

        Assert.Equal(expected, section.OddAndEvenPages);
    }

    [Fact]
    public void Hyperlink_KeepsTheFormattingOfItsRuns()
    {
        var section = Model(Docx(
            "<w:p><w:hyperlink w:anchor=\"target\"><w:r><w:rPr><w:b/></w:rPr><w:t>linked</w:t></w:r></w:hyperlink></w:p>"));

        var run = FirstRun(section.Blocks[0]);

        Assert.Equal(("linked", "#target", true), (run.Text, run.Url, run.Style.Bold));
    }

    [Fact]
    public void TwoPicturesInOneRun_AreEachDrawnOnce()
    {
        var section = Model(Docx($"<w:p><w:r>{InlinePicture()}{InlinePicture()}</w:r></w:p>"));

        Assert.Equal(2, ((Paragraph)section.Blocks[0]).Inlines.OfType<InlineImage>().Count());
    }

    [Fact]
    public void VmlPicture_IsDrawnAtItsStatedSize()
    {
        var section = Model(Docx(
            "<w:p><w:r><w:pict><v:shape style=\"width:50pt;height:25pt\"><v:imagedata r:id=\"rIdImage\"/></v:shape></w:pict></w:r></w:p>"));

        var picture = ((Paragraph)section.Blocks[0]).Inlines.OfType<InlineImage>().Single();

        Assert.Equal((50.0, 25.0), (picture.Width, picture.Height));
    }

    [Fact]
    public void PageBreakAfterText_EndsThePageInsideTheParagraph()
    {
        var section = Model(Docx(
            "<w:p><w:r><w:t>before</w:t></w:r><w:r><w:br w:type=\"page\"/></w:r><w:r><w:t>after</w:t></w:r></w:p>"));

        var paragraph = (Paragraph)section.Blocks[0];

        Assert.False(paragraph.PageBreakBefore);
        Assert.True(paragraph.Inlines.OfType<LineBreakInline>().Single().EndsPage);
    }

    [Fact]
    public void SpacesBetweenWords_AreWrittenToThePdf()
    {
        using var document = UglyToad.PdfPig.PdfDocument.Open(Converters.DocxToPdfBytes(Docx(P("two words"))));

        Assert.Contains(document.GetPage(1).Letters, letter => letter.Value == " ");
    }

    [Theory]
    [InlineData("<w:sz w:val=\"28\"/>", false, false)]
    [InlineData("<w:kern w:val=\"28\"/><w:sz w:val=\"28\"/>", true, false)]
    [InlineData("<w:kern w:val=\"40\"/><w:sz w:val=\"28\"/>", false, false)]
    [InlineData("<w:sz w:val=\"28\"/><w14:ligatures w14:val=\"standard\"/>", false, true)]
    [InlineData("<w:sz w:val=\"28\"/><w14:ligatures w14:val=\"none\"/>", false, false)]
    public void KerningAndLigatures_AreUsedOnlyWhereTheRunAsks(string runProperties, bool kerning, bool ligatures)
    {
        var style = FirstRun(Model(Docx(P("text", runProperties: runProperties))).Blocks[0]).Style;

        Assert.Equal((kerning, ligatures), (style.Kerning, style.Ligatures));
    }

    [Theory]
    [InlineData(ModernMode, true)]
    [InlineData("", false)]
    public void JustifiedLines_NarrowTheirSpacesOnlyInDocumentsMadeForWord2013OrLater(string settings, bool expected)
    {
        var section = Model(Docx(P("text", "<w:jc w:val=\"both\"/>"), settings: settings));

        Assert.Equal(expected, ((Paragraph)section.Blocks[0]).NarrowsSpacesToFit);
    }

    [Theory]
    [InlineData("<w:tblLook w:firstColumn=\"1\"/>", true)]
    [InlineData("<w:tblLook w:firstColumn=\"0\"/>", false)]
    public void FirstColumnStyle_FollowsTheLookOfTheTable(string look, bool expected)
    {
        var section = Model(Docx(Table("<w:tblStyle w:val=\"Lined\"/>" + look, Row(P("cell"))), styles:
            "<w:style w:type=\"table\" w:styleId=\"Lined\"><w:tblStylePr w:type=\"firstCol\"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>"));

        Assert.Equal(expected, FirstRun(FirstCell(section)[0]).Style.Bold);
    }
}
