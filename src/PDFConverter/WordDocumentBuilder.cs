using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

internal static class WordDocumentBuilder
{
    const double MinimumBodyHeightPoints = 10;

    public static Document Build(WordprocessingDocument word, ImageStore images, Action<ConversionWarning>? warn = null)
    {
        var ctx = new WordRenderContext(word, images) { Warn = warn };
        var body = ctx.MainPart.Document?.Body
            ?? throw new InvalidOperationException("Document body not found");

        var properties = word.PackageProperties;
        var document = new Document
        {
            Title = properties.Title, Author = properties.Creator, Subject = properties.Subject, Keywords = properties.Keywords,
        };

        var elements = WordBlockRenderer.Flatten(body).ToList();
        var sectionBreaks = new Queue<W.SectionProperties?>(elements.OfType<W.Paragraph>()
            .Select(paragraph => paragraph.ParagraphProperties?.SectionProperties)
            .Where(sectionProperties => sectionProperties != null)
            .Append(body.Elements<W.SectionProperties>().LastOrDefault()));

        var sections = new SectionStarter(ctx, document);
        var (section, scope) = sections.Start(sectionBreaks.Dequeue());
        foreach (var element in elements)
        {
            WordBlockRenderer.RenderBlock(ctx, element, section.Blocks, scope);
            if (element is W.Paragraph { ParagraphProperties.SectionProperties: not null })
                (section, scope) = sections.Start(sectionBreaks.Dequeue());
        }
        return document;
    }

    // A section that references no header or footer of its own keeps those of the section before it.
    sealed class SectionStarter(WordRenderContext ctx, Document document)
    {
        W.SectionProperties? _headerSource;
        W.SectionProperties? _footerSource;

        public (Section Section, BlockScope Scope) Start(W.SectionProperties? sectionProperties)
        {
            if (sectionProperties?.Elements<W.HeaderReference>().Any() == true) _headerSource = sectionProperties;
            if (sectionProperties?.Elements<W.FooterReference>().Any() == true) _footerSource = sectionProperties;

            var section = document.AddSection();
            section.BodyClearsHeaders = true;
            section.DifferentFirstPage = WordHelpers.IsOn(sectionProperties?.GetFirstChild<W.TitlePage>()) == true;
            section.OddAndEvenPages = ctx.Styles.EvenAndOddHeaders;
            ApplyPageSetup(section, sectionProperties);

            foreach (var reference in _headerSource?.Elements<W.HeaderReference>() ?? [])
            {
                if (Part(ctx, reference) is HeaderPart { Header: { } header })
                    WordBlockRenderer.Render(ctx, header, Container(section, reference, isHeader: true).Blocks,
                        HeaderScope(ctx, section, header));
            }
            foreach (var reference in _footerSource?.Elements<W.FooterReference>() ?? [])
            {
                if (Part(ctx, reference) is FooterPart { Footer: { } footer })
                    WordBlockRenderer.Render(ctx, footer, Container(section, reference, isHeader: false).Blocks,
                        new BlockScope(section.ContentWidth) { TopLevelTables = true });
            }

            return (section, BodyScope(ctx, section));
        }
    }

    static OpenXmlPart? Part(WordRenderContext ctx, W.HeaderFooterReferenceType reference) =>
        reference.Id?.Value is { Length: > 0 } id && ctx.MainPart.TryGetPartById(id, out var part) ? part : null;

    static HeaderFooter Container(Section section, W.HeaderFooterReferenceType reference, bool isHeader)
    {
        var type = reference.Type?.Value;
        if (type == W.HeaderFooterValues.First) return isHeader ? section.FirstPageHeader : section.FirstPageFooter;
        if (type == W.HeaderFooterValues.Even) return isHeader ? section.EvenPageHeader : section.EvenPageFooter;
        return isHeader ? section.PrimaryHeader : section.PrimaryFooter;
    }

    static BlockScope BodyScope(WordRenderContext ctx, Section section) => new(section.ContentWidth)
    {
        TopLevelTables = true,
        Place = image =>
            image.IsPositionedAnchor ? ImagePlacement.Floating :
            image.IsBackground ? ImagePlacement.PageArt :
            ImagePlacement.Inline,
        CollectArt = (image, _) => CollectBackground(ctx, section, image),
    };

    static BlockScope HeaderScope(WordRenderContext ctx, Section section, W.Header header) => new(section.ContentWidth)
    {
        TopLevelTables = true,
        Inline = new InlineOptions(MaxImageWidthPoints: section.PageWidth),
        Place = image => IsPageArt(image, section) ? ImagePlacement.PageArt : ImagePlacement.Inline,
        CollectArt = (image, paragraph) =>
            CollectBackground(ctx, section, image, ArtPosition(section, image, paragraph == header.FirstChild)),
    };

    static void ApplyPageSetup(Section section, W.SectionProperties? sectionProperties)
    {
        var pageSize = sectionProperties?.GetFirstChild<W.PageSize>();
        if (pageSize?.Width is { HasValue: true } width) section.PageWidth = Units.TwipsToPoints(width.Value);
        if (pageSize?.Height is { HasValue: true } height) section.PageHeight = Units.TwipsToPoints(height.Value);

        var margin = sectionProperties?.GetFirstChild<W.PageMargin>();
        if (margin == null) return;

        if (margin.Top is { HasValue: true } top) section.TopMargin = Units.TwipsToPoints(top.Value);
        if (margin.Bottom is { HasValue: true } bottom) section.BottomMargin = Units.TwipsToPoints(bottom.Value);
        if (margin.Left is { HasValue: true } left) section.LeftMargin = Units.TwipsToPoints(left.Value);
        if (margin.Right is { HasValue: true } right) section.RightMargin = Units.TwipsToPoints(right.Value);
        if (margin.Header is { HasValue: true } header) section.HeaderDistance = Units.TwipsToPoints(header.Value);
        if (margin.Footer is { HasValue: true } footer) section.FooterDistance = Units.TwipsToPoints(footer.Value);
    }

    // A header picture behind the text, or one covering most of the page, is painted under everything.
    static bool IsPageArt(WordImage image, Section section)
    {
        if (image.IsBackground) return true;
        if (!image.IsAnchor || !image.ExtentCxEmu.HasValue || !image.ExtentCyEmu.HasValue) return false;
        return image.WidthPoints > section.PageWidth * LayoutDefaults.FullPageImageRatio
            && image.HeightPoints > section.PageHeight * LayoutDefaults.FullPageImageRatio;
    }

    static (double Left, double Top)? ArtPosition(Section section, WordImage image, bool atHeaderTop)
    {
        if (!image.IsPositionedAnchor) return null;
        double? top = WordBlockRenderer.VerticalAnchor(image.VerticalRelativeFrom) switch
        {
            RelativeVertical.Page => 0,
            RelativeVertical.Margin => section.TopMargin,
            _ => atHeaderTop ? section.HeaderDistance : null,
        };
        if (top == null) return null;

        var left = WordBlockRenderer.HorizontalAnchor(image.HorizontalRelativeFrom) == RelativeHorizontal.Page ? 0 : section.LeftMargin;
        return (left + Units.EmuToPoints(image.OffsetXEmu ?? 0), top.Value + Units.EmuToPoints(image.OffsetYEmu ?? 0));
    }

    static void CollectBackground(WordRenderContext ctx, Section section, WordImage image, (double Left, double Top)? position = null)
    {
        var source = ctx.MaterializeImage(image);
        if (source == null) return;
        if (section.Backgrounds.All(art => !ReferenceEquals(art.Image, source)))
            section.Backgrounds.Add(new PageArt(source, image.WidthPoints, image.HeightPoints, position?.Left ?? 0, position?.Top ?? 0));

        if (!image.ExtentCyEmu.HasValue || section.PageHeight <= 0) return;

        var height = image.HeightPoints;
        if (height / section.PageHeight >= LayoutDefaults.HeaderBandPageRatio) return;

        var available = Math.Max(0, section.PageHeight - section.TopMargin - section.BottomMargin - MinimumBodyHeightPoints);
        section.HeaderDistance = Math.Max(section.HeaderDistance, Math.Min(height, available));
    }
}
