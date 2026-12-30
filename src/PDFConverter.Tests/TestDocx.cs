using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter.Tests;

internal static class TestDocx
{
    public static byte[] Build(Action<MainDocumentPart> fill)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            fill(document.AddMainDocumentPart());
        return stream.ToArray();
    }

    public static byte[] Create(params OpenXmlElement[] body) => Create(_ => { }, body);

    public static byte[] Create(Action<MainDocumentPart> parts, params OpenXmlElement[] body) => Build(main =>
    {
        parts(main);
        main.Document = new W.Document(new W.Body(body));
    });

    public static WordprocessingDocument OpenEmpty(W.Styles? styles = null)
    {
        var document = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        var main = document.AddMainDocumentPart();
        main.Document = new W.Document(new W.Body());
        if (styles != null) main.AddNewPart<StyleDefinitionsPart>().Styles = styles;
        return document;
    }

    public static W.Paragraph TextParagraph(string text) => new(new W.Run(new W.Text(text)));

    public static W.SectionProperties LetterSection() => new(new W.PageSize { Width = 12240, Height = 15840 });
}
