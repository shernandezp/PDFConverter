using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;

namespace PDFConverter;

/// <summary>Converter for DOCX files to PDF.</summary>
public static class DocxConverter
{
    /// <summary>Convert a DOCX file to PDF at the specified path.</summary>
    public static void DocxToPdf(string docxPath, string pdfPath) => DocxToPdf(docxPath, pdfPath, null);

    /// <summary>Convert a DOCX stream to PDF at the specified path. The stream is left open.</summary>
    public static void DocxToPdf(Stream docxStream, string pdfPath) => DocxToPdf(docxStream, pdfPath, null);

    /// <summary>Convert DOCX bytes to PDF at the specified path.</summary>
    public static void DocxToPdf(byte[] docxBytes, string pdfPath) => DocxToPdf(docxBytes, pdfPath, null);

    /// <summary>Convert DOCX bytes to PDF and return the PDF bytes.</summary>
    public static byte[] DocxToPdfBytes(byte[] docxBytes) => DocxToPdfBytes(docxBytes, null);

    /// <summary>Convert a DOCX stream to PDF and return the PDF bytes. The stream is left open.</summary>
    public static byte[] DocxToPdfBytes(Stream docxStream) => DocxToPdfBytes(docxStream, null);

    public static void DocxToPdf(string docxPath, string pdfPath, ConversionOptions? options)
    {
        using var word = WordprocessingDocument.Open(docxPath, false);
        Render(word, () => File.Create(pdfPath), options);
    }

    public static void DocxToPdf(Stream docxStream, string pdfPath, ConversionOptions? options)
    {
        ArgumentNullException.ThrowIfNull(docxStream);
        DocxToPdf(docxStream.ReadToEnd(), pdfPath, options);
    }

    public static void DocxToPdf(byte[] docxBytes, string pdfPath, ConversionOptions? options)
    {
        using var buffer = new MemoryStream(docxBytes);
        using var word = WordprocessingDocument.Open(buffer, false);
        Render(word, () => File.Create(pdfPath), options);
    }

    public static byte[] DocxToPdfBytes(byte[] docxBytes, ConversionOptions? options)
    {
        using var buffer = new MemoryStream(docxBytes);
        using var word = WordprocessingDocument.Open(buffer, false);
        var output = new MemoryStream();
        Render(word, () => output, options);
        return output.ToArray();
    }

    public static byte[] DocxToPdfBytes(Stream docxStream, ConversionOptions? options)
    {
        ArgumentNullException.ThrowIfNull(docxStream);
        return DocxToPdfBytes(docxStream.ReadToEnd(), options);
    }

    static void Render(WordprocessingDocument word, Func<Stream> openOutputOnceLaidOut, ConversionOptions? options)
    {
        options ??= ConversionOptions.Default;
        OpenXmlHelpers.EnsureFontResolverInitialized();
        using var images = new ImageStore();
        var document = WordDocumentBuilder.Build(word, images, options.Warning);
        using var engine = new LayoutEngine(FontRegistry.Current, options.Warning);
        var pages = engine.Layout(document);

        using var output = openOutputOnceLaidOut();
        SkiaPdfWriter.Write(pages, output, document, options.Timestamp?.UtcDateTime);
    }
}
