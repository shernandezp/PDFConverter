using DocumentFormat.OpenXml;

namespace PDFConverter;

internal static class OpenXmlElementExtensions
{
    public static string? Attribute(this OpenXmlElement? element, string localName) =>
        element?.GetAttributes().FirstOrDefault(attribute => attribute.LocalName == localName).Value;

    public static long? LongAttribute(this OpenXmlElement? element, string localName) =>
        Units.TryParseLong(element.Attribute(localName), out var value) ? value : null;

    public static OpenXmlElement? Find(this OpenXmlElement? element, string localName) =>
        element?.Descendants().FirstOrDefault(descendant => descendant.LocalName == localName);
}
