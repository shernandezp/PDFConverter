using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;

namespace PDFConverter;

internal static class ThemeColors
{
    const int FirstAccent = 4;
    const int AccentCount = 6;

    static readonly string[] Names =
        ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

    /// <summary>The Office theme, in the order of the theme part.</summary>
    public static readonly IReadOnlyList<string> Office =
    [
        "000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72",
    ];

    /// <summary>The colours of a scheme as RRGGBB, in the order of the theme part.</summary>
    public static IReadOnlyList<string> Read(A.ColorScheme scheme) => Names.Select((name, i) =>
    {
        var color = scheme.Elements().FirstOrDefault(element => element.LocalName == name);
        return color?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value
            ?? color?.GetFirstChild<A.SystemColor>()?.LastColor?.Value
            ?? Office[i];
    }).ToList();

    /// <summary>The colour held by a DrawingML element such as a:solidFill or a:lnRef, as RRGGBB.</summary>
    public static string? Resolve(OpenXmlElement container, IReadOnlyList<string> colors)
    {
        var literal = container.GetFirstChild<A.RgbColorModelHex>();
        if (literal?.Val?.Value is { } rgb) return ColorUtils.Shade(rgb, literal);

        var scheme = container.GetFirstChild<A.SchemeColor>();
        var name = scheme?.Val?.InnerText switch
        {
            "tx1" => "dk1",
            "bg1" => "lt1",
            "tx2" => "dk2",
            "bg2" => "lt2",
            var other => other,
        };
        var index = Array.IndexOf(Names, name);
        return index >= 0 && index < colors.Count ? ColorUtils.Shade(colors[index], scheme!) : null;
    }

    public static IReadOnlyList<string> Of(A.ColorScheme? scheme) => scheme == null ? Office : Read(scheme);

    public static string Accent(IReadOnlyList<string> colors, int index) => colors[FirstAccent + index % AccentCount];
}
