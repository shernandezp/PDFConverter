using SkiaSharp;

namespace PDFConverter;

internal static class ColorUtils
{
    /// <summary>Parses "RRGGBB", "#RRGGBB" or "AARRGGBB"; "auto", empty and malformed input yield false.</summary>
    public static bool TryParse(string? value, out SKColor color)
    {
        color = SKColors.Black;
        if (string.IsNullOrWhiteSpace(value)) return false;

        var hex = value.Trim().TrimStart('#');
        if (string.Equals(hex, "auto", StringComparison.OrdinalIgnoreCase)) return false;
        if (hex.Length == 8) hex = hex[2..];
        if (hex.Length != 6) return false;

        foreach (var c in hex)
            if (!Uri.IsHexDigit(c)) return false;

        var rgb = Convert.ToUInt32(hex, 16);
        color = new SKColor((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);
        return true;
    }

    // lumMod and lumOff are thousandths of a percent of the colour's lightness.
    public static SKColor Shade(SKColor color, DocumentFormat.OpenXml.OpenXmlElement source)
    {
        var modulation = source.GetFirstChild<DocumentFormat.OpenXml.Drawing.LuminanceModulation>()?.Val?.Value;
        var offset = source.GetFirstChild<DocumentFormat.OpenXml.Drawing.LuminanceOffset>()?.Val?.Value;
        if (modulation == null && offset == null) return color;

        color.ToHsl(out var hue, out var saturation, out var lightness);
        return SKColor.FromHsl(hue, saturation,
            Math.Clamp(lightness * (modulation ?? 100000) / 100000f + (offset ?? 0) / 1000f, 0, 100));
    }

    public static string Shade(string rgb, DocumentFormat.OpenXml.OpenXmlElement source)
    {
        if (!TryParse(rgb, out var color)) return rgb;
        var shaded = Shade(color, source);
        return $"{shaded.Red:X2}{shaded.Green:X2}{shaded.Blue:X2}";
    }
}
