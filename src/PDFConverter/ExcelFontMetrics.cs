using System.Buffers.Binary;
using PDFConverter.Layout;
using SkiaSharp;

namespace PDFConverter;

internal readonly record struct ExcelFontMeasure(double Digit, double Space, double Ascent, double Descent, double RowHeight);

/// <summary>Font measurements as Excel takes them for print: on a 600 dpi device, in whole device units.</summary>
internal sealed class ExcelFontMetrics
{
    public const double DeviceUnit = 72.0 / 600;
    const uint Os2Table = 0x4F532F32;
    const uint HeadTable = 0x68656164;
    public const double EdgeInset = 0.48;
    public const double LineGap = 0.96;

    readonly Dictionary<(string Family, double Size, bool Bold, bool Italic), ExcelFontMeasure> _cache = [];

    static FontFace Face(string? family, bool bold, bool italic) => FontRegistry.Current.Resolve(
        string.IsNullOrEmpty(family) ? ExcelTableRenderer.DefaultFontFamily : family, bold, italic);

    public ExcelFontMeasure For(string? family, double size, bool bold = false, bool italic = false)
    {
        var key = (family ?? string.Empty, size, bold, italic);
        if (_cache.TryGetValue(key, out var cached)) return cached;

        // A font that is not available is measured as Calibri, whose digit width Excel's later default fonts keep.
        var face = Face(family, bold, italic);
        if (!string.IsNullOrEmpty(family) && !face.Family.Equals(family, StringComparison.OrdinalIgnoreCase))
            face = Face(null, bold, italic);
        using var device = face.CreateFont(Math.Round(size / DeviceUnit));
        double digit = 0;
        for (var c = '0'; c <= '9'; c++) digit = Math.Max(digit, device.MeasureText(c.ToString()));
        using var font = face.CreateFont(size);
        var (metrics, onDevice) = (font.Metrics, device.Metrics);

        return _cache[key] = new ExcelFontMeasure(Math.Round(digit) * DeviceUnit,
            Math.Round(device.MeasureText(" ")) * DeviceUnit, Math.Max(metrics.Leading, 0) - metrics.Ascent, metrics.Descent,
            RowHeight(face.Typeface, Math.Round(size / DeviceUnit), -onDevice.Ascent, onDevice.Descent));
    }


    // GDI, which Excel measures with, takes a font's height from the Windows metrics in its OS/2 table.
    static double RowHeight(SKTypeface typeface, double pixels, double ascent, double descent)
    {
        if (typeface.TryGetTableData(Os2Table, out var os2) && os2.Length >= 78
            && typeface.TryGetTableData(HeadTable, out var head) && head.Length >= 20
            && BinaryPrimitives.ReadUInt16BigEndian(head.AsSpan(18)) is > 0 and var unitsPerEm)
        {
            ascent = BinaryPrimitives.ReadUInt16BigEndian(os2.AsSpan(74)) * pixels / unitsPerEm;
            descent = BinaryPrimitives.ReadUInt16BigEndian(os2.AsSpan(76)) * pixels / unitsPerEm;
        }
        return (Math.Round(ascent) + Math.Round(descent)) * DeviceUnit + LineGap;
    }

    readonly Dictionary<(string Family, double Size, bool Bold, bool Italic), SKFont> _fonts = [];

    SKFont Font(string? family, double size, bool bold, bool italic)
    {
        var key = (family ?? string.Empty, size, bold, italic);
        if (!_fonts.TryGetValue(key, out var font)) _fonts[key] = font = Face(family, bold, italic).CreateFont(size);
        return font;
    }

    public double Width(string text, string? family, double size, bool bold, bool italic) =>
        Font(family, size, bold, italic).MeasureText(text);

    public (double Top, double Bottom) Ink(string text, string? family, double size, bool bold, bool italic)
    {
        Font(family, size, bold, italic).MeasureText(text, out SKRect bounds);
        return (bounds.Top, bounds.Bottom);
    }
}
