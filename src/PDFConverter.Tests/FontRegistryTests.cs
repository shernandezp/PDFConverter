using PDFConverter.Layout;
using SkiaSharp;
using Xunit;

namespace PDFConverter.Tests;

public class FontRegistryTests
{
    const int CjkCodepoint = 0x4E2D;

    static SKTypeface? FallbackFor(FontRegistry registry, bool bold) =>
        registry.Fallback(registry.Resolve("Arial", bold, false), CjkCodepoint)?.Typeface;

    [Fact]
    public void Fallback_DoesNotDependOnTheStyleRequestedFirst()
    {
        var fresh = FallbackFor(new FontRegistry([], null, null), bold: false);
        var registry = new FontRegistry([], null, null);
        FallbackFor(registry, bold: true);

        var regular = FallbackFor(registry, bold: false);

        Assert.Equal(fresh?.FamilyName, regular?.FamilyName);
        Assert.Equal(fresh?.FontWeight, regular?.FontWeight);
    }

    [Theory]
    [InlineData("Zzq Wide Condensed", "Zzq Wide", "Zzq Wide")]
    [InlineData("Zzq B", "Zzq A", "Zzq A")]
    public void Resolve_FamilyPrefix_PrefersTheShortestThenOrdinalName(string first, string second, string expected)
    {
        var path = Path.GetTempFileName();
        try
        {
            using (var source = typeof(FontRegistry).Assembly.GetManifestResourceStream("PDFConverter.Fonts.NotoEmoji-Regular.ttf")!)
            using (var file = File.Create(path))
                source.CopyTo(file);
            var registry = new FontRegistry([], new Dictionary<string, string> { [first] = path, [second] = path }, null);

            Assert.Equal(expected, registry.Resolve("Zzq", false, false).Family);
        }
        finally
        {
            File.Delete(path);
        }
    }
}
