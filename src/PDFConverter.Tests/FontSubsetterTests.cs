using System.Buffers.Binary;
using System.Text;
using PDFConverter.Layout;
using SkiaSharp;
using Xunit;

namespace PDFConverter.Tests;

public class FontSubsetterTests
{
    static byte[] EmojiFont()
    {
        using var stream = typeof(FontRegistry).Assembly.GetManifestResourceStream("PDFConverter.Fonts.NotoEmoji-Regular.ttf")!;
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    [Fact]
    public void StripUnusedGlyphs_KeepsGlyphIdsAndShrinksTheFont()
    {
        var original = EmojiFont();
        using var typeface = SKTypeface.FromData(SKData.CreateCopy(original));
        using var font = new SKFont(typeface);
        var used = new HashSet<ushort>(font.GetGlyphs("😀☀"));

        var stripped = FontSubsetter.StripUnusedGlyphs(original, used);

        Assert.NotNull(stripped);
        Assert.True(stripped.Length < original.Length / 4, $"{stripped.Length} vs {original.Length}");

        using var subset = SKTypeface.FromData(SKData.CreateCopy(stripped));
        Assert.NotNull(subset);
        Assert.Equal(typeface.GlyphCount, subset.GlyphCount);
        using var subsetFont = new SKFont(subset);
        Assert.Equal(font.GetGlyphs("😀☀"), subsetFont.GetGlyphs("😀☀"));
        Assert.Equal(font.MeasureText("😀☀"), subsetFont.MeasureText("😀☀"), 0.01);
    }

    static Dictionary<string, byte[]> Tables(byte[] font, int collectionIndex, out int entries)
    {
        var data = font.AsSpan();
        var directory = BinaryPrimitives.ReadUInt32BigEndian(data) == 0x74746366
            ? (int)BinaryPrimitives.ReadUInt32BigEndian(data[(12 + collectionIndex * 4)..])
            : 0;
        entries = BinaryPrimitives.ReadUInt16BigEndian(data[(directory + 4)..]);
        var tables = new Dictionary<string, byte[]>();
        for (var i = 0; i < entries; i++)
        {
            var record = data[(directory + 12 + i * 16)..];
            var offset = (int)BinaryPrimitives.ReadUInt32BigEndian(record[8..]);
            var length = (int)BinaryPrimitives.ReadUInt32BigEndian(record[12..]);
            tables[Encoding.ASCII.GetString(record[..4])] = data.Slice(offset, length).ToArray();
        }
        return tables;
    }

    [Fact]
    public void StripUnusedGlyphs_WritesEachTableOnce()
    {
        var stripped = FontSubsetter.StripUnusedGlyphs(EmojiFont(), new HashSet<ushort> { 1 });

        Assert.NotNull(stripped);
        var tables = Tables(stripped, 0, out var entries);
        Assert.Equal(entries, tables.Count);
    }

    [Fact]
    public void StripUnusedGlyphs_KeepsHintingTablesAndThePostHeader()
    {
        OpenXmlHelpers.EnsureFontResolverInitialized();
        var (data, collectionIndex) = FontRegistry.Current.Resolve("Arial", false, false).ReadBytes()!.Value;
        var source = Tables(data, collectionIndex, out _);

        var stripped = FontSubsetter.StripUnusedGlyphs(data, new HashSet<ushort> { 1 }, collectionIndex);

        Assert.NotNull(stripped);
        var tables = Tables(stripped, 0, out _);
        foreach (var tag in new[] { "cvt ", "fpgm", "prep", "gasp" })
            if (source.TryGetValue(tag, out var table)) Assert.Equal(table, tables[tag]);
        Assert.Equal(source["post"][4..32], tables["post"][4..32]);
    }

    [Fact]
    public void StripUnusedGlyphs_RejectsNonTrueTypeData()
    {
        Assert.Null(FontSubsetter.StripUnusedGlyphs([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], new HashSet<ushort>()));
        Assert.Null(FontSubsetter.StripUnusedGlyphs("OTTO"u8.ToArray().Concat(new byte[64]).ToArray(), new HashSet<ushort>()));
    }
}
