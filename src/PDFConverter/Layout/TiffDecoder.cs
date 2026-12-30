using System.Buffers.Binary;
using System.Runtime.InteropServices;
using SkiaSharp;

namespace PDFConverter.Layout;

internal static class TiffDecoder
{
    const int Compression = 259;
    const int Photometric = 262;
    const int StripOffsets = 273;
    const int SamplesPerPixel = 277;
    const int RowsPerStrip = 278;
    const int StripByteCounts = 279;
    const int PlanarConfiguration = 284;
    const int Predictor = 317;
    const int ColorMap = 320;
    const int SampleFormat = 339;

    public static SKBitmap? Decode(byte[] data)
    {
        try
        {
            return DecodeCore(data);
        }
        catch (Exception ex) when (ex is IndexOutOfRangeException or ArgumentException or OverflowException or InvalidDataException or IOException)
        {
            return null;
        }
    }

    readonly record struct Raster(int Width, int Height, int Bits, int Samples, int Compression, int Photometric,
        int Predictor, int RowsPerStrip, long[] Offsets, long[] Counts, uint[] Palette, bool Little)
    {
        public int BytesPerRow => (Width * Samples * Bits + 7) / 8;
    }

    static SKBitmap? DecodeCore(byte[] data)
    {
        if (ReadRaster(data) is not { } raster) return null;
        var pixels = DecodeStrips(data, raster);
        if (raster.Predictor == 2) UndoPredictor(pixels, raster);
        return ToBitmap(pixels, raster);
    }

    static Raster? ReadRaster(byte[] data)
    {
        if (data.Length < 8) return null;
        var little = data[0] == 'I' && data[1] == 'I';
        if (!little && !(data[0] == 'M' && data[1] == 'M')) return null;
        var reader = new Reader(data, little);
        if (reader.U16(2) != 42) return null;

        var tags = ReadTags(reader);
        var width = (int)reader.Value(tags, 256);
        var height = (int)reader.Value(tags, 257);
        if (width <= 0 || height <= 0 || (long)width * height > 50_000_000) return null;

        var bitsPerSample = reader.Values(tags, 258, 1);
        var samples = (int)reader.Value(tags, SamplesPerPixel, 1);
        var raster = new Raster(width, height, (int)bitsPerSample[0], samples,
            (int)reader.Value(tags, Compression, 1),
            (int)reader.Value(tags, Photometric, samples >= 3 ? 2 : 1),
            (int)reader.Value(tags, Predictor, 1),
            (int)Math.Min(reader.Value(tags, RowsPerStrip, height), height),
            reader.Values(tags, StripOffsets, 0),
            reader.Values(tags, StripByteCounts, 0),
            ReadPalette(reader.Values(tags, ColorMap, 0)), little);

        var uniform = bitsPerSample.All(bits => bits == raster.Bits) && reader.Value(tags, SampleFormat, 1) == 1
            && reader.Value(tags, PlanarConfiguration, 1) == 1;
        return uniform && IsSupported(raster) ? raster : null;
    }

    static Dictionary<int, (int Type, int Count, int ValueOffset)> ReadTags(Reader reader)
    {
        var ifd = (int)reader.U32(4);
        var entries = reader.U16(ifd);
        var tags = new Dictionary<int, (int Type, int Count, int ValueOffset)>();
        for (var i = 0; i < entries; i++)
        {
            var entry = ifd + 2 + i * 12;
            tags[reader.U16(entry)] = (reader.U16(entry + 2), (int)reader.U32(entry + 4), entry + 8);
        }
        return tags;
    }

    static uint[] ReadPalette(long[] map)
    {
        var size = map.Length / 3;
        var palette = new uint[size];
        for (var i = 0; i < size; i++)
            palette[i] = Argb((byte)(map[i] >> 8), (byte)(map[size + i] >> 8), (byte)(map[2 * size + i] >> 8));
        return palette;
    }

    static bool IsSupported(Raster raster)
    {
        if (raster.Offsets.Length == 0 || raster.Counts.Length != raster.Offsets.Length) return false;
        if (raster.Bits is not (1 or 4 or 8 or 16) || raster.Compression is not (1 or 5 or 32773)) return false;
        if (raster.Predictor != 1 && !(raster.Predictor == 2 && raster.Bits >= 8)) return false;
        return raster.Photometric switch
        {
            0 or 1 => raster.Samples is 1 or 2,
            2 => raster.Samples is 3 or 4,
            3 => raster.Samples is 1 or 2 && raster.Bits <= 8 && raster.Palette.Length > 0,
            _ => false,
        };
    }

    static byte[] DecodeStrips(byte[] data, Raster raster)
    {
        var bytesPerRow = raster.BytesPerRow;
        var pixels = new byte[bytesPerRow * raster.Height];
        var row = 0;
        for (var strip = 0; strip < raster.Offsets.Length && row < raster.Height; strip++)
        {
            var raw = data.AsSpan((int)raster.Offsets[strip], (int)raster.Counts[strip]);
            var rows = Math.Min(raster.RowsPerStrip, raster.Height - row);
            var expected = rows * bytesPerRow;
            var decoded = raster.Compression switch
            {
                1 => raw.ToArray(),
                5 => Lzw.Decode(raw, expected),
                _ => PackBits.Decode(raw, expected),
            };
            decoded.AsSpan(0, Math.Min(decoded.Length, expected)).CopyTo(pixels.AsSpan(row * bytesPerRow));
            row += rows;
        }
        return pixels;
    }

    static void UndoPredictor(byte[] pixels, Raster raster)
    {
        for (var y = 0; y < raster.Height; y++)
        {
            var line = pixels.AsSpan(y * raster.BytesPerRow, raster.BytesPerRow);
            if (raster.Bits == 8)
            {
                for (var i = raster.Samples; i < line.Length; i++) line[i] += line[i - raster.Samples];
                continue;
            }
            var stride = raster.Samples * 2;
            for (var i = stride; i < line.Length; i += 2)
            {
                var value = (ushort)(ReadU16(line[i..], raster.Little) + ReadU16(line[(i - stride)..], raster.Little));
                if (raster.Little) BinaryPrimitives.WriteUInt16LittleEndian(line[i..], value);
                else BinaryPrimitives.WriteUInt16BigEndian(line[i..], value);
            }
        }
    }

    static SKBitmap ToBitmap(byte[] pixels, Raster raster)
    {
        var output = new uint[raster.Width * raster.Height];
        for (var y = 0; y < raster.Height; y++)
        {
            var line = pixels.AsSpan(y * raster.BytesPerRow, raster.BytesPerRow);
            for (var x = 0; x < raster.Width; x++) output[y * raster.Width + x] = Pixel(line, x, raster);
        }
        var bitmap = new SKBitmap(raster.Width, raster.Height, SKColorType.Bgra8888, SKAlphaType.Unpremul);
        MemoryMarshal.AsBytes(output.AsSpan()).CopyTo(bitmap.GetPixelSpan());
        return bitmap;
    }

    static uint Pixel(ReadOnlySpan<byte> line, int x, in Raster raster)
    {
        var first = x * raster.Samples;
        if (raster.Photometric == 3)
        {
            var index = Sample(line, first, raster);
            return index < raster.Palette.Length ? raster.Palette[index] : Argb(0, 0, 0);
        }
        if (raster.Photometric == 2)
        {
            var alpha = raster.Samples == 4 ? Channel(line, first + 3, raster) : (byte)255;
            return Argb(Channel(line, first, raster), Channel(line, first + 1, raster), Channel(line, first + 2, raster), alpha);
        }
        var level = Channel(line, first, raster);
        var gray = raster.Photometric == 0 ? (byte)(255 - level) : level;
        return Argb(gray, gray, gray, raster.Samples == 2 ? Channel(line, first + 1, raster) : (byte)255);
    }

    static byte Channel(ReadOnlySpan<byte> line, int index, in Raster raster) =>
        (byte)(Sample(line, index, raster) * 255 / ((1 << Math.Min(raster.Bits, 8)) - 1));

    static int Sample(ReadOnlySpan<byte> line, int index, in Raster raster) => raster.Bits switch
    {
        1 => (line[index / 8] >> (7 - index % 8)) & 1,
        4 => (line[index / 2] >> (index % 2 == 0 ? 4 : 0)) & 0xF,
        8 => line[index],
        _ => ReadU16(line[(index * 2)..], raster.Little) >> 8,
    };

    static ushort ReadU16(ReadOnlySpan<byte> data, bool little) => little
        ? BinaryPrimitives.ReadUInt16LittleEndian(data)
        : BinaryPrimitives.ReadUInt16BigEndian(data);

    static uint Argb(byte r, byte g, byte b, byte a = 255) => (uint)(a << 24 | r << 16 | g << 8 | b);

    readonly struct Reader(byte[] data, bool little)
    {
        public ushort U16(int offset) => ReadU16(data.AsSpan(offset), little);

        public uint U32(int offset) => little
            ? BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset))
            : BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(offset));

        public long Value(Dictionary<int, (int Type, int Count, int ValueOffset)> tags, int tag, long fallback = 0)
        {
            var values = Values(tags, tag, fallback);
            return values.Length > 0 ? values[0] : fallback;
        }

        public long[] Values(Dictionary<int, (int Type, int Count, int ValueOffset)> tags, int tag, long fallback)
        {
            if (!tags.TryGetValue(tag, out var entry)) return fallback == 0 ? [] : [fallback];
            var size = entry.Type switch { 1 or 2 or 6 or 7 => 1, 3 or 8 => 2, 4 or 9 => 4, _ => 0 };
            if (size == 0) return [fallback];
            if (entry.Count < 0 || (long)size * entry.Count > data.Length) throw new InvalidDataException("TIFF tag longer than the file.");
            var total = size * entry.Count;
            var offset = total <= 4 ? entry.ValueOffset : (int)U32(entry.ValueOffset);
            var values = new long[entry.Count];
            for (var i = 0; i < entry.Count; i++)
            {
                var at = offset + i * size;
                values[i] = size switch { 1 => data[at], 2 => U16(at), _ => U32(at) };
            }
            return values;
        }
    }

    static class PackBits
    {
        public static byte[] Decode(ReadOnlySpan<byte> input, int expected)
        {
            var output = new List<byte>(expected);
            var i = 0;
            while (i < input.Length && output.Count < expected)
            {
                var n = (sbyte)input[i++];
                if (n >= 0)
                {
                    for (var k = 0; k <= n && i < input.Length; k++) output.Add(input[i++]);
                }
                else if (n != -128 && i < input.Length)
                {
                    var value = input[i++];
                    for (var k = 0; k < 1 - n; k++) output.Add(value);
                }
            }
            return output.ToArray();
        }
    }

    static class Lzw
    {
        public static byte[] Decode(ReadOnlySpan<byte> input, int expected)
        {
            var output = new List<byte>(expected);
            var table = new List<byte[]>();
            void Reset()
            {
                table.Clear();
                for (var i = 0; i < 256; i++) table.Add([(byte)i]);
                table.Add([]);
                table.Add([]);
            }
            Reset();

            var codeSize = 9;
            long bitBuffer = 0;
            var bitCount = 0;
            var position = 0;
            byte[]? previous = null;

            while (output.Count < expected)
            {
                while (bitCount < codeSize && position < input.Length)
                {
                    bitBuffer = (bitBuffer << 8) | input[position++];
                    bitCount += 8;
                }
                if (bitCount < codeSize) break;
                var code = (int)((bitBuffer >> (bitCount - codeSize)) & ((1 << codeSize) - 1));
                bitCount -= codeSize;

                if (code == 256)
                {
                    Reset();
                    codeSize = 9;
                    previous = null;
                    continue;
                }
                if (code == 257) break;

                byte[] entry;
                if (code < table.Count)
                {
                    entry = table[code];
                    if (previous != null) table.Add([.. previous, entry[0]]);
                }
                else if (previous != null)
                {
                    entry = [.. previous, previous[0]];
                    table.Add(entry);
                }
                else
                {
                    break;
                }

                output.AddRange(entry);
                previous = entry;
                if (table.Count + 1 >= 1 << codeSize && codeSize < 12) codeSize++;
            }
            return output.ToArray();
        }
    }
}
