using System.Buffers.Binary;
using PDFConverter.Layout;
using SkiaSharp;
using Xunit;

namespace PDFConverter.Tests;

public class ImageDecoderTests
{
    static byte[] Tiff(int width, int height, byte[] data, ushort compression = 1, ushort bits = 8, ushort photometric = 2,
        ushort samples = 3, ushort predictor = 1, bool little = true)
    {
        const int ifdOffset = 8;
        const int entryCount = 10;
        const int bitsOffset = ifdOffset + 2 + entryCount * 12 + 4;
        var dataOffset = bitsOffset + samples * 2;
        var file = new byte[dataOffset + data.Length];

        void Put16(int at, int value)
        {
            if (little) BinaryPrimitives.WriteUInt16LittleEndian(file.AsSpan(at), (ushort)value);
            else BinaryPrimitives.WriteUInt16BigEndian(file.AsSpan(at), (ushort)value);
        }
        void Put32(int at, int value)
        {
            if (little) BinaryPrimitives.WriteInt32LittleEndian(file.AsSpan(at), value);
            else BinaryPrimitives.WriteInt32BigEndian(file.AsSpan(at), value);
        }

        file[0] = file[1] = (byte)(little ? 'I' : 'M');
        Put16(2, 42);
        Put32(4, ifdOffset);
        Put16(ifdOffset, entryCount);
        var entries = new (int Tag, int Type, int Count, int Value)[entryCount]
        {
            (256, 3, 1, width), (257, 3, 1, height), (258, 3, samples, samples == 1 ? bits : bitsOffset),
            (259, 3, 1, compression), (262, 3, 1, photometric), (273, 4, 1, dataOffset), (277, 3, 1, samples),
            (278, 3, 1, height), (279, 4, 1, data.Length), (317, 3, 1, predictor),
        };
        for (var i = 0; i < entryCount; i++)
        {
            var (tag, type, count, value) = entries[i];
            var at = ifdOffset + 2 + i * 12;
            Put16(at, tag);
            Put16(at + 2, type);
            Put32(at + 4, count);
            if (type == 3 && count == 1) Put16(at + 8, value);
            else Put32(at + 8, value);
        }
        for (var i = 0; i < samples; i++) Put16(bitsOffset + i * 2, bits);
        data.CopyTo(file, dataOffset);
        return file;
    }

    static byte[] Words(bool little, params ushort[] values)
    {
        var bytes = new byte[values.Length * 2];
        for (var i = 0; i < values.Length; i++)
        {
            if (little) BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(i * 2), values[i]);
            else BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(i * 2), values[i]);
        }
        return bytes;
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Tiff_16BitRgb_HonoursTheByteOrder(bool little)
    {
        var data = Words(little, 0xFF01, 0x8002, 0x00FE);

        using var bitmap = TiffDecoder.Decode(Tiff(1, 1, data, bits: 16, little: little));

        Assert.NotNull(bitmap);
        Assert.Equal(new SKColor(0xFF, 0x80, 0x00), bitmap.GetPixel(0, 0));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Tiff_16BitPredictor_CarriesBetweenBytes(bool little)
    {
        var data = Words(little, 0x12F0, 0x0120);

        using var bitmap = TiffDecoder.Decode(
            Tiff(2, 1, data, bits: 16, photometric: 1, samples: 1, predictor: 2, little: little));

        Assert.NotNull(bitmap);
        Assert.Equal(new SKColor(0x12, 0x12, 0x12), bitmap.GetPixel(0, 0));
        Assert.Equal(new SKColor(0x14, 0x14, 0x14), bitmap.GetPixel(1, 0));
    }

    [Fact]
    public void Tiff_Cmyk_IsNotSupported()
    {
        Assert.Null(TiffDecoder.Decode(Tiff(1, 1, [10, 20, 30, 40], photometric: 5, samples: 4)));
    }

    [Fact]
    public void Tiff_UncompressedRgb_IsDecoded()
    {
        var pixels = new byte[] { 255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 255 };

        using var bitmap = TiffDecoder.Decode(Tiff(2, 2, pixels));

        Assert.NotNull(bitmap);
        Assert.Equal(2, bitmap.Width);
        Assert.Equal(SKColors.Red, bitmap.GetPixel(0, 0));
        Assert.Equal(SKColors.Lime, bitmap.GetPixel(1, 0));
        Assert.Equal(SKColors.Blue, bitmap.GetPixel(0, 1));
        Assert.Equal(SKColors.White, bitmap.GetPixel(1, 1));
    }

    [Fact]
    public void Tiff_PackBits_IsDecoded()
    {
        var packed = new byte[] { 0xFE, 0x80, 0x02, 0x10, 0x20, 0x30 };

        using var bitmap = TiffDecoder.Decode(Tiff(2, 1, packed, compression: 32773));

        Assert.NotNull(bitmap);
        Assert.Equal(new SKColor(0x80, 0x80, 0x80), bitmap.GetPixel(0, 0));
        Assert.Equal(new SKColor(0x10, 0x20, 0x30), bitmap.GetPixel(1, 0));
    }

    [Fact]
    public void Tiff_Garbage_ReturnsNull()
    {
        Assert.Null(TiffDecoder.Decode([1, 2, 3]));
        Assert.Null(TiffDecoder.Decode("II*\0garbage"u8.ToArray()));
    }

    static byte[] Dib(int width, int height, byte[] bgr)
    {
        var header = new byte[40];
        BinaryPrimitives.WriteUInt32LittleEndian(header, 40);
        BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(4), width);
        BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(8), height);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(12), 1);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(14), 24);
        return [.. header, .. bgr];
    }

    static byte[] Emf(byte[] dibHeaderAndBits)
    {
        var header = new byte[108];
        BinaryPrimitives.WriteUInt32LittleEndian(header, 1);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(4), 108);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(40), 0x464D4520);

        var record = new byte[80 + dibHeaderAndBits.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(record, 81);
        BinaryPrimitives.WriteUInt32LittleEndian(record.AsSpan(4), (uint)record.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(record.AsSpan(48), 80);
        BinaryPrimitives.WriteUInt32LittleEndian(record.AsSpan(52), 40);
        BinaryPrimitives.WriteUInt32LittleEndian(record.AsSpan(56), 120);
        BinaryPrimitives.WriteUInt32LittleEndian(record.AsSpan(60), (uint)(dibHeaderAndBits.Length - 40));
        dibHeaderAndBits.CopyTo(record, 80);
        return [.. header, .. record];
    }

    [Fact]
    public void Emf_WithStretchDiBitsRecord_YieldsADecodableBitmap()
    {
        var dib = Dib(1, 1, [0, 0, 255, 0]);

        var raster = MetafileImages.ExtractRaster(Emf(dib));

        Assert.NotNull(raster);
        using var image = SKImage.FromEncodedData(raster);
        Assert.NotNull(image);
        Assert.Equal(1, image.Width);
        using var bitmap = SKBitmap.FromImage(image);
        Assert.Equal(SKColors.Red, bitmap.GetPixel(0, 0));
    }

    [Fact]
    public void Emf_WithEmbeddedPng_YieldsThePng()
    {
        using var source = new SKBitmap(3, 2);
        source.Erase(SKColors.Green);
        using var encoded = SKImage.FromBitmap(source).Encode(SKEncodedImageFormat.Png, 100);
        var png = encoded.ToArray();

        var header = new byte[108];
        BinaryPrimitives.WriteUInt32LittleEndian(header, 1);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(4), 108);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(40), 0x464D4520);
        var comment = new byte[12 + png.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(comment, 70);
        BinaryPrimitives.WriteUInt32LittleEndian(comment.AsSpan(4), (uint)comment.Length);
        png.CopyTo(comment, 12);

        var raster = MetafileImages.ExtractRaster([.. header, .. comment]);

        Assert.NotNull(raster);
        using var image = SKImage.FromEncodedData(raster);
        Assert.Equal(3, image!.Width);
    }

    [Fact]
    public void Emf_MalformedRecordAfterAPicture_KeepsThePicture()
    {
        var malformed = new byte[80];
        BinaryPrimitives.WriteUInt32LittleEndian(malformed, 81);
        BinaryPrimitives.WriteUInt32LittleEndian(malformed.AsSpan(4), 80);
        BinaryPrimitives.WriteUInt32LittleEndian(malformed.AsSpan(48), 0x80000000);
        BinaryPrimitives.WriteUInt32LittleEndian(malformed.AsSpan(52), 40);
        BinaryPrimitives.WriteUInt32LittleEndian(malformed.AsSpan(60), 4);

        Assert.NotNull(MetafileImages.ExtractRaster([.. Emf(Dib(1, 1, [0, 0, 255, 0])), .. malformed]));
    }

    [Theory]
    [InlineData(1, 0x0300)]
    [InlineData(2, 0x0100)]
    public void Wmf_WithoutPlaceableHeader_IsDetectedAndDecoded(ushort type, ushort version)
    {
        var dib = Dib(1, 1, [0, 0, 255, 0]);
        var header = new byte[18];
        BinaryPrimitives.WriteUInt16LittleEndian(header, type);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(2), 9);
        BinaryPrimitives.WriteUInt16LittleEndian(header.AsSpan(4), version);
        var record = new byte[28 + dib.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(record, (uint)record.Length / 2);
        BinaryPrimitives.WriteUInt16LittleEndian(record.AsSpan(4), 0x0F43);
        dib.CopyTo(record, 28);
        byte[] wmf = [.. header, .. record];

        Assert.Equal(".wmf", ConverterExtensions.DetectImageExtension(wmf));
        using var source = ImageSource.Create(wmf);
        Assert.Equal(1, source!.Image?.Width);
    }

    [Fact]
    public void Metafile_WithoutRaster_ReturnsNull()
    {
        var header = new byte[108];
        BinaryPrimitives.WriteUInt32LittleEndian(header, 1);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(4), 108);
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(40), 0x464D4520);

        Assert.Null(MetafileImages.ExtractRaster(header));
    }
}
