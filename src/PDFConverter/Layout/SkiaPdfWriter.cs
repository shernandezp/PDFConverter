using System.Text;
using SkiaSharp;

namespace PDFConverter.Layout;

internal static class SkiaPdfWriter
{
    public static void Write(IReadOnlyList<Page> pages, Stream output, Document? document, DateTime? timestamp = null)
    {
        var subsets = new Dictionary<SKTypeface, SKTypeface>();
        try
        {
            BuildSubsets(pages, subsets);
            using var stream = new SKManagedWStream(output, false);
            var written = timestamp ?? DateTime.Now;
            var metadata = SKDocumentPdfMetadata.Default;
            metadata.Title = document?.Title ?? string.Empty;
            metadata.Author = document?.Author ?? string.Empty;
            metadata.Subject = document?.Subject ?? string.Empty;
            metadata.Keywords = document?.Keywords ?? string.Empty;
            metadata.Creator = "PDFConverter";
            metadata.Creation = written;
            metadata.Modified = written;
            using var pdf = SKDocument.CreatePdf(stream, metadata)
                ?? throw new InvalidOperationException("Could not create the PDF document.");

            foreach (var page in pages)
            {
                var canvas = pdf.BeginPage((float)page.Width, (float)page.Height);
                using var painter = new Painter(canvas, subsets);
                painter.Paint(page.Background);
                painter.Paint(page.HeadersAndFooters);
                painter.Paint(page.Body);
                pdf.EndPage();
            }
            pdf.Close();
        }
        finally
        {
            foreach (var (original, subset) in subsets)
                if (!ReferenceEquals(original, subset)) subset.Dispose();
        }
    }

    static void BuildSubsets(IReadOnlyList<Page> pages, Dictionary<SKTypeface, SKTypeface> subsets)
    {
        var glyphs = new Dictionary<SKTypeface, HashSet<ushort>>();
        var faces = new Dictionary<SKTypeface, FontFace>();
        foreach (var page in pages)
        {
            Collect(page.Background, glyphs, faces);
            Collect(page.HeadersAndFooters, glyphs, faces);
            Collect(page.Body, glyphs, faces);
        }

        foreach (var (typeface, used) in glyphs)
        {
            // Skia derives the font descriptor's StemV and CapHeight from these glyphs when the font does not state them.
            using (var probe = new SKFont(typeface))
                used.UnionWith(probe.GetGlyphs("iI!1H"));

            var source = AtDefaultInstance(typeface) ? faces[typeface].ReadBytes() : null;
            var stripped = source is { } font ? FontSubsetter.StripUnusedGlyphs(font.Data, used, font.CollectionIndex) : null;
            using var data = stripped == null ? null : SKData.CreateCopy(stripped);
            var subset = data == null ? null : SKTypeface.FromData(data);
            if (subset == null)
                OpenXmlHelpers.FontLoadLogger?.Invoke($"Embedding '{typeface.FamilyName}' without subsetting.");
            subsets[typeface] = subset ?? typeface;
        }
    }

    // The font file holds the outlines of the default instance only.
    internal static bool AtDefaultInstance(SKTypeface typeface)
    {
        var axes = typeface.VariationDesignParameters;
        return typeface.VariationDesignPosition.All(p => axes.Any(a => a.Tag == p.Axis && a.Default == p.Value));
    }

    static void Collect(List<DrawOp> ops, Dictionary<SKTypeface, HashSet<ushort>> glyphs, Dictionary<SKTypeface, FontFace> faces)
    {
        foreach (var op in ops)
        {
            if (op is ClipOp clip)
            {
                Collect(clip.Children, glyphs, faces);
                continue;
            }
            if (op is ScaleOp scale)
            {
                Collect(scale.Children, glyphs, faces);
                continue;
            }
            if (op is not TextOp text) continue;

            var typeface = text.Face.Typeface;
            if (!glyphs.TryGetValue(typeface, out var used))
            {
                glyphs[typeface] = used = [];
                faces[typeface] = text.Face;
            }
            foreach (var glyph in text.Shaped.Glyphs) used.Add(glyph);
        }
    }

    // A sweep this close to a whole turn becomes one as a float, and an arc of a whole turn draws nothing.
    const double FullCircleDegrees = 359.99;

    sealed class Painter(SKCanvas canvas, Dictionary<SKTypeface, SKTypeface> subsets) : IDisposable
    {
        readonly Dictionary<(SKTypeface, float, bool, bool, float), SKFont> _fonts = [];
        readonly SKPaint _fill = new() { IsAntialias = true, Style = SKPaintStyle.Fill };
        readonly SKPaint _stroke = new() { IsAntialias = true, Style = SKPaintStyle.Stroke };
        readonly SKSamplingOptions _sampling = new(SKFilterMode.Linear, SKMipmapMode.Linear);

        public void Paint(List<DrawOp> ops)
        {
            foreach (var op in ops) Paint(op);
        }

        void Paint(DrawOp op)
        {
            switch (op)
            {
                case TextOp text:
                    PaintText(text);
                    break;

                case ImageOp image:
                    PaintImage(image);
                    break;

                case FillRectOp rect:
                    _fill.Color = rect.Color;
                    canvas.DrawRect((float)rect.X, (float)rect.Y, (float)rect.Width, (float)rect.Height, _fill);
                    break;

                case LineOp line when line.Width > 0:
                    _stroke.Color = line.Color;
                    _stroke.StrokeWidth = (float)line.Width;
                    _stroke.PathEffect = line.Dashes is { } dashes
                        ? SKPathEffect.CreateDash(dashes.Select(length => (float)length).ToArray(), 0)
                        : Dash(line.Pattern, (float)line.Width);
                    canvas.DrawLine((float)line.X1, (float)line.Y1, (float)line.X2, (float)line.Y2, _stroke);
                    _stroke.PathEffect?.Dispose();
                    _stroke.PathEffect = null;
                    break;

                case ShapeOp shape:
                {
                    var bounds = Rect(shape.X, shape.Y, shape.Width, shape.Height);
                    FillAndOutline(shape.Fill, shape.Outline,
                        paint => canvas.DrawRoundRect(bounds, (float)shape.RadiusX, (float)shape.RadiusY, paint));
                    break;
                }

                case PieOp pie:
                {
                    using var path = PiePath(pie);
                    FillAndOutline(pie.Fill, pie.Outline, paint => canvas.DrawPath(path, paint));
                    break;
                }

                case PolygonOp polygon when polygon.Points.Count > 1:
                {
                    using var path = PolygonPath(polygon);
                    FillAndOutline(polygon.Fill, polygon.Outline, paint => canvas.DrawPath(path, paint));
                    break;
                }

                case LinkOp link when link.Url.StartsWith('#'):
                    canvas.DrawLinkDestinationAnnotation(Rect(link.X, link.Y, link.Width, link.Height), link.Url[1..]);
                    break;

                case LinkOp link:
                    canvas.DrawUrlAnnotation(Rect(link.X, link.Y, link.Width, link.Height), link.Url);
                    break;

                case DestinationOp destination:
                    canvas.DrawNamedDestinationAnnotation(new SKPoint((float)destination.X, (float)destination.Y), destination.Name);
                    break;

                case ClipOp clip:
                    canvas.Save();
                    canvas.ClipRect(Rect(clip.X, clip.Y, clip.Width, clip.Height));
                    Paint(clip.Children);
                    canvas.Restore();
                    break;

                case ScaleOp scale:
                    canvas.Save();
                    canvas.Translate((float)scale.X, (float)scale.Y);
                    canvas.RotateDegrees((float)scale.Degrees);
                    canvas.Scale((float)scale.Scale);
                    Paint(scale.Children);
                    canvas.Restore();
                    break;
            }
        }

        void FillAndOutline(SKColor? fill, BorderEdge? outline, Action<SKPaint> draw)
        {
            if (fill is { } color)
            {
                _fill.Color = color;
                draw(_fill);
            }
            if (outline is { IsVisible: true } edge)
            {
                _stroke.Color = edge.Color;
                _stroke.StrokeWidth = (float)edge.Width;
                draw(_stroke);
            }
        }

        static SKPath PiePath(PieOp pie)
        {
            var (x, y, radius) = ((float)pie.CenterX, (float)pie.CenterY, (float)pie.Radius);
            using var builder = new SKPathBuilder();
            if (pie.SweepDegrees >= FullCircleDegrees)
            {
                builder.AddCircle(x, y, radius);
            }
            else
            {
                builder.MoveTo(x, y);
                builder.ArcTo(new SKRect(x - radius, y - radius, x + radius, y + radius),
                    (float)pie.StartDegrees - 90, (float)pie.SweepDegrees, false);
                builder.Close();
            }
            return builder.Detach();
        }

        static SKPath PolygonPath(PolygonOp polygon)
        {
            using var builder = new SKPathBuilder();
            builder.MoveTo((float)(polygon.X + polygon.Points[0].X), (float)(polygon.Y + polygon.Points[0].Y));
            foreach (var point in polygon.Points.Skip(1))
                builder.LineTo((float)(polygon.X + point.X), (float)(polygon.Y + point.Y));
            builder.Close();
            return builder.Detach();
        }

        void PaintImage(ImageOp image)
        {
            var bitmap = image.Image.Image;
            if (bitmap == null) return;
            var destination = Rect(image.X, image.Y, image.Width, image.Height);
            if (image.Image.SourceRect is not { } source)
            {
                canvas.DrawImage(bitmap, destination, _sampling);
                return;
            }

            // A crop that reaches past the picture leaves that part of its frame empty.
            var inside = SKRect.Intersect(source, SKRect.Create(bitmap.Width, bitmap.Height));
            var (scaleX, scaleY) = (destination.Width / source.Width, destination.Height / source.Height);
            canvas.DrawImage(bitmap, inside, new SKRect(
                destination.Left + (inside.Left - source.Left) * scaleX, destination.Top + (inside.Top - source.Top) * scaleY,
                destination.Right - (source.Right - inside.Right) * scaleX,
                destination.Bottom - (source.Bottom - inside.Bottom) * scaleY), _sampling);
        }

        void PaintText(TextOp text)
        {
            var shaped = text.Shaped;
            if (shaped.Glyphs.Length == 0) return;

            _fill.Color = text.Color;
            var font = FontFor(text.Face, text.Size, text.WidthScale);
            var utf8 = Encoding.UTF8.GetBytes(text.Text);
            var clusters = Utf8Clusters(text.Text, shaped.Clusters);

            using var builder = new SKTextBlobBuilder();
            var run = builder.AllocatePositionedTextRun(font, shaped.Glyphs.Length, utf8.Length);
            run.SetGlyphs(shaped.Glyphs);
            run.SetPositions(shaped.Points);
            run.SetText(utf8);
            run.SetClusters(clusters);
            using var blob = builder.Build();
            if (blob != null) canvas.DrawText(blob, (float)text.X, (float)text.Baseline, _fill);
        }

        static uint[] Utf8Clusters(string text, uint[] utf16Clusters)
        {
            var offsets = new uint[text.Length + 1];
            uint bytes = 0;
            for (var i = 0; i < text.Length; i++)
            {
                offsets[i] = bytes;
                if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                {
                    bytes += 4;
                    offsets[++i] = bytes;
                    continue;
                }
                bytes += text[i] < 0x80 ? 1u : text[i] < 0x800 ? 2u : 3u;
            }
            offsets[text.Length] = bytes;

            var clusters = new uint[utf16Clusters.Length];
            for (var i = 0; i < clusters.Length; i++)
                clusters[i] = offsets[Math.Min(utf16Clusters[i], (uint)text.Length)];
            return clusters;
        }

        static SKRect Rect(double x, double y, double width, double height) =>
            new((float)x, (float)y, (float)(x + width), (float)(y + height));

        static SKPathEffect? Dash(LinePattern pattern, float width)
        {
            var unit = Math.Max(width, 0.5f);
            return pattern switch
            {
                LinePattern.Dotted => SKPathEffect.CreateDash([unit, unit * 1.5f], 0),
                LinePattern.Dash => SKPathEffect.CreateDash([unit * 4, unit * 2], 0),
                LinePattern.DotDash => SKPathEffect.CreateDash([unit * 4, unit * 2, unit, unit * 2], 0),
                LinePattern.DotDotDash => SKPathEffect.CreateDash([unit * 4, unit * 2, unit, unit * 2, unit, unit * 2], 0),
                _ => null,
            };
        }

        SKFont FontFor(FontFace face, double size, double scaleX)
        {
            var typeface = subsets.TryGetValue(face.Typeface, out var subset) ? subset : face.Typeface;
            var key = (typeface, (float)size, face.FakeBold, face.FakeItalic, (float)scaleX);
            if (_fonts.TryGetValue(key, out var font)) return font;

            font = face.CreateFont(size, typeface, scaleX);
            _fonts[key] = font;
            return font;
        }

        public void Dispose()
        {
            foreach (var font in _fonts.Values) font.Dispose();
            _fill.Dispose();
            _stroke.Dispose();
        }
    }
}
