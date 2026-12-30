using System.Globalization;
using System.Text;
using HarfBuzzSharp;
using SkiaSharp;
using SkiaSharp.HarfBuzz;
using Buffer = HarfBuzzSharp.Buffer;

namespace PDFConverter.Layout;

internal sealed class ShapedText
{
    public required ushort[] Glyphs;
    public required SKPoint[] Points;
    public required uint[] Clusters;
    public required double Width;

    public static ShapedText Empty { get; } = new() { Glyphs = [], Points = [], Clusters = [], Width = 0 };
}

internal enum TextDirection { Neutral, LeftToRight, RightToLeft }

internal sealed class TextMeasurer(FontRegistry fonts, Action<ConversionWarning>? warn = null) : IDisposable
{
    const int ShapingScale = 512;
    const int LongestCachedText = 64;

    static readonly Tag KerningTag = Tag.Parse("kern");
    static readonly Tag[] LigatureTags = [Tag.Parse("liga"), Tag.Parse("clig")];

    readonly Dictionary<(SKTypeface, float, bool, bool, float), SKFont> _fonts = [];
    readonly Dictionary<(SKTypeface, float, bool, float, float, bool, bool, bool, string), ShapedText> _shaped = [];
    readonly Dictionary<SKTypeface, HarfBuzzSharp.Font> _shapingFonts = [];
    readonly HashSet<string> _substituted = new(StringComparer.OrdinalIgnoreCase);

    public FontRegistry Fonts { get; } = fonts;

    public FontFace Resolve(TextStyle style, TextStyle defaults)
    {
        var family = style.FontFamily ?? defaults.FontFamily;
        var face = Fonts.Resolve(family, style.Bold, style.Italic);
        if (warn != null && !string.IsNullOrEmpty(family) && !face.Family.Equals(family, StringComparison.OrdinalIgnoreCase)
            && _substituted.Add(family))
            warn(new ConversionWarning("font-substituted", $"The font '{family}' is not available; '{face.Family}' is used."));
        return face;
    }

    public SKFont FontFor(FontFace face, double size, double scaleX = 1)
    {
        var key = (face.Typeface, (float)size, face.FakeBold, face.FakeItalic, (float)scaleX);
        if (_fonts.TryGetValue(key, out var font)) return font;
        font = face.CreateFont(size, scaleX: scaleX);
        _fonts[key] = font;
        return font;
    }

    public ShapedText Shape(FontFace face, double size, string text, double scaleX = 1, double spacing = 0, bool rtl = false,
        bool kerning = false, bool ligatures = false)
    {
        if (text.Length == 0) return ShapedText.Empty;
        var key = (face.Typeface, (float)size, face.FakeBold, (float)scaleX, (float)spacing, rtl, kerning, ligatures, text);
        if (_shaped.TryGetValue(key, out var cached)) return cached;

        var font = FontFor(face, size, scaleX);
        using var buffer = new Buffer();
        buffer.AddUtf16(text);
        buffer.GuessSegmentProperties();
        buffer.Direction = rtl ? Direction.RightToLeft : Direction.LeftToRight;
        var result = Shape(buffer, face.Typeface, font, kerning, ligatures);

        var count = result.Codepoints.Length;
        var glyphs = new ushort[count];
        var points = new SKPoint[count];
        for (var i = 0; i < count; i++)
        {
            glyphs[i] = (ushort)result.Codepoints[i];
            points[i] = new SKPoint(result.Points[i].X + (float)(spacing * i), result.Points[i].Y);
        }
        var shaped = new ShapedText
        {
            Glyphs = glyphs, Points = points, Clusters = result.Clusters,
            Width = Math.Max(result.Width + spacing * count, 0),
        };
        if (text.Length <= LongestCachedText) _shaped[key] = shaped;
        return shaped;
    }


    // Word kerns and joins letters only where the document asks; GDI-based applications such as Excel never do.
    SKShaper.Result Shape(Buffer buffer, SKTypeface typeface, SKFont font, bool kerning, bool ligatures)
    {
        if (!_shapingFonts.TryGetValue(typeface, out var shaping))
        {
            using var blob = typeface.OpenStream(out var index).ToHarfBuzzBlob();
            using var face = new Face(blob, index) { Index = index, UnitsPerEm = typeface.UnitsPerEm };
            shaping = new HarfBuzzSharp.Font(face);
            shaping.SetScale(ShapingScale, ShapingScale);
            shaping.SetFunctionsOpenType();
            _shapingFonts[typeface] = shaping;
        }
        var switchedOff = (kerning ? [] : new[] { KerningTag }).Concat(ligatures ? [] : LigatureTags);
        shaping.Shape(buffer, switchedOff.Select(tag => new Feature(tag, 0)).ToArray());

        var (infos, positions) = (buffer.GlyphInfos, buffer.GlyphPositions);
        var scaleY = font.Size / ShapingScale;
        var scaleX = scaleY * font.ScaleX;
        var (codepoints, clusters, points) = (new uint[infos.Length], new uint[infos.Length], new SKPoint[infos.Length]);
        float x = 0, y = 0;
        for (var i = 0; i < infos.Length; i++)
        {
            (codepoints[i], clusters[i]) = (infos[i].Codepoint, infos[i].Cluster);
            points[i] = new SKPoint(x + positions[i].XOffset * scaleX, y - positions[i].YOffset * scaleY);
            x += positions[i].XAdvance * scaleX;
            y += positions[i].YAdvance * scaleY;
        }
        return new SKShaper.Result(codepoints, clusters, points, x);
    }

    public (double Ascent, double Descent, double Leading) Metrics(FontFace face, double size)
    {
        var metrics = FontFor(face, size).Metrics;
        return (-metrics.Ascent, metrics.Descent, Math.Max(metrics.Leading, 0));
    }

    public (double Position, double Thickness) Underline(FontFace face, double size)
    {
        var metrics = FontFor(face, size).Metrics;
        var position = metrics.UnderlinePosition is { } p && p > 0 ? p : size * 0.1;
        var thickness = metrics.UnderlineThickness is { } t && t > 0 ? t : size * 0.07;
        return (position, thickness);
    }

    public bool HasGlyph(FontFace face, int codepoint) => FontFor(face, 10).GetGlyph(codepoint) != 0;

    public void Dispose()
    {
        foreach (var font in _fonts.Values) font.Dispose();
        foreach (var font in _shapingFonts.Values) font.Dispose();
    }
}

internal enum ItemKind { Text, Space, Tab, Image, Destination }

internal sealed class TextSegment
{
    public required string Text;
    public required ShapedText Shaped;
    public required FontFace Face;
    public required double Size;
    public required TextStyle Style;
    public required (double Ascent, double Descent, double Leading) Metrics;
    public TextDirection Direction;
    public SKColor Color;
    public string? Url;
    public double Shift;
    public FieldKind? Field;
    public int FieldOffset;
    public double Width => Shaped.Width;
}

internal sealed class LineItem
{
    public ItemKind Kind;
    public double X;
    public double Width;
    public string Text = string.Empty;
    public ShapedText Shaped = ShapedText.Empty;
    public TextSegment? Source;
    public string? Url;
    public ImageSource? Image;
    public Drawing? Drawing;
    public double Height;
    public string? Destination;

    public TextDirection Direction => Source?.Direction ?? TextDirection.Neutral;
}

internal readonly record struct LineSegment(double Left, double Width, double GapBefore = 0);

internal delegate LineSegment LineGeometry(double yOffset, double estimatedHeight);

internal sealed class LaidOutLine
{
    public const int NotStarted = -1;
    public const int StartsInsideAWord = -2;

    public List<LineItem> Items { get; } = [];
    public double Height;
    public double Baseline;
    public double Width;
    public double Indent;
    public double Offset;
    public double AvailableWidth;
    public bool EndsWithBreak;
    public bool EndsPage;
    public (double Ascent, double Descent, double Leading)? Trimmed;
    public int FirstAtom = NotStarted;
}

internal static class TextLayout
{
    const double SuperscriptScale = 0.65;
    const double SuperscriptRise = 0.33;
    const double SubscriptDrop = 0.12;
    const double StrikeHeight = 0.3;
    const double FitTolerance = 0.01;
    const double MaxSpaceNarrowing = 0.25;
    const double DeviceMetricsSlack = 0.001;
    const int ZeroWidthSpace = 0x200B;
    const int ZeroWidthJoiner = 0x200D;

    enum AtomKind { Word, Space, Tab, Break, Image, Marker }

    sealed class Atom
    {
        public AtomKind Kind;
        public List<TextSegment> Segments = [];
        public bool Breakable = true;
        public bool EndsPage;
        public ImageSource? Image;
        public Drawing? Drawing;
        public double Width, Height;
        public string? Url;
        public string? Marker;

        public double Extent => Kind == AtomKind.Image ? Width : Segments.Sum(segment => segment.Width);
    }

    public static List<LaidOutLine> Layout(Paragraph paragraph, double availableWidth, TextMeasurer measurer,
        Func<FieldKind, string> fieldText, LineGeometry? geometry = null, int resumeAtAtom = 0)
    {
        var atoms = BuildAtoms(paragraph, measurer, fieldText);
        var defaultFace = measurer.Resolve(paragraph.DefaultStyle, paragraph.DefaultStyle);
        var defaultMetrics = measurer.Metrics(defaultFace, paragraph.DefaultStyle.Size);
        geometry ??= (_, _) => new LineSegment(0, availableWidth);

        var lines = new LineBreaker(paragraph, atoms, geometry, defaultMetrics, measurer, resumeAtAtom).Run();
        for (var i = 0; i < lines.Count; i++)
        {
            var line = lines[i];
            var first = i == 0 && resumeAtAtom == 0;
            var stretches = paragraph.Alignment == ParagraphAlignment.Justify && i < lines.Count - 1
                && (!line.EndsWithBreak || paragraph.JustifiesLineBreaks) && line.Width < line.AvailableWidth;
            var narrows = paragraph is { Alignment: ParagraphAlignment.Justify, NarrowsSpacesToFit: true, NoWrap: false }
                && line.Width > line.AvailableWidth;
            if (stretches || narrows) Justify(line, line.AvailableWidth);
            line.Indent = line.Offset + paragraph.LeftIndent + (first ? paragraph.FirstLineIndent : 0)
                + Alignment(paragraph.Alignment, line.AvailableWidth, line.Width, paragraph.NoWrap);
        }
        return lines;
    }

    static double Alignment(ParagraphAlignment alignment, double lineWidth, double width, bool allowOverflow)
    {
        var offset = alignment switch
        {
            ParagraphAlignment.Center => (lineWidth - width) / 2,
            ParagraphAlignment.Right => lineWidth - width,
            _ => 0,
        };
        return allowOverflow ? offset : Math.Max(0, offset);
    }

    static List<Atom> BuildAtoms(Paragraph paragraph, TextMeasurer measurer, Func<FieldKind, string> fieldText)
    {
        var atoms = new List<Atom>();
        foreach (var inline in paragraph.Inlines)
        {
            switch (inline)
            {
                case TextRun run:
                    AddText(atoms, run.Text, run.Style, run.Url, null, paragraph.DefaultStyle, measurer);
                    break;
                case FieldRun field:
                    AddText(atoms, Shifted(fieldText(field.Kind), field.Offset), field.Style, null, field.Kind, paragraph.DefaultStyle,
                        measurer, field.Offset);
                    break;
                case TabInline:
                    atoms.Add(new Atom { Kind = AtomKind.Tab });
                    break;
                case LineBreakInline lineBreak:
                    atoms.Add(new Atom { Kind = AtomKind.Break, EndsPage = lineBreak.EndsPage });
                    break;
                case BookmarkInline bookmark:
                    atoms.Add(new Atom { Kind = AtomKind.Marker, Marker = bookmark.Name });
                    break;
                case InlineDrawing chart:
                    atoms.Add(new Atom
                    {
                        Kind = AtomKind.Image, Drawing = chart.Drawing, Width = chart.Drawing.Width, Height = chart.Drawing.Height,
                    });
                    break;
                case InlineImage image:
                    atoms.Add(new Atom
                    {
                        Kind = AtomKind.Image, Image = image.Image, Width = image.Width,
                        Height = image.ResolvedHeight, Url = image.Url,
                    });
                    break;
            }
        }
        return atoms;
    }

    public static TextDirection DirectionOf(string text)
    {
        var ltr = false;
        foreach (var rune in text.EnumerateRunes())
        {
            if (IsRightToLeft(rune.Value)) return TextDirection.RightToLeft;
            if (!ltr && (Rune.IsLetter(rune) || Rune.IsDigit(rune))) ltr = true;
        }
        return ltr ? TextDirection.LeftToRight : TextDirection.Neutral;
    }

    static bool IsRightToLeft(int value) =>
        value is >= 0x0590 and <= 0x08FF
        || value is >= 0xFB1D and <= 0xFDFF
        || value is >= 0xFE70 and <= 0xFEFF
        || value is >= 0x10800 and <= 0x10FFF
        || value is >= 0x1E800 and <= 0x1EFFF;

    static string Shifted(string text, int offset) =>
        offset != 0 && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number)
            ? (number + offset).ToString(CultureInfo.InvariantCulture)
            : text;

    static void AddText(List<Atom> atoms, string text, TextStyle style, string? url, FieldKind? field,
        TextStyle defaults, TextMeasurer measurer, int fieldOffset = 0)
    {
        if (!string.IsNullOrEmpty(text)) new RunAtoms(atoms, style, defaults, measurer, url, field, fieldOffset).Add(text);
    }

    sealed class RunAtoms(List<Atom> atoms, TextStyle style, TextStyle defaults, TextMeasurer measurer, string? url,
        FieldKind? field, int fieldOffset)
    {
        readonly FontFace _primary = measurer.Resolve(style, defaults);
        readonly double _baseSize = style.Size > 0 ? style.Size : defaults.Size;
        readonly StringBuilder _buffer = new();
        Atom? _current;
        FontFace? _face;
        bool _afterJoiner;

        public void Add(string text)
        {
            foreach (var rune in text.EnumerateRunes())
            {
                var value = rune.Value;
                if (value == '\r' || IsIgnorable(value)) continue;
                if (value is '\n' or ZeroWidthSpace)
                {
                    Start(value == '\n' ? AtomKind.Break : AtomKind.Space);
                    _current = null;
                    continue;
                }

                var isSpace = Rune.IsWhiteSpace(rune) || IsNoBreakSpace(value);
                var breakable = isSpace && !IsNoBreakSpace(value);
                var kind = isSpace ? AtomKind.Space : AtomKind.Word;
                var face = FaceFor(value, isSpace);

                if (_current == null || _current.Kind != kind || (kind == AtomKind.Space && _current.Breakable != breakable))
                {
                    Start(kind, breakable);
                    _face = face;
                }
                else if (!ReferenceEquals(face, _face))
                {
                    Flush();
                    _face = face;
                }

                _buffer.Append(rune.ToString());
            }
            Flush();
        }

        FontFace FaceFor(int value, bool isSpace)
        {
            // A joiner, selector or skin tone belongs to the emoji before it, and so does what a joiner joins.
            var continuesEmoji = _current?.Kind == AtomKind.Word && _face != null && !ReferenceEquals(_face, _primary)
                && (IsEmojiModifier(value) || _afterJoiner && measurer.HasGlyph(_face, value));
            _afterJoiner = value == ZeroWidthJoiner;

            if (continuesEmoji) return _face!;
            return isSpace || measurer.HasGlyph(_primary, value) ? _primary : measurer.Fonts.Fallback(_primary, value) ?? _primary;
        }

        void Start(AtomKind kind, bool breakable = true)
        {
            Flush();
            _current = new Atom { Kind = kind, Breakable = breakable };
            atoms.Add(_current);
        }

        void Flush()
        {
            if (_current == null || _face == null || _buffer.Length == 0) return;

            var text = _buffer.ToString();
            var raised = style.VerticalAlignment != RunVerticalAlignment.Baseline;
            var size = raised ? _baseSize * SuperscriptScale : _baseSize;
            var direction = _current.Kind == AtomKind.Space ? TextDirection.Neutral : DirectionOf(text);
            var spacing = _current.Kind == AtomKind.Space && style.LetterSpacing < 0 ? 0 : style.LetterSpacing;
            _current.Segments.Add(new TextSegment
            {
                Text = text, Face = _face, Size = size, Style = style,
                Color = style.Color ?? defaults.Color ?? SKColors.Black,
                Metrics = measurer.Metrics(_face, _baseSize),
                Url = url, Field = field, FieldOffset = fieldOffset, Direction = direction,
                Shift = style.VerticalAlignment switch
                {
                    RunVerticalAlignment.Superscript => -_baseSize * SuperscriptRise,
                    RunVerticalAlignment.Subscript => _baseSize * SubscriptDrop,
                    _ => 0,
                },
                Shaped = measurer.Shape(_face, size, text, style.WidthScale, spacing, direction == TextDirection.RightToLeft,
                    style.Kerning, style.Ligatures),
            });
            _buffer.Clear();
        }
    }

    static bool IsNoBreakSpace(int value) => value is 0x00A0 or 0x202F or 0x2007;

    static bool IsEmojiModifier(int value) =>
        value is ZeroWidthJoiner or 0xFE0E or 0xFE0F or 0x20E3
        || value is >= 0x1F3FB and <= 0x1F3FF
        || value is >= 0xE0020 and <= 0xE007F;

    static bool IsIgnorable(int value) =>
        value is 0x200C or 0x00AD or 0x2060 or 0xFEFF
        || value is >= 0x180B and <= 0x180D
        || value is >= 0xE0100 and <= 0xE01EF;

    sealed class LineBreaker(Paragraph paragraph, List<Atom> atoms, LineGeometry geometry,
        (double Ascent, double Descent, double Leading) defaults, TextMeasurer measurer, int resumeAtAtom)
    {
        readonly List<LaidOutLine> _lines = [];
        LaidOutLine _line = new();
        double _x;
        double _yOffset;
        double _gapBefore;
        double _estimate = defaults.Ascent + defaults.Descent + defaults.Leading;
        bool _afterWrap = resumeAtAtom > 0;

        bool OnFirstLine => _lines.Count == 0 && resumeAtAtom == 0;

        double LineWidth => paragraph.NoWrap ? double.MaxValue : _line.AvailableWidth;

        // Word lays text out with the metrics of a 600 dpi device, which come out about a thousandth narrower than the font's own.
        double FitWidth => LineWidth * (1 + DeviceMetricsSlack) + FitTolerance;

        bool Fits(double width) => _x + width <= FitWidth;

        // Measured from Word 2013 and later: a justified line takes one more word when its spaces then need narrowing
        // by no more than a quarter, and by no more than half of what they would be widened by without the word.
        bool FitsWithNarrowerSpaces(double width)
        {
            if (Fits(width)) return true;
            if (paragraph is not { NarrowsSpacesToFit: true, Alignment: ParagraphAlignment.Justify }) return false;

            var spaces = _line.Items.Where(item => item.Kind == ItemKind.Space).Sum(item => item.Width);
            var beforeTheWord = Enumerable.Reverse(_line.Items).TakeWhile(item => item.Kind == ItemKind.Space).Sum(item => item.Width);
            if (spaces <= 0) return false;

            var narrowing = (_x + width - FitWidth) / spaces;
            var isTheOnlyGap = spaces <= beforeTheWord;
            var wideningWithoutTheWord = (LineWidth - (_x - beforeTheWord)) / (spaces - beforeTheWord);
            return narrowing <= MaxSpaceNarrowing && (isTheOnlyGap || narrowing <= wideningWithoutTheWord / 2);
        }

        public List<LaidOutLine> Run()
        {
            StartLine();
            var wordKeptWholeUntil = resumeAtAtom;
            for (var index = resumeAtAtom; index < atoms.Count; index++)
            {
                if (_line.FirstAtom == LaidOutLine.NotStarted) _line.FirstAtom = index;
                var atom = atoms[index];
                switch (atom.Kind)
                {
                    case AtomKind.Break:
                        FinishLine(endsWithBreak: true, atom.EndsPage);
                        _afterWrap = false;
                        break;
                    case AtomKind.Marker:
                        _line.Items.Add(new LineItem { Kind = ItemKind.Destination, X = _x, Destination = atom.Marker });
                        break;
                    case AtomKind.Tab:
                        PlaceTab(index);
                        break;
                    case AtomKind.Space when atom.Breakable:
                        if (!_afterWrap || _x != 0) Place(atom);
                        break;
                    case AtomKind.Image:
                        PlaceAlone(atom, index);
                        break;
                    default:
                        if (index >= wordKeptWholeUntil) wordKeptWholeUntil = WrapBeforeWordSpanningRuns(index);
                        if (index < wordKeptWholeUntil) Place(atom);
                        else PlaceAlone(atom, index);
                        break;
                }
            }

            FinishLine(endsWithBreak: false);
            return _lines;
        }

        int WrapBeforeWordSpanningRuns(int index)
        {
            var end = index;
            double width = 0;
            while (end < atoms.Count && atoms[end] is { Kind: AtomKind.Word or AtomKind.Marker } or { Kind: AtomKind.Space, Breakable: false })
                width += atoms[end++].Extent;

            if (width > LineWidth + FitTolerance) return index;
            if (!FitsWithNarrowerSpaces(width) && _line.Items.Count > 0) Wrap(index);
            return end;
        }

        void PlaceAlone(Atom atom, int index)
        {
            var width = atom.Extent;
            if (!FitsWithNarrowerSpaces(width) && _line.Items.Count > 0) Wrap(index);
            if (width > LineWidth + FitTolerance && atom.Kind == AtomKind.Word) CutAcrossLines(atom);
            else Place(atom);
        }

        void PlaceTab(int index)
        {
            // Word measures tab stops from the margin, so a line that starts further in is that much closer to them.
            var start = paragraph.TabsFromMargin ? paragraph.LeftIndent + (OnFirstLine ? paragraph.FirstLineIndent : 0) : 0;
            if (TabTarget(paragraph, atoms, index, _x + start, LineWidth + start) - start is not { } target)
            {
                if (_line.Items.Count > 0) FinishLine(endsWithBreak: false);
                _afterWrap = true;
                return;
            }
            _line.Items.Add(new LineItem { Kind = ItemKind.Tab, X = _x, Width = target - _x });
            _x = target;
        }

        void Wrap(int nextAtom)
        {
            FinishLine(endsWithBreak: false);
            _line.FirstAtom = nextAtom;
            _afterWrap = true;
        }

        void StartLine()
        {
            var segment = geometry(_yOffset, _estimate);
            _line.Offset = segment.Left;
            _line.AvailableWidth = Math.Max(segment.Width - paragraph.LeftIndent - paragraph.RightIndent
                - (OnFirstLine ? paragraph.FirstLineIndent : 0), 1);
            _gapBefore = segment.GapBefore;
            _x = 0;
        }

        void FinishLine(bool endsWithBreak, bool endsPage = false)
        {
            TrimTrailingSpaces(_line);
            _line.EndsWithBreak = endsWithBreak;
            _line.EndsPage = endsPage;
            Reorder(_line, paragraph.RightToLeft);
            Measure(paragraph, _line, defaults);
            _line.Height += _gapBefore;
            _line.Baseline += _gapBefore;
            _yOffset += _line.Height;
            _estimate = _line.Height - _gapBefore;
            _lines.Add(_line);
            _line = new LaidOutLine();
            StartLine();
        }

        void Place(Atom atom)
        {
            if (atom.Kind == AtomKind.Image)
            {
                _line.Items.Add(new LineItem
                {
                    Kind = ItemKind.Image, X = _x, Width = atom.Width, Height = atom.Height,
                    Image = atom.Image, Drawing = atom.Drawing, Url = atom.Url,
                });
                _x += atom.Width;
                return;
            }

            var kind = atom.Kind == AtomKind.Space ? ItemKind.Space : ItemKind.Text;
            foreach (var segment in atom.Segments) Add(segment, kind, segment.Shaped, segment.Text);
        }

        void Add(TextSegment segment, ItemKind kind, ShapedText shaped, string text)
        {
            _line.Items.Add(new LineItem
            {
                Kind = kind, X = _x, Width = shaped.Width, Text = text, Shaped = shaped, Source = segment, Url = segment.Url,
            });
            _x += shaped.Width;
        }

        void CutAcrossLines(Atom atom)
        {
            _afterWrap = true;
            foreach (var segment in atom.Segments)
            {
                var isPageNumberOrCount = segment.Field != null;
                if (isPageNumberOrCount)
                {
                    Add(segment, ItemKind.Text, segment.Shaped, segment.Text);
                    continue;
                }

                var runes = segment.Text.EnumerateRunes().Select(rune => rune.ToString()).ToList();
                for (var start = 0; start < runes.Count;)
                {
                    var (text, shaped, length) = LongestThatFits(segment, runes, start);
                    if (_x > 0 && !Fits(shaped.Width) && _line.Items.Count > 0)
                    {
                        BreakInsideWord();
                        continue;
                    }

                    Add(segment, ItemKind.Text, shaped, text);
                    start += length;
                    if (start < runes.Count) BreakInsideWord();
                }
            }
        }

        (string Text, ShapedText Shaped, int Length) LongestThatFits(TextSegment segment, List<string> runes, int start)
        {
            var text = runes[start];
            var shaped = Shape(segment, text, measurer);
            var length = 1;
            while (start + length < runes.Count)
            {
                var longer = text + runes[start + length];
                var longerShaped = Shape(segment, longer, measurer);
                if (!Fits(longerShaped.Width)) break;
                (text, shaped) = (longer, longerShaped);
                length++;
            }
            return (text, shaped, length);
        }

        void BreakInsideWord()
        {
            FinishLine(endsWithBreak: false);
            _line.FirstAtom = LaidOutLine.StartsInsideAWord;
        }
    }

    static ShapedText Shape(TextSegment segment, string text, TextMeasurer measurer) =>
        measurer.Shape(segment.Face, segment.Size, text, segment.Style.WidthScale, segment.Style.LetterSpacing,
            segment.Direction == TextDirection.RightToLeft, segment.Style.Kerning, segment.Style.Ligatures);

    // Spaces at the end of a line take no width, yet their font still counts towards the height of the line.
    static void TrimTrailingSpaces(LaidOutLine line)
    {
        while (line.Items.Count > 0 && line.Items[^1].Kind == ItemKind.Space)
        {
            var space = line.Items[^1].Source!.Metrics;
            var (ascent, descent, leading) = line.Trimmed ?? default;
            line.Trimmed = (Math.Max(ascent, space.Ascent), Math.Max(descent, space.Descent), Math.Max(leading, space.Leading));
            line.Items.RemoveAt(line.Items.Count - 1);
        }
    }

    static void Reorder(LaidOutLine line, bool rightToLeft)
    {
        var items = line.Items;
        if (items.Count == 0) return;
        var baseLevel = rightToLeft ? 1 : 0;
        var levels = new int[items.Count];
        var hasRtl = rightToLeft;

        for (var i = 0; i < items.Count; i++)
        {
            levels[i] = items[i].Direction switch
            {
                TextDirection.RightToLeft => 1,
                TextDirection.LeftToRight => rightToLeft ? 2 : 0,
                _ => -1,
            };
            if (items[i].Direction == TextDirection.RightToLeft) hasRtl = true;
        }
        if (!hasRtl) return;

        for (var i = 0; i < levels.Length; i++)
        {
            if (levels[i] >= 0) continue;
            var before = i > 0 ? levels[i - 1] : baseLevel;
            var next = i + 1;
            while (next < levels.Length && levels[next] < 0) next++;
            var after = next < levels.Length ? levels[next] : baseLevel;
            var resolved = before == after ? before : baseLevel;
            for (var k = i; k < next; k++) levels[k] = resolved;
        }

        var order = Enumerable.Range(0, items.Count).ToList();
        for (var level = levels.Max(); level >= 1; level--)
        {
            var start = -1;
            for (var i = 0; i <= order.Count; i++)
            {
                var inRun = i < order.Count && levels[order[i]] >= level;
                if (inRun && start < 0) start = i;
                if (!inRun && start >= 0)
                {
                    order.Reverse(start, i - start);
                    start = -1;
                }
            }
        }

        var reordered = order.Select(index => items[index]).ToList();
        double x = 0;
        foreach (var item in reordered)
        {
            item.X = x;
            x += item.Width;
        }
        items.Clear();
        items.AddRange(reordered);
    }

    static double? TabTarget(Paragraph paragraph, List<Atom> atoms, int tabIndex, double x, double lineWidth)
    {
        var extent = atoms.Skip(tabIndex + 1).TakeWhile(atom => atom.Kind is not (AtomKind.Tab or AtomKind.Break)).Sum(atom => atom.Extent);

        foreach (var stop in paragraph.TabStops?.OrderBy(stop => stop.Position) ?? Enumerable.Empty<TabStop>())
        {
            if (stop.Position <= x + FitTolerance) continue;
            var target = stop.Alignment switch
            {
                TabAlignment.Right => stop.Position - extent,
                TabAlignment.Center => stop.Position - extent / 2,
                _ => stop.Position,
            };
            if (target < x) target = stop.Position;
            return target <= lineWidth + FitTolerance ? target : null;
        }

        var next = (Math.Floor(x / LayoutDefaults.TabStopIntervalPoints + 0.001) + 1) * LayoutDefaults.TabStopIntervalPoints;
        return next <= lineWidth + FitTolerance ? next : null;
    }

    static void Measure(Paragraph paragraph, LaidOutLine line, (double Ascent, double Descent, double Leading) defaults)
    {
        var (ascent, descent, leading) = line.Trimmed ?? default;
        var hasText = line.Trimmed != null;
        foreach (var item in line.Items)
        {
            if (item.Source is { } source)
            {
                hasText = true;
                ascent = Math.Max(ascent, source.Metrics.Ascent);
                descent = Math.Max(descent, source.Metrics.Descent);
                leading = Math.Max(leading, source.Metrics.Leading);
            }
            else if (item.Kind == ItemKind.Image)
            {
                ascent = Math.Max(ascent, item.Height);
            }
        }
        if (!hasText)
        {
            if (ascent == 0) ascent = defaults.Ascent;
            descent = Math.Max(descent, line.Items.Any(i => i.Kind == ItemKind.Image) ? 0 : defaults.Descent);
            leading = defaults.Leading;
        }

        var natural = ascent + descent + leading;
        var height = natural;
        if (paragraph.LineSpacing is { } spacing && spacing > 0)
        {
            height = paragraph.LineSpacingRule switch
            {
                LineSpacingRule.Exactly => spacing,
                LineSpacingRule.AtLeast => Math.Max(natural, spacing),
                _ => natural * spacing,
            };
        }

        if (paragraph.LineGapBelow is { } gap) height = natural + gap;

        line.Height = height;
        line.Baseline = paragraph.LineGapBelow != null ? leading + ascent
            : paragraph.LineSpacingRule == LineSpacingRule.Exactly && paragraph.LineSpacing > 0
                ? Math.Max(height - descent - leading, 0)
                : ascent + (height - natural);

        line.Width = line.Items.Count == 0 ? 0 : line.Items.Max(i => i.X + i.Width);
    }

    static void Justify(LaidOutLine line, double lineWidth)
    {
        var spaces = line.Items.Where(item => item.Kind == ItemKind.Space).ToList();
        if (spaces.Count == 0) return;

        var extra = Math.Max(lineWidth - line.Width, -MaxSpaceNarrowing * spaces.Sum(space => space.Width));
        var share = extra / spaces.Count;
        double shift = 0;
        foreach (var item in line.Items)
        {
            item.X += shift;
            if (item.Kind != ItemKind.Space) continue;
            item.Width += share;
            shift += share;
        }
        line.Width += extra;
    }

    public static void Emit(LaidOutLine line, double x, double y, Func<FieldKind, string> fieldText,
        TextMeasurer measurer, List<DrawOp> ops)
    {
        var left = x + line.Indent;
        var baseline = y + line.Baseline;
        LinkOp? link = null;

        foreach (var item in line.Items)
        {
            var itemX = left + item.X;
            if (item.Source is { } source)
                EmitText(item, source, itemX, y, baseline, line.Height, fieldText, measurer, ops);
            else if (item.Kind == ItemKind.Image)
                ops.Add(item.Drawing is { } drawing
                    ? new DrawingOp(itemX, baseline - item.Height, drawing)
                    : new ImageOp(item.Image!, itemX, baseline - item.Height, item.Width, item.Height));
            else if (item.Kind == ItemKind.Destination)
                ops.Add(new DestinationOp(item.Destination!, itemX, y));

            link = ExtendLink(link, item, itemX, y, line.Height, ops);
        }
        if (link != null) ops.Add(link);
    }

    static LinkOp? ExtendLink(LinkOp? open, LineItem item, double x, double y, double height, List<DrawOp> ops)
    {
        const double touching = 0.5;
        if (open != null && open.Url == item.Url && Math.Abs(x - (open.X + open.Width)) < touching)
            return open with { Width = x + item.Width - open.X };

        if (open != null) ops.Add(open);
        return item.Url == null ? null : new LinkOp(x, y, item.Width, height, item.Url);
    }

    static void EmitText(LineItem item, TextSegment source, double x, double top, double baseline, double lineHeight,
        Func<FieldKind, string> fieldText, TextMeasurer measurer, List<DrawOp> ops)
    {
        var (text, shaped, width) = (item.Text, item.Shaped, item.Width);
        if (source.Field is { } field)
        {
            text = Shifted(fieldText(field), source.FieldOffset);
            shaped = Shape(source, text, measurer);
            width = shaped.Width;
        }

        var style = source.Style;
        var textBaseline = baseline + source.Shift;
        if (style.Highlight is { } highlight) ops.Add(new FillRectOp(x, top, width, lineHeight, highlight));
        ops.Add(new TextOp(text, shaped, source.Face, source.Size, source.Color, x, textBaseline, style.WidthScale));

        var underline = item.Kind == ItemKind.Text || !style.UnderlineSkipsSpaces ? style.Underline : null;
        if (underline == null && style.Strike == StrikeStyle.None) return;

        var (position, thickness) = measurer.Underline(source.Face, source.Size);
        void Rule(double ruleY, LinePattern pattern = LinePattern.Solid) =>
            ops.Add(new LineOp(x, ruleY, x + width, ruleY, thickness, source.Color, pattern));

        if (underline is { } pattern) Rule(textBaseline + position, pattern);
        var strikeY = textBaseline - source.Metrics.Ascent * StrikeHeight;
        if (style.Strike == StrikeStyle.Single) Rule(strikeY);
        if (style.Strike == StrikeStyle.Double)
        {
            Rule(strikeY - thickness);
            Rule(strikeY + thickness);
        }
    }
}
