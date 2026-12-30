using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace PDFConverter;

internal sealed record SheetHeader(TextStyle Style, ImageStore Images, string? SheetName, string? FileName, ConversionOptions Options);

internal static class ExcelHeaderFooter
{
    const int MaxFontSize = 409;

    sealed record Source(TextStyle Style, Dictionary<string, InlineImage> Pictures, string? SheetName, string? FileName,
        DateTime Now);

    public static void Apply(Section section, OpenXmlPartRootElement sheet, OpenXmlPart part, SheetHeader header, double gridShift)
    {
        var headerFooter = sheet.Elements<S.HeaderFooter>().FirstOrDefault();
        if (headerFooter == null) return;

        section.DifferentFirstPage = headerFooter.DifferentFirst?.Value == true;
        section.OddAndEvenPages = headerFooter.DifferentOddEven?.Value == true;

        var source = new Source(header.Style, Pictures(sheet, part, header), header.SheetName, header.FileName, header.Options.Now);
        void Fill(HeaderFooter target, string? text, string place) =>
            target.Blocks.AddRange(Paragraphs(text, place, section.ContentWidth, source, gridShift));

        Fill(section.PrimaryHeader, headerFooter.OddHeader?.Text, "H");
        Fill(section.PrimaryFooter, headerFooter.OddFooter?.Text, "F");
        Fill(section.FirstPageHeader, headerFooter.FirstHeader?.Text, "HFIRST");
        Fill(section.FirstPageFooter, headerFooter.FirstFooter?.Text, "FFIRST");
        Fill(section.EvenPageHeader, headerFooter.EvenHeader?.Text, "HEVEN");
        Fill(section.EvenPageFooter, headerFooter.EvenFooter?.Text, "FEVEN");
    }

    // Measured from Excel's print: the room it leaves above header text and below footer text, per point of font size.
    const double HeaderGapRatio = 0.0955;
    const double FooterGapRatio = 0.168;

    static IEnumerable<Paragraph> Paragraphs(string? text, string place, double width, Source source, double gridShift)
    {
        var sections = Parse(text ?? string.Empty, place, source);
        if (sections.All(lines => lines.All(line => line.Count == 0))) yield break;

        var lineCount = sections.Max(lines => lines.Count);
        for (var i = 0; i < lineCount; i++)
        {
            var paragraph = new Paragraph
            {
                DefaultStyle = source.Style,
                TabStops = [new TabStop(width / 2, TabAlignment.Center), new TabStop(width, TabAlignment.Right)],
                LeftIndent = -gridShift,
                RightIndent = gridShift,
                SpaceBefore = place[0] == 'H' && i == 0 ? HeaderGapRatio * source.Style.Size : 0,
                SpaceAfter = place[0] == 'F' && i == lineCount - 1 ? FooterGapRatio * source.Style.Size : 0,
            };
            for (var s = 0; s < sections.Length; s++)
            {
                if (s > 0) paragraph.Add(new TabInline());
                // A footer grows upwards, so its shorter sections line up with the last line.
                var line = place[0] == 'F' ? i - (lineCount - sections[s].Count) : i;
                if (line >= 0 && line < sections[s].Count) paragraph.Inlines.AddRange(sections[s][line]);
            }
            yield return paragraph;
        }
    }

    /// <summary>The left, centre and right sections, each as lines of inlines.</summary>
    static List<List<Inline>>[] Parse(string text, string place, Source source) => new CodeReader(text, place, source).Read();

    sealed class CodeReader(string text, string place, Source source)
    {
        readonly List<List<Inline>>[] _sections = [[[]], [[]], [[]]];
        readonly StringBuilder _buffer = new();
        TextStyle _style = source.Style;
        int _current = 1;
        int _at;

        public List<List<Inline>>[] Read()
        {
            for (_at = 0; _at < text.Length; _at++)
            {
                var c = text[_at];
                if (c == '\n')
                {
                    Flush();
                    _sections[_current].Add([]);
                }
                else if (c == '&' && _at + 1 < text.Length)
                {
                    var code = text[++_at];
                    if (!Content(code) && !Formatting(code) && !char.IsLetter(code)) _buffer.Append('&').Append(code);
                }
                else if (c != '\r')
                {
                    _buffer.Append(c);
                }
            }
            Flush();
            return _sections;
        }

        void Flush()
        {
            if (_buffer.Length == 0) return;
            _sections[_current][^1].Add(new TextRun(_buffer.ToString(), _style));
            _buffer.Clear();
        }

        void Add(Inline inline)
        {
            Flush();
            _sections[_current][^1].Add(inline);
        }

        void Restyle(TextStyle changed)
        {
            Flush();
            _style = changed;
        }

        void StartSection(int index)
        {
            Restyle(source.Style);
            _current = index;
        }

        bool Content(char code)
        {
            switch (char.ToUpperInvariant(code))
            {
                case 'L': StartSection(0); break;
                case 'C': StartSection(1); break;
                case 'R': StartSection(2); break;
                case '&': _buffer.Append('&'); break;
                case 'P': Add(new FieldRun(FieldKind.Page, _style) { Offset = PageOffset() }); break;
                case 'N': Add(new FieldRun(FieldKind.NumPages, _style)); break;
                case 'D': _buffer.Append(source.Now.ToString("d", CultureInfo.CurrentCulture)); break;
                case 'T': _buffer.Append(source.Now.ToString("t", CultureInfo.CurrentCulture)); break;
                case 'F': _buffer.Append(source.FileName); break;
                case 'A': _buffer.Append(source.SheetName); break;
                case 'G':
                    if (source.Pictures.TryGetValue("LCR"[_current] + place, out var picture)) Add(picture);
                    break;
                default: return false;
            }
            return true;
        }

        int PageOffset()
        {
            var end = _at + 2;
            while (end < text.Length && char.IsAsciiDigit(text[end])) end++;
            if (_at + 1 >= text.Length || text[_at + 1] is not ('+' or '-')
                || !int.TryParse(text.AsSpan(_at + 1, end - _at - 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var offset))
                return 0;
            _at = end - 1;
            return offset;
        }

        bool Formatting(char code)
        {
            switch (char.ToUpperInvariant(code))
            {
                case 'B': Restyle(_style with { Bold = !_style.Bold }); break;
                case 'I': Restyle(_style with { Italic = !_style.Italic }); break;
                case 'U' or 'E': Restyle(_style with { Underline = _style.Underline == null ? LinePattern.Solid : null }); break;
                case 'S':
                    Restyle(_style with { Strike = _style.Strike == StrikeStyle.None ? StrikeStyle.Single : StrikeStyle.None });
                    break;
                case 'X': Restyle(_style with { VerticalAlignment = Toggle(_style, RunVerticalAlignment.Superscript) }); break;
                case 'Y': Restyle(_style with { VerticalAlignment = Toggle(_style, RunVerticalAlignment.Subscript) }); break;
                case '"':
                    var close = text.IndexOf('"', _at + 1);
                    if (close < 0) close = text.Length;
                    Restyle(WithFont(_style, source.Style, text[(_at + 1)..close]));
                    _at = close;
                    break;
                case 'K':
                    var end = Math.Min(_at + 7, text.Length);
                    if (ColorUtils.TryParse(text[(_at + 1)..end], out var color)) Restyle(_style with { Color = color });
                    _at = end - 1;
                    break;
                case >= '0' and <= '9':
                    var start = _at;
                    while (_at + 1 < text.Length && char.IsAsciiDigit(text[_at + 1])) _at++;
                    if (int.TryParse(text.AsSpan(start, _at + 1 - start), NumberStyles.None, CultureInfo.InvariantCulture, out var size)
                        && size is > 0 and <= MaxFontSize)
                        Restyle(_style with { Size = size });
                    break;
                default: return false;
            }
            return true;
        }
    }

    static RunVerticalAlignment Toggle(TextStyle style, RunVerticalAlignment alignment) =>
        style.VerticalAlignment == alignment ? RunVerticalAlignment.Baseline : alignment;

    // The code reads "family,style"; a family of "-" keeps the default font.
    static TextStyle WithFont(TextStyle style, TextStyle fallback, string code)
    {
        var parts = code.Split(',', 2);
        var family = parts[0].Trim();
        var variant = parts.Length > 1 ? parts[1] : string.Empty;
        return style with
        {
            FontFamily = family is "" or "-" ? fallback.FontFamily : family,
            Bold = variant.Contains("Bold", StringComparison.OrdinalIgnoreCase),
            Italic = variant.Contains("Italic", StringComparison.OrdinalIgnoreCase),
        };
    }

    /// <summary>Header and footer pictures by the id of their VML shape: section letter, H or F, then FIRST or EVEN.</summary>
    static Dictionary<string, InlineImage> Pictures(OpenXmlPartRootElement sheet, OpenXmlPart sheetPart, SheetHeader header)
    {
        var pictures = new Dictionary<string, InlineImage>(StringComparer.OrdinalIgnoreCase);
        var id = sheet.Elements<S.LegacyDrawingHeaderFooter>().FirstOrDefault()?.Id?.Value;
        if (id == null || !sheetPart.TryGetPartById(id, out var part) || part is not VmlDrawingPart drawing) return pictures;

        XDocument document;
        try
        {
            using var stream = drawing.GetStream();
            document = XDocument.Load(stream);
        }
        catch (XmlException ex)
        {
            header.Options.Warning?.Invoke(new ConversionWarning("header-pictures-not-read",
                $"The pictures of the header and footer could not be read: {ex.Message}", header.SheetName));
            return pictures;
        }

        foreach (var shape in document.Descendants().Where(element => element.Name.LocalName == "shape"))
        {
            var relationship = shape.Elements().FirstOrDefault(element => element.Name.LocalName == "imagedata")
                ?.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == "relid")?.Value;
            if (shape.Attribute("id")?.Value is not { } shapeId || relationship == null
                || !drawing.TryGetPartById(relationship, out var imagePart)) continue;

            using var data = imagePart.GetStream();
            using var buffer = new MemoryStream();
            data.CopyTo(buffer);
            var style = VmlStyle.Parse(shape.Attribute("style")?.Value);
            var (width, height) = (VmlStyle.Points(style.GetValueOrDefault("width")), VmlStyle.Points(style.GetValueOrDefault("height")));
            if (header.Images.Get(buffer.ToArray()) is { } image && width > 0)
                pictures[shapeId] = new InlineImage(image, width, height > 0 ? height : null);
        }
        return pictures;
    }
}
