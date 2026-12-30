using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using V = DocumentFormat.OpenXml.Vml;

namespace PDFConverter;

internal enum ImageWrap { None, Square, Tight, Through, TopAndBottom }

internal sealed record WordImage(
    byte[] Bytes,
    long? ExtentCxEmu = null,
    long? ExtentCyEmu = null,
    string? WrapText = null,
    bool IsBackground = false,
    bool IsAnchor = false,
    long? OffsetXEmu = null,
    long? OffsetYEmu = null,
    int CropLeft = 0,
    int CropTop = 0,
    int CropRight = 0,
    int CropBottom = 0,
    string? HyperlinkUrl = null,
    string? HorizontalRelativeFrom = null,
    string? VerticalRelativeFrom = null,
    ImageWrap Wrap = ImageWrap.None,
    double DistanceTop = 0,
    double DistanceBottom = 0,
    double DistanceLeft = 0,
    double DistanceRight = 0)
{
    public double WidthPoints => ExtentCxEmu.HasValue
        ? Units.EmuToPoints(ExtentCxEmu.Value) : LayoutDefaults.ImageSizePoints;

    public double HeightPoints => ExtentCyEmu.HasValue
        ? Units.EmuToPoints(ExtentCyEmu.Value) : LayoutDefaults.ImageSizePoints;

    public bool IsPositionedAnchor => IsAnchor && OffsetXEmu.HasValue;
}

internal static class WordImageExtractor
{
    const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static List<WordImage> Extract(OpenXmlPart owner, OpenXmlElement scope)
    {
        var images = new List<WordImage>();
        foreach (var blip in scope.Descendants<A.Blip>())
        {
            if (WordHelpers.GetImageBytes(owner, blip.Embed?.Value ?? blip.Link?.Value) is { } bytes
                && ReadDrawing(owner, blip, bytes) is { } image)
                images.Add(image);
        }

        // A picture saved both ways keeps a VML copy only as a fallback for older readers.
        foreach (var data in scope.Descendants<V.ImageData>().Where(data => !data.Ancestors().Any(a => a.LocalName is "Fallback" or "group")))
        {
            var relationshipId = data.RelationshipId?.Value ?? data.Attribute("id") ?? data.Attribute("href");
            if (WordHelpers.GetImageBytes(owner, relationshipId) is { } bytes) images.Add(ReadVml(data, bytes));
        }
        return images;
    }

    public static OpenXmlPart OwnerOf(OpenXmlElement element, MainDocumentPart fallback)
    {
        var root = element as OpenXmlPartRootElement ?? element.Ancestors<OpenXmlPartRootElement>().FirstOrDefault();
        return root?.OpenXmlPart ?? fallback;
    }

    static WordImage? ReadDrawing(OpenXmlPart owner, A.Blip blip, byte[] bytes)
    {
        var frame = blip.Ancestors().FirstOrDefault(a => a.LocalName is "anchor" or "inline");
        if (frame == null) return new WordImage(bytes);

        var isAnchor = frame.LocalName == "anchor";
        var (horizontalFrom, offsetX) = isAnchor ? ReadPosition(frame, "positionH") : default;
        var (verticalFrom, offsetY) = isAnchor ? ReadPosition(frame, "positionV") : default;
        var extent = frame.Find("extent");
        var (cx, cy) = (extent.LongAttribute("cx"), extent.LongAttribute("cy"));
        var isBackground = frame.Attribute("behindDoc") is "1" or "true";

        if (IsInsideGroupShape(blip))
        {
            if (ResolveGroupPlacement(blip) is not { } placement) return null;
            (offsetX, offsetY) = ((offsetX ?? 0) + placement.X, (offsetY ?? 0) + placement.Y);
            (cx, cy) = (placement.Cx, placement.Cy);
            (isAnchor, isBackground) = (true, false);
        }

        var wrap = frame.Descendants().FirstOrDefault(d => WrapOf(d.LocalName) != ImageWrap.None || d.LocalName == "wrapNone");
        var crop = blip.Parent.Find("srcRect");
        return new WordImage(bytes, cx, cy, wrap.Attribute("wrapText"), isBackground, isAnchor, offsetX, offsetY,
            Crop(crop, "l"), Crop(crop, "t"), Crop(crop, "r"), Crop(crop, "b"),
            ReadHyperlink(owner, frame), horizontalFrom, verticalFrom, WrapOf(wrap?.LocalName),
            Distance(frame, "distT"), Distance(frame, "distB"), Distance(frame, "distL"), Distance(frame, "distR"));
    }

    static WordImage ReadVml(V.ImageData data, byte[] bytes)
    {
        var shape = data.Ancestors().FirstOrDefault(a => a.LocalName is "shape" or "rect");
        var style = VmlStyle.Of(shape);
        long? Emu(string name) =>
            style.TryGetValue(name, out var value) ? (long)(VmlStyle.Points(value) * Units.EmuPerPoint) : null;

        var floats = style.GetValueOrDefault("position") == "absolute";
        return new WordImage(bytes, Emu("width"), Emu("height"))
        {
            IsAnchor = floats,
            IsBackground = floats && Units.TryParseLong(style.GetValueOrDefault("z-index"), out var order) && order < 0,
            OffsetXEmu = floats ? Emu("margin-left") ?? 0 : null,
            OffsetYEmu = floats ? Emu("margin-top") ?? 0 : null,
            HorizontalRelativeFrom = style.GetValueOrDefault("mso-position-horizontal-relative"),
            VerticalRelativeFrom = style.GetValueOrDefault("mso-position-vertical-relative"),
            Wrap = WrapOf(shape.Find("wrap").Attribute("type")),
        };
    }

    static ImageWrap WrapOf(string? name) => name switch
    {
        "wrapSquare" or "square" => ImageWrap.Square,
        "wrapTight" or "tight" => ImageWrap.Tight,
        "wrapThrough" or "through" => ImageWrap.Through,
        "wrapTopAndBottom" or "topAndBottom" => ImageWrap.TopAndBottom,
        _ => ImageWrap.None,
    };

    // Each enclosing group maps its child box (chOff/chExt) onto its own box (off/ext), so the transforms compose outward.
    internal static (long X, long Y, long Cx, long Cy)? ResolveGroupPlacement(OpenXmlElement element)
    {
        var shape = element.LocalName is "pic" or "wsp" ? element : element.Ancestors().FirstOrDefault(a => a.LocalName is "pic" or "wsp");
        var transform = shape.Find("xfrm");
        if (transform == null) return null;

        var (x, y, cx, cy) = Box(transform, "off", "ext");
        if (cx <= 0 || cy <= 0) return null;

        foreach (var group in element.Ancestors().Where(a => a.LocalName is "wgp" or "grpSp"))
        {
            var groupTransform = group.ChildElements
                .FirstOrDefault(c => c.LocalName == "grpSpPr")
                ?.ChildElements.FirstOrDefault(c => c.LocalName == "xfrm");
            if (groupTransform == null) continue;

            var (groupX, groupY, groupCx, groupCy) = Box(groupTransform, "off", "ext");
            var child = Box(groupTransform, "chOff", "chExt");
            if (child.Cx <= 0 || child.Cy <= 0) continue;

            var (scaleX, scaleY) = (groupCx / child.Cx, groupCy / child.Cy);
            (x, y) = (groupX + (x - child.X) * scaleX, groupY + (y - child.Y) * scaleY);
            (cx, cy) = (cx * scaleX, cy * scaleY);
        }

        return ((long)x, (long)y, (long)cx, (long)cy);
    }

    static (double X, double Y, double Cx, double Cy) Box(OpenXmlElement transform, string offset, string extent)
    {
        double Value(string localName, string attribute) => Units.TryParseDouble(
            transform.ChildElements.FirstOrDefault(c => c.LocalName == localName).Attribute(attribute), out var value) ? value : 0;
        return (Value(offset, "x"), Value(offset, "y"), Value(extent, "cx"), Value(extent, "cy"));
    }

    internal static (string? RelativeFrom, long? Offset) ReadPosition(OpenXmlElement frame, string localName)
    {
        var position = frame.Find(localName);
        return (position.Attribute("relativeFrom"),
            Units.TryParseLong(position.Find("posOffset")?.InnerText, out var offset) ? offset : null);
    }

    static int Crop(OpenXmlElement? sourceRectangle, string edge) =>
        Units.TryParseInt(sourceRectangle.Attribute(edge), out var value) ? value : 0;

    static string? ReadHyperlink(OpenXmlPart owner, OpenXmlElement frame)
    {
        var link = frame.ChildElements.FirstOrDefault(e => e.LocalName == "docPr")
            ?.ChildElements.FirstOrDefault(e => e.LocalName == "hlinkClick");
        var relationshipId = link?.GetAttributes()
            .FirstOrDefault(a => a.LocalName == "id" && a.NamespaceUri == RelationshipsNamespace).Value;
        return WordHelpers.HyperlinkTarget(owner, relationshipId);
    }

    static double Distance(OpenXmlElement frame, string attribute) =>
        frame.LongAttribute(attribute) is { } emu ? Units.EmuToPoints(emu) : 0;

    internal static bool IsInsideGroupShape(OpenXmlElement element) =>
        element.Ancestors().Any(a => a.LocalName is "wgp" or "wGrp" or "grpSp");
}

internal sealed record WordLine(
    long OffsetXEmu,
    long OffsetYEmu,
    long LengthEmu,
    string? Color,
    string? HorizontalRelativeFrom,
    string? VerticalRelativeFrom,
    long HeightEmu = 0,
    string? Fill = null,
    long? LineWidthEmu = null)
{
    public double LeftPoints => Units.EmuToPoints(OffsetXEmu);
    public double TopPoints => Units.EmuToPoints(OffsetYEmu);
    public double LengthPoints => Units.EmuToPoints(LengthEmu);
    public double HeightPoints => Units.EmuToPoints(HeightEmu);
}

internal static class WordLineExtractor
{
    public static List<WordLine> Extract(OpenXmlElement scope)
    {
        var lines = new List<WordLine>();
        foreach (var shape in scope.Descendants().Where(d => d.LocalName == "wsp"))
        {
            var kind = shape.Find("prstGeom").Attribute("prst");
            var outline = shape.Find("ln");
            var isBox = kind == "rect" && shape.Find("txbx") == null
                && outline?.ChildElements.Any(c => c.LocalName == "noFill") != true;
            var frame = shape.Ancestors().FirstOrDefault(a => a.LocalName == "anchor");
            if ((kind != "line" && !isBox) || frame == null) continue;

            var extent = shape.Find("xfrm")?.ChildElements.FirstOrDefault(c => c.LocalName == "ext") ?? frame.Find("extent");
            var (length, height) = (extent.LongAttribute("cx") ?? 0, extent.LongAttribute("cy") ?? 0);
            if (length <= 0 || (isBox ? height <= 0 : Math.Abs(height) > length)) continue;

            var (horizontalFrom, offsetX) = WordImageExtractor.ReadPosition(frame, "positionH");
            var (verticalFrom, offsetY) = WordImageExtractor.ReadPosition(frame, "positionV");
            if (WordImageExtractor.IsInsideGroupShape(shape) && WordImageExtractor.ResolveGroupPlacement(shape) is { } placed)
                (offsetX, offsetY, length, height) = ((offsetX ?? 0) + placed.X, (offsetY ?? 0) + placed.Y, placed.Cx, placed.Cy);

            var fill = shape.ChildElements.FirstOrDefault(c => c.LocalName == "spPr")
                ?.ChildElements.FirstOrDefault(c => c.LocalName == "solidFill");
            lines.Add(new WordLine(offsetX ?? 0, offsetY ?? 0, length, outline.Find("srgbClr").Attribute("val"),
                horizontalFrom, verticalFrom, isBox ? height : 0, isBox ? fill.Find("srgbClr").Attribute("val") : null,
                outline.LongAttribute("w")));
        }
        return lines;
    }
}
