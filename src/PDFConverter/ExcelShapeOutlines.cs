using A = DocumentFormat.OpenXml.Drawing;

namespace PDFConverter;

/// <summary>Outlines of Office preset shapes at their default adjustments, and of freeform shapes, as corner points.</summary>
internal static class ExcelShapeOutlines
{
    const int CurveSteps = 8;

    public static List<(double X, double Y)>? For(DocumentFormat.OpenXml.OpenXmlElement properties, double width, double height)
    {
        if (width <= 0 || height <= 0) return null;
        if (properties.GetFirstChild<A.CustomGeometry>() is { } custom) return Freeform(custom, width, height);

        var unit = Preset(properties.GetFirstChild<A.PresetGeometry>()?.Preset?.InnerText, width, height);
        return unit?.Select(point => (point.X * width, point.Y * height)).ToList();
    }

    public static bool Covers(DocumentFormat.OpenXml.OpenXmlElement properties) => For(properties, 1, 1) != null;

    static (double X, double Y)[]? Preset(string? name, double width, double height)
    {
        var shortSide = Math.Min(width, height);
        var (dx, dy) = (shortSide / width, shortSide / height);
        var (quarterX, quarterY) = (0.25 * dx, 0.25 * dy);
        var (halfX, halfY) = (0.5 * dx, 0.5 * dy);
        var (cornerX, cornerY) = (0.29289 * dx, 0.29289 * dy);

        return name switch
        {
            "triangle" => [(0.5, 0), (1, 1), (0, 1)],
            "rtTriangle" => [(0, 0), (1, 1), (0, 1)],
            "diamond" => [(0.5, 0), (1, 0.5), (0.5, 1), (0, 0.5)],
            "parallelogram" => [(quarterX, 0), (1, 0), (1 - quarterX, 1), (0, 1)],
            "trapezoid" => [(quarterX, 0), (1 - quarterX, 0), (1, 1), (0, 1)],
            "pentagon" => [(0.5, 0), (1, 0.382), (0.809, 1), (0.191, 1), (0, 0.382)],
            "hexagon" => [(quarterX, 0), (1 - quarterX, 0), (1, 0.5), (1 - quarterX, 1), (quarterX, 1), (0, 0.5)],
            "octagon" => [(cornerX, 0), (1 - cornerX, 0), (1, cornerY), (1, 1 - cornerY), (1 - cornerX, 1), (cornerX, 1),
                (0, 1 - cornerY), (0, cornerY)],
            "rightArrow" => [(0, 0.25), (1 - halfX, 0.25), (1 - halfX, 0), (1, 0.5), (1 - halfX, 1), (1 - halfX, 0.75), (0, 0.75)],
            "leftArrow" => [(1, 0.25), (halfX, 0.25), (halfX, 0), (0, 0.5), (halfX, 1), (halfX, 0.75), (1, 0.75)],
            "upArrow" => [(0.25, 1), (0.25, halfY), (0, halfY), (0.5, 0), (1, halfY), (0.75, halfY), (0.75, 1)],
            "downArrow" => [(0.25, 0), (0.25, 1 - halfY), (0, 1 - halfY), (0.5, 1), (1, 1 - halfY), (0.75, 1 - halfY), (0.75, 0)],
            "leftRightArrow" => [(0, 0.5), (halfX, 0), (halfX, 0.25), (1 - halfX, 0.25), (1 - halfX, 0), (1, 0.5),
                (1 - halfX, 1), (1 - halfX, 0.75), (halfX, 0.75), (halfX, 1)],
            "homePlate" => [(0, 0), (1 - halfX, 0), (1, 0.5), (1 - halfX, 1), (0, 1)],
            "chevron" => [(0, 0), (1 - halfX, 0), (1, 0.5), (1 - halfX, 1), (0, 1), (halfX, 0.5)],
            "plus" => [(quarterX, 0), (1 - quarterX, 0), (1 - quarterX, quarterY), (1, quarterY), (1, 1 - quarterY),
                (1 - quarterX, 1 - quarterY), (1 - quarterX, 1), (quarterX, 1), (quarterX, 1 - quarterY), (0, 1 - quarterY),
                (0, quarterY), (quarterX, quarterY)],
            "star5" => Star(5, 0.19098, 1.05146, 1.10557),
            "star4" => Star(4, 0.125, 1, 1),
            "star6" => Star(6, 0.28868, 1.1547, 1),
            _ => null,
        };
    }

    static (double X, double Y)[] Star(int points, double inner, double stretchX, double stretchY) =>
        Enumerable.Range(0, points * 2).Select(i =>
        {
            var radius = i % 2 == 0 ? 0.5 : inner;
            var angle = Math.PI * (i / (double)points - 0.5);
            return (0.5 + radius * stretchX * Math.Cos(angle), 0.5 * stretchY + radius * stretchY * Math.Sin(angle));
        }).ToArray();

    static List<(double X, double Y)>? Freeform(A.CustomGeometry geometry, double width, double height)
    {
        var path = geometry.PathList?.GetFirstChild<A.Path>();
        if (path == null || path.Descendants<A.ArcTo>().Any()) return null;

        // A path that states no size of its own is as large as the points it reaches.
        var reach = path.Descendants<A.Point>().Select(point => (X: Number(point.X), Y: Number(point.Y))).ToList();
        var extentX = path.Width?.Value is > 0 and var w ? w : reach.Select(corner => corner.X).DefaultIfEmpty(0).Max();
        var extentY = path.Height?.Value is > 0 and var h ? h : reach.Select(corner => corner.Y).DefaultIfEmpty(0).Max();
        var (scaleX, scaleY) = (width / Math.Max(extentX, 1), height / Math.Max(extentY, 1));
        (double X, double Y) At(A.Point point) => (Number(point.X) * scaleX, Number(point.Y) * scaleY);

        var outline = new List<(double X, double Y)>();
        foreach (var step in path.ChildElements)
        {
            var corners = step.Elements<A.Point>().Select(At).ToList();
            if (step is A.MoveTo or A.LineTo || outline.Count == 0) outline.AddRange(corners);
            else if (step is A.CubicBezierCurveTo or A.QuadraticBezierCurveTo && corners.Count >= 2)
                for (var i = 1; i <= CurveSteps; i++) outline.Add(Bezier(corners.Prepend(outline[^1]).ToList(), i / (double)CurveSteps));
        }
        return outline.Count > 2 ? outline : null;
    }

    static double Number(DocumentFormat.OpenXml.StringValue? value) => Units.TryParseDouble(value?.Value, out var number) ? number : 0;

    static (double X, double Y) Bezier(List<(double X, double Y)> control, double t)
    {
        while (control.Count > 1)
            control = control.Zip(control.Skip(1), (a, b) => (a.X + (b.X - a.X) * t, a.Y + (b.Y - a.Y) * t)).ToList();
        return control[0];
    }
}
