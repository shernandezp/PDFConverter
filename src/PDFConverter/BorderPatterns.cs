using PDFConverter.Layout;

namespace PDFConverter;

internal static class BorderPatterns
{
    public static LinePattern From(string? style)
    {
        if (string.IsNullOrEmpty(style)) return LinePattern.Solid;
        var name = style.ToLowerInvariant();
        if (name.Contains("dashdotdot", StringComparison.Ordinal)) return LinePattern.DotDotDash;
        if (name.Contains("dashdot", StringComparison.Ordinal) || name.Contains("dotdash", StringComparison.Ordinal)) return LinePattern.DotDash;
        if (name.Contains("dash", StringComparison.Ordinal)) return LinePattern.Dash;
        if (name.Contains("dot", StringComparison.Ordinal) || name == "hair") return LinePattern.Dotted;
        return LinePattern.Solid;
    }
}
