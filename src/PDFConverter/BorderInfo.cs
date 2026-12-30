namespace PDFConverter;

internal sealed record BorderInfo(
    double TopWidth,
    string? TopColor,
    string? TopStyle,
    double BottomWidth,
    string? BottomColor,
    string? BottomStyle,
    double LeftWidth,
    string? LeftColor,
    string? LeftStyle,
    double RightWidth,
    string? RightColor,
    string? RightStyle)
{
    public static BorderInfo Empty { get; } = new(0, null, null, 0, null, null, 0, null, null, 0, null, null);
}
