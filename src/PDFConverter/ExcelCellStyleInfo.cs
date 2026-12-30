namespace PDFConverter;

internal sealed record ExcelCellStyleInfo(
    string? HorizontalAlignment,
    string? VerticalAlignment,
    string? FillColor,
    uint? NumberFormatId,
    BorderInfo Borders,
    string? FontFamily,
    double? FontSize,
    string? FontColor,
    bool Bold,
    bool Italic,
    bool WrapText = false,
    bool Underline = false,
    bool Strike = false,
    int Indent = 0,
    bool ShrinkToFit = false,
    bool Rotated = false)
{
    public static ExcelCellStyleInfo Empty { get; } = new(null, null, null, null, BorderInfo.Empty, null, null, null, false, false);
}

internal sealed record ExcelFontInfo(
    string? Family, double? Size, string? Color, bool Bold, bool Italic, bool Underline, bool Strike)
{
    public static ExcelFontInfo Empty { get; } = new(null, null, null, false, false, false, false);
}
