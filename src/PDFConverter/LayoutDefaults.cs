namespace PDFConverter;

/// <summary>
/// Fallback measurements used when a document leaves a value unspecified.
/// Values mirror the defaults Word and Excel apply themselves.
/// </summary>
internal static class LayoutDefaults
{
    // --- Word ---
    public const double FontSizePoints = 11.0;
    public const double TabStopIntervalPoints = 36.0;
    public const double BorderWidthPoints = 0.5;
    public const double TableColumnWidthPoints = 100.0;
    public const double AutoSpacingPoints = 14.0;

    /// <summary>Word's default left and right cell margin (108 twips).</summary>
    public const double TableCellMarginPoints = 5.4;

    /// <summary>Size used for a picture whose drawing carries no extent (4 cm).</summary>
    public const double ImageSizePoints = 113.4;

    /// <summary>Page art shorter than this share of the page is a band across the top: the body starts below it.</summary>
    public const double HeaderBandPageRatio = 0.6;

    /// <summary>An anchored header picture covering at least this share of the page is treated as page art.</summary>
    public const double FullPageImageRatio = 0.8;

    // --- Excel ---
    public const double ExcelRowHeightPoints = 14.5;
    public const double ExcelBaseColumnChars = 8;
    public const double ExcelFontSizePoints = 11.0;
    public const double ExcelPageMarginCentimeters = 1.5;
    public const double ExcelHeaderMarginInches = 0.3;
    public const double ExcelGridLineWidthPoints = 0.12;
    public const double ExcelGridFrameWidthPoints = 0.96;
    public const double ExcelImageWidthCentimeters = 8.0;

}
