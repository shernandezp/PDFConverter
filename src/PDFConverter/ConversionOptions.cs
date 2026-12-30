namespace PDFConverter;

public sealed class ConversionOptions
{
    public Action<ConversionWarning>? Warning { get; init; }
    public DateTimeOffset? Timestamp { get; init; }

    /// <summary>XLSX: the smallest factor a sheet is shrunk by to fit the page width; past it the sheet continues on further pages.</summary>
    public double? MinimumScale
    {
        get => _minimumScale;
        init => _minimumScale = value is null or (> 0 and <= 1)
            ? value
            : throw new ArgumentOutOfRangeException(nameof(value), "MinimumScale must be greater than 0 and at most 1.");
    }

    readonly double? _minimumScale;

    /// <summary>XLSX: turns a portrait sheet to landscape when it would be shrunk below <see cref="MinimumScale"/>, or at all when that is not set.</summary>
    public bool AutoLandscape { get; init; }

    /// <summary>XLSX: prints a sheet wider than the page at full size over further pages, as Excel does, instead of zooming it out to fit.</summary>
    public bool SplitWideSheets { get; init; }

    internal static ConversionOptions Default { get; } = new();

    internal DateTime Now => Timestamp?.DateTime ?? DateTime.Now;
}

public sealed record ConversionWarning(string Code, string Message, string? Location = null);
