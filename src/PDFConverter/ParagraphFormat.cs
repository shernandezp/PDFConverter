using PDFConverter.Layout;
using SkiaSharp;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

/// <summary>What one layer of the formatting cascade states about a paragraph; null where it says nothing.</summary>
internal sealed record ParagraphFormat
{
    public static ParagraphFormat Empty { get; } = new();

    public ParagraphAlignment? Alignment { get; init; }
    public double? LeftIndent { get; init; }
    public double? RightIndent { get; init; }
    public double? FirstLineIndent { get; init; }
    public double? SpaceBefore { get; init; }
    public double? SpaceAfter { get; init; }

    /// <summary>Twips for an exact or minimum height, 240ths of a line for a multiple.</summary>
    public double? Line { get; init; }
    public LineSpacingRule? LineRule { get; init; }
    public bool? PageBreakBefore { get; init; }
    public bool? KeepNext { get; init; }
    public bool? KeepLines { get; init; }
    public bool? WidowControl { get; init; }
    public bool? RightToLeft { get; init; }
    public SKColor? Shading { get; init; }
    public Borders? Borders { get; init; }
    public W.Tabs? Tabs { get; init; }

    public ParagraphFormat Over(ParagraphFormat lower) => new()
    {
        Alignment = Alignment ?? lower.Alignment,
        LeftIndent = LeftIndent ?? lower.LeftIndent,
        RightIndent = RightIndent ?? lower.RightIndent,
        FirstLineIndent = FirstLineIndent ?? lower.FirstLineIndent,
        SpaceBefore = SpaceBefore ?? lower.SpaceBefore,
        SpaceAfter = SpaceAfter ?? lower.SpaceAfter,
        Line = Line ?? lower.Line,
        LineRule = LineRule ?? lower.LineRule,
        PageBreakBefore = PageBreakBefore ?? lower.PageBreakBefore,
        KeepNext = KeepNext ?? lower.KeepNext,
        KeepLines = KeepLines ?? lower.KeepLines,
        WidowControl = WidowControl ?? lower.WidowControl,
        RightToLeft = RightToLeft ?? lower.RightToLeft,
        Shading = Shading ?? lower.Shading,
        Borders = Borders ?? lower.Borders,
        Tabs = Tabs ?? lower.Tabs,
    };

    public static ParagraphFormat Read(W.ParagraphProperties? properties)
    {
        if (properties == null) return Empty;

        var indent = properties.Indentation;
        var spacing = properties.SpacingBetweenLines;
        return new ParagraphFormat
        {
            Alignment = properties.Justification?.Val?.Value is { } justification ? Align(justification) : null,
            LeftIndent = Units.TwipsToPoints(indent?.Left?.Value ?? indent?.Start?.Value),
            RightIndent = Units.TwipsToPoints(indent?.Right?.Value ?? indent?.End?.Value),
            FirstLineIndent = Units.TwipsToPoints(indent?.Hanging?.Value) is { } hanging
                ? -hanging
                : Units.TwipsToPoints(indent?.FirstLine?.Value),
            SpaceBefore = spacing?.BeforeAutoSpacing?.Value == true
                ? LayoutDefaults.AutoSpacingPoints
                : Units.TwipsToPoints(spacing?.Before?.Value),
            SpaceAfter = spacing?.AfterAutoSpacing?.Value == true
                ? LayoutDefaults.AutoSpacingPoints
                : Units.TwipsToPoints(spacing?.After?.Value),
            Line = Units.TryParseDouble(spacing?.Line?.Value, out var line) ? line : null,
            LineRule = spacing?.LineRule?.Value is { } rule ? Rule(rule) : null,
            PageBreakBefore = WordHelpers.IsOn(properties.PageBreakBefore),
            KeepNext = WordHelpers.IsOn(properties.KeepNext),
            KeepLines = WordHelpers.IsOn(properties.KeepLines),
            WidowControl = WordHelpers.IsOn(properties.WidowControl),
            RightToLeft = WordHelpers.IsOn(properties.BiDi),
            Shading = ColorUtils.TryParse(properties.Shading?.Fill?.Value, out var fill) ? fill : null,
            Borders = WordBorders.Of(properties.ParagraphBorders),
            Tabs = properties.GetFirstChild<W.Tabs>(),
        };
    }

    static ParagraphAlignment Align(W.JustificationValues value) =>
        value == W.JustificationValues.Center ? ParagraphAlignment.Center :
        value == W.JustificationValues.Right || value == W.JustificationValues.End ? ParagraphAlignment.Right :
        value == W.JustificationValues.Both ? ParagraphAlignment.Justify :
        ParagraphAlignment.Left;

    static LineSpacingRule Rule(W.LineSpacingRuleValues value) =>
        value == W.LineSpacingRuleValues.Exact ? LineSpacingRule.Exactly :
        value == W.LineSpacingRuleValues.AtLeast ? LineSpacingRule.AtLeast :
        LineSpacingRule.Multiple;
}
