using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace PDFConverter;

/// <summary>What the conditional formats of a sheet add to one cell; a null member leaves the cell's own style.</summary>
internal sealed record ConditionalFormat
{
    public string? Fill { get; init; }
    public string? FontColor { get; init; }
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public (string Color, double Fraction)? Bar { get; init; }
    public (string Glyph, string Color)? Icon { get; init; }
    public bool HidesValue { get; init; }

    public ConditionalFormat Over(ConditionalFormat lower) => new()
    {
        Fill = Fill ?? lower.Fill,
        FontColor = FontColor ?? lower.FontColor,
        Bold = Bold || lower.Bold,
        Italic = Italic || lower.Italic,
        Underline = Underline || lower.Underline,
        Strike = Strike || lower.Strike,
        Bar = Bar ?? lower.Bar,
        Icon = Icon ?? lower.Icon,
        HidesValue = HidesValue || lower.HidesValue,
    };
}

/// <summary>Evaluates the rules that depend only on cell values; rules written as formulas are skipped.</summary>
internal static class ExcelConditionalFormats
{
    const string Low = "E0443A";
    const string Middle = "FFC000";
    const string High = "00B050";

    sealed record Scope(List<(int Row, int Column, S.Cell Cell)> Cells, List<double> Sorted, ExcelStyles Styles)
    {
        Dictionary<string, int>? _counts;
        double? _average;
        double? _deviation;

        public double Average => _average ??= Sorted.Average();

        public double Deviation => _deviation ??= Math.Sqrt(Sorted.Sum(value => Math.Pow(value - Average, 2)) / Sorted.Count);

        public int CountOf(string text)
        {
            _counts ??= Cells
                .GroupBy(cell => ExcelTableRenderer.ReadCellValue(cell.Cell, Styles), StringComparer.CurrentCultureIgnoreCase)
                .ToDictionary(group => group.Key, group => group.Count(), StringComparer.CurrentCultureIgnoreCase);
            return _counts.GetValueOrDefault(text);
        }
    }

    public static Dictionary<(int Row, int Column), ConditionalFormat> Read(S.Worksheet worksheet,
        List<(S.Row Row, int Index, List<(S.Cell Cell, int Column)> Cells)> rows, ExcelStyles styles)
    {
        var result = new Dictionary<(int, int), ConditionalFormat>();
        var formattings = worksheet.Elements<S.ConditionalFormatting>().ToList();
        if (formattings.Count == 0) return result;

        var cells = rows
            .SelectMany(row => row.Cells.Select(cell => (Position: (Row: row.Index, cell.Column), cell.Cell))).ToList();

        var rules = new List<(S.ConditionalFormattingRule Rule, Scope Scope)>();
        foreach (var formatting in formattings)
        {
            var ranges = (formatting.SequenceOfReferences?.Items ?? [])
                .Select(reference => CellRange.Parse(reference.Value ?? string.Empty)).OfType<CellRange>().ToList();
            var inside = cells.Where(cell => ranges.Any(range => range.Contains(cell.Position.Row, cell.Position.Column)))
                .Select(cell => (cell.Position.Row, cell.Position.Column, cell.Cell)).ToList();
            var sorted = inside.Select(cell => ExcelHelpers.NumericValue(cell.Cell)).OfType<double>().Order().ToList();
            var scope = new Scope(inside, sorted, styles);
            rules.AddRange(formatting.Elements<S.ConditionalFormattingRule>().Select(rule => (rule, scope)));
        }

        var stopped = new HashSet<(int, int)>();
        foreach (var (rule, scope) in rules.OrderBy(entry => entry.Rule.Priority?.Value ?? int.MaxValue))
        {
            foreach (var (row, column, cell) in scope.Cells)
            {
                if (stopped.Contains((row, column))) continue;
                var (matched, format) = Evaluate(rule, cell, scope);
                if (!matched) continue;

                if (format != null)
                    result[(row, column)] = result.TryGetValue((row, column), out var higher) ? higher.Over(format) : format;
                if (rule.StopIfTrue?.Value == true) stopped.Add((row, column));
            }
        }
        return result;
    }

    // A rule can match without a format of its own, which still counts for "stop if true".
    static (bool Matched, ConditionalFormat? Format) Evaluate(S.ConditionalFormattingRule rule, S.Cell cell, Scope scope)
    {
        var type = rule.Type?.Value;
        var number = ExcelHelpers.NumericValue(cell);

        if (type == S.ConditionalFormatValues.ColorScale || type == S.ConditionalFormatValues.DataBar
            || type == S.ConditionalFormatValues.IconSet)
        {
            if (number is not { } value || scope.Sorted.Count == 0) return (false, null);
            var graded = rule.GetFirstChild<S.ColorScale>() is { } scale ? ColorScale(scale, value, scope)
                : rule.GetFirstChild<S.DataBar>() is { } bar ? DataBar(bar, value, scope)
                : rule.GetFirstChild<S.IconSet>() is { } icons ? IconSet(icons, value, scope) : null;
            return (graded != null, graded);
        }

        if (!Matches(rule, cell, number, scope)) return (false, null);
        return (true, rule.FormatId?.Value is { } id ? scope.Styles.DifferentialFormat(id) : null);
    }

    static bool Matches(S.ConditionalFormattingRule rule, S.Cell cell, double? number, Scope scope)
    {
        var type = rule.Type?.Value;
        var text = ExcelTableRenderer.ReadCellValue(cell, scope.Styles);
        const StringComparison ignoreCase = StringComparison.CurrentCultureIgnoreCase;

        if (type == S.ConditionalFormatValues.CellIs) return CellIs(rule, number, text);
        if (type == S.ConditionalFormatValues.ContainsBlanks) return text.Trim().Length == 0;
        if (type == S.ConditionalFormatValues.NotContainsBlanks) return text.Trim().Length > 0;
        if (type == S.ConditionalFormatValues.DuplicateValues) return text.Length > 0 && scope.CountOf(text) > 1;
        if (type == S.ConditionalFormatValues.UniqueValues) return text.Length > 0 && scope.CountOf(text) == 1;

        if (rule.Text?.Value is { } sought)
        {
            if (type == S.ConditionalFormatValues.ContainsText) return text.Contains(sought, ignoreCase);
            if (type == S.ConditionalFormatValues.NotContainsText) return !text.Contains(sought, ignoreCase);
            if (type == S.ConditionalFormatValues.BeginsWith) return text.StartsWith(sought, ignoreCase);
            if (type == S.ConditionalFormatValues.EndsWith) return text.EndsWith(sought, ignoreCase);
        }

        if (number is not { } value || scope.Sorted.Count == 0) return false;

        if (type == S.ConditionalFormatValues.AboveAverage)
        {
            var above = rule.AboveAverage?.Value != false;
            var limit = scope.Average + (above ? 1 : -1) * (rule.StdDev?.Value ?? 0) * scope.Deviation;
            if (rule.EqualAverage?.Value == true && value == limit) return true;
            return above ? value > limit : value < limit;
        }

        if (type == S.ConditionalFormatValues.Top10)
        {
            var rank = (int)(rule.Rank?.Value ?? 10);
            var count = rule.Percent?.Value == true ? scope.Sorted.Count * rank / 100 : rank;
            count = Math.Clamp(count, 1, scope.Sorted.Count);
            return rule.Bottom?.Value == true ? value <= scope.Sorted[count - 1] : value >= scope.Sorted[^count];
        }

        return false;
    }

    static bool CellIs(S.ConditionalFormattingRule rule, double? number, string text)
    {
        var operands = rule.Elements<S.Formula>().Select(formula => formula.Text.Trim()).ToList();
        var @operator = rule.Operator?.Value;
        if (operands.Count == 0 || @operator == null) return false;

        if (operands[0].Length > 1 && operands[0].StartsWith('"') && operands[0].EndsWith('"'))
        {
            var same = string.Equals(text, operands[0][1..^1], StringComparison.CurrentCultureIgnoreCase);
            return @operator == S.ConditionalFormattingOperatorValues.Equal ? same
                : @operator == S.ConditionalFormattingOperatorValues.NotEqual && !same;
        }

        if (number is not { } value || !Units.TryParseDouble(operands[0], out var first)) return false;

        if (@operator == S.ConditionalFormattingOperatorValues.LessThan) return value < first;
        if (@operator == S.ConditionalFormattingOperatorValues.LessThanOrEqual) return value <= first;
        if (@operator == S.ConditionalFormattingOperatorValues.Equal) return value == first;
        if (@operator == S.ConditionalFormattingOperatorValues.NotEqual) return value != first;
        if (@operator == S.ConditionalFormattingOperatorValues.GreaterThanOrEqual) return value >= first;
        if (@operator == S.ConditionalFormattingOperatorValues.GreaterThan) return value > first;

        if (operands.Count < 2 || !Units.TryParseDouble(operands[1], out var second)) return false;
        if (@operator == S.ConditionalFormattingOperatorValues.Between) return value >= first && value <= second;
        return @operator == S.ConditionalFormattingOperatorValues.NotBetween && (value < first || value > second);
    }

    /// <summary>Null when the threshold is a formula or a reference, which is not evaluated.</summary>
    static double? Threshold(S.ConditionalFormatValueObject source, List<double> sorted)
    {
        var type = source.Type?.Value;
        var (min, max) = (sorted[0], sorted[^1]);
        if (type == S.ConditionalFormatValueObjectValues.Min) return min;
        if (type == S.ConditionalFormatValueObjectValues.Max) return max;
        if (!Units.TryParseDouble(source.Val?.Value, out var value)) return null;

        if (type == S.ConditionalFormatValueObjectValues.Percent) return min + (max - min) * value / 100;
        if (type != S.ConditionalFormatValueObjectValues.Percentile) return value;

        var position = Math.Clamp(value / 100, 0, 1) * (sorted.Count - 1);
        var below = (int)Math.Floor(position);
        var above = Math.Min(below + 1, sorted.Count - 1);
        return sorted[below] + (sorted[above] - sorted[below]) * (position - below);
    }

    static List<double>? Thresholds(DocumentFormat.OpenXml.OpenXmlElement rule, List<double> sorted)
    {
        var stops = rule.Elements<S.ConditionalFormatValueObject>().Select(stop => Threshold(stop, sorted)).ToList();
        return stops.Count >= 2 && stops.All(stop => stop != null) ? stops.Select(stop => stop!.Value).ToList() : null;
    }

    static ConditionalFormat? ColorScale(S.ColorScale scale, double value, Scope scope)
    {
        var colors = scale.Elements<S.Color>().Select(scope.Styles.ResolveColor).ToList();
        if (Thresholds(scale, scope.Sorted) is not { } stops || colors.Count < stops.Count
            || colors.Any(color => color is not { Length: 6 })) return null;

        var upper = 1;
        while (upper < stops.Count - 1 && value > stops[upper]) upper++;
        var span = stops[upper] - stops[upper - 1];
        var share = span <= 0 ? 0 : Math.Clamp((value - stops[upper - 1]) / span, 0, 1);
        return new ConditionalFormat { Fill = Blend(colors[upper - 1]!, colors[upper]!, share) };
    }

    static string Blend(string from, string to, double share)
    {
        var channels = new int[3];
        for (var i = 0; i < 3; i++)
        {
            var start = Convert.ToInt32(from.Substring(i * 2, 2), 16);
            var end = Convert.ToInt32(to.Substring(i * 2, 2), 16);
            channels[i] = (int)Math.Round(start + (end - start) * share, MidpointRounding.AwayFromZero);
        }
        return $"{channels[0]:X2}{channels[1]:X2}{channels[2]:X2}";
    }

    const double DefaultMinBarPercent = 10;
    const double DefaultMaxBarPercent = 90;

    static ConditionalFormat? DataBar(S.DataBar bar, double value, Scope scope)
    {
        var color = scope.Styles.ResolveColor(bar.GetFirstChild<S.Color>());
        if (Thresholds(bar, scope.Sorted) is not { } stops || color == null) return null;

        var shortest = (bar.MinLength?.Value ?? DefaultMinBarPercent) / 100;
        var longest = (bar.MaxLength?.Value ?? DefaultMaxBarPercent) / 100;
        var span = stops[1] - stops[0];
        var share = span <= 0 ? 1 : Math.Clamp((value - stops[0]) / span, 0, 1);
        return new ConditionalFormat
        {
            Bar = (color, shortest + (longest - shortest) * share),
            HidesValue = bar.ShowValue?.Value == false,
        };
    }

    static ConditionalFormat? IconSet(S.IconSet icons, double value, Scope scope)
    {
        var sources = icons.Elements<S.ConditionalFormatValueObject>().ToList();
        if (Thresholds(icons, scope.Sorted) is not { } stops) return null;

        var index = 0;
        for (var i = 1; i < stops.Count; i++)
            if (sources[i].GreaterThanOrEqual?.Value == false ? value > stops[i] : value >= stops[i]) index = i;
        if (icons.Reverse?.Value == true) index = stops.Count - 1 - index;

        var level = (double)index / (stops.Count - 1);
        var color = level < 0.5 ? Blend(Low, Middle, level * 2) : Blend(Middle, High, level * 2 - 1);
        return new ConditionalFormat
        {
            Icon = (Glyph(icons.IconSetValue?.InnerText ?? string.Empty, index, stops.Count), color),
            HidesValue = icons.ShowValue?.Value == false,
        };
    }

    static string Glyph(string set, int index, int count)
    {
        if (set.Contains("Arrows", StringComparison.Ordinal))
        {
            string[] arrows = count switch
            {
                3 => ["\u2193", "\u2192", "\u2191"],
                4 => ["\u2193", "\u2198", "\u2197", "\u2191"],
                _ => ["\u2193", "\u2198", "\u2192", "\u2197", "\u2191"],
            };
            return arrows[Math.Min(index, arrows.Length - 1)];
        }
        if (set.Contains("Symbols", StringComparison.Ordinal)) return index == 0 ? "\u2716" : index == count - 1 ? "\u2714" : "!";
        return set.Contains("Flags", StringComparison.Ordinal) ? "\u2691" : "\u25CF";
    }
}
