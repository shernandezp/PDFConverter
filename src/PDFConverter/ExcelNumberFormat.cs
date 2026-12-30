using System.Globalization;
using System.Text;

namespace PDFConverter;

internal static class ExcelNumberFormat
{
    public const int GeneralSignificantDigits = 11;
    const int Date1904OffsetDays = 1462;

    // Excel counts a 29 February 1900 that never was, so its earlier serials are one day behind .NET's.
    const int LeapYearBugSerial = 60;

    public static bool IsGeneral(string? formatCode) =>
        string.IsNullOrEmpty(formatCode) || formatCode.Equals("General", StringComparison.OrdinalIgnoreCase);

    public static string Apply(string rawValue, string? formatCode, bool date1904 = false)
    {
        if (string.IsNullOrEmpty(formatCode) || string.IsNullOrEmpty(rawValue)) return rawValue;
        if (!Units.TryParseDouble(rawValue, out var value)) return rawValue;

        var section = SelectSection(SplitSections(formatCode), value);
        if (section.Length == 0) return string.Empty;

        var tokens = Tokenize(section);
        if (tokens.Any(t => t.Kind == TokenKind.Value))
            return string.Concat(tokens.Select(t => t.Kind == TokenKind.Value ? General(Math.Abs(value))
                : t.Kind == TokenKind.Literal ? t.Text : string.Empty));

        var isDate = tokens.Any(t => t.Kind is TokenKind.DateTime or TokenKind.Elapsed) && tokens.All(t => t.Kind != TokenKind.Numeric);
        if (!isDate && tokens.Any(t => t is { Kind: TokenKind.Separator, Text: "/" })) return Fraction(tokens, section, value);

        var pattern = Translate(tokens, value);
        if (pattern.Length == 0) return string.Empty;

        try
        {
            // A lone letter would be read as one of .NET's standard formats.
            return isDate
                ? DateTime.FromOADate(value + (date1904 ? Date1904OffsetDays : value < LeapYearBugSerial ? 1 : 0))
                    .ToString(pattern.Length == 1 ? "%" + pattern : pattern, CultureInfo.CurrentCulture)
                : Math.Abs(value).ToString(pattern, CultureInfo.CurrentCulture);
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException or OverflowException)
        {
            return rawValue;
        }
    }

    /// <summary>Text shown by the fourth section of a format, or by a single section that places the text with "@".</summary>
    public static string ApplyText(string text, string? formatCode)
    {
        if (string.IsNullOrEmpty(formatCode)) return text;
        var sections = SplitSections(formatCode);
        var section = sections.Count >= 4 ? sections[3] : sections.Count == 1 && sections[0].Contains('@', StringComparison.Ordinal) ? sections[0] : null;
        if (section == null) return text;
        return string.Concat(Tokenize(section).Select(t => t.Kind == TokenKind.Value ? text
            : t.Kind == TokenKind.Literal ? t.Text : string.Empty));
    }

    // Excel's "General" format carries at most 11 significant digits, so a value stored as
    // 4.099999999998545 displays as 4.1 rather than exposing its binary-rounding tail.
    public static string General(double value)
    {
        var culture = CultureInfo.CurrentCulture;
        if (value == 0 || double.IsNaN(value) || double.IsInfinity(value)) return value.ToString(culture);

        var decimals = GeneralSignificantDigits - 1 - (int)Math.Floor(Math.Log10(Math.Abs(value)));
        if (decimals is < 0 or > 15) return value.ToString("G15", culture);
        return Math.Round(value, decimals, MidpointRounding.AwayFromZero).ToString("G15", culture);
    }

    static readonly System.Text.RegularExpressions.Regex ConditionPattern =
        new(@"\[(<=|>=|<>|<|>|=)\s*(-?[0-9.]+)\]", System.Text.RegularExpressions.RegexOptions.Compiled);

    static Func<double, bool>? Condition(string section)
    {
        var match = ConditionPattern.Match(section);
        if (!match.Success || !Units.TryParseDouble(match.Groups[2].Value, out var limit)) return null;
        return match.Groups[1].Value switch
        {
            "<=" => value => value <= limit,
            ">=" => value => value >= limit,
            "<>" => value => value != limit,
            "<" => value => value < limit,
            ">" => value => value > limit,
            _ => value => value == limit,
        };
    }

    // Excel formats read "positive;negative;zero;text" and bake the sign into the chosen section,
    // so once a section is picked the magnitude is what gets formatted. Sections that state a
    // condition are tried in order, and the first one without a condition takes the rest.
    static string SelectSection(List<string> sections, double value)
    {
        var conditions = sections.Take(3).Select(Condition).ToList();
        if (conditions.Any(condition => condition != null))
        {
            var chosen = conditions.FindIndex(condition => condition != null && condition(value));
            if (chosen < 0) chosen = conditions.FindIndex(condition => condition == null);
            if (chosen < 0) return string.Empty;
            return value < 0 && conditions[chosen] == null ? "-" + sections[chosen] : sections[chosen];
        }

        if (sections.Count == 1) return value < 0 ? "-" + sections[0] : sections[0];
        if (value < 0) return sections[1];
        if (value == 0 && sections.Count > 2) return sections[2];
        return sections[0];
    }

    const int MaxDenominatorDigits = 4;

    // The digits become a fraction; the text before and after them stays as the section writes it, sign included.
    static string Fraction(List<Token> tokens, string section, double value)
    {
        static bool Places(Token token) => token.Kind is TokenKind.Numeric or TokenKind.Separator;
        static string Literals(IEnumerable<Token> part) =>
            string.Concat(part.Where(token => token.Kind == TokenKind.Literal).Select(token => token.Text));

        return Literals(tokens.Take(tokens.FindIndex(Places))) + FractionDigits(section, Math.Abs(value))
            + Literals(tokens.Skip(tokens.FindLastIndex(Places) + 1));
    }

    static string FractionDigits(string section, double magnitude)
    {
        var slash = section.IndexOf('/', StringComparison.Ordinal);
        var denominator = new string(section[(slash + 1)..].TakeWhile(c => c is '?' or '#' || char.IsDigit(c)).ToArray());
        var stated = denominator.Any(c => c is >= '1' and <= '9') && Units.TryParseInt(denominator, out var given) ? given : 0;
        var limit = (int)Math.Pow(10, Math.Clamp(denominator.Length, 1, MaxDenominatorDigits)) - 1;
        var before = section[..slash].TrimEnd('?', '#', '0');
        var hasWhole = before.Any(c => c is '?' or '#' or '0');

        var whole = hasWhole ? Math.Floor(magnitude) : 0;
        var rest = magnitude - whole;
        var (top, bottom) = (0, 1);
        for (var d = stated > 0 ? stated : 1; d <= (stated > 0 ? stated : limit); d++)
        {
            var n = (int)Math.Round(rest * d, MidpointRounding.AwayFromZero);
            if (bottom != 1 && Math.Abs(rest - (double)n / d) >= Math.Abs(rest - (double)top / bottom) - 1e-12) continue;
            (top, bottom) = (n, d);
            if (Math.Abs(rest - (double)n / d) < 1e-12) break;
        }
        if (hasWhole && top == bottom) (whole, top) = (whole + 1, 0);

        var text = new StringBuilder();
        if (hasWhole && (whole > 0 || top == 0)) text.Append(whole.ToString("0", CultureInfo.CurrentCulture));
        if (top > 0) text.Append(text.Length > 0 && char.IsDigit(text[^1]) ? " " : string.Empty).Append(top).Append('/').Append(bottom);
        return text.ToString();
    }

    static List<string> SplitSections(string formatCode)
    {
        var sections = new List<string>();
        var current = new StringBuilder();
        var inQuotes = false;
        var inBracket = false;

        foreach (var c in formatCode)
        {
            if (c == '"') inQuotes = !inQuotes;
            else if (!inQuotes && c == '[') inBracket = true;
            else if (!inQuotes && c == ']') inBracket = false;

            if (c == ';' && !inQuotes && !inBracket)
            {
                sections.Add(current.ToString());
                current.Clear();
                continue;
            }
            current.Append(c);
        }
        sections.Add(current.ToString());
        return sections;
    }

    static string Translate(List<Token> tokens, double value)
    {
        var hasAmPm = tokens.Any(t => t.Kind == TokenKind.AmPm);

        var pattern = new StringBuilder();
        for (var i = 0; i < tokens.Count; i++)
        {
            pattern.Append(tokens[i].Kind switch
            {
                TokenKind.AmPm => "tt",
                TokenKind.DateTime => TranslateDateToken(tokens[i].Text, tokens, i, hasAmPm),
                TokenKind.Elapsed => EscapeLiteral(Elapsed(tokens[i].Text, value)),
                TokenKind.Numeric or TokenKind.Separator => tokens[i].Text,
                _ => EscapeLiteral(tokens[i].Text),
            });
        }
        return pattern.ToString();
    }

    static string TranslateDateToken(string token, List<Token> tokens, int index, bool hasAmPm)
    {
        var letter = token[0];
        if (letter == 'h') return new string(hasAmPm ? 'h' : 'H', token.Length);
        if (letter == 's') return new string('s', token.Length);
        if (letter == 'y') return token.Length <= 2 ? "yy" : "yyyy";
        if (letter is 'd' or 'f') return token;
        return IsMinuteContext(tokens, index) ? new string('m', token.Length) : token.ToUpperInvariant();
    }

    // "m" means minutes next to an hour or second field and months everywhere else.
    static bool IsMinuteContext(List<Token> tokens, int index)
    {
        return Neighbour(tokens, index, -1) || Neighbour(tokens, index, 1);

        static bool Neighbour(List<Token> tokens, int index, int step)
        {
            for (var i = index + step; i >= 0 && i < tokens.Count; i += step)
            {
                if (tokens[i].Kind is TokenKind.Separator or TokenKind.Literal) continue;
                return tokens[i].Kind is TokenKind.DateTime or TokenKind.Elapsed && tokens[i].Text[0] is 'h' or 's';
            }
            return false;
        }
    }

    static string EscapeLiteral(string text)
    {
        var escaped = new StringBuilder(text.Length * 2);
        foreach (var c in text) escaped.Append('\\').Append(c);
        return escaped.ToString();
    }

    // A bracketed hour, minute or second counts the whole time gone by rather than the time of day.
    static string Elapsed(string token, double value)
    {
        var units = token[0] == 'h' ? 24 : token[0] == 'm' ? 1440 : 86400;
        return Math.Floor(Math.Abs(value) * units + 1e-6).ToString(new string('0', token.Length), CultureInfo.InvariantCulture);
    }

    enum TokenKind { Literal, Separator, DateTime, AmPm, Numeric, Elapsed, Value }

    readonly record struct Token(TokenKind Kind, string Text);

    static List<Token> Tokenize(string section)
    {
        var tokens = new List<Token>();
        var i = 0;
        while (i < section.Length)
        {
            var taken = Enclosed(section, i, tokens);
            if (taken == 0) taken = Keyword(section, i, tokens);
            i += taken == 0 ? Symbol(section, i, tokens) : taken;
        }
        return tokens;
    }

    static int Enclosed(string section, int i, List<Token> tokens)
    {
        switch (section[i])
        {
            case '[':
            {
                var close = section.IndexOf(']', i);
                var inside = close < 0 ? string.Empty : section[(i + 1)..close].ToLowerInvariant();
                if (inside.Length > 0 && inside[0] is 'h' or 'm' or 's' && inside.All(letter => letter == inside[0]))
                    tokens.Add(new Token(TokenKind.Elapsed, inside));
                return (close < 0 ? section.Length : close + 1) - i;
            }
            case '"':
            {
                var close = section.IndexOf('"', i + 1);
                var text = close < 0 ? section[(i + 1)..] : section[(i + 1)..close];
                if (text.Length > 0) tokens.Add(new Token(TokenKind.Literal, text));
                return (close < 0 ? section.Length : close + 1) - i;
            }
            case '\\' when i + 1 < section.Length:
                tokens.Add(new Token(TokenKind.Literal, section[i + 1].ToString()));
                return 2;
            // "_x" reserves the width of x and "*x" pads with x; neither has a .NET equivalent.
            case '_' or '*':
                return 2;
            default:
                return 0;
        }
    }

    static int Keyword(string section, int i, List<Token> tokens)
    {
        var c = section[i];
        if (c == '@' || string.Compare(section, i, "General", 0, 7, StringComparison.OrdinalIgnoreCase) == 0)
        {
            tokens.Add(new Token(TokenKind.Value, string.Empty));
            return c == '@' ? 1 : 7;
        }
        if (MatchesAt(section, i, "AM/PM") || MatchesAt(section, i, "am/pm"))
        {
            tokens.Add(new Token(TokenKind.AmPm, string.Empty));
            return 5;
        }
        if (char.ToLowerInvariant(c) is 'y' or 'm' or 'd' or 'h' or 's')
        {
            var end = i;
            while (end < section.Length && char.ToLowerInvariant(section[end]) == char.ToLowerInvariant(c)) end++;
            tokens.Add(new Token(TokenKind.DateTime, section[i..end].ToLowerInvariant()));
            return end - i;
        }
        if (c is 'E' or 'e' && i + 1 < section.Length && section[i + 1] is '+' or '-')
        {
            tokens.Add(new Token(TokenKind.Numeric, section.Substring(i, 2)));
            return 2;
        }
        return 0;
    }

    static int Symbol(string section, int i, List<Token> tokens)
    {
        var c = section[i];
        if (c == '.' && tokens.Count > 0 && tokens[^1] is { Kind: TokenKind.DateTime } seconds && seconds.Text[0] == 's'
            && i + 1 < section.Length && section[i + 1] == '0')
        {
            var digits = section[(i + 1)..].TakeWhile(digit => digit == '0').Count();
            tokens.Add(new Token(TokenKind.Separator, "."));
            tokens.Add(new Token(TokenKind.DateTime, new string('f', digits)));
            return 1 + digits;
        }

        tokens.Add(c switch
        {
            '0' or '#' or '%' => new Token(TokenKind.Numeric, c.ToString()),
            '?' => new Token(TokenKind.Numeric, "#"),
            '.' or ',' or '/' or ':' => new Token(TokenKind.Separator, c.ToString()),
            _ => new Token(TokenKind.Literal, c.ToString()),
        });
        return 1;
    }

    static bool MatchesAt(string text, int index, string value) =>
        index + value.Length <= text.Length && string.CompareOrdinal(text, index, value, 0, value.Length) == 0;
}
