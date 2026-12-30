using System.Globalization;
using System.Runtime.CompilerServices;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

/// <summary>
/// Per-document cache for style, theme and numbering lookups. Resolving these from the OpenXML tree
/// costs a linear scan each time, which is significant when it happens once per run or per list item.
/// </summary>
internal sealed class WordStyleCache
{
    static readonly ConditionalWeakTable<MainDocumentPart, WordStyleCache> s_caches = new();

    readonly MainDocumentPart _mainPart;
    readonly Dictionary<string, W.Style> _stylesById;
    readonly Dictionary<string, W.RunProperties?> _runPropertiesByStyle = new(StringComparer.Ordinal);
    readonly Dictionary<string, W.ParagraphProperties?> _paragraphPropertiesByStyle = new(StringComparer.Ordinal);
    readonly Dictionary<(string numId, int level), NumberingLevel> _numberingLevels = new();

    W.RunProperties? _docDefaultsRun;
    W.ParagraphProperties? _docDefaultsParagraph;
    string? _themeMinorFont;
    string? _themeMajorFont;
    bool _docDefaultsRead;
    bool _themeFontsRead;
    W.Numbering? _numbering;
    bool _numberingRead;

    WordStyleCache(MainDocumentPart mainPart)
    {
        _mainPart = mainPart;
        _stylesById = new Dictionary<string, W.Style>(StringComparer.Ordinal);
        var styles = mainPart.StyleDefinitionsPart?.Styles;
        if (styles == null) return;
        foreach (var style in styles.Elements<W.Style>())
        {
            var id = style.StyleId?.Value;
            if (!string.IsNullOrEmpty(id)) _stylesById.TryAdd(id, style);
        }
    }

    public static WordStyleCache For(MainDocumentPart mainPart) =>
        s_caches.GetValue(mainPart, part => new WordStyleCache(part));

    public W.Style? GetStyle(string? styleId) =>
        !string.IsNullOrEmpty(styleId) && _stylesById.TryGetValue(styleId, out var style) ? style : null;

    /// <summary>
    /// Walks a style and its basedOn chain, returning the first style whose <paramref name="select"/> yields a value.
    /// </summary>
    T? WalkStyleChain<T>(string? styleId, Func<W.Style, T?> select) where T : class
    {
        var style = GetStyle(styleId);
        var guard = 0;
        while (style != null && guard++ < MaxStyleDepth)
        {
            var value = select(style);
            if (value != null) return value;
            style = GetStyle(style.BasedOn?.Val?.Value);
        }
        return null;
    }

    public W.RunProperties? GetStyleRunPropertiesOrNull(string? styleId) =>
        string.IsNullOrEmpty(styleId) ? null : GetStyleRunProperties(styleId);

    public T? WalkTableStyles<T>(string? styleId, Func<W.Style, T?> select) where T : class =>
        WalkStyleChain(styleId, style => style.Type?.Value == W.StyleValues.Table || style.Type == null
            ? select(style)
            : null);

    public W.RunProperties? GetStyleRunProperties(string styleId)
    {
        if (_runPropertiesByStyle.TryGetValue(styleId, out var cached)) return cached;
        var resolved = MergeStyleChain<W.RunProperties>(styleId, s => s.StyleRunProperties);
        _runPropertiesByStyle[styleId] = resolved;
        return resolved;
    }

    /// <summary>The paragraph style a paragraph has when it names none.</summary>
    public string DefaultParagraphStyleId => _defaultParagraphStyleId ??= _stylesById.Values
        .FirstOrDefault(style => style.Type?.Value == W.StyleValues.Paragraph && style.Default?.Value == true)?.StyleId?.Value
        ?? "Normal";

    string? _defaultParagraphStyleId;

    public string DefaultTableStyleId => _defaultTableStyleId ??= _stylesById.Values
        .FirstOrDefault(style => style.Type?.Value == W.StyleValues.Table && style.Default?.Value == true)?.StyleId?.Value
        ?? "TableNormal";

    string? _defaultTableStyleId;

    const int Word2013 = 15;
    const int MaxStyleDepth = 32;

    /// <summary>Word 2013 and later measure a table's indent to its edge and narrow the spaces of justified lines; a document made for an earlier version says so.</summary>
    public bool LaysOutAsWord2013 => _laysOutAsWord2013 ??= Units.TryParseInt(
        _mainPart.DocumentSettingsPart?.Settings?.Descendants<W.CompatibilitySetting>()
            .FirstOrDefault(setting => setting.Name?.Value == W.CompatSettingNameValues.CompatibilityMode)?.Val?.Value,
        out var mode) && mode >= Word2013;

    bool? _laysOutAsWord2013;

    public bool EvenAndOddHeaders => _evenAndOddHeaders ??=
        WordHelpers.IsOn(_mainPart.DocumentSettingsPart?.Settings?.GetFirstChild<W.EvenAndOddHeaders>()) == true;

    bool? _evenAndOddHeaders;

    public bool ExpandsLineBreaks => _expandsLineBreaks ??=
        _mainPart.DocumentSettingsPart?.Settings?.Descendants<W.DoNotExpandShiftReturn>().Any() != true;

    bool? _expandsLineBreaks;

    static readonly HashSet<string> MergedByAttribute = ["rFonts", "spacing", "ind"];

    // A style keeps what the styles it is based on set, and overrides it one property at a time.
    T? MergeStyleChain<T>(string styleId, Func<W.Style, DocumentFormat.OpenXml.OpenXmlElement?> select)
        where T : DocumentFormat.OpenXml.OpenXmlCompositeElement, new()
    {
        T? merged = null;
        var style = GetStyle(styleId);
        for (var guard = 0; style != null && guard < MaxStyleDepth; guard++, style = GetStyle(style.BasedOn?.Val?.Value))
        {
            if (select(style) is not { } properties) continue;
            if (merged == null)
            {
                merged = CopyProperties<T>(properties);
                continue;
            }

            foreach (var inherited in properties.ChildElements)
            {
                var own = merged.ChildElements.FirstOrDefault(
                    child => child.LocalName == inherited.LocalName && child.NamespaceUri == inherited.NamespaceUri);
                if (own == null) merged.AddChild(inherited.CloneNode(true), false);
                else if (MergedByAttribute.Contains(inherited.LocalName)) InheritAttributes(own, inherited);
            }
        }
        return merged;
    }

    // A font set by name and one set through the theme are two spellings of the same setting.
    static void InheritAttributes(DocumentFormat.OpenXml.OpenXmlElement own, DocumentFormat.OpenXml.OpenXmlElement inherited)
    {
        static string Setting(string name) =>
            name.EndsWith("theme", StringComparison.OrdinalIgnoreCase) ? name[..^5].ToLowerInvariant() : name.ToLowerInvariant();

        var set = own.GetAttributes().Select(attribute => Setting(attribute.LocalName)).ToHashSet();
        foreach (var attribute in inherited.GetAttributes())
            if (!set.Contains(Setting(attribute.LocalName))) own.SetAttribute(attribute);
    }

    public W.ParagraphProperties? GetStyleParagraphProperties(string styleId)
    {
        if (_paragraphPropertiesByStyle.TryGetValue(styleId, out var cached)) return cached;
        var resolved = MergeStyleChain<W.ParagraphProperties>(styleId, s => s.StyleParagraphProperties);
        _paragraphPropertiesByStyle[styleId] = resolved;
        return resolved;
    }

    /// <summary>
    /// StyleRunProperties / StyleParagraphProperties carry the same children as their run/paragraph
    /// counterparts but are distinct OpenXML types, so a cast-based clone always fails; copy the children instead.
    /// </summary>
    static T? CopyProperties<T>(DocumentFormat.OpenXml.OpenXmlElement? source) where T : DocumentFormat.OpenXml.OpenXmlElement, new()
    {
        if (source == null) return null;
        var target = new T();
        foreach (var child in source.ChildElements)
            target.AppendChild(child.CloneNode(true));
        return target;
    }

    public W.RunProperties? DocDefaultsRunProperties
    {
        get { ReadDocDefaults(); return _docDefaultsRun; }
    }

    public W.ParagraphProperties? DocDefaultsParagraphProperties
    {
        get { ReadDocDefaults(); return _docDefaultsParagraph; }
    }

    void ReadDocDefaults()
    {
        if (_docDefaultsRead) return;
        _docDefaultsRead = true;
        var docDefaults = _mainPart.StyleDefinitionsPart?.Styles?.GetFirstChild<W.DocDefaults>();

        // Parsing a .docx yields the *BaseStyle types here, which are distinct from the run and
        // paragraph property types despite holding the same children; building the tree in memory
        // can yield either.
        var runDefault = docDefaults?.GetFirstChild<W.RunPropertiesDefault>();
        _docDefaultsRun = runDefault?.GetFirstChild<W.RunProperties>()
            ?? CopyProperties<W.RunProperties>(runDefault?.GetFirstChild<W.RunPropertiesBaseStyle>());

        var paragraphDefault = docDefaults?.GetFirstChild<W.ParagraphPropertiesDefault>();
        _docDefaultsParagraph = paragraphDefault?.GetFirstChild<W.ParagraphProperties>()
            ?? CopyProperties<W.ParagraphProperties>(
                paragraphDefault?.GetFirstChild<W.ParagraphPropertiesBaseStyle>());
    }

    public string? ThemeFont { get { ReadThemeFonts(); return _themeMinorFont; } }

    public string? ThemeMajorFont { get { ReadThemeFonts(); return _themeMajorFont ?? _themeMinorFont; } }

    void ReadThemeFonts()
    {
        if (_themeFontsRead) return;
        _themeFontsRead = true;
        var fontScheme = _mainPart.ThemePart?.Theme?.ThemeElements?.FontScheme;
        _themeMinorFont = Normalize(fontScheme?.MinorFont?.LatinFont?.Typeface?.Value);
        _themeMajorFont = Normalize(fontScheme?.MajorFont?.LatinFont?.Typeface?.Value);

        static string? Normalize(string? typeface) => string.IsNullOrEmpty(typeface) ? null : typeface;
    }

    public NumberingLevel GetNumberingLevel(string? numId, int level)
    {
        if (string.IsNullOrEmpty(numId)) return NumberingLevel.Default;
        var key = (numId, level);
        if (_numberingLevels.TryGetValue(key, out var cached)) return cached;
        var resolved = ResolveNumberingLevel(numId, level);
        _numberingLevels[key] = resolved;
        return resolved;
    }

    /// <summary>The level of a list that a paragraph style is tied to, for a style that numbers its paragraphs.</summary>
    public int? LevelLinkedTo(string numId, string styleId) =>
        AbstractOf(Instance(numId))?.Elements<W.Level>()
            .FirstOrDefault(level => level.ParagraphStyleIdInLevel?.Val?.Value == styleId)?.LevelIndex?.Value;

    W.NumberingInstance? Instance(string numId)
    {
        if (!_numberingRead)
        {
            _numberingRead = true;
            _numbering = _mainPart.NumberingDefinitionsPart?.Numbering;
        }
        return _numbering?.Elements<W.NumberingInstance>()
            .FirstOrDefault(n => n.NumberID?.Value.ToString(CultureInfo.InvariantCulture) == numId);
    }

    W.AbstractNum? AbstractOf(W.NumberingInstance? instance) => instance?.AbstractNumId?.Val?.Value is { } id
        ? _numbering!.Elements<W.AbstractNum>().FirstOrDefault(a => a.AbstractNumberId?.Value == id)
        : null;

    NumberingLevel ResolveNumberingLevel(string numId, int level)
    {
        var num = Instance(numId);
        if (num == null) return NumberingLevel.Default;

        // A w:lvlOverride on the instance replaces the abstract definition for that level.
        var over = num.Elements<W.LevelOverride>().FirstOrDefault(o => o.LevelIndex?.Value == level);
        var startOverride = over?.StartOverrideNumberingValue?.Val?.Value;

        var lvl = over?.Level ?? AbstractOf(num)?.Elements<W.Level>().FirstOrDefault(l => l.LevelIndex?.Value == level);
        if (lvl == null) return NumberingLevel.Default with { StartAt = startOverride };

        var indent = lvl.PreviousParagraphProperties?.Indentation;
        var symbol = lvl.NumberingSymbolRunProperties;
        return new NumberingLevel(
            lvl.NumberingFormat?.Val?.InnerText ?? "decimal",
            lvl.LevelText?.Val?.Value ?? "%1.",
            startOverride ?? lvl.StartNumberingValue?.Val?.Value,
            Units.TwipsToPoints(indent?.Left?.Value ?? indent?.Start?.Value),
            Units.TwipsToPoints(indent?.Hanging?.Value) is { } hanging ? -hanging : Units.TwipsToPoints(indent?.FirstLine?.Value),
            symbol?.RunFonts?.Ascii?.Value ?? symbol?.RunFonts?.HighAnsi?.Value,
            Units.HalfPointsToPoints(symbol?.FontSize?.Val?.Value),
            symbol?.Color?.Val?.Value);
    }
}

internal readonly record struct NumberingLevel(string Format, string LevelText, int? StartAt,
    double? LeftIndent = null, double? FirstLineIndent = null, string? FontFamily = null, double? FontSize = null, string? Color = null)
{
    public static NumberingLevel Default { get; } = new("decimal", "%1.", null);
}
