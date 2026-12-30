using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;
using W = DocumentFormat.OpenXml.Wordprocessing;
using W14 = DocumentFormat.OpenXml.Office2010.Word;

namespace PDFConverter;

internal static class WordHelpers
{
    public static byte[]? GetImageBytes(OpenXmlPart owner, string? relationshipId)
    {
        if (string.IsNullOrEmpty(relationshipId) || !owner.TryGetPartById(relationshipId, out var part) || part is not ImagePart image)
            return null;
        try
        {
            using var stream = image.GetStream();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            return buffer.ToArray();
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException)
        {
            OpenXmlHelpers.ImageLoadLogger?.Invoke($"Picture '{relationshipId}' could not be read: {ex.Message}");
            return null;
        }
    }

    public static string? HyperlinkTarget(OpenXmlPart owner, string? relationshipId) => string.IsNullOrEmpty(relationshipId)
        ? null
        : owner.HyperlinkRelationships.FirstOrDefault(relationship => relationship.Id == relationshipId)?.Uri?.ToString();

    public static string? GetRunFontFamily(W.RunProperties? rPr) => GetFontFamily(rPr?.RunFonts);

    static string? GetFontFamily(W.RunFonts? fonts) =>
        fonts == null ? null : fonts.Ascii?.Value ?? fonts.HighAnsi?.Value ?? fonts.ComplexScript?.Value;

    public static W.RunProperties? GetStyleRunProperties(MainDocumentPart? mainPart, string styleId) =>
        mainPart == null || string.IsNullOrEmpty(styleId)
            ? null
            : WordStyleCache.For(mainPart).GetStyleRunProperties(styleId);

    public static W.ParagraphProperties? GetStyleParagraphProperties(MainDocumentPart? mainPart, string styleId) =>
        mainPart == null || string.IsNullOrEmpty(styleId)
            ? null
            : WordStyleCache.For(mainPart).GetStyleParagraphProperties(styleId);

    /// <summary>Column widths in points. Percentage widths need <paramref name="availableWidthPoints"/> to resolve.</summary>
    public static List<double> GetTableGridColumnWidths(W.Table table, double availableWidthPoints = 0)
    {
        var widths = new List<double>();

        var grid = table.GetFirstChild<W.TableGrid>();
        if (grid != null)
        {
            foreach (var column in grid.Elements<W.GridColumn>())
                widths.Add(Units.TwipsToPoints(column.Width?.Value) ?? LayoutDefaults.TableColumnWidthPoints);
            if (widths.Count > 0) return widths;
        }

        var firstRow = table.Elements<W.TableRow>().FirstOrDefault();
        if (firstRow == null) return widths;

        foreach (var cell in firstRow.Elements<W.TableCell>())
        {
            var tcPr = cell.GetFirstChild<W.TableCellProperties>();
            var cellWidth = ResolveWidth(tcPr?.GetFirstChild<W.TableCellWidth>(), availableWidthPoints);
            var gridSpan = (int)(tcPr?.GetFirstChild<W.GridSpan>()?.Val?.Value ?? 1);
            for (var i = 0; i < gridSpan; i++)
                widths.Add(cellWidth / gridSpan);
        }

        return widths;
    }

    static double ResolveWidth(W.TableWidthType? width, double availableWidthPoints)
    {
        if (!Units.TryParseDouble(width?.Width?.Value, out var value))
            return LayoutDefaults.TableColumnWidthPoints;

        var type = width!.Type?.Value;
        if (type == W.TableWidthUnitValues.Dxa) return Units.TwipsToPoints(value);
        if (type == W.TableWidthUnitValues.Pct && availableWidthPoints > 0)
            return value / Units.FiftiethsOfPercentPerWhole * availableWidthPoints;
        return LayoutDefaults.TableColumnWidthPoints;
    }

    /// <summary>Total table width in points, or null when the table is auto-sized.</summary>
    public static double? GetTableWidth(W.TableProperties? tblPr, double availableWidthPoints)
    {
        var tblW = tblPr?.TableWidth;
        if (tblW == null) return null;
        var type = tblW.Type?.Value;
        if (type == W.TableWidthUnitValues.Auto || type == W.TableWidthUnitValues.Nil) return null;
        if (!Units.TryParseDouble(tblW.Width?.Value, out var value) || value <= 0) return null;
        if (type == W.TableWidthUnitValues.Pct)
            return value / Units.FiftiethsOfPercentPerWhole * availableWidthPoints;
        return Units.TwipsToPoints(value);
    }

    public static bool? IsOn(W.OnOffType? element) =>
        element == null ? null : element.Val == null || element.Val.Value;

    public static RunFormat ResolveRunFormatting(MainDocumentPart? mainPart, W.Run run, W.Paragraph? paragraph)
    {
        var cache = mainPart == null ? null : WordStyleCache.For(mainPart);
        var direct = run.RunProperties;

        // Lowest to highest priority, matching the OOXML formatting cascade.
        var layers = new List<W.RunProperties?>
        {
            cache?.DocDefaultsRunProperties,
            cache?.GetStyleRunPropertiesOrNull(paragraph?.ParagraphProperties?.ParagraphStyleId?.Val?.Value
                ?? cache.DefaultParagraphStyleId),
            cache?.GetStyleRunPropertiesOrNull(direct?.RunStyle?.Val?.Value),
            direct,
        };

        string? fontFamily = null, color = null;
        double? size = null;
        bool bold = false, italic = false, allCaps = false, strike = false, doubleStrike = false, hidden = false;
        W.Underline? underline = null;
        string? highlight = null;
        double letterSpacing = 0, widthScale = 1;
        var (kerningFrom, ligatures) = (0, false);
        var verticalAlignment = RunVerticalAlignment.Baseline;

        foreach (var layer in layers)
        {
            if (layer == null) continue;
            fontFamily = ResolveFont(layer.RunFonts, cache) ?? fontFamily;
            color = layer.Color?.Val?.Value ?? color;
            size = Units.HalfPointsToPoints(layer.FontSize?.Val?.Value) ?? size;
            bold = IsOn(layer.Bold) ?? bold;
            italic = IsOn(layer.Italic) ?? italic;
            allCaps = IsOn(layer.Caps) ?? allCaps;
            strike = IsOn(layer.Strike) ?? strike;
            doubleStrike = IsOn(layer.DoubleStrike) ?? doubleStrike;
            hidden = IsOn(layer.Vanish) ?? hidden;
            if (layer.Underline != null) underline = layer.Underline;
            if (layer.Highlight?.Val != null) highlight = HighlightColor(layer.Highlight.Val.InnerText);
            if (ColorUtils.TryParse(layer.Shading?.Fill?.Value, out _)) highlight = layer.Shading!.Fill!.Value;
            if (layer.Spacing?.Val?.Value is { } spacing) letterSpacing = Units.TwipsToPoints(spacing);
            if (layer.Kern?.Val?.Value is { } from) kerningFrom = (int)from;
            if (layer.GetFirstChild<W14.Ligatures>()?.Val?.Value is { } joined) ligatures = joined != W14.LigaturesValues.None;
            if (layer.CharacterScale?.Val?.Value is { } scale && scale > 0) widthScale = scale / 100.0;
            if (layer.VerticalTextAlignment?.Val?.Value is { } vAlign)
            {
                verticalAlignment =
                    vAlign == W.VerticalPositionValues.Superscript ? RunVerticalAlignment.Superscript :
                    vAlign == W.VerticalPositionValues.Subscript ? RunVerticalAlignment.Subscript :
                    RunVerticalAlignment.Baseline;
            }
        }

        fontFamily ??= cache?.ThemeFont;

        var boldSpecified = direct?.Bold != null
            || (cache?.GetStyleRunPropertiesOrNull(direct?.RunStyle?.Val?.Value))?.Bold != null;

        var underlineOn = underline?.Val?.Value is { } style && style != W.UnderlineValues.None;

        return new RunFormat(fontFamily, color, bold, italic, underlineOn, size, boldSpecified,
            MapUnderline(underline?.Val?.Value), verticalAlignment, allCaps,
            doubleStrike ? StrikeStyle.Double : strike ? StrikeStyle.Single : StrikeStyle.None,
            highlight, hidden, letterSpacing, widthScale, underline?.Val?.Value == W.UnderlineValues.Words, kerningFrom, ligatures);
    }

    static string? HighlightColor(string? name) => name?.ToLowerInvariant() switch
    {
        "yellow" => "FFFF00", "green" => "00FF00", "cyan" => "00FFFF", "magenta" => "FF00FF",
        "blue" => "0000FF", "red" => "FF0000", "darkblue" => "000080", "darkcyan" => "008080",
        "darkgreen" => "008000", "darkmagenta" => "800080", "darkred" => "800000", "darkyellow" => "808000",
        "darkgray" => "808080", "lightgray" => "C0C0C0", "black" => "000000", "white" => "FFFFFF",
        _ => null,
    };

    static string? ResolveFont(W.RunFonts? fonts, WordStyleCache? cache)
    {
        var explicitFont = GetFontFamily(fonts);
        if (!string.IsNullOrEmpty(explicitFont)) return explicitFont;
        if (fonts == null || cache == null) return null;

        var theme = fonts.AsciiTheme?.Value ?? fonts.HighAnsiTheme?.Value;
        if (theme == null) return null;
        return theme == W.ThemeFontValues.MajorHighAnsi || theme == W.ThemeFontValues.MajorAscii
            ? cache.ThemeMajorFont
            : cache.ThemeFont;
    }

    static LinePattern MapUnderline(W.UnderlineValues? value)
    {
        if (value is not { } v) return LinePattern.Solid;
        if (v == W.UnderlineValues.Dotted || v == W.UnderlineValues.DottedHeavy) return LinePattern.Dotted;
        if (v == W.UnderlineValues.Dash || v == W.UnderlineValues.DashedHeavy
            || v == W.UnderlineValues.DashLong || v == W.UnderlineValues.DashLongHeavy) return LinePattern.Dash;
        if (v == W.UnderlineValues.DotDash || v == W.UnderlineValues.DashDotHeavy) return LinePattern.DotDash;
        if (v == W.UnderlineValues.DotDotDash || v == W.UnderlineValues.DashDotDotHeavy) return LinePattern.DotDotDash;
        return LinePattern.Solid;
    }

    internal readonly record struct CellMargins(double Left, double Right, double Top, double Bottom)
    {
        public static CellMargins WordDefault { get; } =
            new(LayoutDefaults.TableCellMarginPoints, LayoutDefaults.TableCellMarginPoints, 0, 0);
    }

    /// <summary>Default cell margins for a table: inline tblCellMar over the table style's, over Word's own.</summary>
    internal static CellMargins GetTableCellMargins(MainDocumentPart? mainPart, W.TableProperties? tblPr)
    {
        var margins = CellMargins.WordDefault;

        var styleId = tblPr?.GetFirstChild<W.TableStyle>()?.Val?.Value;
        if (!string.IsNullOrEmpty(styleId) && mainPart != null)
        {
            var styleMargins = WordStyleCache.For(mainPart).WalkTableStyles(styleId,
                style => style.StyleTableProperties?.GetFirstChild<W.TableCellMarginDefault>());
            margins = Merge(margins, styleMargins);
        }

        return Merge(margins, tblPr?.GetFirstChild<W.TableCellMarginDefault>());
    }

    static CellMargins Merge(CellMargins margins, W.TableCellMarginDefault? source) => source == null
        ? margins
        : new CellMargins(
            MarginEdge(source, "left", "start") ?? margins.Left,
            MarginEdge(source, "right", "end") ?? margins.Right,
            MarginEdge(source, "top") ?? margins.Top,
            MarginEdge(source, "bottom") ?? margins.Bottom);

    // tblCellMar spells its edges left/right in the original schema and start/end in the strict one,
    // and types the width differently per edge, so the attribute is read by name.
    static double? MarginEdge(W.TableCellMarginDefault source, params string[] localNames)
    {
        foreach (var name in localNames)
        {
            var edge = source.ChildElements.FirstOrDefault(c => c.LocalName == name);
            var width = edge.Attribute("w");
            if (Units.TryParseDouble(width, out var twips)) return Units.TwipsToPoints(twips);
        }
        return null;
    }

    /// <summary>Table borders from the referenced table style, overridden by inline tblPr borders.</summary>
    public static W.TableBorders? ResolveTableBorders(MainDocumentPart? mainPart, W.TableProperties? tblPr)
    {
        var inline = tblPr?.GetFirstChild<W.TableBorders>();
        if (inline != null) return inline;

        var styleId = tblPr?.GetFirstChild<W.TableStyle>()?.Val?.Value;
        if (string.IsNullOrEmpty(styleId) || mainPart == null) return null;

        return WordStyleCache.For(mainPart)
            .WalkTableStyles(styleId, style => style.StyleTableProperties?.GetFirstChild<W.TableBorders>());
    }

    public static W.TableStyleProperties? GetTableStyleConditionalFormatting(
        MainDocumentPart? mainPart, W.TableProperties? tblPr, W.TableStyleOverrideValues conditionType)
    {
        var styleId = tblPr?.GetFirstChild<W.TableStyle>()?.Val?.Value;
        if (string.IsNullOrEmpty(styleId) || mainPart == null) return null;

        return WordStyleCache.For(mainPart).WalkTableStyles(styleId,
            style => style.Elements<W.TableStyleProperties>().FirstOrDefault(p => p.Type?.Value == conditionType));
    }

    public static bool IsFirstRow(W.TableRow row, W.TableProperties? tblPr, int rowIndex)
    {
        var cnf = row.GetFirstChild<W.TableRowProperties>()?.GetFirstChild<W.ConditionalFormatStyle>();
        if (cnf != null && (cnf.FirstRow?.Value == true || CnfStyleBit(cnf, 0))) return true;

        var tblLook = tblPr?.GetFirstChild<W.TableLook>();
        return tblLook != null && rowIndex == 0 && (tblLook.FirstRow?.Value == true || TblLookBit(tblLook, 0x0020));
    }

    public static bool IsFirstColumn(W.TableCell cell, W.TableProperties? tblPr, int column)
    {
        var cnf = cell.GetFirstChild<W.TableCellProperties>()?.GetFirstChild<W.ConditionalFormatStyle>();
        if (cnf != null && (cnf.FirstColumn?.Value == true || CnfStyleBit(cnf, 2))) return true;

        var tblLook = tblPr?.GetFirstChild<W.TableLook>();
        return tblLook != null && column == 0 && (tblLook.FirstColumn?.Value == true || TblLookBit(tblLook, 0x0080));
    }

    /// <summary>Reads the pre-2010 hexadecimal tblLook bitmask.</summary>
    static bool TblLookBit(W.TableLook tblLook, int bitMask)
    {
        var value = tblLook.Attribute("val");
        if (string.IsNullOrEmpty(value)) return false;
        return int.TryParse(value, System.Globalization.NumberStyles.HexNumber,
            System.Globalization.CultureInfo.InvariantCulture, out var bits) && (bits & bitMask) != 0;
    }

    /// <summary>Reads the pre-2010 cnfStyle binary string; 0=firstRow, 2=firstColumn.</summary>
    static bool CnfStyleBit(W.ConditionalFormatStyle cnf, int position)
    {
        var value = cnf.Attribute("val");
        return !string.IsNullOrEmpty(value) && position < value.Length && value[position] == '1';
    }
}
