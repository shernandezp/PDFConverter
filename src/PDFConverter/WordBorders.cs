using PDFConverter.Layout;
using SkiaSharp;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

internal static class WordBorders
{
    /// <summary>Null when the border is not stated; an edge that draws nothing when it is stated as none.</summary>
    public static BorderEdge? Edge(W.BorderType? border)
    {
        if (border == null) return null;
        if (border.Val?.Value == W.BorderValues.None || border.Val?.Value == W.BorderValues.Nil) return BorderEdge.None;

        var width = border.Size is { HasValue: true } size
            ? Units.EighthPointsToPoints(size.Value)
            : LayoutDefaults.BorderWidthPoints;
        return new BorderEdge(width, ColorUtils.TryParse(border.Color?.Value, out var color) ? color : SKColors.Black,
            BorderPatterns.From(border.Val?.InnerText));
    }

    public static Borders? Of(W.ParagraphBorders? source)
    {
        if (source == null) return null;
        var borders = new Borders
        {
            Top = Edge(source.TopBorder),
            Bottom = Edge(source.BottomBorder),
            Left = Edge(source.LeftBorder),
            Right = Edge(source.RightBorder),
        };
        return new[] { borders.Top, borders.Bottom, borders.Left, borders.Right }.Any(edge => edge is { IsVisible: true })
            ? borders
            : null;
    }

    /// <summary>A cell's own borders over the table's: the outer ones on the table's edge, the inner ones elsewhere.</summary>
    public static void Apply(Borders target, W.TableCellBorders? own, W.TableBorders? table,
        (bool Top, bool Bottom, bool Left, bool Right) onEdge)
    {
        target.Top = Edge(own?.TopBorder) ?? Edge(onEdge.Top ? table?.TopBorder : table?.InsideHorizontalBorder);
        target.Bottom = Edge(own?.BottomBorder) ?? Edge(onEdge.Bottom ? table?.BottomBorder : table?.InsideHorizontalBorder);
        target.Left = Edge((W.BorderType?)own?.LeftBorder ?? own?.StartBorder)
            ?? Edge(onEdge.Left ? (W.BorderType?)table?.LeftBorder ?? table?.StartBorder : table?.InsideVerticalBorder);
        target.Right = Edge((W.BorderType?)own?.RightBorder ?? own?.EndBorder)
            ?? Edge(onEdge.Right ? (W.BorderType?)table?.RightBorder ?? table?.EndBorder : table?.InsideVerticalBorder);
    }
}
