using PDFConverter.Layout;
using SkiaSharp;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter.Tests;

public class WordBordersTests
{
    static readonly (bool, bool, bool, bool) Inside = (false, false, false, false);
    static readonly (bool, bool, bool, bool) TopLeftCorner = (true, false, true, false);

    static W.TableBorders Box(uint outer, uint? inner = null)
    {
        var borders = new W.TableBorders(
            new W.TopBorder { Val = W.BorderValues.Single, Size = outer },
            new W.LeftBorder { Val = W.BorderValues.Single, Size = outer },
            new W.BottomBorder { Val = W.BorderValues.Single, Size = outer },
            new W.RightBorder { Val = W.BorderValues.Single, Size = outer });
        if (inner is { } size)
        {
            borders.Append(new W.InsideHorizontalBorder { Val = W.BorderValues.Single, Size = size },
                new W.InsideVerticalBorder { Val = W.BorderValues.Single, Size = size });
        }
        return borders;
    }

    [Fact]
    public void Edge_ReadsWidthColourAndPattern()
    {
        var edge = WordBorders.Edge(new W.TopBorder { Val = W.BorderValues.Dotted, Size = 16, Color = "FF0000" })!.Value;

        Assert.Equal((2.0, SKColors.Red, LinePattern.Dotted), (edge.Width, edge.Color, edge.Pattern));
    }

    [Fact]
    public void Edge_TellsNoBorderFromNoneStated()
    {
        Assert.Null(WordBorders.Edge(null));
        Assert.False(WordBorders.Edge(new W.TopBorder { Val = W.BorderValues.Nil })!.Value.IsVisible);
        Assert.Equal(LayoutDefaults.BorderWidthPoints, WordBorders.Edge(new W.TopBorder { Val = W.BorderValues.Single })!.Value.Width);
    }

    [Fact]
    public void Apply_CellOnTheEdge_TakesTheOuterBordersThere()
    {
        var borders = new Borders();

        WordBorders.Apply(borders, null, Box(outer: 16, inner: 4), TopLeftCorner);

        Assert.Equal((2.0, 2.0, 0.5, 0.5),
            (borders.Top!.Value.Width, borders.Left!.Value.Width, borders.Bottom!.Value.Width, borders.Right!.Value.Width));
    }

    [Fact]
    public void Apply_TableWithOnlyAnOuterBox_LeavesInnerEdgesBare()
    {
        var borders = new Borders();

        WordBorders.Apply(borders, null, Box(outer: 8), Inside);

        Assert.Equal((null, null, null, null), (borders.Top, borders.Bottom, borders.Left, borders.Right));
    }

    [Fact]
    public void Apply_CellBorders_ReplaceThoseOfTheTableEdgeByEdge()
    {
        var borders = new Borders();
        var own = new W.TableCellBorders(
            new W.TopBorder { Val = W.BorderValues.Single, Size = 24 },
            new W.BottomBorder { Val = W.BorderValues.Nil });

        WordBorders.Apply(borders, own, Box(outer: 8, inner: 8), Inside);

        Assert.Equal((3.0, false, 1.0), (borders.Top!.Value.Width, borders.Bottom!.Value.IsVisible, borders.Left!.Value.Width));
    }
}
