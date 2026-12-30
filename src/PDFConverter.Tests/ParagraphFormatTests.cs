using PDFConverter.Layout;
using SkiaSharp;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter.Tests;

public class ParagraphFormatTests
{
    [Fact]
    public void Read_NoProperties_StatesNothing()
    {
        Assert.Equal(ParagraphFormat.Empty, ParagraphFormat.Read(null));
        Assert.Equal(ParagraphFormat.Empty, ParagraphFormat.Read(new W.ParagraphProperties()));
    }

    [Fact]
    public void Read_Alignment()
    {
        (W.JustificationValues Stated, ParagraphAlignment Expected)[] cases =
        [
            (W.JustificationValues.Left, ParagraphAlignment.Left),
            (W.JustificationValues.Center, ParagraphAlignment.Center),
            (W.JustificationValues.Right, ParagraphAlignment.Right),
            (W.JustificationValues.End, ParagraphAlignment.Right),
            (W.JustificationValues.Both, ParagraphAlignment.Justify),
        ];

        foreach (var (stated, expected) in cases)
            Assert.Equal(expected, ParagraphFormat.Read(new W.ParagraphProperties(new W.Justification { Val = stated })).Alignment);
    }

    [Fact]
    public void Read_Indents_AreInPoints()
    {
        var format = ParagraphFormat.Read(new W.ParagraphProperties(
            new W.Indentation { Left = "720", Right = "360", FirstLine = "200" }));

        Assert.Equal((36.0, 18.0, 10.0), (format.LeftIndent, format.RightIndent, format.FirstLineIndent));
    }

    [Fact]
    public void Read_StartAndEndIndents_CountAsLeftAndRight()
    {
        var format = ParagraphFormat.Read(new W.ParagraphProperties(new W.Indentation { Start = "720", End = "360" }));

        Assert.Equal((36.0, 18.0), (format.LeftIndent, format.RightIndent));
    }

    [Fact]
    public void Read_HangingIndent_IsANegativeFirstLineAndWinsOverIt()
    {
        var format = ParagraphFormat.Read(new W.ParagraphProperties(new W.Indentation { FirstLine = "200", Hanging = "300" }));

        Assert.Equal(-15.0, format.FirstLineIndent);
    }

    [Fact]
    public void Read_Spacing_IsInPointsAndOnlyWhereStated()
    {
        var format = ParagraphFormat.Read(new W.ParagraphProperties(new W.SpacingBetweenLines { Before = "240" }));

        Assert.Equal((12.0, null), (format.SpaceBefore, format.SpaceAfter));
    }

    [Fact]
    public void Read_AutomaticSpacing_IsFourteenPoints()
    {
        var format = ParagraphFormat.Read(new W.ParagraphProperties(
            new W.SpacingBetweenLines { BeforeAutoSpacing = true, AfterAutoSpacing = true, Before = "0", After = "0" }));

        Assert.Equal((14.0, 14.0), (format.SpaceBefore, format.SpaceAfter));
    }

    [Fact]
    public void Read_LineSpacing_KeepsValueAndRuleApart()
    {
        var multiple = ParagraphFormat.Read(new W.ParagraphProperties(new W.SpacingBetweenLines { Line = "276" }));
        var exact = ParagraphFormat.Read(new W.ParagraphProperties(
            new W.SpacingBetweenLines { Line = "240", LineRule = W.LineSpacingRuleValues.Exact }));
        var atLeast = ParagraphFormat.Read(new W.ParagraphProperties(
            new W.SpacingBetweenLines { Line = "300", LineRule = W.LineSpacingRuleValues.AtLeast }));

        Assert.Equal((276.0, null), (multiple.Line, multiple.LineRule));
        Assert.Equal((240.0, LineSpacingRule.Exactly), (exact.Line, exact.LineRule));
        Assert.Equal((300.0, LineSpacingRule.AtLeast), (atLeast.Line, atLeast.LineRule));
    }

    [Fact]
    public void Read_TogglesShadingAndBorders()
    {
        var format = ParagraphFormat.Read(new W.ParagraphProperties(
            new W.KeepNext(),
            new W.KeepLines(),
            new W.PageBreakBefore(),
            new W.WidowControl { Val = false },
            new W.ParagraphBorders(new W.BottomBorder { Val = W.BorderValues.Dashed, Size = 8 }),
            new W.Shading { Fill = "FFFF00" }));

        Assert.Equal((true, true, true, false), (format.KeepNext, format.KeepLines, format.PageBreakBefore, format.WidowControl));
        Assert.Equal(new SKColor(0xFF, 0xFF, 0x00), format.Shading);
        Assert.Equal((1.0, LinePattern.Dash), (format.Borders!.Bottom!.Value.Width, format.Borders.Bottom.Value.Pattern));
        Assert.Null(format.Borders.Top);
    }

    [Fact]
    public void Over_TakesFromTheLowerLayerOnlyWhatIsNotStated()
    {
        var upper = new ParagraphFormat { LeftIndent = 10, Line = 240 };
        var lower = new ParagraphFormat { LeftIndent = 20, RightIndent = 5, LineRule = LineSpacingRule.Exactly };

        var merged = upper.Over(lower);

        Assert.Equal((10.0, 5.0, 240.0, LineSpacingRule.Exactly), (merged.LeftIndent, merged.RightIndent, merged.Line, merged.LineRule));
    }
}
