using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using PDFConverter.Layout;
using SkiaSharp;
using Xunit;
using Color = DocumentFormat.OpenXml.Spreadsheet.Color;
using static PDFConverter.Tests.TestWorkbook;

namespace PDFConverter.Tests;

public class ExcelConditionalFormatTests
{
    [Fact]
    public void ColorScale_ShadesEachCellBetweenTheEndColours()
    {
        var cells = Cells([0, 50, 100], Rule(ConditionalFormatValues.ColorScale, new ColorScale(
            Value(ConditionalFormatValueObjectValues.Min), Value(ConditionalFormatValueObjectValues.Max),
            new Color { Rgb = "FFFFFFFF" }, new Color { Rgb = "FFFF0000" })));

        Assert.Equal([SKColors.White, new SKColor(255, 128, 128), SKColors.Red], cells.Select(cell => cell.Shading!.Value));
    }

    [Fact]
    public void DataBar_GrowsWithTheValue()
    {
        var cells = Cells([10, 55, 100], Rule(ConditionalFormatValues.DataBar, new DataBar(
            Value(ConditionalFormatValueObjectValues.Min), Value(ConditionalFormatValueObjectValues.Max),
            new Color { Rgb = "FF638EC6" })));

        Assert.Equal([0.1, 0.5, 0.9], cells.Select(cell => cell.Bar!.Value.Fraction), (a, b) => Math.Abs(a - b) < 0.001);
        Assert.All(cells, cell => Assert.Equal(new SKColor(0x63, 0x8E, 0xC6), cell.Bar!.Value.Color));
    }

    [Fact]
    public void IconSet_PutsAnIconBeforeTheValue()
    {
        var cells = Cells([1, 50, 100], Rule(ConditionalFormatValues.IconSet, new IconSet(
            Value(ConditionalFormatValueObjectValues.Percent, "0"),
            Value(ConditionalFormatValueObjectValues.Percent, "33"),
            Value(ConditionalFormatValueObjectValues.Percent, "67"))
        { IconSetValue = IconSetValues.ThreeArrows }));

        var icons = cells.Select(cell => Runs(cell)[0]).ToList();
        Assert.Equal(["\u2193", "\u2192", "\u2191"], icons.Select(icon => icon.Text));
        Assert.Equal(3, icons.Select(icon => icon.Style.Color).Distinct().Count());
        Assert.Equal(["1", "50", "100"], cells.Select(cell => Runs(cell)[^1].Text));
    }

    [Theory]
    [InlineData("greaterThan", "50", new[] { false, false, true })]
    [InlineData("lessThanOrEqual", "50", new[] { true, true, false })]
    [InlineData("between", "40|60", new[] { false, true, false })]
    public void CellValueRule_AppliesItsFormatToTheCellsThatMatch(
        string @operator, string operands, bool[] highlighted)
    {
        var rule = Rule(ConditionalFormatValues.CellIs, operands.Split('|').Select(operand => new Formula(operand)).ToArray());
        rule.Operator = new ConditionalFormattingOperatorValues(@operator);
        rule.FormatId = 0;
        var cells = Cells([10, 50, 100], rule);

        Assert.Equal(highlighted, cells.Select(cell => cell.Shading == SKColors.Yellow));
        Assert.Equal(highlighted, cells.Select(cell => Runs(cell)[0].Style.Bold));
    }

    [Fact]
    public void DuplicateRule_HighlightsTheValuesThatRepeat()
    {
        var rule = Rule(ConditionalFormatValues.DuplicateValues);
        rule.FormatId = 0;

        Assert.Equal([true, false, true], Cells([7, 8, 7], rule).Select(cell => cell.Shading == SKColors.Yellow));
    }

    [Fact]
    public void TopRule_HighlightsTheLargestValues()
    {
        var rule = Rule(ConditionalFormatValues.Top10);
        rule.Rank = 2;
        rule.FormatId = 0;

        Assert.Equal([false, true, true], Cells([10, 50, 100], rule).Select(cell => cell.Shading == SKColors.Yellow));
    }

    [Fact]
    public void StopIfTrueRuleWithoutAFormat_KeepsLaterRulesOffTheCellsItMatches()
    {
        var stop = Rule(ConditionalFormatValues.Top10);
        stop.Rank = 1;
        stop.StopIfTrue = true;
        var highlight = Rule(ConditionalFormatValues.CellIs, new Formula("0"));
        highlight.Operator = ConditionalFormattingOperatorValues.GreaterThan;
        highlight.FormatId = 0;
        highlight.Priority = 2;

        Assert.Equal([true, false], Cells([10, 100], stop, highlight).Select(cell => cell.Shading == SKColors.Yellow));
    }

    [Fact]
    public void RuleThatNeedsAFormulaOrAMissingText_IsSkipped()
    {
        var between = Rule(ConditionalFormatValues.CellIs, new Formula("5"), new Formula("$B$1"));
        between.Operator = ConditionalFormattingOperatorValues.NotBetween;
        between.FormatId = 0;
        var contains = Rule(ConditionalFormatValues.ContainsText);
        contains.FormatId = 0;
        var scale = Rule(ConditionalFormatValues.ColorScale, new ColorScale(
            Value(ConditionalFormatValueObjectValues.Formula, "$B$1"), Value(ConditionalFormatValueObjectValues.Max),
            new Color { Rgb = "FFFFFFFF" }, new Color { Rgb = "FFFF0000" }));

        Assert.All(Cells([10, 100], between, contains, scale), cell => Assert.Null(cell.Shading));
    }

    [Fact]
    public void LowerPriorityNumber_WinsWhenTwoRulesSetTheSameProperty()
    {
        var scale = Rule(ConditionalFormatValues.ColorScale, new ColorScale(
            Value(ConditionalFormatValueObjectValues.Min), Value(ConditionalFormatValueObjectValues.Max),
            new Color { Rgb = "FFFFFFFF" }, new Color { Rgb = "FFFF0000" }));
        scale.Priority = 2;
        var top = Rule(ConditionalFormatValues.Top10);
        top.Rank = 1;
        top.FormatId = 0;
        top.Priority = 1;

        Assert.Equal([SKColors.White, SKColors.Yellow], Cells([0, 100], scale, top).Select(cell => cell.Shading!.Value));
    }

    static ConditionalFormatValueObject Value(ConditionalFormatValueObjectValues type, string? value = null) =>
        new() { Type = type, Val = value };

    static ConditionalFormattingRule Rule(ConditionalFormatValues type, params OpenXmlElement[] children) =>
        new(children) { Type = type, Priority = 1 };

    static List<TextRun> Runs(TableCell cell) =>
        cell.Blocks.OfType<Paragraph>().SelectMany(paragraph => paragraph.Inlines).OfType<TextRun>().ToList();

    static List<TableCell> Cells(double[] values, params ConditionalFormattingRule[] rules)
    {
        var xlsx = Create(
            values.Select((value, index) => Row(index + 1, new Cell
            {
                CellReference = $"A{index + 1}",
                CellValue = new CellValue(value.ToString(System.Globalization.CultureInfo.InvariantCulture)),
            })),
            sheet => sheet.Append(new ConditionalFormatting(rules)
            {
                SequenceOfReferences = new ListValue<StringValue> { InnerText = $"A1:A{values.Length}" },
            }),
            new Stylesheet(new DifferentialFormats(new DifferentialFormat(
                new Font(new Bold()),
                new Fill(new PatternFill(new BackgroundColor { Rgb = "FFFFFF00" }) { PatternType = PatternValues.Solid })))));

        return Tables(xlsx).SelectMany(table => table.Rows).Select(row => row.Cells[0]!).ToList();
    }
}
