using PDFConverter.Layout;

namespace PDFConverter.Tests;

internal static class TestLayout
{
    public static readonly TextStyle Style = new("Arial", 10);

    public static TextMeasurer Measurer() => new(FontRegistry.Current);

    public static Paragraph ParagraphOf(string text, TextStyle? style = null, ParagraphAlignment alignment = ParagraphAlignment.Left)
    {
        var paragraph = new Paragraph { Alignment = alignment, DefaultStyle = Style };
        paragraph.Add(new TextRun(text, style ?? Style));
        return paragraph;
    }

    public static IEnumerable<DrawOp> Flatten(IEnumerable<DrawOp> ops) =>
        ops.SelectMany(op => op is ClipOp clip ? Flatten(clip.Children) : [op]);
}
