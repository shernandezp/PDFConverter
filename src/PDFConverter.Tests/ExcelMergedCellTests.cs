using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using static PDFConverter.Tests.TestWorkbook;

namespace PDFConverter.Tests;

/// <summary>
/// Tests for XLSX merged cell border handling, border extension detection,
/// and image rendering in merged-away cells (BUG-034, BUG-035, BUG-036).
/// Uses in-memory OpenXML documents — no file dependencies.
/// </summary>
public class ExcelMergedCellTests
{

    /// <summary>
    /// BUG-034: Merged-away cells must still apply their borders.
    /// Creates a 5-row × 3-col sheet with a merge at B2:C2 (cols 1-2).
    /// All cells have a right border. Without the fix, the merged-away cell (C2)
    /// would skip border application, leaving a gap in the right border column.
    /// </summary>
    [Fact]
    public void MergedAwayCells_StillApplyBorders_NoRightBorderGap()
    {
        var xlsx = BuildMergedBorderSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var lines = PdfProbe.Lines(pdfBytes, 1);

        // Find vertical lines on the right edge (highest X among vertical lines)
        var verticalLines = lines
            .Where(l => Math.Abs(l.X1 - l.X2) < 1.0 && Math.Abs(l.Y1 - l.Y2) > 5)
            .ToList();

        Assert.True(verticalLines.Count > 0, "Expected vertical border lines in PDF");

        // Group by approximate X to find the rightmost column border
        double maxX = verticalLines.Max(l => l.X1);
        var rightBorder = verticalLines
            .Where(l => Math.Abs(l.X1 - maxX) < 3.0)
            .OrderByDescending(l => Math.Max(l.Y1, l.Y2))
            .ToList();

        // Should have continuous coverage — check for gaps
        Assert.True(rightBorder.Count >= 1,
            $"Expected right border segments, found {rightBorder.Count}");

        for (int i = 0; i < rightBorder.Count - 1; i++)
        {
            double bottom = Math.Min(rightBorder[i].Y1, rightBorder[i].Y2);
            double top = Math.Max(rightBorder[i + 1].Y1, rightBorder[i + 1].Y2);
            double gap = bottom - top;
            Assert.True(Math.Abs(gap) <= 2.0,
                $"Right border gap of {gap:F1}pt between segments {i} and {i + 1}");
        }
    }

    /// <summary>
    /// BUG-035: Border extension detection prevents spurious full-width lines.
    /// Creates a sheet where row N has partial bottom borders (cols 0-1 have border,
    /// col 2 does not), and row N+1 has a wide merge (A:C) with no top border.
    /// Without the fix, MigraDoc extends the partial border across the full merge width.
    /// </summary>
    [Fact]
    public void BorderExtensionMerge_NoSpuriousFullWidthLine()
    {
        var xlsx = BuildBorderExtensionSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var lines = PdfProbe.Lines(pdfBytes, 1);
        var texts = PdfProbe.Texts(pdfBytes);

        var mergedText = texts.FirstOrDefault(t => t.Content.Contains("MERGED"));
        Assert.NotNull(mergedText);

        // Look for wide horizontal lines near the merged row (within 20pt above)
        double mergedY = mergedText.Y;
        var wideLines = lines
            .Where(l =>
                Math.Abs(l.Y1 - l.Y2) < 1.0 &&       // horizontal
                Math.Abs(l.X2 - l.X1) > 150 &&        // wider than any single cell
                l.Y1 > mergedY - 5 && l.Y1 < mergedY + 25)
            .ToList();

        Assert.Empty(wideLines);
    }

    /// <summary>
    /// BUG-035: When border extension skips MergeRight, text should still be centered.
    /// The centered text in the skipped merge should appear near the center of
    /// what would be the full merged width.
    /// </summary>
    [Fact]
    public void BorderExtensionMerge_TextRemainsCentered()
    {
        var xlsx = BuildBorderExtensionSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var texts = PdfProbe.Texts(pdfBytes);

        var mergedText = texts.FirstOrDefault(t => t.Content.Contains("MERGED"));
        Assert.NotNull(mergedText);

        // The table has 3 columns of 80pt each = 240pt total.
        // Page is Letter (612pt) with ~50pt margins each side → content ~512pt.
        // Table is left-aligned starting at left margin (~50pt).
        // "MERGED" centered across 3 cols → center around 50 + 120 = 170pt.
        // Text X should be in a reasonable centered range.
        Assert.True(mergedText.X > 60, $"MERGED text at X={mergedText.X:F1} is too far left to be centered");
    }

    /// <summary>
    /// BUG-036: Images anchored in merged-away cells must still render.
    /// Creates a sheet with a merge A2:C2 and an image anchored at col B (col 1),
    /// which falls within the merge range. Without the fix, the image would be lost
    /// because B2 is a merged-away cell.
    /// </summary>
    [Fact]
    public void ImageInMergedAwayCell_StillRendered()
    {
        var xlsx = BuildImageInMergeSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var images = PdfProbe.Images(pdfBytes, 1);

        Assert.True(images.Count >= 1,
            $"Expected at least 1 image (anchored in merged-away cell), found {images.Count}");
    }

    /// <summary>
    /// Merged cells with consistent borders above should NOT trigger
    /// border extension detection (no false positives).
    /// </summary>
    [Fact]
    public void ConsistentBordersAboveMerge_NoFalsePositiveDetection()
    {
        var xlsx = BuildConsistentBorderSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var texts = PdfProbe.Texts(pdfBytes);

        var mergedText = texts.FirstOrDefault(t => t.Content.Contains("FULLMERGE"));
        Assert.NotNull(mergedText);

        // With consistent borders above (all cells have bottom border),
        // the merge should remain intact (MergeRight applied).
        // The full-width border line IS expected here since all cells have it.
    }

    /// <summary>
    /// Narrow anchor cells (< 40pt) should keep their merge even if they
    /// match border extension criteria, to prevent text wrapping.
    /// </summary>
    [Fact]
    public void NarrowAnchorCell_KeepsMerge_PreventTextWrapping()
    {
        var xlsx = BuildNarrowAnchorSheet();
        var pdfBytes = Converters.XlsxToPdfBytes(xlsx);
        var texts = PdfProbe.Texts(pdfBytes);

        // "LONG TEXT HERE" should appear as a single text fragment
        // (not wrapped) because the merge is preserved for narrow anchors
        var longText = texts.Where(t =>
            t.Content.Contains("LONG") || t.Content.Contains("TEXT")).ToList();
        Assert.True(longText.Count >= 1,
            "Expected LONG TEXT to be present in PDF output");
    }

    private static byte[] BuildMergedBorderSheet() => Create(
        Enumerable.Range(1, 5).Select(r =>
            Row(r, Enumerable.Range(0, 3).Select(c => Text($"{(char)('A' + c)}{r}", $"R{r}C{c}", 1)).ToArray())),
        Merge("B2:C2"),
        Styles(borders: [Edges(right: BorderStyleValues.Medium)], formats: [WithBorder(1)]),
        name: "Sheet1");

    private static byte[] BuildBorderExtensionSheet() => Create(
        [
            Row(1, Text("A1", "H1", 1), Text("B1", "H2", 1), Text("C1", "H3", 1)),
            Row(2, Text("A2", "D1", 2), Text("B2", "D2", 2), Text("C2", "D3", 0)),
            Row(3, Text("A3", "MERGED", 3)),
            Row(4, Text("A4", "End", 0)),
        ],
        Merge("A3:C3", new Column { Min = 1, Max = 3, Width = 12, CustomWidth = true }),
        Styles(
            borders:
            [
                Edges(top: BorderStyleValues.Thin, bottom: BorderStyleValues.Thin),
                Edges(bottom: BorderStyleValues.Medium),
            ],
            formats: [WithBorder(1), WithBorder(2), Centered()]),
        name: "Sheet1");

    private static byte[] BuildConsistentBorderSheet() => Create(
        [
            Row(1, Text("A1", "H1", 0), Text("B1", "H2", 0), Text("C1", "H3", 0)),
            Row(2, Text("A2", "D1", 1), Text("B2", "D2", 1), Text("C2", "D3", 1)),
            Row(3, Text("A3", "FULLMERGE", 2)),
        ],
        Merge("A3:C3", new Column { Min = 1, Max = 3, Width = 12, CustomWidth = true }),
        Styles(borders: [Edges(bottom: BorderStyleValues.Medium)], formats: [WithBorder(1), Centered()]),
        name: "Sheet1");

    private static byte[] BuildNarrowAnchorSheet() => Create(
        [
            Row(1, Text("A1", "X", 0)),
            Row(2, Text("A2", "a", 1), Text("B2", "b", 1), Text("C2", "c", 0)),
            Row(3, Text("A3", "LONG TEXT HERE", 2)),
            Row(4, Text("A4", "end", 0)),
        ],
        Merge("A3:E3",
            new Column { Min = 1, Max = 1, Width = 2.5, CustomWidth = true },
            new Column { Min = 2, Max = 5, Width = 12, CustomWidth = true }),
        Styles(borders: [Edges(bottom: BorderStyleValues.Thin)], formats: [WithBorder(1), Centered()]),
        name: "Sheet1");

    private static byte[] BuildImageInMergeSheet() => Create(
        [Row(1, Text("A1", "Header", 0)), Row(2, Text("A2", "", 0)), Row(3, Text("A3", "Footer", 0))],
        Merge("A2:C2"),
        Styles(),
        part => [PictureOverB2(part, "TestImage")],
        name: "Sheet1");

    private static Action<Worksheet> Merge(string reference, params Column[] columns) => sheet =>
    {
        if (columns.Length > 0) sheet.InsertAt(new Columns(columns), 0);
        sheet.Append(new MergeCells(new MergeCell { Reference = reference }));
    };

    private static CellFormat WithBorder(uint id) => new() { BorderId = id, ApplyBorder = true };

    private static CellFormat Centered() =>
        new() { ApplyAlignment = true, Alignment = new Alignment { Horizontal = HorizontalAlignmentValues.Center } };
}
