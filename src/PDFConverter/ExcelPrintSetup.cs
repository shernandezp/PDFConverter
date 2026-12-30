using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace PDFConverter;

/// <summary>Zero-based and inclusive; a whole-row or whole-column reference ends at <see cref="int.MaxValue"/>.</summary>
internal readonly partial record struct CellRange(int StartRow, int StartColumn, int EndRow, int EndColumn)
{
    public const int LastSheetRow = 1048575;
    public const int LastSheetColumn = 16383;

    [GeneratedRegex(@"^(\$?[A-Za-z]{1,3}\$?[1-9]\d*|\$?[A-Za-z]{1,3}|\$?[1-9]\d*)$")]
    private static partial Regex Cell();

    public bool Contains(int row, int column) =>
        row >= StartRow && row <= EndRow && column >= StartColumn && column <= EndColumn;

    /// <summary>Null unless the text is a plain cell, range, row or column reference.</summary>
    public static CellRange? Parse(string reference)
    {
        var cells = reference[(reference.LastIndexOf('!') + 1)..].Split(':');
        if (cells.Length > 2 || !cells.All(cell => Cell().IsMatch(cell))) return null;

        var (startColumn, startRow) = ExcelHelpers.ParseCellReference(cells[0]);
        var (endColumn, endRow) = ExcelHelpers.ParseCellReference(cells[^1]);
        var allColumns = endColumn < 0 || (startColumn <= 0 && endColumn >= LastSheetColumn);
        var allRows = endRow < 0 || (startRow <= 0 && endRow >= LastSheetRow);

        return new CellRange(Math.Max(startRow, 0), Math.Max(startColumn, 0),
            allRows ? int.MaxValue : endRow, allColumns ? int.MaxValue : endColumn);
    }
}

internal sealed class ExcelPrintSetup
{
    const double MinScalePercent = 10;
    const double MaxScalePercent = 400;

    public List<CellRange> Areas { get; private init; } = [];
    public (int Start, int End)? TitleRows { get; private init; }
    public (int Start, int End)? TitleColumns { get; private init; }
    public HashSet<int> PageStartRows { get; private init; } = [];
    public HashSet<int> PageStartColumns { get; private init; } = [];
    public double Scale { get; private init; } = 1;
    public bool FitToPage { get; private init; }
    public int FitPagesWide { get; private init; }
    public int FitPagesTall { get; private init; }
    public bool CenterHorizontally { get; private init; }
    public bool GridLines { get; private init; }

    // A sheet that asks for none of these keeps its columns on one page by narrowing them.
    public bool SplitsColumns => PageStartColumns.Count > 0 || (FitToPage ? FitPagesWide != 1 : Scale != 1);

    public static ExcelPrintSetup Read(WorkbookPart workbookPart, S.Worksheet worksheet, int sheetIndex)
    {
        var titles = Ranges(workbookPart, "_xlnm.Print_Titles", sheetIndex);
        var pageSetup = worksheet.Elements<S.PageSetup>().FirstOrDefault();
        var printOptions = worksheet.Elements<S.PrintOptions>().FirstOrDefault();
        var fitToPage = worksheet.Elements<S.SheetProperties>().FirstOrDefault()
            ?.PageSetupProperties?.FitToPage?.Value == true;

        return new ExcelPrintSetup
        {
            Areas = Ranges(workbookPart, "_xlnm.Print_Area", sheetIndex),
            TitleRows = titles.Where(range => range.EndColumn == int.MaxValue)
                .Select(range => ((int, int)?)(range.StartRow, range.EndRow)).FirstOrDefault(),
            TitleColumns = titles.Where(range => range.EndRow == int.MaxValue)
                .Select(range => ((int, int)?)(range.StartColumn, range.EndColumn)).FirstOrDefault(),
            PageStartRows = fitToPage ? [] : PageStarts(worksheet.Elements<S.RowBreaks>()),
            PageStartColumns = fitToPage ? [] : PageStarts(worksheet.Elements<S.ColumnBreaks>()),
            Scale = fitToPage ? 1 : Math.Clamp(pageSetup?.Scale?.Value ?? 100.0, MinScalePercent, MaxScalePercent) / 100,
            FitToPage = fitToPage,
            FitPagesWide = fitToPage ? (int)(pageSetup?.FitToWidth?.Value ?? 1) : 0,
            FitPagesTall = fitToPage ? (int)(pageSetup?.FitToHeight?.Value ?? 1) : 0,
            CenterHorizontally = printOptions?.HorizontalCentered?.Value == true,
            GridLines = printOptions?.GridLines?.Value == true,
        };
    }

    // A break id is the one-based row or column the break follows, which is the zero-based one that starts the next page.
    static HashSet<int> PageStarts(IEnumerable<DocumentFormat.OpenXml.OpenXmlElement> breaks) =>
        breaks.SelectMany(list => list.Elements<S.Break>()).Select(item => (int)(item.Id?.Value ?? 0)).ToHashSet();

    static List<CellRange> Ranges(WorkbookPart workbookPart, string name, int sheetIndex)
    {
        var definedName = workbookPart.Workbook?.DefinedNames?.Elements<S.DefinedName>()
            .FirstOrDefault(d => d.Name?.Value == name && d.LocalSheetId?.Value == sheetIndex);

        // A name defined by a formula or another name is not a list of references, so the whole sheet prints.
        var ranges = SplitReferences(definedName?.Text ?? string.Empty).Select(CellRange.Parse).ToList();
        return ranges.All(range => range != null) ? ranges.Select(range => range!.Value).ToList() : [];
    }

    // Commas separate the references, but a quoted sheet name may contain one.
    static IEnumerable<string> SplitReferences(string text)
    {
        var start = 0;
        var quoted = false;
        for (var i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] == '\'') quoted = !quoted;
            if (i < text.Length && (text[i] != ',' || quoted)) continue;
            yield return text[start..i];
            start = i + 1;
        }
    }
}
