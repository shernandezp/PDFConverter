using DocumentFormat.OpenXml.Packaging;
using PDFConverter.Layout;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace PDFConverter;

/// <summary>Converter for XLSX files to PDF.</summary>
public static class XlsxConverter
{
    /// <summary>Convert an XLSX file to PDF at the specified path.</summary>
    public static void XlsxToPdf(string xlsxPath, string pdfPath) => XlsxToPdf(xlsxPath, pdfPath, null);

    /// <summary>Convert an XLSX stream to PDF at the specified path. The stream is left open.</summary>
    public static void XlsxToPdf(Stream xlsxStream, string pdfPath) => XlsxToPdf(xlsxStream, pdfPath, null);

    /// <summary>Convert XLSX bytes to PDF at the specified path.</summary>
    public static void XlsxToPdf(byte[] xlsxBytes, string pdfPath) => XlsxToPdf(xlsxBytes, pdfPath, null);

    /// <summary>Convert XLSX bytes to PDF and return the PDF bytes.</summary>
    public static byte[] XlsxToPdfBytes(byte[] xlsxBytes) => XlsxToPdfBytes(xlsxBytes, null);

    /// <summary>Convert an XLSX stream to PDF and return the PDF bytes. The stream is left open.</summary>
    public static byte[] XlsxToPdfBytes(Stream xlsxStream) => XlsxToPdfBytes(xlsxStream, null);

    public static void XlsxToPdf(string xlsxPath, string pdfPath, ConversionOptions? options)
    {
        using var spreadsheet = SpreadsheetDocument.Open(xlsxPath, false);
        Render(spreadsheet, () => File.Create(pdfPath), options, Path.GetFileName(xlsxPath));
    }

    public static void XlsxToPdf(Stream xlsxStream, string pdfPath, ConversionOptions? options)
    {
        ArgumentNullException.ThrowIfNull(xlsxStream);
        XlsxToPdf(xlsxStream.ReadToEnd(), pdfPath, options);
    }

    public static void XlsxToPdf(byte[] xlsxBytes, string pdfPath, ConversionOptions? options)
    {
        using var buffer = new MemoryStream(xlsxBytes);
        using var spreadsheet = SpreadsheetDocument.Open(buffer, false);
        Render(spreadsheet, () => File.Create(pdfPath), options);
    }

    public static byte[] XlsxToPdfBytes(byte[] xlsxBytes, ConversionOptions? options)
    {
        using var buffer = new MemoryStream(xlsxBytes);
        using var spreadsheet = SpreadsheetDocument.Open(buffer, false);
        var output = new MemoryStream();
        Render(spreadsheet, () => output, options);
        return output.ToArray();
    }

    public static byte[] XlsxToPdfBytes(Stream xlsxStream, ConversionOptions? options)
    {
        ArgumentNullException.ThrowIfNull(xlsxStream);
        return XlsxToPdfBytes(xlsxStream.ReadToEnd(), options);
    }

    static void Render(SpreadsheetDocument spreadsheet, Func<Stream> openOutputOnceLaidOut, ConversionOptions? options,
        string? fileName = null)
    {
        options ??= ConversionOptions.Default;
        OpenXmlHelpers.EnsureFontResolverInitialized();
        using var images = new ImageStore();
        var document = BuildDocument(spreadsheet, images, fileName, options);
        using var engine = new LayoutEngine(FontRegistry.Current, options.Warning);
        var pages = engine.Layout(document);

        using var output = openOutputOnceLaidOut();
        SkiaPdfWriter.Write(pages, output, document, options.Timestamp?.UtcDateTime);
    }

    internal static Document BuildDocument(SpreadsheetDocument spreadsheet, ImageStore images, string? fileName,
        ConversionOptions? options = null)
    {
        options ??= ConversionOptions.Default;
        var workbookPart = spreadsheet.WorkbookPart
            ?? throw new InvalidOperationException("The workbook has no content.");
        var sheets = workbookPart.Workbook?.Sheets?.Elements<S.Sheet>().ToList() ?? [];
        if (sheets.Count == 0) throw new InvalidOperationException("No sheets found");

        var properties = spreadsheet.PackageProperties;
        var document = new Document
        {
            Title = properties.Title, Author = properties.Creator, Subject = properties.Subject, Keywords = properties.Keywords,
        };

        var defaultFont = ExcelStyles.For(workbookPart).GetCellStyle(0);
        var headerStyle = new TextStyle(
            string.IsNullOrEmpty(defaultFont.FontFamily) ? ExcelTableRenderer.DefaultFontFamily : defaultFont.FontFamily,
            defaultFont.FontSize ?? LayoutDefaults.ExcelFontSizePoints);

        for (var index = 0; index < sheets.Count; index++)
        {
            var sheet = sheets[index];
            if (IsHidden(sheet) || sheet.Id?.Value == null || !workbookPart.TryGetPartById(sheet.Id.Value, out var part)) continue;

            var name = sheet.Name?.Value;
            var header = new SheetHeader(headerStyle, images, name, fileName, options);
            if (part is ChartsheetPart chartsheet) AddChartSheet(document, chartsheet, workbookPart, header);
            if (part is not WorksheetPart { Worksheet: { } worksheet } worksheetPart) continue;

            var hasRows = worksheet.Elements<S.SheetData>().FirstOrDefault()?.Elements<S.Row>().Any() == true;
            if (!hasRows && worksheetPart.DrawingsPart == null) continue;

            var section = document.AddSection();
            var gridShift = ApplyPageSetup(section, worksheet);
            ExcelTableRenderer.RenderSheet(section, workbookPart, worksheetPart, worksheet, images,
                ExcelPrintSetup.Read(workbookPart, worksheet, index), options, name);
            if (section.Blocks.Count == 0 && !hasRows) document.Sections.Remove(section);
            else ExcelHeaderFooter.Apply(section, worksheet, worksheetPart, header, gridShift);
        }

        if (document.Sections.Count == 0) document.AddSection();
        return document;
    }

    static void AddChartSheet(Document document, ChartsheetPart part, WorkbookPart workbookPart, SheetHeader header)
    {
        if (part.Chartsheet is not { } chartsheet
            || part.DrawingsPart?.ChartParts.FirstOrDefault()?.ChartSpace is not { } space) return;

        // Excel prints a chart sheet in landscape unless the sheet says otherwise.
        var setup = chartsheet.GetFirstChild<S.ChartSheetPageSetup>();
        var (width, height) = PaperSize(setup?.PaperSize?.Value);
        if (setup?.Orientation?.Value != S.OrientationValues.Portrait) (width, height) = (height, width);

        var section = document.AddSection();
        (section.PageWidth, section.PageHeight) = (width, height);
        ApplyMargins(section, chartsheet.GetFirstChild<S.PageMargins>());

        void Warn(ConversionWarning warning) => header.Options.Warning?.Invoke(warning with { Location = header.SheetName });
        var drawing = ChartRenderer.Render(space, section.ContentWidth, height - section.TopMargin - section.BottomMargin,
            ThemeColors.Of(workbookPart.ThemePart?.Theme?.ThemeElements?.ColorScheme), ExcelStyles.For(workbookPart).Date1904, Warn);
        if (drawing == null)
        {
            Warn(new ConversionWarning("chart-not-drawn", "The chart is of a kind that is not drawn."));
            document.Sections.Remove(section);
            return;
        }

        section.Blocks.Add(drawing);
        ExcelHeaderFooter.Apply(section, chartsheet, part, header, gridShift: 0);
    }

    static bool IsHidden(S.Sheet sheet) =>
        sheet.State?.Value == S.SheetStateValues.Hidden || sheet.State?.Value == S.SheetStateValues.VeryHidden;

    static void ApplyMargins(Section section, S.PageMargins? margins)
    {
        var fallback = Units.CentimetersToPoints(LayoutDefaults.ExcelPageMarginCentimeters);
        double Margin(double? inches) => margins == null ? fallback : Math.Max(inches ?? 0, 0) * 72;

        section.LeftMargin = Margin(margins?.Left?.Value);
        section.RightMargin = Margin(margins?.Right?.Value);
        section.TopMargin = Margin(margins?.Top?.Value);
        section.BottomMargin = Margin(margins?.Bottom?.Value);
        section.HeaderDistance = (margins?.Header?.Value ?? LayoutDefaults.ExcelHeaderMarginInches) * 72;
        section.FooterDistance = (margins?.Footer?.Value ?? LayoutDefaults.ExcelHeaderMarginInches) * 72;
    }

    static double ApplyPageSetup(Section section, S.Worksheet worksheet)
    {
        ApplyMargins(section, worksheet.Elements<S.PageMargins>().FirstOrDefault());

        // Excel starts its grid half a thin border in from the top and left margins, and half a border the other
        // way on a sheet it centres.
        var options = worksheet.Elements<S.PrintOptions>().FirstOrDefault();
        var across = options?.HorizontalCentered?.Value == true ? -ExcelFontMetrics.EdgeInset : ExcelFontMetrics.EdgeInset;
        var down = options?.VerticalCentered?.Value == true ? -ExcelFontMetrics.EdgeInset : ExcelFontMetrics.EdgeInset;
        section.LeftMargin += across;
        section.RightMargin -= across;
        section.TopMargin += down;
        section.BottomMargin -= down;

        var printSetup = worksheet.Elements<S.PageSetup>().FirstOrDefault();
        var (width, height) = PaperSize(printSetup?.PaperSize?.Value);
        if (printSetup?.Orientation?.Value == S.OrientationValues.Landscape)
            (width, height) = (height, width);

        section.PageWidth = width;
        section.PageHeight = height;

        if (printSetup?.UseFirstPageNumber?.Value == true)
            section.FirstPageNumber = (int)(printSetup.FirstPageNumber?.Value ?? 1);
        section.CenterVertically = options?.VerticalCentered?.Value == true;
        return across;
    }

    static (double Width, double Height) PaperSize(uint? paperSize) => paperSize switch
    {
        3 or 17 => (792, 1224),
        4 => (1224, 792),
        5 => (612, 1008),
        6 => (396, 612),
        7 => (522, 756),
        8 => (841.89, 1190.55),
        9 or 10 => (595.276, 841.89),
        11 => (419.528, 595.276),
        12 => (728.504, 1031.811),
        13 => (515.906, 728.504),
        14 => (612, 936),
        20 => (297, 684),
        27 => (311.811, 623.622),
        66 => (1190.55, 1683.78),
        70 => (297.638, 419.528),
        _ => (612, 792),
    };
}
