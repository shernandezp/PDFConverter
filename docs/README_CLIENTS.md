# PDFConverter - Client Documentation

Complete guide for integrating PDFConverter into your application.

## Installation

```bash
dotnet add package DocxXlsx.PDFConverter
```

Or via the NuGet Package Manager in Visual Studio, search for **DocxXlsx.PDFConverter**.

## API Reference

### DOCX to PDF

| Method | Description |
|--------|-------------|
| `Converters.DocxToPdf(string docxPath, string pdfPath)` | Convert from file path to file |
| `Converters.DocxToPdf(Stream docxStream, string pdfPath)` | Convert from stream to file |
| `Converters.DocxToPdf(byte[] docxBytes, string pdfPath)` | Convert from byte array to file |
| `Converters.DocxToPdfBytes(byte[] docxBytes)` | Convert from byte array, returns PDF bytes |
| `Converters.DocxToPdfBytes(Stream docxStream)` | Convert from stream, returns PDF bytes |

### XLSX to PDF

| Method | Description |
|--------|-------------|
| `Converters.XlsxToPdf(string xlsxPath, string pdfPath)` | Convert from file path to file |
| `Converters.XlsxToPdf(Stream xlsxStream, string pdfPath)` | Convert from stream to file |
| `Converters.XlsxToPdf(byte[] xlsxBytes, string pdfPath)` | Convert from byte array to file |
| `Converters.XlsxToPdfBytes(byte[] xlsxBytes)` | Convert from byte array, returns PDF bytes |
| `Converters.XlsxToPdfBytes(Stream xlsxStream)` | Convert from stream, returns PDF bytes |

## Usage Examples

### Basic file conversion

```csharp
using PDFConverter;

Converters.DocxToPdf("document.docx", "document.pdf");
Converters.XlsxToPdf("spreadsheet.xlsx", "spreadsheet.pdf");
```

### Stream-based conversion

Useful when receiving files via HTTP uploads or reading from cloud storage:

```csharp
using var fs = File.OpenRead("report.docx");
Converters.DocxToPdf(fs, "report.pdf");
```

### Byte array conversion (file to file)

```csharp
var bytes = File.ReadAllBytes("workbook.xlsx");
Converters.XlsxToPdf(bytes, "workbook.pdf");
```

### In-memory conversion (no file I/O)

Ideal for web APIs, cloud functions, or when you need to return the PDF directly:

```csharp
byte[] docxBytes = File.ReadAllBytes("report.docx");
byte[] pdfBytes = Converters.DocxToPdfBytes(docxBytes);

// Example: return as HTTP response in ASP.NET
return File(pdfBytes, "application/pdf", "report.pdf");
```

### Stream to bytes

```csharp
using var stream = File.OpenRead("report.docx");
byte[] pdfBytes = Converters.DocxToPdfBytes(stream);
```

## Font Registration

If your documents use specific fonts, register them at application startup to ensure correct rendering:

```csharp
// Register all fonts from a directory
OpenXmlHelpers.RegisterFontsFromDirectory("/path/to/fonts");

// Register specific font family mappings
OpenXmlHelpers.RegisterFontMappings(new Dictionary<string, string>
{
    { "Calibri", "/path/to/Calibri.ttf" },
    { "Arial MT", "/path/to/ArialMT.ttf" }
});
```

If a font is not found, the closest installed family is substituted. The output will still be readable, but character widths may differ slightly from the original document.

## Conversion Options

Every method has an overload that takes a `ConversionOptions` as its last argument:

```csharp
var warnings = new List<ConversionWarning>();
var options = new ConversionOptions
{
    Warning = warnings.Add,
    Timestamp = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero),
    MinimumScale = 0.6,
    AutoLandscape = true,
    SplitWideSheets = false,
};
byte[] pdf = Converters.XlsxToPdfBytes(xlsxBytes, options);
```

| Option | Applies to | Effect |
|--------|-----------|--------|
| `Warning` | DOCX, XLSX | Called for the things the converter knows it left out or approximated in this conversion. Each warning has a `Code`, a `Message` and, when known, a `Location` such as `Sheet1!B4`. Codes: `font-substituted`, `chart-not-drawn`, `chart-group-not-drawn`, `chart-axis-not-drawn` and `chart-series-not-drawn` (DOCX and XLSX); `formula-without-value`, `drawing-not-drawn` and `header-pictures-not-read` (XLSX only). Other unsupported content, such as SmartArt in DOCX or formula-based conditional formats, is left out without a warning. |
| `Timestamp` | DOCX, XLSX | Date written to the PDF and printed by header and footer date and time codes. With a fixed value, the same input gives the same bytes on machines in the same time zone. |
| `MinimumScale` | XLSX | The smallest factor a sheet is zoomed out by to fit the page width. A sheet that would need more keeps this factor and continues on further pages; `1` never zooms, which is how Excel prints. |
| `AutoLandscape` | XLSX | Turns a portrait sheet to landscape when it would be zoomed out below `MinimumScale`, or zoomed out at all when no minimum is set. |
| `SplitWideSheets` | XLSX | `false` by default: a sheet wider than the page is zoomed out to fit its width. `true` prints it at full size and carries the extra columns over to further pages, as Excel does. |

## Logging

By default the library does not produce any console output. Two optional hooks report what the converter did with images and fonts:

```csharp
OpenXmlHelpers.ImageLoadLogger = message => Console.WriteLine(message);
OpenXmlHelpers.FontLoadLogger = message => Console.WriteLine(message);
```

## Important Notes

- **Stream handling**: Stream overloads copy the input into memory to allow seeking. The caller's stream is not closed.
- **Thread safety**: Each conversion call is independent. Multiple conversions can run concurrently.
- **Pictures**: PNG, JPEG, GIF, BMP, WebP, TIFF and the raster content of EMF/WMF metafiles are decoded on every platform; vector-only metafiles render on Windows only.
- **XLSX floating images**: Images in spacer columns that overflow rows are rendered as absolutely positioned floating images to match Excel's layout.
- **XLSX print settings**: hidden rows and columns, the print area, repeated title rows and columns, manual page breaks, scaling, centring, gridlines and the header and footer are honoured, as are value-based conditional formats and the common chart types. A sheet is centred on the page only when the file asks for it. The file name code in a header or footer is filled only by the overload that takes a file path.
- **Culture**: Conversion is culture-independent for parsing; number and date *output* follows the current culture, as Excel does.
- **Scope**: The library is designed for documents with common formatting and objects. Very complex Office features (SmartArt, advanced VML, chart kinds other than column, bar, line, area, scatter, pie and doughnut) may not render perfectly.
