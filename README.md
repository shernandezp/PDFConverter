# PDFConverter

[![CI Build](https://github.com/shernandezp/PDFConverter/actions/workflows/ci-build.yml/badge.svg)](https://github.com/shernandezp/PDFConverter/actions/workflows/ci-build.yml)
[![NuGet](https://img.shields.io/nuget/v/DocxXlsx.PDFConverter.svg)](https://www.nuget.org/packages/DocxXlsx.PDFConverter/)

A lightweight, free and open-source .NET library that converts **DOCX** and **XLSX** files to **PDF** using [OpenXML SDK](https://github.com/dotnet/Open-XML-SDK) and [SkiaSharp](https://github.com/mono/SkiaSharp). No Microsoft Office installation required.

## Features

- **DOCX → PDF** — paragraphs, tables, images, headers/footers, styles, hyperlinks, VML textboxes, emoji
- **XLSX → PDF** — cell formatting, merged cells, column widths, images (including floating images that overflow rows), connector shape rendering (signature lines), shapes with their text, hyperlinks, print settings (print area, title rows and columns, page breaks, scaling, centring, gridlines, headers and footers)
- Multiple input formats: file path, `Stream`, or `byte[]`
- Output to file or `byte[]` for in-memory workflows
- Embedded emoji font (Noto Emoji) for cross-platform rendering
- No Office interop — runs on servers and containers

## Installation

```bash
dotnet add package DocxXlsx.PDFConverter
```

## Quick Start

```csharp
using PDFConverter;

// DOCX to PDF — from file
Converters.DocxToPdf("report.docx", "report.pdf");

// DOCX to PDF — from stream
using var stream = File.OpenRead("report.docx");
Converters.DocxToPdf(stream, "report.pdf");

// DOCX to PDF — get bytes (no file I/O)
byte[] docxBytes = File.ReadAllBytes("report.docx");
byte[] pdfBytes = Converters.DocxToPdfBytes(docxBytes);

// XLSX to PDF
Converters.XlsxToPdf("data.xlsx", "data.pdf");

// XLSX to PDF — get bytes
byte[] xlsxBytes = File.ReadAllBytes("data.xlsx");
byte[] pdfBytes2 = Converters.XlsxToPdfBytes(xlsxBytes);

// With options: collect warnings and keep wide sheets readable
var warnings = new List<ConversionWarning>();
byte[] pdfBytes3 = Converters.XlsxToPdfBytes(xlsxBytes,
    new ConversionOptions { Warning = warnings.Add, MinimumScale = 0.6, AutoLandscape = true });
```

For more usage examples, see the [Client Documentation](docs/README_CLIENTS.md).

## Font Registration

To ensure fonts used in documents are available for PDF rendering:

```csharp
// Register all fonts from a directory
OpenXmlHelpers.RegisterFontsFromDirectory("/path/to/fonts");

// Register specific font mappings
OpenXmlHelpers.RegisterFontMappings(new Dictionary<string, string>
{
    { "Calibri", "/path/to/Calibri.ttf" },
    { "Arial MT", "/path/to/ArialMT.ttf" }
});
```

## Supported Features

| Feature | DOCX | XLSX |
|---------|------|------|
| Text formatting (bold, italic, underline, color, size) | ✅ | ✅ |
| Paragraph alignment and indentation | ✅ | — |
| Tables with borders and shading | ✅ | ✅ |
| Tables inside table cells | ✅ | — |
| Conditional table formatting (header row, banded rows) | ✅ | — |
| Inline and floating images | ✅ | ✅ |
| Connector shapes (signature lines) | ✅ | ✅ |
| Shapes: rectangles, rounded rectangles, ellipses, lines, triangles, diamonds, arrows, stars and other straight-edged or freeform outlines, text inside shapes | — | ✅ |
| Image cropping (srcRect) | ✅ | ✅ |
| Headers and footers | ✅ | ✅ |
| Hyperlinks | ✅ | ✅ |
| VML textboxes, in the text or at a set position | ✅ | — |
| Rectangle shapes, such as a frame around the page | ✅ | ✅ |
| Emoji | ✅ | ✅ |
| Tab stops | ✅ | — |
| Merged cells | ✅ | ✅ |
| Lists and numbering (bullets, multi-level) | ✅ | — |
| Page number fields (PAGE, NUMPAGES) | ✅ | ✅ |
| Hidden rows, columns and sheets left out | — | ✅ |
| Print area, repeated title rows and columns, manual page breaks | — | ✅ |
| Print scaling (scale, fit to page), centring, gridlines | — | ✅ |
| Conditional formatting (colour scales, data bars, icon sets, value rules) | — | ✅ |
| Charts (column, bar, line, area, scatter, pie, doughnut) | ✅ | ✅ |
| Landscape orientation | ✅ | ✅ |
| Section breaks with their own page setup, headers and footers | ✅ | — |
| Widow/orphan control, keep with next, keep lines together | ✅ | — |
| Character spacing, width scaling, strike-through, highlight, hidden text | ✅ | — |
| Paragraph borders | ✅ | — |
| Dashed and dotted borders | ✅ | ✅ |
| PDF metadata from document properties | ✅ | ✅ |
| Text flowing beside pictures (square, tight, through) | ✅ | — |
| Complex scripts (HarfBuzz) | ✅ | ✅ |
| Kerning and ligatures where the document asks for them | ✅ | — |
| Right-to-left paragraphs and mixed-direction lines | ✅ | — |
| TIFF, EMF and WMF pictures on every platform | ✅ | ✅ |

## Known Limitations

- **Font substitution**: If a document uses fonts not installed on the system, the closest available family is used, which may cause minor layout differences.
- **Line breaks in DOCX**: Word measures text with the metrics of a 600 dpi device, and widths here come from the font itself. In a test of 5,760 paragraphs at closely spaced widths the first line held the same words as in Word 99.6% of the time; in the rest one word lands on the neighbouring line.
- **Character spacing**: condensed spacing is not applied to space characters, because converter-generated documents use it to encode line breaks; letters may therefore wrap slightly differently from Word.
- **Color emoji**: Only monochrome emoji glyphs (Noto Emoji) are rendered; color emoji (COLR/CPAL) is not supported.
- **Tight and through wrapping** use the picture's bounding box, like square wrapping; text never follows the picture's outline.
- **Metafiles (EMF, WMF)**: only the raster picture embedded in the metafile is rendered; vector-only metafiles need Windows, where GDI+ converts them.
- **Bidirectional text**: right-to-left runs are reordered per line with a simplified algorithm; nested embeddings and bracket mirroring are not handled.
- **XLSX page width**: a sheet wider than the page is zoomed out to fit, where Excel would carry the extra columns over to further pages; set `SplitWideSheets = true` to print as Excel does. A sheet that sets a scale, a page count across or a column break continues on further pages, always down first and then across.
- **XLSX text that does not fit**: where Excel would cut text off at the edge of its cell, the text is wrapped and the row grows to hold it.
- **XLSX print measurements**: Excel takes them from the printer and the display scaling of the machine it runs on, so its own printouts differ slightly between machines; positions here follow a 600 dpi device and agree with Excel to within about a point. A printer that cannot print to the edge of the paper moves Excel's own output by its unprintable margins when the sheet's margins are smaller; the sheet's margins are used here as stated. A sheet fitted to pages is zoomed in one factor, where Excel shrinks rows and columns by slightly different amounts, so its far columns can sit about two points off.
- **XLSX text across column pages**: text that runs past the last column of a page is cut at the page edge and does not continue on the next page.
- **XLSX formulas** are not calculated: a cell saved without its result is left blank.
- **Charts**: column, bar, line, area, scatter, pie and doughnut charts are drawn from their saved values with a plain look, with their title, legend, axes and axis titles; other chart types, secondary axes, and the chart's own fonts, gradients and effects, are left out. A chart that mixes kinds which cannot share a plot draws the first kind, and a chart anchored to a position in a Word page is drawn in the line where it is anchored.
- **XLSX conditional formatting**: rules written as formulas are skipped, and icon sets are drawn with symbol characters rather than Excel's artwork.
- **XLSX shapes**: rectangles, rounded rectangles, ellipses, straight lines, the common straight-edged presets and freeform outlines are drawn at their default proportions; other shapes show their text only, and text is not rotated.
- **Complex layouts**: Very complex Office features (advanced VML, SmartArt) may not be reproduced exactly.

## Building & Contributing

See the [Developer Documentation](docs/README_DEVELOPERS.md) for project structure, build instructions, and contribution guidelines.

```bash
dotnet build
dotnet test
```

## License

[MIT](LICENSE)

The embedded [Noto Emoji](https://github.com/googlefonts/noto-emoji) font is licensed under the [SIL Open Font License 1.1](https://opensource.org/licenses/OFL-1.1).
