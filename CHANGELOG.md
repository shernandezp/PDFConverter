# Changelog

All notable changes to this project will be documented in this file.

## [0.5.0] - 2026-12-29

### Added
- `ConversionOptions`, accepted by a new overload of every conversion method: a `Warning` callback for content that is left out or approximated, a fixed `Timestamp` for reproducible output, and `MinimumScale`, `AutoLandscape` and `SplitWideSheets` for wide sheets
- XLSX: print setup — print area, repeated title rows and columns, manual page breaks, scaling and fit to page, centring, gridlines, more paper sizes, and headers and footers with their codes and pictures
- XLSX: conditional formatting that depends on cell values (colour scales, data bars, icon sets and the value rules)
- XLSX: formatted runs, underline, strike-through and hyperlinks in cells; shrink-to-fit and indent; shapes with text, and picture cropping
- Charts in DOCX and XLSX, chart sheets included: column, bar, line, area, scatter, pie and doughnut
- DOCX: text boxes and rectangles placed at a set position, tables inside table cells, list numbers in cells, headers and footers, pictures stored as VML, and a page break in the middle of a paragraph
- Fonts that Office downloads on demand, such as Aptos, are found on Windows without being installed

### Changed
- XLSX: sizes and positions follow what Excel prints — column widths, row heights, borders, cell padding, pictures at their anchors — and a sheet is printed from A1 at the left margin
- XLSX: a sheet wider than the page is zoomed out to fit instead of having its columns narrowed; `SplitWideSheets` carries the extra columns to further pages as Excel does
- XLSX: a number too wide for its cell shows as Excel shows it, and text in a row of fixed height is clipped
- XLSX: page margins are used as stated; margins under 0.2 in were raised to 0.2 in
- DOCX: styles, tables, lists, tab stops and paragraph spacing follow Word's rules more closely, in the body and in headers and footers alike
- DOCX: a first-page header or footer is used only when the section turns it on (`titlePg`), and even-page ones only when the document does
- DOCX: kerning and ligatures are applied only where the document asks for them, and a justified line may narrow its spaces to take one more word, as Word does
- DOCX: page numbers inside table cells and text boxes are those of the page they land on
- The output file is created only after the document has been read and laid out, so a failed conversion leaves an existing file as it was
- `MinimumScale` must be greater than 0 and at most 1
- `FontUtils` is no longer public; register fonts through `OpenXmlHelpers`

### Fixed
- XLSX: hidden rows and columns, hidden values and zeros, formulas without a saved result and phonetic text were printed
- XLSX: number formats (elapsed time, conditions, fractions, fractional seconds) and dates in 1904 workbooks or before March 1900 printed wrong text
- XLSX: borders ran through merged cells; shapes, lines and pictures were misplaced or dropped at page breaks and print-area edges
- DOCX: pictures in table cells took room in the text, two pictures in one run were drawn twice, and tabs, line breaks and fields inside a hyperlink were dropped
- Charts: trailing categories, label alignment, crowded labels and date labels in 1904 workbooks
- The spaces between words were not written to the PDF, so copying or searching text could join words
- Images and fonts: 16-bit TIFF decoding, WMF detection, and a fallback font reused for the wrong weight or slant
- The PDF creation date was written at the wrong instant when a `Timestamp` with another offset was given

## [0.4.1] - 2026-12-27

### Fixed
- XLSX: a rectangle shape with no height was drawn as a box one row tall, and one with no width was not drawn; both are drawn as a line

## [0.4.0] - 2026-12-27

### Added
- XLSX: rectangle shapes are drawn with their outline and solid fill; the colour comes from the shape, or from its style and the workbook theme

### Fixed
- XLSX: a picture saved with only its start cell was drawn over the rows below it, because the empty rows it covers were collapsed

## [0.3.0] - 2026-12-19

### Fixed
- Fonts: an embedded subset listed its `head` table twice, so PDF viewers on iOS rejected the font and drew every character as a dot
- Fonts: a bold or other non-default instance of a variable font was embedded with the outlines of the default instance; only the default instance is subset now
- Fonts: subsets dropped the hinting tables (`cvt`, `fpgm`, `prep`, `gasp`) while the glyphs kept their instructions, so a viewer that hints rendered them differently from the original font
- Fonts: the PDF font descriptor of a subset reported an italic angle and stem width of 0, and a default cap height for fonts that do not state one

### Changed
- Dependencies updated: SkiaSharp, SkiaSharp.HarfBuzz and SkiaSharp.NativeAssets.Linux.NoDependencies 4.159.0, System.Drawing.Common 11.0.1, Microsoft.NET.Test.Sdk 18.13.0, xunit.v3 4.0.4, xunit.runner.visualstudio 4.0.2

## [0.2.0] - 2026-10-25

### Changed
- Rendering backend replaced: PDFsharp/MigraDoc (AGPL since 6.5.0) gives way to SkiaSharp and SkiaSharp.HarfBuzz 4.153.1 (MIT) with an in-house layout engine; public API unchanged
- Fonts are embedded as glyph-stripped subsets (`.ttc` included); pictures are decoded in memory without temporary files
- Tests and `PdfInspector` read PDFs with PdfPig
- Dependencies updated: System.Drawing.Common 10.0.13, Microsoft.NET.Test.Sdk 18.11.0, xunit.v3 4.0.2, xunit.runner.visualstudio 4.0.1

### Added
- DOCX: section breaks with their own page setup, headers and footers; widow/orphan and keep controls; paragraph borders; character spacing and scaling, strike-through, highlight and hidden text
- Text flows around pictures with square, tight or through wrapping
- HarfBuzz shaping (kerning, ligatures, complex scripts) and right-to-left paragraphs
- Dashed and dotted borders; PDF metadata from the document properties
- TIFF, EMF and WMF pictures decoded on every platform
- XLSX: text overflow into empty neighbouring cells, vertical merges, pictures keep their anchor offsets

### Fixed
- DOCX: `nil` cell borders no longer inherit the table border; exact row heights clip; bookmark links are internal annotations
- Fonts: a regular face inside a `.ttc` collection resolved to its bold or italic file
- XLSX: cells default to bottom vertical alignment and numbers to right alignment

### Removed
- `TextMeasure`, `PdfImageLinks`, `TempImageStore` and `DirectoryFontResolver`

## [0.1.0] - 2026-09-14

### Added
- DOCX: `PAGE` and `NUMPAGES` fields, manual page breaks and `w:pageBreakBefore`
- DOCX: bullet glyphs, multi-level list labels (`%1.%2`) and `w:lvlOverride`
- DOCX: superscript/subscript, all caps, underline styles, paragraph shading, bookmark links, `w:sym` and non-breaking hyphens
- DOCX: header and footer text, with first-page and even-page variants kept separate
- DOCX: DrawingML group shapes and straight-connector lines (the rules above signature blocks)
- DOCX: table width (`w:tblW`), cell margins (`w:tblCellMar`), table indent and alignment, repeating header rows
- XLSX: theme and indexed colours, `defaultColWidth`, error and date cell types
- Images: BMP, TIFF, EMF and WMF are re-encoded so PdfSharp can embed them

### Fixed
- All: numbers were parsed with the current culture, so a locale using `,` as the decimal separator misread Excel values and OpenXML measurements
- DOCX: `w:docDefaults` was never read — it parses as `*BaseStyle` types — so the document's default font, size and spacing were ignored, as was the paragraph mark's own size
- DOCX: an explicit `w:b val="0"` was overridden by a style that enables bold, and likewise for italic and underline
- DOCX: relationship ids resolved against the main part first, so a header or footer picture could pick up a different body image; an unresolvable id returned the first picture in the package
- DOCX: table cell content lost document order — hyperlinks and content controls were appended after the surrounding text
- DOCX: pictures were scaled from the image file's aspect ratio rather than the drawing's extent, and page art was stretched to the page rather than its declared size
- DOCX: percentage column widths resolved against a placeholder width, and a word wider than its cell spilled into the next column
- DOCX: background pictures were drawn twice, and a standalone image gained a phantom empty paragraph after it
- DOCX: runs marked `xml:space="preserve"` lost their spacing; the first paragraph lost its `w:spacing w:before`
- DOCX: square and tight wrapping reserved a full-width band, displacing far more text than Word does, and a picture anchored to the first block lost its vertical offset
- XLSX: landscape sheets rendered as portrait, hidden sheets were rendered, and empty sheets produced blank pages
- XLSX: number format codes were converted by chained string replace, turning minutes into months and emitting raw format codes for anything it could not handle
- XLSX: unformatted numbers printed their full binary value (`4.099999999998545` rather than `4.1`)
- XLSX: pictures and connector lines ignored their anchor's `colOff`, and cells carried MigraDoc's default padding instead of the width Excel declares
- XLSX: text parked in a short spacer row was visible, where Excel clips a row given an explicit height
- Fonts: every system font file was read into memory at startup; faces are now indexed by path and loaded on demand
- Fonts: bold and italic are simulated for a family shipping only a regular face, and an unknown family falls back to a known text font rather than an arbitrary one
- Images: a picture reused across a document is embedded once instead of once per occurrence
- Tooling: `dotnet test` failed outright on the .NET 10 SDK, as xUnit v3 requires Microsoft.Testing.Platform; `global.json` now opts into it, so CI actually runs the suite

### Changed
- `OpenXmlHelpers` no longer forwards OpenXML parsing helpers; it keeps font registration and the diagnostic loggers. `Converters`, `DocxConverter`, `XlsxConverter` and `FontUtils` are unchanged
- Tables are no longer scaled up to fill the page when narrower than half the content width; the declared table width is used instead

## [0.0.4] - 2026-04-04

### Added
- DOCX: Structured Document Tags (SDT) support — `w:sdt` content controls now render their inner text, images, and hyperlinks in both body paragraphs and table cells
- DOCX: Theme font resolution — runs inheriting fonts from document theme (e.g., minor font) now resolve correctly
- DOCX: Diagnostic tool (PdfInspector) for inspecting generated PDF page structure, images, and text content
- DOCX: IMGLOG environment variable support in TestConsole for image processing diagnostics
- DOCX: PNG format conversion for indexed-palette and low-bit-depth images incompatible with PdfSharp

### Fixed
- DOCX: Bold formatting override in conditional table styles — explicit `w:b val="0"` now respected when conditional style applies bold
- DOCX: Anchor images with `behindDoc` flag rendered inline instead of as floating shapes at their specified positions
- DOCX: Anchor image horizontal/vertical positioning now maps Word `relativeFrom` attributes (page, margin, column, paragraph) to correct MigraDoc relative positioning
- DOCX: VML group shape images no longer extracted as individual broken inline images
- DOCX: VML fallback images no longer duplicated when DrawingML images exist in the same paragraph
- DOCX: Document default font size (docDefaults) now used as fallback when no style or run specifies a size

## [0.0.3] - 2026-02-15

### Fixed
- DOCX: Images with DrawingML hyperlinks (`a:hlinkClick` in `wp:docPr`) now produce clickable PDF link annotations via post-render overlay

## [0.0.2] - 2026-02-15

### Fixed
- DOCX: Footer distance (`pgMar.Footer`) was not read from section properties, causing tables near the bottom of the page to overlap the footer in the PDF output

## [0.0.1] - 2026-02-14

### Added
- DOCX to PDF conversion with full formatting support
- XLSX to PDF conversion with cell styles, merged cells, and images
- `byte[]` return overloads (`DocxToPdfBytes`, `XlsxToPdfBytes`) for in-memory workflows
- Stream-based input overloads for all converters
- Embedded Noto Emoji font for cross-platform emoji rendering
- Table style resolution with conditional formatting (firstRow, lastRow, firstColumn, lastColumn)
- VML textbox extraction and rendering
- Floating anchor image positioning
- Header/footer rendering with image support
- Tab stop parsing with default fallback
- Image format detection from magic bytes (not file extension)
- srcRect image cropping support
- Right indent and hanging indent support
- Landscape orientation support
- Hyperlink rendering in tables (WordprocessingML and DrawingML)
- MigraDoc border extension detection algorithm for XLSX merged cells
- Centering simulation without MergeRight via LeftIndent for border-extension merges
- 138 unit and integration tests (all in-memory, no file dependencies)

### Fixed
- Style paragraph/run property resolution (OpenXML 3.x type cast issue)
- Line spacing rule comparison (OpenXML 3.x enum ToString() issue)
- MigraDoc 6.x Row.Cells.Count returning 0
- RunFormat.ApplyTo replacing entire Font object
- Auto line spacing rendered as Exactly instead of Multiple
- ProcessRun tab/text ordering for columnar layouts
- behindDoc anchor images stretching to full page
- DrawingML hyperlinks parsed as OpenXmlUnknownElement
- Header images not grouped per paragraph
- Redundant spacer paragraph after tables causing extra pages
- XLSX: 25 bug fixes for XLSX rendering (BUG-012 through BUG-036)
- XLSX: Merged-away cells now apply borders to maintain continuous outer frame
- XLSX: Spurious full-width border lines across merged cells detected and suppressed
- XLSX: Images anchored in merged-away cells rendered through merge anchor matching
- XLSX: Floating image dimensions from EMU extents
- XLSX: Connector underscore signature lines clearly separated
- XLSX: Text labels centered under connector underscore lines
