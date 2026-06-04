# Changelog

## Unreleased

- Consolidated scattered README, changelog, emergency, and final-fix notes into `README.md` and `CHANGELOG.md`.
- Archived old root-level documentation files under `docs/archive/`.
- Fixed WPF read-only `SolidColorBrush` crash during theme/resource updates by replacing shared brush resources instead of mutating frozen brush instances.
- Replaced theme-dependent `StaticResource` references with `DynamicResource` where runtime theme changes are needed.
- Fixed Reader, Preview, thumbnails, and Split page lists so all PDF pages are represented immediately instead of visually stopping at 8 pages.
- Improved button contrast across normal, hover, pressed, and disabled states in light and dark themes.
- Added and made default `Dari/Pashto Editable OCR` for editable thesis/demo DOCX output.
- Forced the Dari/Pashto editable OCR path to render each page at 300 DPI and use Tesseract `fas+pus+eng`.
- Removed `ara` from the main OCR path and updated missing traineddata validation around `fas.traineddata` and `pus.traineddata`.
- Preserved OCR page boundaries in DOCX output, including pages with no recognized text.
- Removed dead manual RTL line/paragraph reversal helpers from DOCX export.
- Added OCR page result tracking with average confidence and low-confidence warnings.
- Added `Exact PDF Layout` as a visual, image-only fallback that skips OCR and does not append editable text.
- Added Home and Settings screens, conversion mode cards, visible OCR progress log, and keyboard shortcuts.
- Persisted default conversion mode, DPI, force RTL, page-break preservation, digit mode, output folder, tessdata path, and theme.
- Added split range `all`, Select All/Clear/Invert page selection actions, and current page thumbnail highlighting.

## Latest Applied Fixes

### RTL and Persian/Dari/Pashto Fixes

- Added full OCR language options: Auto Detect, English, Persian/Dari, Pashto, Arabic, Mixed RTL, and Mixed English + RTL.
- Corrected Tesseract language mappings: English `eng`, Persian/Dari `fas`, Pashto `pus`, Arabic `ara`, Mixed RTL `fas+pus+ara`, and Mixed English + RTL `eng+fas+pus+ara`.
- Added validation for missing `.traineddata` files before OCR starts.
- Added Unicode-script language profiling for Latin, Arabic-script, Persian/Dari-specific, Pashto-specific, and Arabic-heavy text.
- Added safe RTL normalization in `RtlTextService`.
- Removed unsafe whole-paragraph visual-to-logical reversal.
- Preserved English words, numbers, dates, and punctuation inside mixed RTL text.
- Added digit handling modes for original, English, Persian, and Arabic-Indic digits.

### DOCX Export Fixes

- Added consistent OpenXML RTL paragraph settings using `BiDi`, right alignment, and paragraph mark RTL properties.
- Added RTL run settings using `RightToLeftText`, bidi language values, and complex-script fonts.
- Added language-specific bidi mapping: Persian/Dari `fa-IR`, Pashto `ps-AF`, Arabic `ar-SA`.
- Split mixed LTR/RTL text into directional runs instead of exporting everything as one run.
- Sanitized OpenXML-invalid characters before DOCX writing, including invalid values such as `0xFFFF`.
- Improved RTL table handling with real Word tables, RTL cell paragraphs, and RTL table direction options.
- Kept Hybrid Visual + Text mode for high visual fidelity by embedding rendered PDF pages and adding searchable/editable text where available.

### UI Fixes

- Modernized the main WPF UI with Reader, Convert, Batch, Compare, Tools, and Settings sections.
- Added top command bar, status cards, empty states, clearer progress, and modern button styles.
- Added light, dark, and system theme support with accent color and compact mode.
- Fixed the read-only WPF brush crash by replacing theme brush resources with new `SolidColorBrush` instances.
- Ensured theme-dependent brushes use `DynamicResource` so runtime theme changes update safely.
- Added OCR confidence display and low-confidence warnings.
- Added Compare view with PDF preview and extracted text side by side.
- Added batch conversion queue with progress, status, output path, errors, and cancellation.

### Local AI / PaddleOCR Fixes

- Added optional local/offline PaddleOCR layout workflow.
- Added `INSTALL_PADDLEOCR_LOCAL.bat` for one-time local AI dependency setup.
- Added first-page-fast preview loading and background page loading.
- Cached preview pages and rendered thumbnails at lower DPI for speed.
- Added PaddleOCR language fallback behavior when the installed PaddleOCR build lacks Arabic support.
- Added setting to enable or disable local AI layout support.

### PDF Rendering Fixes

- Standardized preview/rendering around PdfiumViewer.
- Replaced old PdfPig-style API assumptions with `PdfiumViewer.PdfDocument.Load`, `PageCount`, and `Render`.
- Added safe temporary ASCII path handling for PDFs with Dari/Persian/Arabic filenames, spaces, parentheses, or `#`.
- Fixed Save PDF behavior so it uses a direct original-file copy instead of rendering pages into a new PDF.
- Added scroll-based current page updates in Reader and Convert previews.
- Added fit mode on preview load and viewer size changes.

### Dependency Fixes

- Kept .NET Framework 4.8 and WPF compatibility.
- Kept OpenXML for Word export.
- Kept Tesseract OCR integration.
- Kept PdfiumViewer native rendering package.
- Kept PDFsharp for PDF split and merge.
- Removed obsolete dependency notes that conflicted with the current PdfiumViewer/PDFsharp implementation.

### Removed iTextSharp

- Removed iTextSharp from the project.
- Replaced PDF split/merge implementation with PDFsharp.
- Preserved Save As PDF / Save PDF Copy as a byte-for-byte copy of the original file.
- Kept PaddleOCR local AI workflow and OpenXML Word export after removing iTextSharp.

## Previous Fix History

### Reader and Preview

- Reader preview loads automatically after opening a PDF.
- The first page appears quickly while the remaining pages load in the background.
- Thumbnails remain connected to page selection.
- Full-screen preview opens from the current page.
- Convert result preview shows final page visuals rather than only raw OCR text.
- Added Fit, Zoom, and Full Screen controls to the result preview.

### Save PDF

- The old Save Searchable PDF behavior rendered PDF pages to images and could create incorrect output.
- Save PDF Copy now uses direct copy logic through `PdfToolkitService.SaveCopyAsync`.
- The app no longer creates a blank/generated page containing only page separators.

### Conversion Settings

- Conversion settings now bind to real ViewModel properties.
- Smart detection skips OCR/PaddleOCR when selectable text already exists.
- Preserve layout and Hybrid visual layer settings affect Word export.
- Local PaddleOCR toggle controls backend selection.

### Layout Preservation

- Hybrid mode was introduced as the recommended path for high visual similarity.
- Each PDF page can be embedded as an image in Word with optional invisible/searchable text overlay.
- This approach is recommended when exact visual preservation matters more than full editability.

### RTL Export History

- Earlier builds added basic RTL/Tahoma handling for Dari/Pashto text.
- Later fixes added stronger OpenXML RTL properties, language-specific bidi values, and safer normalization.
- Final RTL behavior should be inspected in Microsoft Word because Word is the target renderer.

### Installation Notes

- Visual Studio 2022 with .NET desktop development is required.
- Tesseract OCR 5.x is required for classic OCR.
- Python 3.10 x64 is required only for optional PaddleOCR layout mode.
- If old dependency errors appear after changing packages, delete `bin` and `obj`, restore NuGet packages, and rebuild.
