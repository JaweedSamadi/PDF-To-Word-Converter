# Testing and Acceptance Checklist

This checklist covers the Dari/Pashto editable OCR requirement for the PDF To Word Converter app.

## Static Verification

Run from the repository root:

```powershell
powershell -ExecutionPolicy Bypass -File tools\verify_acceptance.ps1
```

Expected result:
- The solution builds for .NET Framework 4.8.
- The default conversion mode is `Dari/Pashto Editable OCR`.
- The main OCR path uses `fas+pus+eng`.
- The main OCR path never uses `ara`.
- Missing `fas.traineddata` or `pus.traineddata` validation is present.
- DOCX export contains RTL paragraph/run settings, right alignment, and page breaks.
- Reader, thumbnail, and split page models are created for every PDF page.
- Only rendered bitmap caches are limited.
- OCR page confidence and low-confidence warnings are surfaced.
- `Exact PDF Layout` is available as a visual, not-editable fallback.
- Keyboard shortcuts are available: Ctrl+O, Ctrl+E, Ctrl+S, Esc.

## Manual Test Setup

Use a tessdata folder containing:
- `eng.traineddata`
- `fas.traineddata`
- `pus.traineddata`

Do not require or install `ara.traineddata` for the main Dari/Pashto OCR workflow.

Use Microsoft Word for final DOCX inspection because Word rendering is the target behavior. The Dari/Pashto editable OCR mode renders each PDF page at 300 DPI.

## Test Matrix

| ID | Case | Input | Settings | Expected result | Status |
| --- | --- | --- | --- | --- | --- |
| 1 | Thesis sample | `وب پیشرفته با (PHP).pdf` | Mode: Dari/Pashto Editable OCR; OCR Language: Dari / Pashto; Export: DOCX | Output is editable. Dari text is readable. English terms such as `PHP`, `HTML`, `MySQL`, and `URL` remain readable. | Manual |
| 2 | Persian/Dari scanned PDF | Scanned Persian/Dari page containing Dari/Persian letters such as pe, che, zhe, and gaf | Mode: Dari/Pashto Editable OCR | OCR uses `fas+pus+eng`. Text is not manually reversed. DOCX paragraphs are RTL and right aligned. | Manual |
| 3 | Pashto scanned PDF | Scanned Pashto page containing Pashto-specific letters such as tte, ddal, rre, ghe, xeen, gaf, noon ghunna, tse, and dze | Mode: Dari/Pashto Editable OCR | Pashto support is available through `pus.traineddata`. Text is usable and editable in Word. | Manual |
| 4 | Missing traineddata | Temporarily remove or rename `fas.traineddata` or `pus.traineddata` | Mode: Dari/Pashto Editable OCR | App shows a clear missing traineddata error before OCR work starts. App does not crash. | Manual |
| 5 | Multi-page reader/thumbnails | PDF with more than 8 pages | Open PDF; inspect Reader, Thumbnail, and Split views | All pages are listed. Page placeholders exist for every page. Only rendered bitmap caches are limited. | Manual |
| 6 | Exact visual fallback | Any PDF | Mode: Exact PDF Layout; Save Word | One rendered PDF page is inserted per Word page. No OCR is run and no editable text is appended. | Manual |
| 7 | Split all pages | PDF with more than 8 pages | Split range: `all`; extract pages | Output includes all pages. Range `150-154` also works for a 154-page PDF. | Manual |
| 8 | OCR confidence UI | Scanned Dari/Pashto PDF | Mode: Dari/Pashto Editable OCR | Progress log shows OCR page progress and average confidence. Low-confidence pages produce a warning. | Manual |
| 9 | Keyboard shortcuts | Any loaded PDF | Press Ctrl+O, Ctrl+E, Ctrl+S, Esc | Open, convert, save, and cancel commands are reachable from the keyboard. | Manual |

## Acceptance Notes

- The result does not need to be pixel-perfect like the PDF.
- The output must be usable and editable in Word.
- Do not manually reverse whole lines or paragraphs for RTL text.
- Do not append rendered PDF page images before the editable OCR text in the Dari/Pashto Editable OCR mode.
- Detailed exception information should go to `log.txt`; user-facing UI should show short, clear messages.
- Inspect the final DOCX in Microsoft Word, not only in the app preview.
