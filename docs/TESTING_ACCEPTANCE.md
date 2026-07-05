# Testing and Acceptance Checklist

This project is accepted only for a narrow thesis-grade goal: readable editable DOCX output for Dari, Persian, Pashto, Arabic, and mixed English/RTL PDFs. It is not accepted as a universal replacement for Microsoft Word conversion.

## Automated Verification

From the repository root:

```powershell
powershell -ExecutionPolicy Bypass -File tools\verify_acceptance.ps1
```

Focused tests can also be run directly:

```powershell
dotnet run --project Tests\PdfToWordConverter.Tests\PdfToWordConverter.Tests.csproj
```

Expected automated coverage:

- OCR language mapping for `eng`, `fas`, `pus`, and `ara`
- Dari RTL paragraph detection
- Pashto RTL paragraph detection
- mixed Dari + English term preservation
- mixed Pashto + English term preservation
- DOCX bidi/run/font properties
- no manual text-reversal operations in the extraction/export pipeline
- known reversed text regression: `شزومآ رد یعونصم شوه تیمها`
- no output file after a failing operation

## OCR Data Setup

Use a tessdata folder containing the files needed for the selected profile:

- English: `eng.traineddata`
- Dari / Persian: `fas.traineddata`
- Pashto: `pus.traineddata`
- Arabic: `ara.traineddata`

The app must stop conversion with a clear message when a selected language file is missing. It must not create a DOCX after OCR setup failure.

## Manual Test Matrix

| ID | Case | Input | Settings | Expected result |
|---|---|---|---|---|
| 1 | English searchable PDF | PDF with selectable English text | Mode: Smart Editable or Editable Text; Profile: English | Text extracts quickly. Output DOCX is editable, LTR, valid, and not empty. |
| 2 | Dari/Persian searchable PDF | Searchable Dari/Persian PDF | Mode: Editable Text; Profile: Dari/Persian | Native text is exported without manual reversal. If the extracted text appears reversed, conversion stops and recommends OCR Editable. |
| 3 | Pashto searchable PDF | Searchable Pashto PDF | Mode: Editable Text; Profile: Pashto | Native text is exported without manual reversal. English terms remain readable. |
| 4 | English scanned PDF | Image-only English PDF | Mode: OCR Editable; Profile: English | OCR uses `eng`. Output DOCX contains readable editable English text. |
| 5 | Dari/Persian scanned PDF | Image-only Dari/Persian PDF | Mode: OCR Editable or Dari/Pashto OCR | OCR uses `fas+eng` or `fas+pus+eng`. DOCX text is readable, RTL, right aligned, and not reversed. |
| 6 | Pashto scanned PDF | Image-only Pashto PDF with Pashto-specific letters | Mode: Pashto profile or Dari/Pashto OCR | OCR uses `pus+fas+eng` or `fas+pus+eng`. Pashto output is editable and readable in Word. |
| 7 | Arabic scanned PDF | Image-only Arabic PDF | Mode: Arabic profile | If `ara.traineddata` exists, OCR uses `ara` or `ara+eng`. DOCX is RTL and readable. If missing, app shows a clear missing-data error. |
| 8 | Mixed RTL + English terms | Dari/Pashto PDF containing `AI`, `OCR`, `PDF`, `Word`, `Machine Learning` | Smart Editable or OCR Editable | English terms remain readable and are not reversed inside RTL paragraphs. |
| 9 | Visual reference | Visual-heavy PDF | Mode: Visual Reference | DOCX contains rendered page images only. It is clearly non-editable reference output. |
| 10 | Large PDF | 100+ page PDF | Smart Editable or OCR Editable | UI remains responsive. Processing is page-by-page. Cancel stops work. |
| 11 | Split/Merge | Multi-page PDF and missing merge input negative test | Split range `all`, `1-3`, invalid `x-y`; merge valid and invalid inputs | Valid operations succeed. Invalid operations fail clearly and do not create misleading output files. |

## Microsoft Word Comparison

Ask the user to provide:

- original PDF
- Microsoft Word converted DOCX
- this app's converted DOCX

Run:

```powershell
powershell -ExecutionPolicy Bypass -File tools\evaluate_quality.ps1 `
  -OriginalPdf "input.pdf" `
  -MicrosoftWordDocx "word-output.docx" `
  -AppDocx "app-output.docx" `
  -OutputReport "quality-report.md"
```

Acceptable improvement claims must be based on:

- fewer likely reversed RTL lines
- fewer unreadable lines
- better preservation of English terms inside RTL paragraphs
- valid editable DOCX output

Do not claim pixel-perfect layout superiority.

## DOCX Inspection

Open output files in Microsoft Word and verify:

- Word opens the document without repair prompts.
- English text is LTR.
- Dari/Persian/Pashto/Arabic text is RTL, right aligned, and readable.
- English terms inside RTL paragraphs remain readable.
- Page breaks are preserved when the setting is enabled.
- Empty or corrupt output is not produced after failures.

## Failure Behavior

Expected failure cases:

- Missing `eng`, `fas`, `pus`, or `ara` traineddata for the selected profile.
- Searchable PDF extraction produces likely reversed RTL text.
- Encrypted, corrupt, or unsupported PDF.
- Missing merge input file.
- Output folder not writable.
- User cancellation.

For each failure, the app should show a short useful message, log technical details, and avoid creating or replacing the final output file.
