# PDF To Word Studio

PDF To Word Studio is a focused Windows WPF thesis project for **readable, editable RTL PDF-to-DOCX conversion**. It is specialized for Dari, Persian, Pashto, Arabic, and mixed English/RTL documents.

It does **not** claim to beat Microsoft Word for every PDF or to recreate every layout perfectly. The defensible goal is narrower:

- keep Dari/Persian/Pashto/Arabic text readable in logical Unicode order
- preserve English terms such as `AI`, `OCR`, `PDF`, `Word`, and `Machine Learning` inside RTL paragraphs
- use correct OCR language mapping for `fas`, `pus`, `ara`, and `eng`
- produce valid editable DOCX files
- stop with a clear error instead of silently saving likely reversed RTL text

When layout and readability conflict, readability wins.

## Main Features

- Editable Text mode for searchable PDFs
- OCR Editable mode for scanned PDFs
- Dari/Pashto OCR profile using Persian/Dari, Pashto, and English language data
- Arabic OCR profile when `ara.traineddata` is installed
- RTL-aware DOCX export with paragraph bidi, right alignment, RTL run properties, and complex-script fonts
- English term preservation inside mixed RTL/LTR paragraphs
- Atomic Word save flow: write temp DOCX, validate it, then replace the final file
- Reversed RTL text detection for known failure patterns such as `شزومآ رد یعونصم شوه تیمها`
- Optional Visual Reference output for non-editable page-image reference
- Optional experimental PaddleOCR/PyMuPDF layout analysis
- PDF preview, split, and merge tools
- Quality comparison script for Microsoft Word output vs this app output

## Requirements

- Windows 10/11 x64
- Visual Studio 2022
- .NET Framework 4.8 Developer Pack
- Tesseract OCR 5.x
- NuGet package restore access
- Optional: Python 3.10 x64 for experimental PaddleOCR layout mode

The app targets x64 because Pdfium native assets are x64.

## OCR Language Data

Install the required `.traineddata` files in the configured tessdata folder, usually:

```text
C:\Program Files\Tesseract-OCR\tessdata
```

| Language | Tesseract code | File |
|---|---|---|
| English | `eng` | `eng.traineddata` |
| Dari / Persian | `fas` | `fas.traineddata` |
| Pashto | `pus` | `pus.traineddata` |
| Arabic | `ara` | `ara.traineddata` |

If a selected OCR language file is missing, conversion stops before OCR and no DOCX is produced.

## Conversion Modes

- **Smart Editable**: uses native text for searchable PDFs and OCR only when the PDF is scanned.
- **Editable Text**: extracts selectable PDF text only. It does not OCR by default.
- **OCR Editable**: runs OCR page by page and exports readable editable text.
- **Dari/Pashto OCR**: OCR Editable mode optimized for Afghan RTL documents using `fas+pus+eng`.
- **Reference + Text**: optional visual page reference plus editable text.
- **Experimental Layout**: optional PaddleOCR/PyMuPDF layout reconstruction. Use only when readable text mode is not enough.
- **Visual Reference**: rendered page images only. This is not editable and is not the main thesis solution.

## Quality Comparison

To compare Microsoft Word conversion against this app:

```powershell
powershell -ExecutionPolicy Bypass -File tools\evaluate_quality.ps1 `
  -OriginalPdf "input.pdf" `
  -MicrosoftWordDocx "word-output.docx" `
  -AppDocx "app-output.docx" `
  -OutputReport "quality-report.md"
```

The report measures:

- likely reversed RTL line count
- unreadable line count
- English term preservation
- RTL paragraph readability

It does not measure pixel-perfect visual layout.

## How To Run

```powershell
dotnet build PdfToWordConverter.sln
powershell -ExecutionPolicy Bypass -File tools\verify_acceptance.ps1
dotnet run --project Tests\PdfToWordConverter.Tests\PdfToWordConverter.Tests.csproj
```

## Settings

Use `appsettings.example.txt` as a template. Real user settings are saved to:

```text
%LOCALAPPDATA%\PDF To Word Studio\appsettings.txt
```

Logs are saved to:

```text
%LOCALAPPDATA%\PDF To Word Studio\log.txt
```

## Optional PaddleOCR

PaddleOCR layout mode is experimental and optional. The main thesis path is Editable Text or OCR Editable.

Run:

```bat
INSTALL_PADDLEOCR_LOCAL.bat
```

Paddle language mapping uses `en` for English and `arabic` for Arabic-script documents when the installed PaddleOCR build supports it.

## Troubleshooting

- **Missing OCR language data**: install the named `.traineddata` files and confirm the tessdata path.
- **Searchable PDF extracts reversed RTL text**: use OCR Editable mode with the correct language data. The app should stop instead of silently saving reversed text.
- **Unreadable scanned output**: check scan quality, DPI, and selected OCR profile.
- **Output is image-only**: Visual Reference intentionally creates non-editable page images. Use Editable Text or OCR Editable for editable text.
- **Unsupported, encrypted, or corrupt PDF**: the app should show a clear PDF error and stop conversion.
- **PaddleOCR unavailable**: use Editable Text or OCR Editable.
- **PaddleOCR error mentioning `np.sctypes` or NumPy 2.0**: run `INSTALL_PADDLEOCR_LOCAL.bat` again, or run `python -m pip install --force-reinstall "numpy>=1.26.0,<2.0"`.

## Project Structure

```text
Core/        Shared exceptions
Helpers/     WPF converters, commands, base ViewModel
Models/      Data models
Services/    PDF, OCR, Word export, settings, logging services
ViewModels/  Main MVVM logic
Views/       WPF windows and XAML UI
Tests/       Focused executable checks
docs/        Testing and GitHub notes
tools/       Verification, comparison, and optional PaddleOCR helper scripts
```

## GitHub Notes

Do not commit local `appsettings.txt`, OCR data files, generated conversions, build output, or Python cache files.
