# PDF To Word Studio

A WPF desktop application for converting PDF files to Word documents, with special focus on **editable Dari/Persian and Pashto RTL text**.

This project is designed as a bachelor thesis project and includes PDF preview, OCR, Word export, split/merge tools, and optional local AI layout analysis.

## Main Features

- PDF reader and page preview
- PDF to editable Word conversion
- Dari/Persian OCR support using `fas.traineddata`
- Pashto OCR support using `pus.traineddata`
- English technical word support using `eng.traineddata`
- RTL DOCX export with right-aligned paragraphs
- Split PDF
- Merge PDF
- OCR confidence and progress logs
- Optional PaddleOCR layout workflow
- Exact visual Word fallback mode

## Recommended Thesis Workflow

For Dari/Pashto documents, use:

```text
Conversion Mode: Dari/Pashto Editable OCR
OCR Language: fas+pus+eng
DPI: 300
Force RTL: Enabled
Preserve Page Breaks: Enabled
```

This mode creates **editable Word text** instead of image-only Word pages.

## Supported Languages

Main OCR workflow:

| Language | Tesseract code |
|---|---|
| Dari / Persian | `fas` |
| Pashto | `pus` |
| English | `eng` |

Recommended combined language code:

```text
fas+pus+eng
```

## Requirements

- Windows 10/11
- Visual Studio 2022
- .NET Framework 4.8 Developer Pack
- Tesseract OCR 5.x
- Tesseract language data:
  - `fas.traineddata`
  - `pus.traineddata`
  - `eng.traineddata`
- Python 3.10 x64 only if you want to use optional PaddleOCR/local AI layout mode

## OCR Setup

Install Tesseract OCR and make sure these files exist in the `tessdata` folder:

```text
fas.traineddata
pus.traineddata
eng.traineddata
```

Typical path:

```text
C:\Program Files\Tesseract-OCR\tessdata
```

If the app shows a missing language-data error, download the required `.traineddata` file and place it in the tessdata folder.

## Optional Local AI Setup

Run once:

```bat
INSTALL_PADDLEOCR_LOCAL.bat
```

This installs the optional Python dependencies for PaddleOCR layout analysis.

## How to Run

1. Clone or download this repository.
2. Open `PdfToWordConverter.sln` in Visual Studio 2022.
3. Restore NuGet packages.
4. Build the solution.
5. Press `F5` to run.

## Main Conversion Modes

- **Dari/Pashto Editable OCR**: recommended for editable Dari/Pashto Word output.
- **Direct Text Extraction**: fast mode for selectable/simple PDFs.
- **OCR Text Only**: OCR text with simpler layout.
- **Exact PDF Layout**: visual fallback; best appearance but not editable.
- **Smart Convert**: automatic fallback workflow.

## Keyboard Shortcuts

- `Ctrl + O`: Open PDF
- `Ctrl + E`: Convert
- `Ctrl + S`: Save Word
- `Esc`: Cancel current operation

## Troubleshooting

### NuGet restore fails

Check that Visual Studio can access:

```text
https://api.nuget.org/v3/index.json
```

If it cannot, try a different network, VPN, DNS, or clear NuGet cache.

### Tesseract OCR fails

Check the tessdata path in the app settings and verify that these files exist:

```text
fas.traineddata
pus.traineddata
eng.traineddata
```

### Preview fails

Restore NuGet packages and rebuild the solution. Delete `bin` and `obj` folders if old build artifacts cause problems.

### Output is image-only

Use **Dari/Pashto Editable OCR** when editable text is required. **Exact PDF Layout** is only a visual fallback.

## Project Structure

```text
Core/        Shared core exceptions and helpers
Helpers/     WPF converters, commands, base ViewModel
Models/      Data models
Services/    PDF, OCR, Word export, settings, logging services
ViewModels/  Main MVVM logic
Views/       WPF windows and XAML UI
docs/        Testing notes and archived documentation
tools/       Optional PaddleOCR helper scripts
```

## Notes for GitHub

This repository intentionally excludes build output and local machine files:

- `bin/`
- `obj/`
- `.vs/`
- `packages/`
- `appsettings.txt`
- generated `.docx`, `.pdf`, `.zip`, `.rar`, `.7z` files

Use `appsettings.example.txt` as a template for local settings.

## License

Educational use only.
