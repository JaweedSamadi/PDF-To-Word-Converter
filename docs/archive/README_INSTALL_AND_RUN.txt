PDF To Word - Professional Final Build (No iTextSharp)

1) Requirements
- Windows 10/11
- Visual Studio 2022
- .NET desktop development workload
- Tesseract installed
- Ghostscript installed
- Python 3.10
- Local PaddleOCR environment already installed:
  python -m pip install numpy==1.26.4
  python -m pip install opencv-python==4.6.0.66 opencv-contrib-python==4.6.0.66
  python -m pip install paddlepaddle==2.6.2
  python -m pip install paddleocr==2.7.0.3
  python -m pip install PyMuPDF

2) Open project
- Extract the ZIP.
- Open PdfToWordConverter.sln in Visual Studio.
- Build > Restore NuGet Packages.
- Build > Clean Solution.
- Build > Rebuild Solution.
- Press F5.

3) Important NuGet changes
- iTextSharp has been removed.
- Split/Merge now use PDFsharp.
- Word export still uses DocumentFormat.OpenXml.

4) If old errors appear
Delete these folders, then rebuild:
- bin
- obj

5) Features kept
- Reader preview
- Fullscreen preview
- Save As PDF exact copy
- Convert to Word
- Hybrid Word export with PDF page images embedded
- RTL/Tahoma handling for Dari/Pashto text mode
- PaddleOCR local AI workflow
- Split PDF
- Merge PDF

6) Notes
- For best results with Dari/Pashto, use Hybrid mode. This preserves the visual PDF page as an image in Word and avoids adding extra raw OCR text at the end.
- Exact fully editable reconstruction of every font/shape/table is not perfectly possible with free offline tools, but this build preserves the visual page much better and keeps the project stable.
