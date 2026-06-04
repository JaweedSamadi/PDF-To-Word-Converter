# PDF To Word - Offline AI Layout + Reader Fixes

## What changed in this version

1. Reader preview now loads automatically after selecting a PDF.
2. The first page appears quickly, then the rest of the pages load in the background.
3. Preview pages are cached so clicking thumbnails or scrolling is faster after first render.
4. Thumbnails are rendered at lower DPI for speed.
5. `Save As PDF` no longer rebuilds a PDF from text. It makes a byte-for-byte copy of the original PDF, so it will not create a blank page saying `--- Page 1 ---`.
6. Added an optional fully local/offline PaddleOCR layout mode.

## PaddleOCR local/offline mode

This is not an online API. It is a local AI OCR/layout helper.

One-time setup:

1. Install Python 3 for Windows.
2. Run `INSTALL_PADDLEOCR_LOCAL.bat` once.
3. The first PaddleOCR run may download models. After the models are downloaded, it can work offline.

In the app, choose:

`Local AI Layout (PaddleOCR)`

This mode is intended for scanned documents, especially documents that need layout understanding. For best visual preservation when exporting to Word, use:

`Hybrid Visual + Text`

That mode keeps each PDF page visually as a page image and adds editable recognized text. It is the safest way to preserve the original shape of the PDF.

## Important reality

No free OCR engine can recreate every PDF as 100% editable Word with identical fonts, shapes, tables, and Dari/Pashto typography. The highest visual similarity is Hybrid mode, because it preserves the original page appearance.
