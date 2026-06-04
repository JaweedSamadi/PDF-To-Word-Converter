# Emergency Delivery Fixes

This version focuses on the two urgent problems reported before project delivery.

## 1. Save PDF no longer converts the PDF to images

The Convert tab button that previously said "Save Searchable PDF" was using `SaveSearchablePdfAsync`, which rendered pages to images and created an image-based PDF.

It is now changed to:

- Button label: `Save PDF Copy`
- Command: `SavePdfCommand`
- Implementation: `SavePdfCommand` now calls `SavePdfCopyAsync`

That means Save PDF now uses byte-for-byte copying through `PdfToolkitService.SaveCopyAsync`.
It does not render pages.
It does not convert pages to images.
It preserves the original PDF exactly.

## 2. Reader page number updates while scrolling

`ReaderScroll` and `ConvertScroll` now have ScrollChanged handlers.
The code checks which page is closest to the center of the visible viewport and updates `CurrentPage`.

This fixes:
- page number not updating during scroll
- fullscreen starting from wrong page
- thumbnail/page navigation mismatch

## 3. Default Fit mode

When the Reader or Convert preview scroll viewer loads or changes size, the app applies Fit mode automatically using the actual viewer width.

This makes opened PDFs fit the preview area by default.

## Important for testing

After extracting:
1. Open the solution in Visual Studio.
2. Clean Solution.
3. Rebuild Solution.
4. Open a PDF.
5. Check Reader: it should fit by default.
6. Scroll pages: Page number should update.
7. Convert tab: Save PDF Copy should preserve the original PDF, not create image PDF.
