# Final fix: Persian/Dari/Pashto Word export

Applied fixes:

1. OpenXML invalid characters are removed before writing DOCX.
   This fixes errors such as:
   `hexadecimal value 0xFFFF is an invalid character`.

2. Persian/Dari/Pashto/Arabic text is detected and exported as RTL by default.

3. If the selected OCR language is Dari/Pashto/Arabic/Persian/Farsi, Word export uses RTL even when some extracted text is mixed or incomplete.

4. Hybrid overlay text and direct text export are sanitized before being passed to OpenXML.

Recommended settings for Dari/Pashto/Persian PDFs:
- Smart Detection: ON
- Preserve Layout: ON
- Hybrid Visual Layer: ON if visual similarity matters
- OCR Language: Dari / Pashto / Arabic or English depending on the document
