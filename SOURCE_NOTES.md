Source: user-provided pdf-toolkit-v3.html

The conversion preserves the source's tool list, browser-only processing model, UI styling, options, and processing logic. The source uses pdf-lib, pdf.js, JSZip, Tesseract.js, and SheetJS/XLSX. See the original attachment for the exact source implementation.

## Exact Layout DOCX fix

Fixed the Exact Layout PDF-to-Word generator so the generated OOXML is valid for Microsoft Word. In particular, the document now declares the Office relationships namespace used by `r:embed`, includes explicit styles/settings parts and relationships, and sizes the Word section from the PDF's actual first-page dimensions. This prevents Word's "Word experienced an error trying to open the file" error caused by malformed document XML.
