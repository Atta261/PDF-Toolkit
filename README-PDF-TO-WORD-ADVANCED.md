# PDF Toolkit — Advanced Editable PDF → Word

The PDF → Word converter now has a dedicated **Advanced Editable — Native Word Layout** mode.

## What it does

The converter is designed for PDFs that were originally produced from Word/Office documents. It combines several signals instead of treating a PDF as plain text:

- PDF.js text transforms and font metrics
- PDF.js `getStructTree()` semantic roles when the PDF is tagged
- Heading roles (`H1`, `H2`, `H3`)
- List roles (`L`, `LI`, `Lbl`, `LBody`)
- Baseline/Y-coordinate analysis
- X-coordinate indentation analysis
- Font family and font-size detection
- Bold/italic detection
- Line-spacing and paragraph-spacing reconstruction
- Native Word bullet numbering
- Numbered/lettered prefixes retained as editable text
- Simple repeated-column table detection and native Word tables
- Letter/A4/custom PDF page dimensions
- Normal Word paragraphs and runs only — no text boxes
- Inline images where PDF.js can expose raster image data

## Important limitation

A PDF is a fixed-layout drawing format and DOCX is a reflowable document format. A converter therefore cannot guarantee pixel-identical results for every arbitrary PDF while keeping the document fully editable.

This mode deliberately favors **native Word structure** over absolute positioning. It is particularly effective for PDFs generated from conventional Word documents with headings, paragraphs, lists and tables.

If visual appearance is more important than editability, use **Visual Copy — Maximum Visual Fidelity**.

## Running

```powershell
npm install
npm run dev
```

If PowerShell blocks `npm.ps1`:

```powershell
npm.cmd install
npm.cmd run dev
```
