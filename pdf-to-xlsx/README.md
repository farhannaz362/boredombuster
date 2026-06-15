# PDF → XLSX Converter (Offline)

A single-page website that turns a PDF into an Excel `.xlsx` file **entirely in
your browser**. Nothing is uploaded — the file is read, parsed, and converted
locally — so it works with no internet connection.

## How to use

1. Open `index.html` in any modern browser (Chrome, Edge, Firefox, Safari).
   You can just double-click the file — no server needed.
2. Drag a PDF onto the drop zone (or click **browse files**).
3. The spreadsheet is generated instantly. Review the preview, then click
   **Download XLSX**.

## Options

- **Layout**
  - *Detect tables* — reconstructs rows and columns from the PDF's text
    positions (best for invoices, statements, reports with tabular data).
  - *Plain text* — one line of the PDF per spreadsheet row.
- **Sheets** — one worksheet per PDF page, or everything in a single sheet.
- **Column sensitivity** — how aggressively columns are split in table mode.
  Lower = more columns, higher = fewer/wider columns. Adjust if columns look
  merged or over-split, then re-drop the file.

Numeric-looking cells are stored as real numbers (so Excel can sum/sort them),
while values that look like IDs, zip codes, or numbers with leading zeros are
kept as text.

## What works / what doesn't

- ✅ Text-based PDFs (exported from Word, Excel, accounting software, etc.).
- ❌ Scanned or image-only PDFs have no selectable text, so there is nothing to
  extract. (OCR is not included.)

## How it's built

- [PDF.js](https://mozilla.github.io/pdf.js/) — reads the PDF and reports each
  text fragment with its on-page x/y position.
- [SheetJS](https://sheetjs.com/) — writes the `.xlsx` workbook.

Both libraries are bundled in `vendor/`, so the app has zero network
dependencies. The conversion logic lives in `app.js`.
