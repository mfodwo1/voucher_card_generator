# Voucher Card Generator

Upload a CSV or Excel file, pick which column holds the voucher/code, and get a
printable grid of bordered cards you can print directly or export as a PDF.

No backend, no build step — plain HTML/CSS/JS. All parsing and PDF generation
happens in the browser via [SheetJS](https://sheetjs.com/), [html2canvas](https://html2canvas.hertzen.com/),
and [jsPDF](https://github.com/parallax/jsPDF).

## Run locally

Just open `index.html` in a browser, or serve the folder statically:

```bash
npx serve .
```

## Deploy for free

**Netlify**: drag-and-drop this folder in the Netlify dashboard, or connect
the repo — `netlify.toml` is already configured (publish dir = `.`).

**Vercel**: `vercel deploy` from this folder, or import the repo in the
Vercel dashboard — `vercel.json` is already configured.

## Usage

1. Upload a `.csv`, `.xlsx`, or `.xls` file (drag-and-drop or click).
2. If the file has multiple columns, choose which one contains the voucher
   codes from the "Voucher column" dropdown (auto-guessed by header name).
3. Optionally set a heading, cards-per-row, card height, and whether to show
   the other columns as small print on each card.
4. Tick **Number the vouchers** to print a sequential number in the corner of
   every card, and **Add page numbers** to stamp "Page X of Y" at the bottom of
   each page of the exported PDF.
4. Click **Print** to print directly, or **Download PDF** to export an A4 PDF
   of the card grid.

A `sample.csv` is included for quick testing.
