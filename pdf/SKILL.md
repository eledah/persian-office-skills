---
name: pdf
description: Create searchable Persian PDFs, extract text and tables, OCR scans, fill forms, and merge, rotate or split PDF pages. Use for Persian and bilingual PDFs, including PDF exports from Office and HTML.
license: MIT
compatibility: Use available local tools such as Poppler, LibreOffice, qpdf, OCRmyPDF with Tesseract, or Python with pypdf and pdfplumber. Only the chosen workflow needs its dependencies.
metadata:
  language: fa
  category: productivity
---

# Persian PDF documents

Identify the deliverable first. «متن این اسکن را استخراج کن» asks for text;
«این اسکن را قابل جست‌وجو کن» asks for a PDF with the original page image and
an aligned text layer. «فرم را پر کن» does not imply permission to sign it,
flatten its fields, or submit it. Keep the original and write to a new path.
Work locally with personal records. Do not bypass passwords or permissions;
ask for an authorized readable copy if needed. Editing can invalidate signatures.

## Inspect the pages, not just the file

Use Poppler to compare the visible page and its text layer. Start with a
representative page of each kind, including any differing annexes or scans.

```bash
pdfinfo input.pdf
pdffonts input.pdf
pdftotext -f 1 -l 1 -enc UTF-8 input.pdf sample.txt
pdftotext -f 1 -l 1 -layout input.pdf layout.txt
pdftoppm -f 1 -l 1 -singlefile -scale-to 1600 -png input.pdf sample
```

- If the text and reading order are usable, extract directly. Keep page numbers
  for citations. For columns, compare plain and layout extraction with the
  image; read each column downwards in the intended order, usually right first.
- If the letters look right but copy as garbage, check the font's Unicode map
  and try a second extractor. Embedded fonts alone do not guarantee search.
  Check for bidi controls before diagnosing reversed text. Never reverse whole
  strings: that also reverses numbers, dates and Latin fragments.
- If only some pages lack text, process those pages. A page number or watermark
  can fool a simple “has text” test. A scan may already have invisible OCR.

Use only the tools needed. For optional Python libraries use the Liara mirror,
not a fallback index: `python -m pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ pypdf pdfplumber`.
Poppler, Tesseract language data, fonts and Office renderers are separate.

## Create a searchable PDF

Export from the editable source when available. Set Persian paragraph direction
and the complex-script font **before** export. For HTML use `lang="fa" dir="rtl"`,
wrap a token such as `INV-104/A` in `<bdi dir="ltr">`, wait for fonts to load,
and print from a browser with print styles. For Office use the target application
when pagination is contractual. For LibreOffice, check that the matching
component is installed (Calc for XLSX, Writer for DOCX, Impress for PPTX).
For example, after checking the print area and page scale of a budget:

```bash
mkdir -p preview
soffice --headless --convert-to pdf --outdir preview budget-fa.xlsx
pdfinfo preview/budget-fa.pdf
pdffonts preview/budget-fa.pdf
pdftotext -enc UTF-8 preview/budget-fa.pdf preview/budget-fa.txt
pdftoppm -f 1 -l 1 -singlefile -png preview/budget-fa.pdf preview/first
```

For new prose, prefer a flowing document or HTML over positioning individual
words. Use a shaping engine and a font licensed for embedding, such as Vazirmatn.
Keep logical Unicode, Persian ی and ک, and meaningful نیم‌فاصله. A right-aligned
string in a drawing API is not necessarily shaped or bidirectional. Do not
rasterize a text document to fix shaping. Test a real phrase, a joined word,
a date and an identifier in both the rendered page and search/copy. Do not
claim PDF/A or accessible tagged PDF from visual appearance alone.

## OCR and tables

For an ordinary mixed file with good existing text pages and image-only scans,
check that both requested language models are installed, then run:

```bash
tesseract --list-langs
ocrmypdf --skip-text --rotate-pages --deskew -l fas+eng input.pdf searchable.pdf
pdftotext -enc UTF-8 searchable.pdf searchable.txt
```

Use `fas` alone for Persian-only content. `--skip-text` skips **whole pages**;
for a scan with a digital header, render and OCR the missing region separately.
For bad prior OCR, inspect a trial page before replacing its text layer. Do not
force rasterization across the file. Check rotation, stamp visibility and text
selection against the original. Flag doubtful readings by page rather than
guessing a name, account number or amount.

For ruled tables try `pdfplumber` line-based extraction; for borderless tables
crop to the table and group words by row and column boundaries. Map columns by
visible headers, not by guessing that every extracted row should be reversed.
For example, locate `شرح`, `تعداد` and `مبلغ (ریال)` on the image and verify
one complete row and its total. Remove repeated headers across page breaks,
not repeated transactions. Preserve the source text for IDs such as `۰۰۱۲`.
Keep `۱٬۲۵۰` and `۱۲٫۵٪` distinct from dates; convert to typed values only in
the requested data output. Never infer تومان from ریال. Reconcile subtotals
and report discrepancies with page references.

## Page operations and forms

For example, to assemble pages 3, 1 and 2 in that order from a plain PDF:

```bash
qpdf input.pdf --pages . 3,1-2 -- reordered.pdf
qpdf --check reordered.pdf
```

Page numbers here are physical pages starting at 1, not printed labels.
Check bookmarks, internal links, attachments, rotation and page sizes after
changes. Page selection is not secure redaction. For redaction use a tool that
removes content, including underlying OCR; check extraction, images, annotations
and metadata. A black overlay is not removal.

For a form, inventory fields before writing. Do not print personal values in logs.

```python
from pypdf import PdfReader
reader = PdfReader('input.pdf')
for key, field in (reader.get_fields() or {}).items():
    print(key, field.get('/FT'), field.get('/Ff', 0))
```

- **Interactive:** map each fully qualified key to the visible label and widget
  page. Check read-only flags, allowed options and checkbox/radio export states;
  the checked value is not always `/Yes`. Clone the document, not just pages,
  to retain the form tree. Update only supplied fields. Verify both stored
  values and rendered appearances after reopening. Persian text can be stored
  correctly but appear blank or disconnected. Use a form editor that generates
  shaped appearances with a suitable font if needed. Preserve editability unless
  flattening was requested. Route XFA forms to a compatible editor.
- **Static:** confirm there are no usable widgets before overlaying text. Mark
  target rectangles on a disposable rendering. For an unrotated crop box with
  lower-left `(x0,y0)` and size `W,H`, a pixel point `(u,v)` on its `w,h` image
  maps to `(x0 + u*W/w, y0 + H - v*H/h)` in PDF user space. Undo display rotation
  first. Map both corners and allow room for the baseline. Check the longest
  Persian value against borders and adjacent labels before filling all pages.

Deliver the requested file, not just an extraction or preview. Compare page
count and order, inspect changed pages and mixed-script examples, and state
which checks actually ran. A successful `qpdf --check` establishes neither
correct Persian text nor correct field values.
