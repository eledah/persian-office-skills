---
name: xlsx
description: Create, read, analyze, clean, and edit Persian-first Excel (.xlsx) workbooks with openpyxl. Use when a spreadsheet is the primary input or output, including budgets, reports, trackers, formulas, charts, supplied-workbook edits, and CSV/TSV ingestion or export. Legacy .xls needs conversion; .xlsm needs an explicit preservation decision.
license: MIT
compatibility: Python 3.10+ and openpyxl. Excel or LibreOffice is needed to calculate formulas; a Persian-capable font is required for display.
metadata:
  language: fa
  category: productivity
---

# Persian Excel workbooks

Build useful, editable spreadsheets with `openpyxl`, not decorative tables made
from images. Resolve bundled paths relative to this skill directory. Work
directly; no second agent or mandatory checker pipeline is required.

## Define the workbook

Identify the purpose, source data, units, currency, date/calendar policy, required
calculations, and intended audience. Preserve a supplied template when feasible.
Otherwise use Persian sheet names and labels, an RTL view, Vazirmatn 11 pt,
readable headers, restrained fills, sensible widths, filters, and frozen headers.
Separate inputs, calculations, and summaries only when the workbook needs them;
do not add empty dashboard or instruction sheets as filler.

Do not invent source values. Distinguish missing data from zero. State units
explicitly, especially تومان versus ریال; never silently multiply or divide by ten.

## Inspect before editing

Work from a copy. Inspect sheet names, used ranges, designated input cells,
formulas, merged ranges, tables, validations, charts, and representative styling
before changing a supplied workbook. Identify input/formula conventions from
labels, font colors, fills, comments, and any instructions; do not infer edit
permission from color alone. Existing conventions override new-file defaults.

Make the smallest requested change. Preserve formulas outside the requested
scope, table boundaries, names, and formatting. Only the top-left anchor of a
merged range stores a writable cell value. If cached results are useful for
inspection, load a separate `data_only=True` copy; never save it over the
formula-preserving workbook. Use `rich_text=True` when partial cell formatting
must survive a supported load/save workflow.

For CSV/TSV imports, determine the delimiter, encoding, header structure, and
column types before conversion. Preserve leading-zero identifiers and treat
untrusted formula-like text literally. These text formats do not retain workbook
styles, sheets, or formulas as workbook objects. Do not claim native `.xls`
support or full `.xlsm` feature preservation.

## Assumptions and reusable templates

Make non-obvious assumptions and hardcoded model inputs discoverable inside the
workbook, using labeled cells, adjacent notes, or comments. Identify values as
user-provided, sourced, or estimated; cite real sources where available. Put
adjustable assumptions in clearly labeled input cells and reference those cells
from formulas, rather than hiding unexplained constants in calculations.
Preserve an existing model's input/formula styling instead of imposing a new
universal color scheme.

For a blank template intended for others to fill in, provide a short input legend
and useful constraints. Include an example row only when helpful and clearly
separate it from live data and totals. Do not add fictitious sample records to
an existing workbook or treat examples as real results.

For a new financial model, label the scale in the header (`مبلغ (میلیون تومان)`)
and document the source unit, conversion and rounding rule. Keep full precision
unless the business rule rounds each line. If inputs are in ریال and the report
is in تومان, put the confirmed conversion factor in a labeled cell, e.g.
`'فرض‌ها'!$B$2`, and use `=C2/'فرض‌ها'!$B$2`. Keep the row relative and the
factor fixed when filling down. Make editable inputs distinguishable with both
a label and styling. Record source, date and page or cell for material inputs.

## Environment

Use the Liara Python mirror at `https://package-mirror.liara.ir/repository/pypi/`
for all Python package installations, including any extra libraries needed for
this task. Its pip index endpoint is the mirror's `simple/` path. Do not silently
fall back to another index or disable TLS verification if it is unavailable.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ 'openpyxl>=3.1,<4'
```

Use an existing environment when available. Installing a Python package does
not install the chosen font or a calculation engine.

## Persian text and RTL

- Keep strings in logical Unicode order. Never reverse Persian text or pre-shape
  Arabic-script glyphs. Preserve ZWNJ and meaningful diacritics.
- Use Persian `ی` and `ک` for authored labels, without silently normalizing
  customer identifiers, imported records, URLs, or quoted text.
- Set `worksheet.sheet_view.rightToLeft = True`. This changes the view, not
  cell addresses or formula semantics: A1 remains A1, shown at the right.
- Use `Alignment(horizontal='right', readingOrder=2)` for Persian text.
  Use `readingOrder=1` for English, URLs, and code-like values. Set wrapping
  deliberately; assigning alignment replaces the previous alignment object.
- Do not reverse the data columns as well as setting the RTL view unless the
  user explicitly requires a different logical column order.
- Cell alignment applies to the cell, not individual text fragments. Mixed-script
  identifiers may be clearer in separate columns. Do not sprinkle invisible
  bidi controls into searchable keys or formula inputs.
- Sheet names must be unique, at most 31 characters, and exclude `[]:*?/\\`.
  Excel table names should be unique ASCII identifiers without spaces.

## Store values correctly

**Numbers remain numbers.** Store quantities, rates, prices, percentages, and
amounts as numeric values. Use number formats for display, not Persian-digit
strings. A percentage of 15% is stored as `0.15`, not `15`.

Persian-digit input intended as a number may be parsed at the ingestion boundary
using an explicit translation policy. Do not apply this conversion to account
numbers, phone numbers, postal codes, product codes, or values with meaningful
leading zeroes: those are text. Number-format locale behavior varies across
Excel and LibreOffice; do not promise Persian numeric glyphs on every client.

For example, `۱٬۲۰۰٫۵` means `1200.5` with U+066C grouping and U+066B decimal;
`۱۲٫۵٪` becomes `0.125`. Validate grouping **before** removing separators.
Do not guess whether `/` in `۱۲/۵` means a decimal, a fraction or a date.
Keep raw values alongside parsed data when cleaning uncertain records. For
joins, compare normalized keys separately and report collisions rather than
merging `علي` and `علی` on spelling alone.

Use native dates for sortable Gregorian dates and format them as dates. Excel
does not provide a portable native Jalali date type. When Jalali dates are
required, keep an explicitly labeled Jalali text column and, when calculations
are needed, a corresponding real Gregorian date column. Use a calendar library
for conversion, not a handwritten approximation. Ask when the calendar is
ambiguous; do not treat a Jalali year as Gregorian.

## Working implementation

```python
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.properties import CalcProperties

wb = Workbook()
ws = wb.active
ws.title = 'بودجه'
ws.sheet_view.rightToLeft = True
ws.freeze_panes = 'A2'
rows = [
    ['شرح', 'تعداد', 'قیمت واحد (تومان)', 'مبلغ (تومان)'],
    ['خدمات طراحی', 2, 1500000, '=B2*C2'],
    ['تولید محتوا', 3, 800000, '=B3*C3'],
]
for row in rows:
    ws.append(row)

for row in ws.iter_rows(min_row=1, max_row=3, max_col=4):
    for cell in row:
        cell.font = Font(name='Vazirmatn', size=11)
        cell.alignment = Alignment(
            horizontal='right', vertical='center',
            readingOrder=2, wrap_text=True,
        )
for cell in ws[1]:
    cell.font = Font(name='Vazirmatn', size=11, bold=True, color='FFFFFF')
    cell.fill = PatternFill('solid', fgColor='214E50')
ws.row_dimensions[1].height = 32
for row in ws.iter_rows(min_row=2, max_row=3, min_col=2, max_col=4):
    for cell in row:
        cell.number_format = '#,##0;[Red](#,##0);0'
for column, width in {'A': 30, 'B': 12, 'C': 26, 'D': 26}.items():
    ws.column_dimensions[column].width = width

# The total is outside the filterable data table.
table = Table(displayName='BudgetItems', ref='A1:D3')
table.tableStyleInfo = TableStyleInfo(
    name='TableStyleMedium2', showRowStripes=True,
)
ws.add_table(table)
ws['A4'] = 'جمع'
ws['D4'] = '=SUM(D2:D3)'
for cell in ws[4]:
    cell.font = Font(name='Vazirmatn', size=11, bold=True)
    cell.alignment = Alignment(horizontal='right', readingOrder=2)
ws['D4'].number_format = '#,##0'
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = 'landscape'
ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.print_title_rows = '1:1'
ws.print_area = 'A1:D4'
wb.calculation = CalcProperties(
    calcMode='auto', fullCalcOnLoad=True, forceFullCalc=True,
)
wb.save('budget-fa.xlsx')
```

Replace the illustrative data and ranges with the user's actual data. Format
all populated ranges, including totals and newly added rows; avoid styling a
million empty cells. Column widths are font-dependent estimates, not pixel
measurements. Wrapped rows need suitable heights; openpyxl does not auto-fit.

## Formulas and calculation

- Write formula function names in English with comma separators, regardless of
  the user's UI language. Use formulas for derived values rather than hard-coded
  totals. Quote sheet names in references, e.g. `='داده‌ها'!B2`.
- `openpyxl` writes formulas but does not evaluate them or populate their cached
  results. Recalculation flags request calculation when a spreadsheet app opens
  the file; they do not calculate it during generation.
- `load_workbook(path, data_only=True)` reads cached results, which can be stale
  or absent. Use the default `data_only=False` when preserving/editing formulas.
  Do not save a data-only load over the original formula workbook.
- For results needed before opening in Excel, use an available calculation engine
  on a separate copy, or compute a clearly labeled static summary in Python.
  Do not claim formula results were recalculated unless they actually were.
- When calculation is actually performed and results matter, inspect a few
  representative formula outputs and totals, including relevant errors such as
  `#REF!`, `#DIV/0!`, `#VALUE!`, or `#NAME?`. Successful evaluation does not prove
  business logic is correct. Disclose unsupported functions, missing external
  links, stale results, or unavailable calculation; preserve the formulas rather
  than hiding problems with invented values. This is a focused inspection, not
  a mandatory new checker pipeline.
- Protect against divide-by-zero where it has defined business meaning, but do
  not use `IFERROR` everywhere to hide broken references or invalid inputs.
- Treat untrusted imported strings beginning with `=` as literal text unless
  the user intended a formula. Set the cell's `data_type = 's'` after assignment
  when needed. Apply equivalent care to CSV exports and their formula triggers.
  Never convert untrusted input into formulas, hyperlinks, or external links.

## Verify a calculated workbook

Decide whether a total covers **all** records (`SUM`) or **visible** records
(`SUBTOTAL(109,D2:D3)`). Label the latter `جمع ردیف‌های نمایان`. Test the first
and last data rows, one blank or zero input, and a negative adjustment where
applicable. Change one assumption on a disposable copy: the expected outputs
should move and unrelated periods should not. Reconcile one total independently
in source units. A perfectly valid formula can still be wrong by a factor of ten.

For the example above, a local calculation check on a trusted, ordinary `.xlsx`
can use LibreOffice in a fresh directory and profile. Do not refresh untrusted
links or enable macros. For Excel-specific features use Excel instead. Keep the
source: conversion may rewrite formulas, formatting or unsupported objects.

```bash
work=$(mktemp -d) || exit 1
soffice -env:UserInstallation="file://$work/profile" --headless \
  --convert-to xlsx --outdir "$work" budget-fa.xlsx
python3 - "$work/budget-fa.xlsx" <<'PY'
import sys
from openpyxl import load_workbook

source = load_workbook('budget-fa.xlsx')
formulas = load_workbook(sys.argv[1])
values = load_workbook(sys.argv[1], data_only=True)
for sheet in source:
    for row in sheet.iter_rows():
        for cell in row:
            if cell.data_type != 'f':
                continue
            addr = cell.coordinate
            result = values[sheet.title][addr]
            if formulas[sheet.title][addr].data_type != 'f':
                print(sheet.title, addr, 'formula lost')
            if result.data_type == 'e' or result.value is None:
                print(sheet.title, addr, 'error or blank cache:', result.value)
print('جمع (تومان):', values['بودجه']['D4'].value)  # Expect 5400000.
PY
```

Investigate reported cells by sheet and address. A blank can be an intentional
empty result; a populated cache is not proof of freshness. Check the actual
file being delivered. If only a temporary copy was calculated, say so: saving
again with openpyxl can clear caches. Do not replace a complex template with a
LibreOffice round trip merely to obtain cached results.

## Usability and editing

Use tables/filters for record sets, freeze relevant headers, and use data
validation for constrained inputs. Avoid merged cells inside sortable tables.
Use conditional formatting only when its thresholds convey useful meaning; do
not rely on color alone. Charts should answer a real question, include units,
and use numeric source values. RTL sheet views do not guarantee RTL chart axes
or legends; set chart orientation and text styling deliberately when needed.

When editing, use `load_workbook` and preserve existing sheet names and formulas
unless changes are required. `insert_rows`/`delete_rows` and column moves do not
reliably update every formula, chart, table, or external reference. Update affected
ranges explicitly. Do not promise preservation of every drawing, slicer, or
unsupported Excel feature through an openpyxl round trip.

This skill targets `.xlsx`. Legacy `.xls` requires conversion. Macro-enabled
`.xlsm` requires a separate preservation decision (`keep_vba=True` and the
correct extension); never claim openpyxl authors or runs VBA.

## Delivery

Save the workbook to an explicit output path and provide the `.xlsx` file.
Avoid building new tests or validators for ordinary workbook generation.
Briefly state sheets, units/calendar assumptions, and whether formulas await
Excel/LibreOffice recalculation. Do not claim a visual review or calculation
that was not performed. Supply PDF only as an additional requested view, not
as a replacement for the editable workbook.
