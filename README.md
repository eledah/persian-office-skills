# persian-office-skills

Six self-contained Agent Skills for clear Persian writing, PowerPoint, Word,
Excel, PDF, and interactive HTML presentations. Built for Persian/RTL and bilingual
work, with logical Unicode text, Persian-capable fonts, mixed-script handling,
and format-specific layout instructions.

| Folder | Skill | Library | Typical work |
| --- | --- | --- | --- |
| [`clear-persian-writing/`](clear-persian-writing/SKILL.md) | `clear-persian-writing` | No dependencies | Persian composition, editing, translation, and summaries |
| [`pptx/`](pptx/SKILL.md) | `pptx` | `python-pptx` | Presentations, pitch decks, charts, slide templates |
| [`docx/`](docx/SKILL.md) | `docx` | `python-docx` | Reports, letters, proposals, structured documents |
| [`xlsx/`](xlsx/SKILL.md) | `xlsx` | `openpyxl` | Budgets, trackers, formulas, tabular reports |
| [`pdf/`](pdf/SKILL.md) | `pdf` | Poppler, optional OCR and PDF tools | Searchable exports, scanned records, tables, forms |
| [`html/`](html/SKILL.md) | `html` | HTML, CSS, JavaScript | Offline browser presentations, interactive slides |

Each folder contains its own `SKILL.md` and can be installed independently.
There is no root skill that loads all workflows at once. The Word and
Excel skills include working generation recipes and do not depend on resources
outside their folders. The PowerPoint folder retains its builders, references,
assets, examples, and optional diagnostic tools. The HTML skill includes a
neutral standalone starter with RTL navigation, tabs, presentation mode,
mobile reading layout, and print styles. Its instructions generalize reusable
presentation techniques without copying reference-specific identities or facts.

## Install

For agents supporting directory-based Agent Skills, install the desired folder
as a skill, or copy it into the agent's skills directory. For example, for Pi:

```bash
git clone https://github.com/eledah/persian-office-skills.git
mkdir -p ~/.pi/agent/skills
cp -R persian-office-skills/{clear-persian-writing,pptx,docx,xlsx,pdf,html} ~/.pi/agent/skills/
```

For Hermes, install the skill entry points:

```bash
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/clear-persian-writing/SKILL.md --name clear-persian-writing
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/pptx/SKILL.md --name pptx
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/docx/SKILL.md --name docx
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/xlsx/SKILL.md --name xlsx
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/pdf/SKILL.md --name pdf
hermes skills install https://raw.githubusercontent.com/eledah/persian-office-skills/main/html/SKILL.md --name html
```

Word and Excel include optional Python tools under `scripts/`; Word also has
`references/`. PowerPoint uses sibling `scripts/`, `references/`, and `assets/`;
the HTML skill uses `assets/starter.html`. If an installer downloads only
`SKILL.md`, copy the entire relevant skill directory into its installed location. Run bundled builders from the
installed `pptx/` directory so their relative asset paths resolve.

After installation, reload skills or start a new agent session. The old
`powerpoint-fa` entry point is now `pptx`; remove an old installation if it
would cause duplicate skill selection.

## Python dependencies

The HTML starter needs no Python packages or build step. For the Office skills,
install only the library needed, or install all three Python libraries. Use the
Liara mirror at `https://package-mirror.liara.ir/repository/pypi/`; pip uses its
`simple/` index endpoint. The PDF skill lists optional tools separately: Poppler for
inspection, OCRmyPDF with Tesseract `fas` data for Persian scans, and libraries
such as `pypdf` for forms. These are not installed by `requirements.txt`.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ -r requirements.txt
```

The project also supports `pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ .` for Python dependencies; install the
skill folders separately as described above. Dependencies do not install fonts
or Office applications. Install an approved Persian-capable font such as
Vazirmatn on machines that render or view the output. Font names in files do
not embed fonts.

## Usage

Ask your agent to use the desired skill, for example:

- **clear-persian-writing:** «این نامه را ساده‌تر و محترمانه بنویس. شرط پرداخت و مهلت اعتراض را عوض نکن.»
- **pptx:** «یک ارائهٔ فارسی ۱۰ اسلایدی دربارهٔ نقشهٔ راه محصول بساز.»
- **docx:** «این یادداشت‌ها را به یک گزارش رسمی فارسی با جدول و تیترهای منظم تبدیل کن.»
- **xlsx:** «یک فایل بودجهٔ فارسی با مبالغ تومانی، فرمول جمع و فیلتر بساز.»
- **pdf:** «این فاکتور اسکن‌شده را قابل جست‌وجو کن و شماره‌ها و مبالغ ریالی را با تصویر تطبیق بده.»
- **html:** «یک ارائهٔ تعاملی فارسی و آفلاین با فهرست و ناوبری صفحه‌کلید بساز.»

Use `clear-persian-writing` alone for prose or alongside a file skill. For
example, ask it to turn a report into clear slide titles, then use `pptx` to
build the deck. The writing skill governs wording, not file layout or data.

Supply source material, templates, units, calendar requirements, and branding
when relevant. Each skill instructs the agent to create the file directly;
mandatory test suites, checker gates, and second-agent reviews are not part
of the normal generation workflow. Existing PPTX diagnostics remain optional.

Correct instructions reduce common mistakes, but do not prove visual fidelity.
The agent must not claim rendering, formula calculation, or font availability
that it did not actually establish. Excel formulas written by `openpyxl` need
a spreadsheet calculation engine to populate results. LibreOffice can provide
PDF previews, but its rendering is not identical to Microsoft Office.

For work spanning formats, keep one source of truth. For example, when turning
scanned invoices into a workbook and a slide deck, keep the page reference and
raw identifier with each row, reconcile the workbook in the original currency,
and use the same verified total, scale and reporting date in the deck. Check the
exported PDF separately: editable text in Office does not guarantee searchable
Persian in the export.

## Optional Office tools

Run these from the repository root with the relevant Office library installed.
The reports may include private notes and deleted text; review them locally.

| Command | Result |
| --- | --- |
| `python3 docx/scripts/review_docx_fa.py draft.docx` | Lists common Word revisions and comments as JSON. |
| `python3 docx/scripts/suggest_edit_fa.py draft.docx edited.docx 'می شود' 'می‌شود' --author 'ویراستار'` | Proposes one tracked change in a plain body run, without overwriting a file. |
| `python3 xlsx/scripts/check_formulas_fa.py budget.xlsx` | Checks cached results. Add `--recalculate` only for a trusted workbook with LibreOffice Calc installed. |
| `python3 pptx/scripts/inventory_fa.py deck.pptx` | Lists slide objects, table text and notes as JSON. |
| `python3 pptx/scripts/contact_sheet_fa.py render overview.png` | Arranges numbered `slide-N.png` previews right to left. |

## Repository layout

```text
clear-persian-writing/
  SKILL.md
pptx/
  SKILL.md
  scripts/
  references/
  assets/
  examples/showcase/
  tests/                 # Retained existing PPTX tests; optional.
  build_showcase.py
  build_tark_strategy.py
  validate.py            # Retained showcase-specific utility.
  research-report.md
docx/
  SKILL.md
  scripts/
  references/
xlsx/
  SKILL.md
  scripts/
pdf/
  SKILL.md
html/
  SKILL.md
  assets/starter.html     # Neutral standalone presentation foundation.
```

The original PowerPoint showcase is preserved in
[`pptx/examples/showcase/`](pptx/examples/showcase/), with its source in
[`pptx/build_showcase.py`](pptx/build_showcase.py).

## Development

Run the PowerPoint and Word regression tests during development, not as a
required step when generating a document:

```bash
.venv/bin/python -m pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ '.[test]'
.venv/bin/pytest -q
```

This repository was expanded from `eledah/hermes-pptx-skill-fa`. Historical
research and reference documents remain under `pptx/`; the current `SKILL.md`
in each format folder defines its workflow.
