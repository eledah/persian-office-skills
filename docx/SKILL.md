---
name: docx
description: Create, read, extract, analyze, and edit Persian-first Word (.docx) documents with python-docx. Use when Word files are inputs or outputs, including Persian or bilingual reports, letters, proposals, tables, text extraction, and template-based edits that preserve RTL text, styles, and pagination.
license: MIT
compatibility: Python 3.10+ and python-docx. A Persian-capable font is required on the viewing machine; LibreOffice is optional for PDF export.
metadata:
  language: fa
  category: productivity
---

# Persian Word documents

Produce editable, professional `.docx` documents, not screenshots of text. Use
`python-docx` for new documents and existing templates. Resolve bundled paths
relative to this skill directory. Work directly; no second agent or mandatory
checker pipeline is required.

## Start with the document

Determine the document's purpose, audience, required sections, source material,
and whether a template must be preserved. Follow supplied branding and page
settings. Otherwise use A4, 2.5 cm margins, Vazirmatn, 11 pt body text, modest
paragraph spacing, and a restrained heading hierarchy. Use Persian prose and
RTL body paragraphs by default; do not force English quotations or code RTL.

Keep content structured: Title, Heading 1/2/3, body, real lists, captions, and
actual tables. Do not simulate layout with repeated spaces, blank paragraphs,
or manually typed page numbers. Do not fabricate facts, references, signatures,
or missing company details. Ask only for information that blocks completion.

## Inspect before editing

For a supplied document, work from a copy and inspect its paragraph/character
styles, sections and page geometry, numbering, tables, fields, hyperlinks, and
representative runs before changing content. Inspect headers and footers,
including whether they are linked to previous sections. Existing conventions
take precedence over the defaults for new documents.

Make the smallest change that fulfills the request. Use targeted run-level
edits for simple replacements; a phrase may span several runs, so locate it
without flattening the whole paragraph. Preserve surrounding formatting and
relationships. Never overwrite a field or hyperlink merely because its visible
text resembles an ordinary run.

If tracked changes, complex fields, floating objects, or unsupported parts must
be preserved exactly, do not blindly load and save with `python-docx`. Use a
narrow package-level edit only when you understand the relevant XML and
relationships; otherwise explain the limitation before attempting a lossy edit.
Do not accept/reject tracked changes or rebuild numbering without permission.

Retain supplied citations and distinguish user-provided facts from researched
claims. Use real source references where available; label assumptions rather
than turning them into unsupported factual statements.

## Environment

Use the Liara Python mirror at `https://package-mirror.liara.ir/repository/pypi/`
for all Python package installations, including any extra libraries needed for
this task. Its pip index endpoint is the mirror's `simple/` path. Do not silently
fall back to another index or disable TLS verification if it is unavailable.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ 'python-docx>=1.1,<2'
```

Use an existing environment when available. A font name in the document does
not install or embed the font. Use the user's approved Persian-capable font
when supplied, and report substitution rather than silently pretending it exists.

## Persian text rules

- Store logical Unicode text. Never reverse strings or use Arabic reshaping
  to produce presentation-form glyphs for Word.
- Preserve meaningful ZWNJ (`U+200C`), as in `می‌شود`. Use Persian `ی` and `ک`
  for authored Persian prose; do not rewrite identifiers or quoted source data.
- Paragraph right alignment and paragraph bidi direction are separate settings.
  Set both on Persian paragraphs. Set run RTL and complex-script font properties
  on Persian runs; use LTR runs for English, URLs, email, and code.
- Apply language `fa-IR` to Persian runs. Language metadata alone does not set RTL.
- Keep numbers and punctuation in logical reading order. Use Persian display
  digits for prose when appropriate, but do not transform URLs, identifiers,
  equations, or machine-readable fields indiscriminately.
- For genuinely ambiguous mixed fragments, prefer separate runs. Directional
  isolates may help particular renderers but are not a substitute for bidi settings.

## Working implementation

Use small, namespace-qualified WordprocessingML helpers for properties not
exposed by `python-docx`. Word uses `w:bidi`, `w:rtl`, and `w:rFonts`; PowerPoint
DrawingML attributes are not interchangeable with them.

```python
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def property_element(parent, tag, **attributes):
    element = parent.find(qn(tag))
    if element is None:
        element = OxmlElement(tag)
        parent.append(element)
    for name, value in attributes.items():
        element.set(qn(name), str(value))
    return element


def paragraph_direction(paragraph, rtl=True):
    paragraph.alignment = (
        WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT
    )
    property_element(paragraph._p.get_or_add_pPr(), 'w:bidi',
                     **{'w:val': '1' if rtl else '0'})


def style_run(run, rtl=True, size=11, bold=False, font='Vazirmatn'):
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.rtl = rtl
    run.font.complex_script = rtl
    rpr = run._r.get_or_add_rPr()
    property_element(rpr, 'w:rFonts', **{
        'w:ascii': font, 'w:hAnsi': font, 'w:cs': font, 'w:eastAsia': font,
    })
    property_element(rpr, 'w:lang', **{
        'w:val': 'fa-IR' if rtl else 'en-US',
        'w:bidi': 'fa-IR' if rtl else 'en-US',
    })
    # Complex-script sizes are stored in half-points independently of w:sz.
    property_element(rpr, 'w:szCs', **{'w:val': str(round(size * 2))})
    property_element(rpr, 'w:bCs', **{'w:val': '1' if bold else '0'})


doc = Document()
section = doc.sections[0]
section.page_width, section.page_height = Cm(21), Cm(29.7)
section.top_margin = section.bottom_margin = Cm(2.5)
section.left_margin = section.right_margin = Cm(2.5)
normal = doc.styles['Normal']
normal.font.name = 'Vazirmatn'
normal.font.size = Pt(11)
normal.paragraph_format.space_after = Pt(6)
normal.paragraph_format.line_spacing = 1.15

p = doc.add_paragraph(style='Title')
paragraph_direction(p)
style_run(p.add_run('گزارش پیشرفت'), size=22, bold=True)
p = doc.add_paragraph()
paragraph_direction(p)
style_run(p.add_run('این گزارش برای پروژهٔ '))
style_run(p.add_run('Office'), rtl=False)
style_run(p.add_run(' تهیه شده است.'))
doc.save('report-fa.docx')
```

Apply the same direction and run styling to headers, footers, captions, list
paragraphs, and every cell paragraph. For larger documents, put those properties
in named paragraph/character styles as well, rather than formatting body text
while leaving headings or newly inserted paragraphs with English defaults.
Do not overwrite an existing template's styles globally without a reason.

## Review a Persian draft without losing the author's changes

Distinguish a clean edit, comments and tracked revisions. For a review list,
anchor each suggestion to a heading and a short exact quotation; page numbers
shift when fonts change. Separate spelling fixes from changes in meaning.
For example, `می شود` → `می‌شود` is a spacing edit, but `می‌تواند` → `باید`
changes an obligation. Never silently apply the latter as proofreading.

For precise edits, locate the passage by section and surrounding words. If
Arabic ي/ك, spacing or ZWNJ variants complicate matching, normalize a **search
copy** only and map the match back to original run offsets. Stop on ambiguous
matches. Search table cells, headers and footers separately; `doc.paragraphs`
is not a complete view of a package, especially inside revision markup.

For tracked delivery, use Word's Track Changes while editing or compare the
original and edited copies in Word when the source has no unresolved revisions.
Setting `w:trackRevisions` after editing does not record past changes. A red
font or strikethrough is not a revision. Verify on disposable copies that
rejecting your changes restores the source text and accepting them produces
the intended text, including ZWNJs and punctuation. Preserve earlier revisions.
If the available editor cannot do that, disclose it and propose a change list
rather than delivering a clean rewrite as a redline.

### Optional Word tools

Run from this skill directory. Both scripts use `lxml`, installed with
`python-docx`. Keep reports local: they can include deleted text and names.

```bash
python3 scripts/review_docx_fa.py report-fa.docx
python3 scripts/suggest_edit_fa.py report-fa.docx review.docx 'پیشرفت' 'پیشرفت پروژه' --author 'ویراستار'
python3 scripts/review_docx_fa.py review.docx
```

The reader lists insertions, deletions, moves and classic comments in common
Word parts. Paragraph numbers count XML paragraphs within each part, not pages.
It is not a full revision history or a formatting-change detector. The writer
proposes **one** unique, literal, single-run replacement in an ordinary body
paragraph of a plain, unsigned DOCX. Use an authorized reviewer name. It
copies run formatting, so do not use it to switch script direction. It writes
a new file only. Use Word instead for split runs, existing revisions, fields,
protected documents and complex structures. Do not remove protections or
flatten markup to make a rejected edit pass. See `references/word-xml-fa.md`
for the package structure and verification steps.

## Tables and lists

For a right-leading Word table, set `table.table_direction = WD_TABLE_DIRECTION.RTL`
(import from `docx.enum.table`) and populate logical cells in their intended
sequence. Set paragraph bidi inside cells independently. Do not both reverse
columns manually and set RTL table direction: that can double-reverse the table.
Use deliberate column widths, readable padding, restrained borders, and a
repeating header row (`w:tblHeader` on the first row's `w:trPr`) for long tables.
Keep numeric columns consistent; use LTR runs for Latin codes and identifiers.

Use real Word numbering definitions for lists. Existing template list styles
are preferable; `List Bullet` and `List Number` may need RTL indentation and
numbering adjustments. Right alignment alone does not move a numbering marker.
For custom RTL lists, define `w:lvlJc` as `right` and appropriate right/hanging
indentation in numbering definitions. Do not type bullets or numbers into body
text to imitate an editable list.

## Pagination and editing

- Set `keep_with_next` on headings and captions, and use page breaks only for
  meaningful boundaries. Do not force every section onto its own page.
- Use section breaks for genuinely different page geometry or headers/footers.
  Unlink headers/footers before changing a section that must differ.
- Use Word `PAGE` fields for page numbers, not hard-coded text. TOCs and other
  fields may need updating in Word or LibreOffice; do not claim they are computed.
- Preserve styles, runs, hyperlinks, fields, and relationships when editing.
  Assigning `paragraph.text` replaces its runs and can destroy inline formatting.
- Work from a copy of supplied documents. Do not promise preservation of tracked
  changes, macros, floating shapes, or other unsupported features through a
  `python-docx` round trip. Legacy `.doc` requires conversion first.

## Delivery

Reopen the saved copy. Check each replacement in context and look for leftover
template markers, including in first-page headers and table cells. For package
edits, check that affected relationship IDs resolve from the part that owns
them. A link in a header need not use the main document's relationships.

Save the `.docx` to an explicit output path and provide that file. Avoid building
new tests or validators for ordinary document generation. If pagination matters
and LibreOffice Writer is installed, export an optional PDF for preview.
Check that a new PDF exists; the `soffice` launcher alone does not establish
that Writer can import DOCX.

```bash
mkdir -p preview
soffice --headless --convert-to pdf --outdir preview report-fa.docx
```

When previewing, look for stranded headings, split or overflowing table rows,
missing repeated table headers, clipped headers/footers, unexpected blank pages,
font substitution, and incorrect mixed-script reading order. Fix relevant
layout problems without making a new checker pipeline mandatory.

Word and LibreOffice can paginate differently. State whether a preview was
actually produced and disclose missing fonts or unsupported features. A saved
file alone is not proof of correct visual layout. Deliver the editable document
even when a PDF preview is requested, unless the user asks otherwise.
