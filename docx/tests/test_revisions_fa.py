"""Check both readings of a small tracked Persian edit without launching Word."""

from pathlib import Path
import subprocess
import sys
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from lxml import etree
import pytest


SCRIPT = Path(__file__).resolve().parents[1] / 'scripts' / 'suggest_edit_fa.py'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
PART = 'word/document.xml'


def suggest(source, output):
    return subprocess.run([sys.executable, SCRIPT, source, output, 'می شود', 'می‌شود',
                           '--author', 'ویراستار'], capture_output=True)


def test_readings_and_untouched_parts(tmp_path):
    source, output = tmp_path / 'draft.docx', tmp_path / 'review.docx'
    doc = Document()
    run = doc.add_paragraph().add_run('پرداخت می شود یا نه؟')
    run._r.get_or_add_rPr().append(OxmlElement('w:rtl'))
    doc.save(source)
    suggest(source, output).check_returncode()
    with ZipFile(source) as before, ZipFile(output) as after:
        assert before.namelist() == after.namelist()
        assert [p for p in before.namelist() if before.read(p) != after.read(p)] == [PART]
        root = etree.fromstring(after.read(PART))
    for skipped, expected in [('ins', 'پرداخت می شود یا نه؟'), ('del', 'پرداخت می‌شود یا نه؟')]:
        reading = ''.join(n.text for n in root.iter(W + 't', W + 'delText')
                          if not list(n.iterancestors(W + skipped)))
        assert reading == expected
    assert all(r.find(W + 'rPr/' + W + 'rtl') is not None for r in root.iter(W + 'r'))
    original_output = output.read_bytes()
    assert suggest(source, output).returncode != 0
    assert output.read_bytes() == original_output


@pytest.mark.parametrize('chunks', [('می شود', ' یا می شود'), ('می ', 'شود')])
def test_ambiguous_or_split_text_does_not_create_output(tmp_path, chunks):
    doc = Document()
    paragraph = doc.add_paragraph()
    for chunk in chunks:
        paragraph.add_run(chunk)
    source, output = tmp_path / 'draft.docx', tmp_path / 'review.docx'
    doc.save(source)
    assert suggest(source, output).returncode == 2
    assert not output.exists()
