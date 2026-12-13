"""The first body paragraph can hold both editable text and page stories."""
from hashlib import sha256
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree as ET
import pytest

from test_rt_row_objects import invoke


SECTION = 'Contents/section0.xml'


@pytest.fixture
def form(tmp_path):
    seed, template, prepared = [tmp_path / name for name in ('seed.docx', 'template.hwpx', 'prepared.docx')]
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = '원본 머리말'
    doc.sections[0].footer.paragraphs[0].text = '원본 꼬리말'
    first = doc.add_paragraph()
    first.add_run('[')
    first.add_run('첨부').bold = True
    first.add_run('] 제출서류')
    doc.add_paragraph('다음 문단')
    doc.save(seed)
    invoke('docx-to-hwpx', seed, '-o', template)
    invoke('convert', template, '--roundtrip-anchors', '-o', prepared)
    doc = Document(prepared)
    assert doc.paragraphs[0].text == '[첨부] 제출서류'
    assert doc.paragraphs[0]._p.find(qn('w:bookmarkStart')) is None
    assert doc.paragraphs[1]._p.find(qn('w:bookmarkStart')) is not None
    return template, doc


def test_first_body_edit_preserves_page_properties_and_stories(form, tmp_path):
    template, doc = form
    edited, output, reopened = [tmp_path / name for name in ('edited.docx', 'output.hwpx', 'reopened.docx')]
    doc.paragraphs[0].text = '[첨1부] 제출서류'
    doc.save(edited)
    inputs = [template, edited]
    hashes = [sha256(p.read_bytes()).digest() for p in inputs]
    report = invoke('roundtrip', edited, '--template', template, '-o', output)
    assert report['path'] == 'aligned' and report['unapplied'] == []
    assert report['applied']['text'] == 1 and report['verification']['ok']
    assert report['conservation'] == {'mismatches': 0, 'unexplained': 0}
    with ZipFile(template) as before, ZipFile(output) as after:
        first, following = ET.fromstring(after.read(SECTION)).findall('{*}p')
        old_first, old_following = ET.fromstring(before.read(SECTION)).findall('{*}p')
        assert ET.tostring(first[0], method='c14n') == ET.tostring(old_first[0], method='c14n')
        assert ET.tostring(following, method='c14n') == ET.tostring(old_following, method='c14n')
        assert [r.attrib for r in first.findall('{*}run')] == [r.attrib for r in old_first.findall('{*}run')]
        assert [t.text for t in first.findall('{*}run/{*}t')] == ['[', '첨1부', '] 제출서류']
    invoke('convert', output, '-o', reopened)
    saved = Document(reopened)
    assert [p.text for p in saved.paragraphs] == ['[첨1부] 제출서류', '다음 문단']
    assert saved.sections[0].header.paragraphs[0].text == '원본 머리말'
    assert saved.sections[0].footer.paragraphs[0].text == '원본 꼬리말'
    assert [sha256(p.read_bytes()).digest() for p in inputs] == hashes


@pytest.mark.parametrize('change', ['delete', 'insert', 'tab', 'field'])
def test_first_body_unsafe_change_still_refused(form, tmp_path, change):
    template, doc = form
    first = doc.paragraphs[0]
    if change == 'delete':
        first._p.getparent().remove(first._p)
    else:
        first.text = '[첨1부] 제출서류'
        if change == 'insert':
            first.insert_paragraph_before('새 문단')
        elif change == 'tab':
            first.add_run().add_tab()
        else:
            field = OxmlElement('w:fldSimple')
            field.set(qn('w:instr'), 'DATE')
            first._p.append(field)
    edited, output = tmp_path / 'edited.docx', tmp_path / 'output.hwpx'
    doc.save(edited)
    output.write_bytes(b'existing output')
    report = invoke('roundtrip', edited, '--template', template, '-o', output, '--overwrite', success=False)
    assert 'UNANCHORED_PARAGRAPH_CHANGED' in {x['reason'] for x in report['unapplied']}
    assert not report['published'] and output.read_bytes() == b'existing output'
