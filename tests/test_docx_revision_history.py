"""Coercing tracked text to its final value must be disclosed."""
from hashlib import sha256
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

from test_comment_threads import cli, W, SECTION


@pytest.mark.parametrize('host', ['body', 'cell', 'header'])
@pytest.mark.parametrize('tag', ['ins', 'del', 'both', 'accepted'])
def test_tracked_text_reports_history_loss_once_per_part(tmp_path, host, tag):
    doc = Document()
    doc.add_paragraph('start')
    add = {'cell': lambda: doc.add_table(1, 1).cell(0, 0).paragraphs[0],
           'body': doc.add_paragraph, 'header': doc.sections[0].header.add_paragraph}[host]
    for i in range(2):
        p = add()
        if tag == 'accepted':
            p.add_run('-')
        for op, value in [('del', 'private'), ('ins', '-')]:
            if tag not in (op, 'both'):
                continue
            rev = ET.SubElement(p._p, W+op, {W+'id':str(2*i + int(op=='ins')), W+'author':'hidden author',
                                             W+'date':'2026-01-01T00:00:00Z'})
            ET.SubElement(ET.SubElement(rev, W+'r'), W+('delText' if op=='del' else 't')).text = value
        p.add_run('100')
    src, out = tmp_path/'in.docx', tmp_path/'out.hwpx'
    doc.save(src)
    digest = sha256(src.read_bytes()).digest()
    report = cli('docx-to-hwpx', src, '-o', out, '--verify')
    warnings = report['warnings']
    assert 'hidden author' not in str(warnings) and 'private' not in str(warnings)
    expected = [code+'_HISTORY_NOT_PRESERVED' for item, code in [('del','DELETE'), ('ins','INSERT')]
                if tag in (item, 'both')]
    messages = [w for w in warnings if w.get('feature') in ('ins','del')]
    assert [w['reason'] for w in messages] == expected
    assert all(w['part'] == ('word/header1.xml' if host == 'header' else 'word/document.xml') for w in messages)
    verification = cli('verify-hwpx', out, '--source-docx', src)['semantic_comparison']
    if expected:
        assert not verification['full_text_fidelity']
    with ZipFile(out) as z:
        text = ''.join(ET.fromstring(z.read(SECTION)).itertext('{*}t'))
    assert 'private' not in text and text.count('100') == 2
    assert text.count('-100') == (0 if tag == 'del' else 2)
    assert digest == sha256(src.read_bytes()).digest()
