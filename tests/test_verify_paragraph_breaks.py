"""A direct page-break override can collapse two pages without changing text."""
from hashlib import sha256

from docx import Document
from lxml import etree as ET
import pytest

from test_word_sum import cli, W
from test_word_sum_bindings import edit


@pytest.mark.parametrize('case', ['0', 'false', 'off', 'implicit-on', 'inherited', 'hard-break',
                                  'ordinary', 'table', 'auto-added'])
def test_direct_paragraph_break_verification(tmp_path, case):
    src, template, prepared, changed = [tmp_path / name for name in
                                         ('in.docx', 'in.hwpx', 'prepared.docx', 'changed.docx')]
    doc = Document()
    doc.add_paragraph('첫 페이지 100')
    if case == 'table':
        doc.add_table(1, 1).cell(0, 0).text = '내용'
    p = doc.add_paragraph('다음 페이지 200')
    p.paragraph_format.page_break_before = case not in ('ordinary', 'auto-added')
    doc.save(src)
    cli('docx-to-hwpx', src, '-o', template, '--verify')
    cli('convert', template, '-o', prepared, '--verify', '--roundtrip-anchors')

    def modify(root):
        paragraphs = root.find(W+'body').findall(W+'p')
        para = paragraphs[-1]
        mark = para.find(W+'pPr/'+W+'pageBreakBefore')
        if case == 'implicit-on':
            mark.attrib.pop(W+'val')
        elif case == 'inherited':
            assert Document(prepared).paragraphs[-1].style.paragraph_format.page_break_before
            mark.getparent().remove(mark)
        elif case == 'hard-break':
            ET.SubElement(ET.SubElement(paragraphs[-2], W+'r'), W+'br', {W+'type': 'page'})
            mark.set(W+'val', '0')
        elif case == 'auto-added':
            mark.set(W+'val', '1')
        elif case != 'table':
            mark.set(W+'val', case if case != 'ordinary' else '0')

    edit(prepared, changed, modify)
    before = [sha256(p.read_bytes()).digest() for p in (template, changed)]
    expected = case not in ('0', 'false', 'off')
    report = cli('verify', changed, '--source', template, ok=expected)
    assert report['checks']['accepted_body_text']
    if not expected:
        assert not report['checks']['explicit_page_breaks']
        assert {'check': 'explicit_page_breaks', 'paragraph': 2} in report['issues']
    assert before == [sha256(p.read_bytes()).digest() for p in (template, changed)]
