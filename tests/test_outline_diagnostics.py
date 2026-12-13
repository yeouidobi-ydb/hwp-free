"""Report effective Word outline levels without synthesizing numbering."""
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree as ET
import pytest

import test_docx_to_hwpx as cli


def _level(element, level):
    outline = OxmlElement('w:outlineLvl')
    outline.set(qn('w:val'), str(level))
    element.get_or_add_pPr().append(outline)


@pytest.mark.parametrize('mode, expected', [
    ('heading', '0'), ('direct', '8'), ('inherited', '3'), ('override', '5'),
    ('body', None), ('bold', None), ('name', None),
])
def test_outline_diagnostic(tmp_path, mode, expected):
    word = Document()
    if mode in ('inherited', 'override', 'body'):
        base = word.styles.add_style('Parent', WD_STYLE_TYPE.PARAGRAPH)
        _level(base.element, 3)
        middle = word.styles.add_style('Middle', WD_STYLE_TYPE.PARAGRAPH)
        middle.base_style = base
        derived = word.styles.add_style('Derived', WD_STYLE_TYPE.PARAGRAPH)
        derived.base_style = middle
    if mode == 'name':
        word.styles.add_style('Heading 100', WD_STYLE_TYPE.PARAGRAPH)
    for text in ('보고서', '부록'):
        p = word.add_paragraph(text)
        if mode == 'heading':
            p.style = 'Heading 1'
        elif mode == 'direct':
            _level(p._p, 8)
        elif mode == 'bold':
            p.runs[0].bold = True
        elif mode == 'name':
            p.style = 'Heading 100'
        else:
            p.style = derived
            if mode != 'inherited':
                _level(p._p, 9 if mode == 'body' else 5)
    source, output = tmp_path / 'a.docx', tmp_path / 'a.hwpx'
    word.save(source)
    report = cli.AnchorFixTests().invoke('docx-to-hwpx', source, '-o', output, '--verify')
    warnings = [event for event in report['warnings'] if event.get('feature') == 'outlineLvl']
    assert [(event['kind'], event['source_value']) for event in warnings] == (
        [('degraded_word_feature', expected)] if expected is not None else [])
    with ZipFile(output) as archive:
        header = ET.fromstring(archive.read('Contents/header.xml'))
        section = ET.fromstring(archive.read('Contents/section0.xml'))
    assert ''.join(section.itertext('{*}t')) == '보고서부록'
    assert all(node.get('type') == 'NONE' for node in header.iter('{*}heading'))
