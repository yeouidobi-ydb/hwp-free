"""Word inserts a row copied from a compacted, mixed-style form heading."""
from lxml import etree as ET
import pytest

from test_rt_merged_rows import h, w
from hwp_docx_ai.hwpx_rt_tables import (
    inherited_form_height, inserted_run_context, prepare_inserted_cell_paragraph,
)


@pytest.mark.parametrize('projected,edited,exact,keep', [
    (580, 580, False, True),   # page-fit factor .88
    (540, 540, False, True),   # tighter form factor .82
    (659, 659, False, False),  # ordinary export, no compaction
    (580, 560, False, False),  # manual resize
    (580, 580, True, False),   # fixed height
    (659, 580, False, False),  # manual resize to a compact-looking value
])
def test_inherit_only_a_copied_form_minimum(projected, edited, exact, keep):
    source = ET.Element(h('tr'))
    for _ in range(2):
        ET.SubElement(ET.SubElement(source, h('tc')), h('cellSz'), height='3295')
    original, added = ET.Element(w('tr')), ET.Element(w('tr'))
    heights = {original: (5 * projected, False), added: (5 * edited, exact)}
    assert inherited_form_height(heights, original, added, source) is keep
    source[1][0].set('height', '3000')
    assert not inherited_form_height(heights, original, added, source)


def _run(p, style, text):
    r = ET.SubElement(p, w('r'))
    ET.SubElement(ET.SubElement(r, w('rPr')), w('rStyle'), {w('val'): style})
    ET.SubElement(r, w('t')).text = text
    return r


@pytest.mark.parametrize('mode,expected', [
    ('plain', '41'), ('mixed', '71'), ('other', '71'), ('override', '71'), ('missing', '71'),
])
def test_inserted_single_heading_style(mode, expected):
    baseline = ET.Element(w('tr'))
    donor = ET.SubElement(baseline, w('p'))
    ET.SubElement(donor, w('bookmarkStart'), {w('name'): 'DbExample'})
    _run(donor, 'HRun4', '□')
    _run(donor, 'HRun3', ' ')
    _run(donor, 'HRun3', '신청현황')
    edited = ET.Element(w('tbl'))
    ET.SubElement(edited, w('tr'))
    new = ET.SubElement(ET.SubElement(edited, w('tr')), w('p'))
    if mode == 'mixed':
        _run(new, 'HRun4', '□')
        _run(new, 'HRun3', ' 가상일정')
    else:
        r = _run(new, 'HRun3' if mode == 'other' else 'HRun4', '□ 가상일정')
        if mode == 'override':
            ET.SubElement(r[0], w('b'))
    view = ET.Element(w('p'))
    context = inserted_run_context(baseline, edited, view)
    clone = ET.Element(h('p'))
    for ref, text in [('41', '□'), ('71', ' 가상일정')]:
        ET.SubElement(ET.SubElement(clone, h('run'), charPrIDRef=ref), h('t')).text = text
    prepare_inserted_cell_paragraph(clone, view, context=context,
                                    anchor=None if mode == 'missing' else 'DbExample')
    assert [r.get('charPrIDRef') for r in clone] == ['41', expected]
    assert ''.join(clone.itertext()) == '□ 가상일정'
