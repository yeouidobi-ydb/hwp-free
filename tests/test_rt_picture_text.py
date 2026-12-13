"""Repeat editing of a plain label after an unchanged inline cell image."""
from copy import deepcopy
from hashlib import sha256
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

from test_rt_merged_rows import h, w, SECTION
from test_rt_row_objects import invoke, picture


@pytest.mark.parametrize('case', ['text', 'split', 'style', 'flip', 'move', 'duplicate',
                                  'extra_p', 'no_flag', 'broken_embed', 'other_cell', 'two_pictures'])
def test_reedit_picture_cell(tmp_path, case):
    seed, tpl, base, changed, out, back = [tmp_path / n for n in (
        'seed.docx', 'tpl.hwpx', 'base.docx', 'changed.docx', 'out.hwpx', 'back.docx')]
    doc = Document()
    table = doc.add_table(1, 2 if case in ('other_cell', 'two_pictures') else 1)
    cell = table.cell(0, 0)
    image = picture(cell)
    cell.paragraphs[0].add_run('P-001')
    if case == 'other_cell':
        table.cell(0, 1).text = 'fixed'
    elif case == 'two_pictures':
        picture(table.cell(0, 1))
    doc.save(seed)
    invoke('docx-to-hwpx', seed, '-o', tpl)
    invoke('convert', tpl, '-o', base, '--roundtrip-anchors')
    doc = Document(base)
    cell = doc.tables[0].cell(0, 0)
    p = cell.paragraphs[0]._p
    draw = next(p.iter(w('drawing')))
    text = next(n for n in p.iter(w('t')) if '001' in n.text)
    text.text = text.text.replace('001', '002')
    if case in ('split', 'style'):
        run = text.getparent()
        digit = deepcopy(run)
        digit.find(w('t')).text = '2'
        text.text = text.text[:-1]
        run.addnext(digit)
        ET.SubElement(draw.getparent().get_or_add_rPr(), w('noProof'))
        if case == 'style':
            ET.SubElement(digit.get_or_add_rPr(), w('b'))
    elif case == 'other_cell':
        doc.tables[0].cell(0, 1).text = 'changed'
    elif case == 'flip':
        draw.find('.//{*}xfrm').set('flipH', '1')
    elif case == 'move':
        p.append(draw.getparent())
    elif case == 'duplicate':
        p.append(deepcopy(draw.getparent()))
    elif case == 'extra_p':
        cell.add_paragraph('other')
    elif case == 'broken_embed':
        doc.inline_shapes[0]._inline.graphic.graphicData.pic.blipFill.blip.embed = 'rIdMissing'
    doc.save(changed)
    before = [sha256(x.read_bytes()).digest() for x in (tpl, changed)]
    flags = [] if case == 'no_flag' else ['--apply-picture-edits']
    safe = case in ('text', 'split')
    result = invoke('roundtrip', changed, '--template', tpl, '-o', out, *flags, success=safe)
    assert before == [sha256(x.read_bytes()).digest() for x in (tpl, changed)]
    if not safe:
        assert not out.exists()
        return
    assert result['changes']['patched'] == 1
    with ZipFile(out) as z:
        assert [z.read(n) for n in z.namelist() if n.startswith('BinData/')] == [image]
        p = ET.fromstring(z.read(SECTION)).find('.//' + h('tc') + '//' + h('p'))
        assert [e.tag for e in p.iter(h('pic'), h('t'))] == [h('pic'), h('t')]
        assert ''.join(p.itertext(h('t'))) == 'P-002'
    invoke('convert', out, '-o', back, '--roundtrip-anchors')
    doc = Document(back)
    assert doc.tables[0].cell(0, 0).text == 'P-002'
    assert len(doc.inline_shapes) == 1
