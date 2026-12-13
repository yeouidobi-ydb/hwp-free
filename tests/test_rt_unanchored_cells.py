"""Unchanged break cells and an unchanged one-cell drawing can locate edits."""
from copy import deepcopy
from hashlib import sha256
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

from test_rt_merged_rows import h, w, SECTION
from test_rt_row_objects import invoke, picture


@pytest.mark.parametrize('where', ['before', 'after', 'duplicate', 'edited'])
@pytest.mark.parametrize('label', ['A', ''])
def test_only_picture_row(tmp_path, where, label):
    src, tpl, base, edit, out, back = [tmp_path / n for n in (
        'src.docx', 'tpl.hwpx', 'base.docx', 'edit.docx', 'out.hwpx', 'back.docx')]
    doc = Document()
    cell = doc.add_table(1, 1).cell(0, 0)
    cell.text = label
    image = picture(cell)
    doc.save(src)
    invoke('docx-to-hwpx', src, '-o', tpl)
    invoke('convert', tpl, '-o', base, '--roundtrip-anchors')
    doc = Document(base)
    table = doc.tables[0]
    if where == 'duplicate':
        table._tbl.append(deepcopy(table.rows[0]._tr))
    else:
        row = table.add_row()
        row.cells[0].text = '-1.00'
        if where == 'before':
            table.rows[0]._tr.addprevious(row._tr)
        if where == 'edited':
            table.cell(0, 0).paragraphs[0].add_run('changed')
    doc.save(edit)
    inputs = [src, tpl, base, edit]
    hashes = [sha256(path.read_bytes()).digest() for path in inputs]
    safe = where in ('before', 'after')
    result = invoke('roundtrip', edit, '--template', tpl, '-o', out, '--apply-picture-edits', success=safe)
    assert hashes == [sha256(path.read_bytes()).digest() for path in inputs]
    if not safe:
        assert not out.exists()
        return
    assert not result['unapplied'] and result['changes']['rows_inserted'] == 1
    original = int(where == 'before')
    with ZipFile(out) as z:
        root = ET.fromstring(z.read(SECTION))
        rows = list(root.iter(h('tr')))
        assert [tr.find('.//' + h('cellAddr')).get('rowAddr') for tr in rows] == ['0', '1']
        assert len(set(p.get('id') for p in root.iter(h('p')))) == len(list(root.iter(h('p'))))
        assert len(list(root.iter(h('pic')))) == 1
        assert rows[original].find('.//' + h('pic')) is not None
        assert [z.read(n) for n in z.namelist() if n.startswith('BinData/')] == [image]
    invoke('convert', out, '-o', back, '--roundtrip-anchors')
    reopened = Document(back).tables[0]
    assert reopened.cell(original, 0).text == label
    assert reopened.cell(1 - original, 0).text == '-1.00'


@pytest.mark.parametrize('position', [1, 2])
@pytest.mark.parametrize('case', ['unique', 'copied', 'lost', 'no_witness'])
def test_adjacent_to_column_break(tmp_path, position, case):
    src, raw, tpl, base, edit, out, back = [tmp_path / n for n in (
        'src.docx', 'raw.hwpx', 'tpl.hwpx', 'base.docx', 'edit.docx', 'out.hwpx', 'back.docx')]
    doc = Document()
    table = doc.add_table(3, 3)
    for i in range(3):
        for j in range(3):
            table.cell(i, j).text = str(i) + str(j)
    doc.save(src)
    invoke('docx-to-hwpx', src, '-o', raw)
    with ZipFile(raw) as src_zip, ZipFile(tpl, 'w') as dst:
        for info in src_zip.infolist():
            data = src_zip.read(info)
            if info.filename == SECTION:
                root = ET.fromstring(data)
                for i, row in enumerate(root.iter(h('tr'))):
                    if i == 1 or case == 'no_witness':
                        row.findall(h('tc'))[1].find('.//' + h('p')).set('columnBreak', '1')
                data = ET.tostring(root)
            dst.writestr(info, data)
    invoke('convert', tpl, '-o', base, '--roundtrip-anchors')
    doc = Document(base)
    table = doc.tables[0]._tbl
    grid = table.find(w('tblGrid'))
    grid.insert(position, deepcopy(grid[1]))
    for i, tr in enumerate(table.findall(w('tr'))):
        cells = tr.findall(w('tc'))
        new = deepcopy(cells[1])
        if i == 1 and case == 'lost':
            mark = cells[1].find('.//' + w('br'))
            mark.getparent().remove(mark)
        if i != 1 or case != 'copied':
            for p in new.findall(w('p')):
                new.remove(p)
            ET.SubElement(ET.SubElement(ET.SubElement(new, w('p')), w('r')), w('t')).text = 'B' + str(i)
        cells[position].addprevious(new)
    doc.save(edit)
    invoke('roundtrip', edit, '--template', tpl, '-o', out, success=case == 'unique')
    if case != 'unique':
        assert not out.exists()
        return
    with ZipFile(out) as z:
        root = ET.fromstring(z.read(SECTION))
        marked = [p for p in root.iter(h('p')) if p.get('columnBreak') == '1']
        assert len(marked) == 1
        cell = marked[0].getparent().getparent()
        assert cell.find(h('cellAddr')).get('colAddr') == str(3 - position)
        assert ''.join(marked[0].itertext(h('t'))) == '11'
    invoke('convert', out, '-o', back, '--roundtrip-anchors')
    reopened = Document(back).tables[0]
    assert [reopened.cell(i, position).text for i in range(3)] == ['B0', 'B1', 'B2']
    assert reopened.cell(1, 3 - position)._tc.find('.//' + w('br')).get(w('type')) == 'column'
