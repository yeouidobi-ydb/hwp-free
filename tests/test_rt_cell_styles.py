"""Ownership of cell and table border/fill changes in a prepared Word form."""
from hashlib import sha256
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

from test_rt_tables import StubPool, T, cell, h, props_table, template, w, word
from test_rt_row_objects import invoke, picture, prepare

FILL = '<w:shd w:val="clear" w:fill="88CC99"/>'
BOTTOM = '<w:tcBorders><w:bottom w:val="single" w:sz="12" w:color="AA1234"/></w:tcBorders>'


def merged(styles):
    def at(i, j):
        return styles.get((i, j), '')
    return word([1000] * 4, [
        [cell('AB', span=2, pr='<w:vMerge w:val="restart"/>' + at(0, 0)), cell('C1'), cell('D1')],
        [cell('', span=2, pr='<w:vMerge/>' + at(1, 0)), cell('C2', pr=at(1, 1)), cell('D2', pr=at(1, 2))]])


def source():
    _, tbl = template(widths=(5000,) * 4, rows=(('AB', 'C1', 'D1'), ('C2', 'D2')),
                      spans={(0, 0): 2}, row_span={(0, 0): 2})
    for j, tc in enumerate(tbl.findall(h('tr'))[1].findall(h('tc')), 2):
        tc.find(h('cellAddr')).set('colAddr', str(j))
    return tbl


@pytest.mark.parametrize('style', [BOTTOM, FILL, FILL + BOTTOM])
@pytest.mark.parametrize('index', [1, 2])
def test_continuation_consumes_no_physical_slot(index, style):
    tbl = source()
    current = merged({(1, index): style})
    pool = StubPool()
    ops, unmapped = T.table_property_ops(merged({}), current, tbl, pool)
    assert not unmapped
    assert [(op['row'], op['cell']) for op in ops] == [(1, index - 1)]
    assert T.apply_table_property_ops(ops) == 1
    assert [tc.find('.//' + h('t')).text for tc in tbl.iter(h('tc')) if tc.get('borderFillIDRef') == '9'] == [
        'C2' if index == 1 else 'D2']
    shifted = merged({(1, 3 - index): style})
    issues = T.table_gate(shifted, current)
    assert {i['col'] for i in issues} == {2, 3}
    assert T.table_gate(current, current) == []


def test_last_fragment_bottom_is_the_merged_cell_bottom():
    current = merged({(1, 0): BOTTOM})
    pool = StubPool()
    ops, unmapped = T.table_property_ops(merged({}), current, source(), pool)
    assert not unmapped
    assert [(op['row'], op['cell']) for op in ops] == [(0, 0)]
    T.apply_table_property_ops(ops)
    assert pool.calls[0][0].find(w('bottom')).get(w('color')) == 'AA1234'
    assert T.table_gate(merged({(0, 0): BOTTOM, (1, 0): BOTTOM}), current) == []


def test_conflicting_continuation_fill_refused():
    current = merged({(1, 0): FILL})
    ops, unmapped = T.table_property_ops(merged({}), current, source())
    assert unmapped and not ops
    assert T.table_gate(merged({}), current)


def test_common_style_and_inner_edges_do_not_overwrite_explicit_cell():
    pr = FILL + '<w:tblBorders><w:insideV w:val="single" w:color="FF0000"/></w:tblBorders>'
    override = '<w:tcBorders><w:right w:val="nil"/></w:tcBorders>'
    edited = props_table({(0, 0): override}, tbl_pr=pr)
    pool = StubPool()
    _, tbl = template()
    ops, unmapped = T.table_property_ops(props_table(), edited, tbl, pool)
    assert not unmapped
    T.apply_table_property_ops(ops)
    assert tbl.get('borderFillIDRef') == '9'
    assert pool.calls[0][1].get(w('fill')) == '88CC99'
    assert pool.calls[1][0].find(w('right')).get(w('val')) == 'nil'
    assert pool.calls[2][0].find(w('left')).get(w('color')) == 'FF0000'
    assert {e['feature'] for e in T.table_gate(props_table(), edited)} == {'table_shading', 'borders'}


@pytest.mark.parametrize('vertical', [False, True])
def test_inserted_row_cell_styles_and_picture(tmp_path, vertical):
    template_path, doc, left, right = prepare(tmp_path, vertical)
    data = picture(left)
    left._tc.find(w('tcPr')).append(ET.Element(w('shd'), {w('val'): 'clear', w('fill'): '88CC99'}))
    edge = right._tc.find(w('tcPr') + '/' + w('tcBorders') + '/' + w('bottom'))
    edge.attrib.update({w('val'): 'single', w('sz'): '12', w('color'): 'AA1234'})
    edit, out, back = [tmp_path / name for name in ('edit.docx', 'out.hwpx', 'back.docx')]
    doc.save(edit)
    before = [sha256(p.read_bytes()).digest() for p in (template_path, edit)]
    assert not invoke('roundtrip', edit, '--template', template_path, '-o', out)['unapplied']
    with ZipFile(out) as z:
        header = ET.fromstring(z.read('Contents/header.xml'))
        records = {n.get('id'): n for n in header.iter('{*}borderFill')}
        root = ET.fromstring(z.read('Contents/section0.xml'))
        row = root.find('.//{*}tbl').findall('{*}tr')[1]
        a, b = [records[c.get('borderFillIDRef')] for c in row.findall('{*}tc')[-2:]]
        assert a.find('.//{*}winBrush').get('faceColor') == '#88CC99'
        assert b.find('{*}bottomBorder').get('color') == '#AA1234'
    invoke('convert', out, '-o', back, '--roundtrip-anchors')
    reopened = Document(back)
    a, b = reopened.tables[0].rows[1].cells[-2:]
    assert a._tc.find('.//' + w('shd')).get(w('fill')) == '88CC99'
    assert b._tc.find('.//' + w('bottom')).get(w('color')) == 'AA1234'
    rel = next(a._tc.iter('{*}blip')).get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
    assert reopened.part.related_parts[rel].blob == data
    assert [sha256(p.read_bytes()).digest() for p in (template_path, edit)] == before
