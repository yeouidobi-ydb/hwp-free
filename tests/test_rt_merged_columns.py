"""Regridding a column that intersects or introduces a vertical merge."""
from lxml import etree as ET
import pytest

from test_rt_tables import T, cell, h, layout, template, w, word

START = '<w:vMerge w:val="restart"/>'
CONTINUE = '<w:vMerge/>'
GRID = [1000, 1400, 1800]


def rows(span=2):
    return [[cell('AB', span=span, pr=START), cell('C1')],
            [cell('', span=span, pr=CONTINUE), cell('C2')],
            [cell('A3'), cell('B3'), cell('C3')]]


@pytest.fixture
def source():
    sec, tbl = template(widths=(5000, 7000, 9000), rows=(('AB', 'C1'), ('C2',), ('A3', 'B3', 'C3')),
                        spans={(0, 0): 2}, row_span={(0, 0): 2})
    # The builder does not skip the implicit A2:B2 continuation in row 2.
    c2 = tbl.findall(h('tr'))[1].find(h('tc'))
    c2.find(h('cellAddr')).set('colAddr', '2')
    c2.find(h('cellSz')).attrib.update({'width': '9000', 'height': '1400'})
    tbl.find(h('tr')).find(h('tc')).find(h('cellSz')).set('height', '2400')
    tbl.find(h('sz')).set('height', '3400')
    return sec, tbl, word(GRID, rows())


def insert(through, anchors=False):
    data = rows(3 if through else 2)
    index = 1 if through else 2
    if not through:
        data[0].insert(1, cell('M', anchors=anchors, pr=START))
        data[1].insert(1, cell('', pr=CONTINUE))
    data[2].insert(index, cell('N', anchors=anchors))
    return word(GRID[:index] + [800] + GRID[index:], data)


@pytest.mark.parametrize('through', [True, False])
def test_insert_and_remove(source, through):
    sec, tbl, baseline = source
    original = layout(tbl)
    plan = T.plan_regrid(tbl, baseline, insert(through))
    assert plan.kind == 'add_col'
    assert T.apply_regrid(tbl, plan)['cells_added'] == (1 if through else 2)
    first, second, last = layout(tbl)
    assert first == ([(0, 3, 16000, 'AB')] if through else [(0, 2, 12000, 'AB'), (2, 1, 4000, 'M')]) + [(3, 1, 9000, 'C1')]
    assert second == [(3, 1, 9000, 'C2')]
    assert [x[3] for x in last] == (['A3', 'N', 'B3', 'C3'] if through else ['A3', 'B3', 'N', 'C3'])
    for tc in tbl.find(h('tr')).findall(h('tc'))[:-1]:
        assert tc.find(h('cellSpan')).get('rowSpan') == '2'
        assert tc.find(h('cellSz')).get('height') == '2400'
    assert T.verify_table_widths({'Contents/section0.xml': sec}) == []
    undo = T.plan_regrid(tbl, insert(through, anchors=True), baseline)
    assert undo.kind == 'del_col'
    assert T.apply_regrid(tbl, undo)['cells_removed'] == (1 if through else 2)
    assert layout(tbl) == original


@pytest.mark.parametrize('bad_width', [True, False])
def test_shrink_compound_merge(source, bad_width):
    _, tbl, baseline = source
    data = rows(1)
    data[2].pop(1)
    edited = word([1000, 1800], data)
    if bad_width:
        edited.find('.//' + w('tcW')).set(w('w'), '2400')
        assert isinstance(T.plan_regrid(tbl, baseline, edited), T.Refusal)
        return
    plan = T.plan_regrid(tbl, baseline, edited)
    assert plan.kind == 'del_col'
    T.apply_regrid(tbl, plan)
    assert layout(tbl) == [[(0, 1, 5000, 'AB'), (1, 1, 9000, 'C1')], [(1, 1, 9000, 'C2')],
                           [(0, 1, 5000, 'A3'), (1, 1, 9000, 'C3')]]


@pytest.mark.parametrize('problem', ['orphan', 'restart', 'hidden', 'missing', 'wrong', 'moved'])
def test_bad_insert_preserves_source(source, problem):
    _, tbl, baseline = source
    initial = ET.tostring(tbl)
    edited = insert(False)
    top, bottom, last = edited.findall(w('tr'))
    cont = bottom.findall(w('tc'))[1]
    width = cont.find('.//' + w('tcW'))
    if problem == 'orphan':
        top.findall(w('tc'))[1].find('.//' + w('vMerge')).set(w('val'), 'continue')
    elif problem == 'restart':
        cont.find('.//' + w('vMerge')).set(w('val'), 'restart')
    elif problem == 'hidden':
        ET.SubElement(ET.SubElement(cont.find(w('p')), w('r')), w('t')).text = '99'
    elif problem == 'missing':
        width.getparent().remove(width)
    elif problem == 'wrong':
        width.set(w('w'), '1800')
    else:
        last.append(last.findall(w('tc'))[2])
    assert isinstance(T.plan_regrid(tbl, baseline, edited), T.Refusal)
    assert ET.tostring(tbl) == initial


def test_new_cell_does_not_duplicate_field_identity(source):
    _, tbl, baseline = source
    existing = tbl.find(h('tr')).findall(h('tc'))[1]
    existing.set('name', 'Price')
    existing.find(h('subList')).attrib.update({'id': '42', 'linkListNextIDRef': '43', 'hasNumRef': '1'})
    plan = T.plan_regrid(tbl, baseline, insert(False))
    T.apply_regrid(tbl, plan)
    assert [c.get('name') for c in tbl.iter(h('tc')) if c.get('name')] == ['Price']
    clone = tbl.find(h('tr')).findall(h('tc'))[1].find(h('subList'))
    assert (clone.get('id'), clone.get('linkListNextIDRef'), clone.get('hasNumRef')) == ('', '0', '0')
    assert existing.find(h('subList')).get('linkListNextIDRef') == '43'
