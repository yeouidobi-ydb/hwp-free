"""Mode B row permutations preserve the original cells and their formatting."""
from contextlib import redirect_stdout
from copy import deepcopy
from hashlib import sha256
from io import StringIO
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from docx.shared import Twips
from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MAIN = 'word/document.xml'


def invoke(*args, success=True):
    output = StringIO()
    with redirect_stdout(output):
        code = main([str(arg) for arg in args] + ['--json', '--verify'])
    assert code == (0 if success else 1), output.getvalue()
    return json.loads(output.getvalue())


def prepare(folder, merged=False, identical=False, *, named=False, span=2):
    doc = Document()
    table = doc.add_table(span + 1, 2)
    if merged:
        table.cell(0, 0).merge(table.cell(span - 1, 0))
    for i in range(span + 1):
        table.rows[i].height = Twips(400 + i * 100)
        if not merged or i in (0, span):
            table.cell(i, 0).text = '같음'
        cell = table.cell(i, 1)
        cell.text = '100' if identical else str(100 * (i + 1))
        cell.paragraphs[0].runs[0].bold = i == 1
    seed, template, prepared = (folder / name for name in ('seed.docx', 'form.hwpx', 'prepared.docx'))
    doc.save(seed)
    invoke('docx-to-hwpx', seed, '-o', template)
    if named:
        original = folder / 'unnamed.hwpx'
        template.rename(original)
        with ZipFile(original) as src, ZipFile(template, 'w') as dst:
            for info in src.infolist():
                data = src.read(info)
                if info.filename == 'Contents/section0.xml':
                    root = ET.fromstring(data)
                    next(root.iter('{*}tc')).set('name', '성명')
                    data = ET.tostring(root)
                dst.writestr(info, data)
    invoke('convert', template, '--roundtrip-anchors', '-o', prepared)
    return template, prepared


def restore(files, edit, success=True):
    template, prepared = files
    edited, out = prepared.with_name('edited.docx'), prepared.with_name('out.hwpx')
    with ZipFile(prepared) as src, ZipFile(edited, 'w') as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == MAIN:
                root = ET.fromstring(data)
                edit(*root.iter(W + 'tr'))
                data = ET.tostring(root)
            dst.writestr(info, data)
    hashes = {p: sha256(p.read_bytes()).digest() for p in (template, prepared, edited)}
    report = invoke('roundtrip', edited, '--template', template, '-o', out, success=success)
    assert all(sha256(p.read_bytes()).digest() == original for p, original in hashes.items())
    assert out.exists() == success
    return report, out


def rows(path):
    with ZipFile(path) as z:
        root = ET.fromstring(z.read('Contents/section0.xml'))
        table = next(root.iter('{*}tbl'))
        result = table.findall('{*}tr')
        assert int(table.get('rowCnt')) == len(result)
        for i, row in enumerate(result):
            for addr in row.iter('{*}cellAddr'):
                assert int(addr.get('rowAddr')) == i
                del addr.attrib['rowAddr']
        return result


def clear_marks(row):
    for mark in list(row.iter(W + 'bookmarkStart', W + 'bookmarkEnd')):
        mark.getparent().remove(mark)


@pytest.mark.parametrize('merged,identical', [(False, False), (False, True), (True, False)])
def test_permutation_moves_whole_rows_without_rebuilding_cells(tmp_path, merged, identical):
    files = prepare(tmp_path, merged, identical)
    before = rows(files[0])
    report, out = restore(files, lambda a, b, c: a.addprevious(c))
    assert not report['unapplied']
    for part in ('changes', 'applied'):
        assert report[part]['rows_reordered'] == 3
        assert report[part]['rows_inserted'] == report[part]['rows_deleted'] == 0
    # Compare every cell property, span, height, paragraph ID and text run.
    assert [ET.tostring(row) for row in rows(out)] == [ET.tostring(before[i]) for i in (2, 0, 1)]


def test_swap_with_text_and_bold_edit(tmp_path):
    def edit(a, b, c):
        a.addprevious(b)
        text = next(n for n in a.iter(W + 't') if n.text == '100')
        text.text = '101'
        ET.SubElement(text.getparent().find(W + 'rPr'), W + 'b')

    report, out = restore(prepare(tmp_path), edit)
    assert report['applied']['rows_reordered'] == 2
    assert report['applied']['text'] == 1 and 'bold' in report['formatting_applied']
    with ZipFile(out) as z:
        styles = {n.get('id'): n.find('{*}bold') is not None
                  for n in ET.fromstring(z.read('Contents/header.xml')).iter('{*}charPr')}
    cells = [row.findall('{*}tc')[1] for row in rows(out)]
    assert [''.join(c.itertext('{*}t')) for c in cells] == ['200', '101', '300']
    assert [styles[next(c.iter('{*}run')).get('charPrIDRef')] for c in cells] == [True, True, False]


@pytest.mark.parametrize('case', ['lost_moved', 'lost_other', 'split_merge', 'reverse_merge'])
def test_ambiguous_or_broken_permutation_refused(tmp_path, case):
    def edit(a, b, c):
        if case == 'split_merge':
            a.addnext(c)
        else:
            a.addprevious(b)
        if case.startswith('lost'):
            clear_marks(a if case == 'lost_moved' else c)

    report, _ = restore(prepare(tmp_path, merged=case.endswith('merge')), edit, success=False)
    assert 'ROW_ORDER_CHANGED' in [u['reason'] for u in report['unapplied']]


@pytest.mark.parametrize('case', ['insert', 'delete', 'replace'])
def test_ordinary_row_changes_are_not_permutations(tmp_path, case):
    def edit(a, b, c):
        if case != 'delete':
            added = deepcopy(b)
            clear_marks(added)
            next(n for n in added.iter(W + 't') if n.text == '200').text = '400'
            b.addnext(added)
        if case != 'insert':
            a.getparent().remove(a)

    report, out = restore(prepare(tmp_path), edit)
    assert 'rows_reordered' not in report['changes']
    assert 'rows_reordered' not in report.get('applied', {})
    values = [''.join(r.findall('{*}tc')[1].itertext('{*}t')) for r in rows(out)]
    assert values == {'insert': ['100', '200', '400', '300'], 'delete': ['200', '300'],
                      'replace': ['200', '400', '300']}[case]


@pytest.mark.parametrize('merged', [False, True])
@pytest.mark.parametrize('add', [False, True])
def test_move_and_change_last_column(tmp_path, merged, add):
    def edit(a, b, c):
        a.addprevious(c)
        grid = a.getparent().find(W + 'tblGrid')
        if add:
            grid.append(deepcopy(grid[-1]))
        else:
            grid.remove(grid[-1])
        for tr in (a, b, c):
            cell = tr.findall(W + 'tc')[-1]
            if add:
                copy = deepcopy(cell)
                clear_marks(copy)
                next(copy.iter(W + 't')).text = '-1'
                tr.append(copy)
            else:
                tr.remove(cell)

    files = prepare(tmp_path, merged)
    report, out = restore(files, edit)
    assert report['applied']['rows_reordered'] == 3
    assert not report['unapplied']
    result = rows(out)
    table = result[0].getparent()
    assert table.get('colCnt') == ('3' if add else '1')
    assert table.find('{*}sz').get('height') == '7500'
    if merged:
        assert next(result[1].iter('{*}cellSpan')).get('rowSpan') == '2'
        assert next(result[1].iter('{*}cellSz')).get('height') == '4500'
    for j, row in enumerate(result):
        expected = [] if merged and j == 2 else ['같음']
        if add:
            expected.extend([['300', '100', '200'][j], '-1'])
        assert [''.join(tc.itertext('{*}t')) for tc in row.findall('{*}tc')] == expected


def test_move_one_continuation_releases_plain_cell(tmp_path):
    def edit(a, b, c):
        a.addnext(c)
        for tr in (a, b):
            mark = next(tr.iter(W + 'vMerge'))
            mark.getparent().remove(mark)

    files = prepare(tmp_path, merged=True, named=True)
    report, out = restore(files, edit)
    assert report['applied']['rows_reordered'] == 2
    cells = [r.findall('{*}tc')[0] for r in rows(out)]
    assert [''.join(c.itertext('{*}t')) for c in cells] == ['같음', '같음', '']
    assert [c.find('{*}cellSz').get('height') for c in cells] == ['2000', '3000', '2500']
    assert all(c.find('{*}cellSpan').get('rowSpan') == '1' for c in cells)
    assert [c.get('name') for c in cells] == ['성명', '', '']
    assert next(cells[0].iter('{*}p')).get('id') != next(cells[2].iter('{*}p')).get('id')


@pytest.mark.parametrize('origin', [True, False])
def test_moving_part_of_three_rows_only_keeps_explicit_merged_pair(tmp_path, origin):
    def edit(a, b, c, d):
        moving = a if origin else c
        d.addnext(moving)
        mark = next(moving.iter(W + 'vMerge'))
        mark.getparent().remove(mark)
        if origin:
            next(b.iter(W + 'vMerge')).set(W + 'val', 'restart')

    files = prepare(tmp_path, merged=True, named=True, span=3)
    report, out = restore(files, edit)
    assert not report['unapplied']
    result = rows(out)
    assert result[0].getparent().find('{*}sz').get('height') == '11000'
    first = result[0].find('{*}tc')
    last = result[3].find('{*}tc')
    assert first.find('{*}cellSpan').get('rowSpan') == '2'
    assert first.find('{*}cellSz').get('height') == ('5500' if origin else '4500')
    assert last.find('{*}cellSz').get('height') == ('2000' if origin else '3000')
    assert len(result[1].findall('{*}tc')) == 1
    owner, released = (last, first) if origin else (first, last)
    assert owner.get('name') == '성명' and ''.join(owner.itertext('{*}t')) == '같음'
    assert not released.get('name') and not ''.join(released.itertext('{*}t'))
