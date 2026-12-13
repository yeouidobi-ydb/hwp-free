"""Cell-local objects inserted together with a new Word row."""
from contextlib import redirect_stdout
from copy import deepcopy
from hashlib import sha256
from io import BytesIO, StringIO
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Twips
from lxml import etree as ET
from PIL import Image
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main


def invoke(*args, success=True):
    buf = StringIO()
    with redirect_stdout(buf):
        code = main([str(a) for a in args] + ['--verify', '--json'])
    assert code == (0 if success else 1), buf.getvalue()
    return json.loads(buf.getvalue())


def prepare(tmp_path, merged=False):
    seed, template, prepared = (tmp_path / name for name in ('seed.docx', 'template.hwpx', 'prepared.docx'))
    doc = Document()
    t = doc.add_table(2, 3)
    if merged:
        t.cell(0, 0).merge(t.cell(1, 0))
    for i in range(2):
        for j in range(3):
            if not (merged and i == 1 and j == 0):
                t.cell(i, j).text = str(100 * (i + 1) + j)
    doc.save(seed)
    invoke('docx-to-hwpx', seed, '-o', template)
    invoke('convert', template, '-o', prepared, '--roundtrip-anchors')
    doc = Document(prepared)
    t = doc.tables[0]
    row = deepcopy(t.rows[1]._tr)
    for mark in list(row.iter(qn('w:bookmarkStart'), qn('w:bookmarkEnd'))):
        mark.getparent().remove(mark)
    t.rows[0]._tr.addnext(row)
    left, right = t.rows[1].cells[-2:]
    left.text, right.text = '-1.00', '0.0100'
    return template, doc, left, right


def picture(cell, color='yellow'):
    image = BytesIO()
    Image.new('RGB', (13, 17), color).save(image, format='PNG')
    cell.paragraphs[0].add_run().add_picture(image, width=Twips(300))
    return image.getvalue()


@pytest.mark.parametrize('merged', [True, False])
@pytest.mark.parametrize('only', [True, False])
def test_row_picture_and_table_stay_in_their_cells(tmp_path, merged, only):
    template, doc, left, right = prepare(tmp_path, merged)
    if only:
        left.text = ''
    image = picture(left)
    if not only:
        left.paragraphs[0].add_run('끝')
    nested = right.add_table(1, 2)
    nested.cell(0, 0).text, nested.cell(0, 1).text = '-2', '0.0100'
    if only:
        right._tc.remove(right.paragraphs[0]._p)
    edit, out, back = (tmp_path / name for name in ('edit.docx', 'out.hwpx', 'back.docx'))
    doc.save(edit)
    hashes = [sha256(p.read_bytes()).digest() for p in (template, edit)]
    report = invoke('roundtrip', edit, '--template', template, '-o', out)
    assert report['verification']['ok'] and report['unapplied'] == []
    with ZipFile(out) as z:
        section = ET.fromstring(z.read('Contents/section0.xml'))
        rows = section.find('.//{*}tbl').findall('{*}tr')
        assert len(rows) == 3
        cells = rows[1].findall('{*}tc')
        assert len(cells) == (2 if merged else 3)
        assert len(list(section.iter('{*}pic'))) == 1
        assert cells[-2].find('.//{*}pic') is not None
        assert cells[-1].find('.//{*}tbl') is not None
        assert [z.read(n) for n in z.namelist() if n.startswith('BinData/')] == [image]
    invoke('convert', out, '--roundtrip-anchors', '-o', back)
    reopened = Document(back)
    a, b = reopened.tables[0].rows[1].cells[-2:]
    rel = next(a._tc.iter(qn('a:blip'))).get(qn('r:embed'))
    assert reopened.part.related_parts[rel].blob == image
    assert a.text == ('' if only else '-1.00끝')
    assert [c.text for c in b.tables[0].rows[0].cells] == ['-2', '0.0100']
    assert [sha256(p.read_bytes()).digest() for p in (template, edit)] == hashes


@pytest.mark.parametrize('bad', ['missing-image', 'field', 'deeper-table'])
def test_unsupported_row_object_is_not_silently_lost(tmp_path, bad):
    template, doc, left, right = prepare(tmp_path)
    if bad == 'missing-image':
        picture(left)
        next(left._tc.iter(qn('a:blip'))).set(qn('r:embed'), 'rId999')
    elif bad == 'field':
        field = ET.SubElement(left.paragraphs[0]._p, qn('w:fldSimple'))
        field.set(qn('w:instr'), 'PAGE')
    else:
        right.add_table(1, 1).cell(0, 0).add_table(1, 1).cell(0, 0).text = '9'
    edit, out = tmp_path / 'edit.docx', tmp_path / 'out.hwpx'
    doc.save(edit)
    report = invoke('roundtrip', edit, '--template', template, '-o', out, success=False)
    assert 'INSERTED_ROW_CONTENT_NOT_APPLIED' in [u['reason'] for u in report['unapplied']]
    assert not out.exists()


def test_row_picture_gate_detects_swap_even_when_both_files_are_present(tmp_path, monkeypatch):
    from hwp_docx_ai import hwpx_rt_apply

    template, doc, left, right = prepare(tmp_path)
    first, second = picture(left), picture(right, 'blue')
    edit, out = tmp_path / 'edit.docx', tmp_path / 'out.hwpx'
    doc.save(edit)
    original = hwpx_rt_apply.apply_pictures

    def swap(node, pictures, additions, parts, in_table):
        target = pictures[0][2]
        other = second if parts[target] == first else first
        return original(node, pictures, additions, {**parts, target: other}, in_table)

    monkeypatch.setattr(hwpx_rt_apply, 'apply_pictures', swap)
    report = invoke('roundtrip', edit, '--template', template, '-o', out, success=False)
    assert [u['reason'] for u in report['unapplied']].count('PICTURE_INSERT_NOT_APPLIED') == 2
    assert not out.exists()


@pytest.mark.parametrize('kind', ['picture', 'equation'])
@pytest.mark.parametrize('neighbour', [False, True])
def test_new_text_row_does_not_copy_neighbours_object(tmp_path, kind, neighbour):
    seed, template, prepared = [tmp_path / n for n in ('seed.docx', 'base.hwpx', 'prepared.docx')]
    doc = Document()
    table = doc.add_table(2 if neighbour else 1, 1)
    first = table.cell(0, 0)
    first.text = 'A'
    if neighbour:
        table.cell(1, 0).text = 'C'
    if kind == 'picture':
        picture(first)
    else:
        math = ET.SubElement(first.paragraphs[0]._p, qn('m:oMath'))
        ET.SubElement(ET.SubElement(math, qn('m:r')), qn('m:t')).text = 'x+2'
    doc.save(seed)
    invoke('docx-to-hwpx', seed, '-o', template, '--editable-equations')
    invoke('convert', template, '--roundtrip-anchors', '-o', prepared)
    doc = Document(prepared)
    table = doc.tables[0]
    added = table.add_row()
    added.cells[0].text = 'B'
    table.rows[0]._tr.addnext(added._tr)
    edit, out, back = [tmp_path / n for n in ('edit.docx', 'out.hwpx', 'back.docx')]
    doc.save(edit)
    args = ['roundtrip', edit, '--template', template, '-o', out]
    if kind == 'picture' and not neighbour:
        result = invoke(*args, success=False)
        assert 'TABLE_ANCHOR_AMBIGUOUS' in [u['reason'] for u in result['unapplied']]
        assert not out.exists()
        return
    result = invoke(*args)
    assert result['verification']['ok'] and not result['unapplied']
    tag = '{*}pic' if kind == 'picture' else '{*}equation'
    with ZipFile(template) as original, ZipFile(out) as result:
        before = ET.fromstring(original.read('Contents/section0.xml'))
        after = ET.fromstring(result.read('Contents/section0.xml'))
        obj, = after.iter(tag)
        assert ET.tostring(obj) == ET.tostring(next(before.iter(tag)))
        cells = after.findall('.//{*}tr/{*}tc')
        assert cells[0].find('.//' + tag) is obj
        assert [c.find('{*}cellAddr').get('rowAddr') for c in cells] == (['0', '1', '2'] if neighbour else ['0', '1'])
    invoke('convert', out, '--roundtrip-anchors', '-o', back)
    reopened = Document(back).tables[0]
    assert [row.cells[0].text for row in reopened.rows] == (['A', 'B', 'C'] if neighbour else ['A', 'B'])
    assert len(list(reopened._tbl.iter(qn('w:drawing' if kind == 'picture' else 'm:oMath')))) == 1


@pytest.mark.parametrize('kind,value', [('checkBtn', '☑ X'), ('checkBtn', '☒ X'),
                                         ('radioBtn', 'B'), ('edit', 'X'), ('btn', 'B'),
                                         ('comboBox', 'B'), ('listBox', 'B'), ('unknownWidget', 'B')])
@pytest.mark.parametrize('extra', [False, True])
def test_new_row_does_not_duplicate_named_control(tmp_path, kind, value, extra):
    seed, plain, template, prepared = [tmp_path / n for n in ('seed.docx', 'p.hwpx', 'base.hwpx', 'p.docx')]
    doc = Document()
    table = doc.add_table(1, 2)
    table.cell(0, 0).text = 'X'
    table.cell(0, 1).text = '100'
    doc.save(seed)
    invoke('docx-to-hwpx', seed, '-o', plain)
    part = 'Contents/section0.xml'
    with ZipFile(plain) as src, ZipFile(template, 'w') as dst:
        for item in src.infolist():
            data = src.read(item)
            if item.filename == part:
                root = ET.fromstring(data)
                node = root.find('.//{*}tc/{*}subList/{*}p/{*}run/{*}t')
                button = ET.Element(node.tag[:-1] + kind, value='UNCHECKED', name='named1',
                                    printable='1' if kind == 'checkBtn' else '0', caption='X')
                if kind == 'checkBtn':
                    node.getparent().replace(node, button)
                else:
                    node.addnext(button)
                data = ET.tostring(root)
            dst.writestr(item, data)
    invoke('convert', template, '--roundtrip-anchors', '-o', prepared)
    doc = Document(prepared)
    table = doc.tables[0]
    row = deepcopy(table.rows[0]._tr)
    for mark in list(row.iter(qn('w:bookmarkStart'), qn('w:bookmarkEnd'))):
        mark.getparent().remove(mark)
    table.rows[0]._tr.addnext(row)
    left, right = table.rows[1].cells
    left.text, right.text = value, '-1.00'
    if extra:
        right.add_paragraph('Tail')
    edit, out, back = [tmp_path / n for n in ('edit.docx', 'out.hwpx', 'back.docx')]
    doc.save(edit)
    if kind == 'unknownWidget':
        report = invoke('roundtrip', edit, '--template', template, '-o', out, success=False)
        assert 'INSERTED_ROW_NOT_A_SAFE_CLONE' in [u['reason'] for u in report['unapplied']]
        assert not out.exists()
        return
    report = invoke('roundtrip', edit, '--template', template, '-o', out)
    assert report['path'] == ('aligned' if extra else 'strict')
    with ZipFile(out) as result:
        section = ET.fromstring(result.read(part))
        control, = section.iter(button.tag)
        assert control.attrib == button.attrib
        old, new = section.findall('.//{*}tr')
        assert old.find('.//' + button.tag) is control
        assert new.find('{*}tc//{*}t').text == value
    invoke('convert', out, '--roundtrip-anchors', '-o', back)
    assert Document(back).tables[0].cell(1, 0).text == value


@pytest.mark.parametrize('column', [False, True])
@pytest.mark.parametrize('original,requested,style', [
    ('1', None, False), ('1', '0', False), ('0', '1', False), ('1', '1', False),
    ('1', None, True), ('1', '0', True), ('1', '1', True)])
def test_inserted_cell_uses_its_own_page_break(tmp_path, column, original, requested, style):
    from test_rt_merged_rows import merged_template, SECTION, MAIN, h, w

    def change(src, part, dst, callback):
        with ZipFile(src) as source, ZipFile(dst, 'w') as target:
            for info in source.infolist():
                data = source.read(info)
                if info.filename == part:
                    root = ET.fromstring(data)
                    callback(root.find('.//{*}tbl'))
                    data = ET.tostring(root)
                elif style and info.filename == 'Contents/header.xml':
                    header = ET.fromstring(data)
                    for settings in header.iter('{*}breakSetting'):
                        settings.set('pageBreakBefore', original)
                    data = ET.tostring(header)
                target.writestr(info, data)

    def mark(table):
        for p in table.iter(h('p')):
            p.set('pageBreak', original)

    def add(table):
        def write(tc, index):
            for p in tc.findall(w('p')):
                tc.remove(p)
            p = ET.SubElement(tc, w('p'))
            if requested is not None:
                ET.SubElement(ET.SubElement(p, w('pPr')), w('pageBreakBefore')).set(w('val'), requested)
            ET.SubElement(ET.SubElement(p, w('r')), w('t')).text = 'X' + str(index)
        if column:
            grid = table.find(w('tblGrid'))
            grid.append(deepcopy(grid[-1]))
            for i, row in enumerate(table.findall(w('tr'))):
                first = row.find(w('tc'))
                new = deepcopy(first)
                write(new, i)
                first.addnext(new)
        else:
            first = table.find(w('tr'))
            new = deepcopy(first)
            for i, tc in enumerate(new.findall(w('tc'))):
                write(tc, i)
            first.addnext(new)

    raw, template, prepared = [tmp_path / n for n in ('raw.hwpx', 'template.hwpx', 'base.docx')]
    edited, out, back = [tmp_path / n for n in ('edited.docx', 'out.hwpx', 'back.docx')]
    merged_template(raw, layout=[(i, j, 1, str(2*i+j)) for i in range(2) for j in range(2)], named=True)
    change(raw, SECTION, template, mark)
    invoke('convert', template, '-o', prepared, '--roundtrip-anchors')
    change(prepared, MAIN, edited, add)
    assert invoke('roundtrip', edited, '--template', template, '-o', out)['verification']['ok']
    with ZipFile(out) as z:
        table = ET.fromstring(z.read(SECTION)).find('.//' + h('tbl'))
        assert len({p.get('id') for p in table.iter(h('p'))}) == 6
        for cell in table.iter(h('tc')):
            p = cell.find('.//' + h('p'))
            added = p.find('.//' + h('t')).text.startswith('X')
            assert p.get('pageBreak', '0') == ((requested or '0') if added else original)
            assert bool(cell.get('name')) != added
            assert cell.find(h('subList')).get('linkListIDRef') == ('0' if added else '12')
    invoke('convert', out, '--roundtrip-anchors', '-o', back)
    for row in Document(back).tables[0].rows:
        for cell in row.cells:
            expected = requested if cell.text.startswith('X') else original
            assert bool(cell.paragraphs[0].paragraph_format.page_break_before) == (expected == '1')
