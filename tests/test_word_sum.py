"""Public CLI coverage of the optional Word table SUM projection."""
from contextlib import redirect_stdout
from hashlib import sha256
from io import StringIO
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main
from hwp_docx_ai.word_sum import W, recalculate_table


def cli(*args, ok=True):
    output = StringIO()
    with redirect_stdout(output):
        rc = main([str(x) for x in args] + ['--json'])
    assert rc == (0 if ok else 1), output.getvalue()
    return json.loads(output.getvalue())


def field(p, instruction, kind='simple'):
    def run(node, tag, value=None, **attrs):
        item = ET.SubElement(ET.SubElement(node, W+'r'), W+tag, {W+k: v for k, v in attrs.items()})
        item.text = value
        return item

    if kind == 'simple':
        start = ET.SubElement(p, W+'fldSimple', {W+'instr': instruction})
        run(start, 't', '99')
    else:
        start = run(p, 'fldChar', fldCharType='begin')
        run(p, 'instrText', instruction[:3])
        run(p, 'instrText', instruction[3:])
        if kind != 'empty':
            run(p, 'fldChar', fldCharType='separate')
            run(p, 't', '9')
            run(p, 't', '9')
        run(p, 'fldChar', fldCharType='end')
    return start


def make(formula, kind='simple'):
    doc = Document()
    t = doc.add_table(3, 3)
    for i, text in enumerate(['1,000.25', '-2.2', '0.1', '0.05', '2.2', '0.2', '-1', '34.5']):
        t.cell(*divmod(i, 3)).text = text
    start = field(t.cell(2, 2).paragraphs[0]._p, formula, kind)
    return doc, t, start


def last(path):
    with ZipFile(path) as z:
        root = ET.fromstring(z.read('Contents/section0.xml'))
    return ''.join(list(root.iter('{*}tc'))[-1].itertext('{*}t'))


@pytest.mark.parametrize('formula,kind,value', [
    ('=SUM(ABOVE)', 'simple', '0.3'),
    (' = sum ( left ) ', 'complex', '33.5'),
    ('=SUM(A1:B2)', 'empty', '1000.3'),
    (r'=SUM(A1:B2) \# "#,##0.00"', 'simple', '1,000.30'),
])
def test_recalculate_and_independent_verification(tmp_path, formula, kind, value):
    src, out = tmp_path/'x.docx', tmp_path/'x.hwpx'
    make(formula, kind)[0].save(src)
    digest = sha256(src.read_bytes()).digest()
    cli('docx-to-hwpx', src, '-o', out, '--verify')
    assert last(out) == ('' if kind == 'empty' else '99')
    verify = ('verify-hwpx', out, '--source-docx', src)
    cli(*verify, '--recalculate-sum', ok=False)
    result = cli('docx-to-hwpx', src, '-o', out, '--verify', '--overwrite', '--recalculate-sum')
    assert last(out) == value
    assert [d['code'] for d in result['warnings']] == ['SUM_RECALCULATED']
    assert not cli(*verify, '--recalculate-sum')['semantic_comparison']['full_text_fidelity']
    cli(*verify, ok=False)
    assert sha256(src.read_bytes()).digest() == digest


@pytest.mark.parametrize('formula,case', [
    ('=SUM(A1:C3)', 'self_reference'), ('=SUM(A1:X9)', 'invalid_range'),
    ('=SUM(ABOVE)+1', 'unsupported_formula'), ('=SUM(ABOVE)', 'ambiguous_grid'),
    ('=SUM(ABOVE)', 'non_literal_operand'), ('=SUM(ABOVE)', 'locked'),
    (r'=SUM(ABOVE) \# "0"', 'rounding_required'),
])
def test_unsafe_sum_keeps_cache(tmp_path, formula, case):
    src, out = tmp_path/'x.docx', tmp_path/'x.hwpx'
    doc, table, start = make(formula)
    if case == 'ambiguous_grid':
        table.cell(0, 0).merge(table.cell(1, 0))
    if case == 'non_literal_operand':
        table.cell(0, 2).text = '10,20'
    if case == 'locked':
        start.set(W+'fldLock', '1')
    doc.save(src)
    result = cli('docx-to-hwpx', src, '-o', out, '--recalculate-sum', '--verify')
    assert last(out) == '99'
    assert any(d.get('reason') == case and d['code'] == 'SUM_NOT_RECALCULATED' for d in result['warnings'])


@pytest.mark.parametrize('node', ['tr', 'tc'])
def test_wrapped_rows_and_cells_never_shift_operands(node):
    _, t, _ = make('=SUM(ABOVE)')
    element = next(t._tbl.iter(W+node))
    sdt = ET.Element(W+'sdt')
    element.addprevious(sdt)
    ET.SubElement(sdt, W+'sdtContent').append(element)
    diagnostics = []
    before = ET.tostring(t._tbl)
    assert not recalculate_table(t._tbl, 'test', diagnostics)
    assert diagnostics[0]['reason'] == 'ambiguous_grid'
    assert ET.tostring(t._tbl) == before


def test_cycle_never_uses_other_cached_fields(tmp_path):
    src, out = tmp_path/'x.docx', tmp_path/'x.hwpx'
    doc = Document()
    table = doc.add_table(2, 1)
    for i in range(2):
        field(table.cell(i, 0).paragraphs[0]._p, '=SUM(A%d:A%d)' % (2-i, 2-i))
    doc.save(src)
    result = cli('docx-to-hwpx', src, '-o', out, '--recalculate-sum')
    assert last(out) == '99'
    assert sum(w.get('reason') == 'non_literal_operand' for w in result['warnings']) == 2


@pytest.mark.parametrize('kind', ['simple', 'complex', 'empty', 'locked'])
def test_anchored_sum_respects_guards(tmp_path, kind):
    src, tpl, prep, edited, out = (tmp_path/n for n in ['x.docx', 't.hwpx', 'p.docx', 'e.docx', 'o.hwpx'])
    doc = Document()
    table = doc.add_table(3, 1)
    for i, text in enumerate(['0.1', '0.2', '99']):
        table.cell(i, 0).text = text
    doc.save(src)
    cli('docx-to-hwpx', src, '-o', tpl)
    cli('convert', tpl, '--roundtrip-anchors', '-o', prep)
    with ZipFile(prep) as z, ZipFile(edited, 'w') as dst:
        for info in z.infolist():
            data = z.read(info)
            if info.filename == 'word/document.xml':
                root = ET.fromstring(data)
                ps = [tc.find(W+'p') for tc in root.iter(W+'tc')]
                next(ps[0].iter(W+'t')).text = '0.7'
                p = ps[-1]
                for run in p.findall(W+'r'):
                    p.remove(run)
                end = p.find(W+'bookmarkEnd')
                p.remove(end)
                start = field(p, '=SUM(ABOVE)', kind)
                if kind == 'locked':
                    start.set(W+'fldLock', 'true')
                p.append(end)
                data = ET.tostring(root)
            dst.writestr(info, data)
    saved = {f: sha256(f.read_bytes()).digest() for f in [tpl, edited, prep]}
    args = ('roundtrip', edited, '--template', tpl, '-o', out, '--verify')
    cli(*args, ok=False)
    report = cli(*args, '--recalculate-sum', ok=kind != 'locked')
    if kind == 'locked':
        assert not out.exists() and report['warnings'][-1]['reason'] == 'locked'
    else:
        assert last(out) == '0.9'
    assert all(sha256(f.read_bytes()).digest() == digest for f, digest in saved.items())
