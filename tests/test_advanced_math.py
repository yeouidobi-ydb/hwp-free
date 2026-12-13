"""Opt-in HWP ROOT/OF and ATOP conversion in both directions."""
from hashlib import sha256
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

from test_editable_math import M, STACK, editable_item, formula, frac, root, run, structure, sup, main
from test_rt_math import MAIN, SECTION, read, save
from test_rt_row_objects import invoke
from hwp_docx_ai.hwpx_equations import equation

FLAG = '--advanced-equations'
CUBE = root(run('8'), run('3'))


@pytest.mark.parametrize('body,script', [
    (CUBE, 'ROOT {3} OF {8}'),
    (STACK, '{5} ATOP {2}'),
    (root(STACK, run('n+1')), 'ROOT {n+1} OF {{5} ATOP {2}}'),
    (sup(CUBE, run('5')), '{ROOT {3} OF {8}}^{5}'),
    (frac(STACK, CUBE), '{{5} ATOP {2}} OVER {ROOT {3} OF {8}}'),
])
def test_explicit_opt_in_nested_math(body, script):
    node = formula(body)
    assert editable_item(node) is None
    assert editable_item(node, advanced=True)['script'] == script
    back, error = equation(script)
    assert not error
    assert structure(back) == structure(node)


@pytest.mark.parametrize('hide', [None, '1', 'true', 'on', 'invalid'])
def test_hidden_degree_is_never_exposed(hide):
    node = formula(CUBE)
    pr = ET.Element(M + 'radPr')
    ET.SubElement(pr, M + 'degHide', {M+'val': hide} if hide else {})
    node[0].insert(0, pr)
    assert editable_item(node, advanced=True) is None


@pytest.mark.parametrize('script', ['ATOP 1', '1 atop', 'root {} of x', 'root 3 of'])
def test_incomplete_advanced_script_warns(script):
    assert equation(script)[1]


@pytest.fixture
def prepared(tmp_path):
    src, tpl, word = [tmp_path / name for name in ('a.docx', 't.hwpx', 'word.docx')]
    d = Document()
    table = d.add_table(1, 4)
    hidden = CUBE.replace('<m:rad>', '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>')
    for c, item in zip(table.rows[0].cells, (CUBE, STACK, hidden)):
        c.text = 'A'
        c.paragraphs[0]._p.append(formula(item))
    table.cell(0, 3).text = '-101.50'
    d.save(src)
    digest = sha256(src.read_bytes()).digest()
    report = invoke('docx-to-hwpx', src, '-o', tpl, FLAG)
    assert sum(w.get('fallback') == 'linear_equation_text' for w in report['warnings']) == 1
    assert main(['verify-hwpx', str(tpl), '--source-docx', str(src), FLAG, '--json']) == 0
    invoke('convert', tpl, '-o', word, '--roundtrip-anchors')
    assert digest == sha256(src.read_bytes()).digest()
    assert [''.join(c.itertext('{*}t')) for c in read(tpl, SECTION).iter('{*}tc')] == [
        'A', 'A', 'A√(8)', '-101.50']
    return src, tpl, word


@pytest.mark.parametrize('change', ['degree', 'bar', 'swap'])
def test_changed_equation_verification(prepared, tmp_path, change):
    src, tpl, _ = prepared
    bad = tmp_path / 'bad.hwpx'
    data = read(tpl, SECTION)
    a, b = data.iter('{*}script')
    if change == 'degree':
        a.text = 'ROOT {4} OF {8}'
    elif change == 'bar':
        b.text = '{5} OVER {2}'
    else:
        a.text, b.text = b.text, a.text
    with ZipFile(tpl) as archive, ZipFile(bad, 'w') as dst:
        for entry in archive.infolist():
            dst.writestr(entry, ET.tostring(data) if entry.filename == SECTION else archive.read(entry))
    assert main(['verify-hwpx', str(bad), '--source-docx', str(src), FLAG, '--json']) == 1


@pytest.mark.parametrize('change', ['degree', 'bar', 'hide'])
def test_anchored_equation_edit(prepared, tmp_path, change):
    _, tpl, word = prepared
    mod, out, back = [tmp_path / n for n in ('mod.docx', 'result.hwpx', 'back.docx')]
    doc = read(word, MAIN)
    assert next(doc.iter(M+'degHide')).get(M+'val') == '0'
    assert next(doc.iter(M+'type')).get(M+'val') == 'noBar'
    if change == 'degree':
        next(doc.iter(M+'deg')).find('.//'+M+'t').text = '4'
    elif change == 'bar':
        next(doc.iter(M+'type')).set(M+'val', 'bar')
    else:
        next(doc.iter(M+'degHide')).set(M+'val', '1')
    save(word, doc, mod)
    hashes = [sha256(p.read_bytes()).digest() for p in (tpl, mod)]
    args = ['roundtrip', mod, '--template', tpl, '-o', out]
    invoke(*args, '--editable-equations', success=False)
    assert not out.exists()
    result = invoke(*args, FLAG, success=change != 'hide')
    if change == 'hide':
        assert result['unapplied'][0]['reason'] == 'EQUATION_NOT_APPLIED'
        assert not out.exists()
    else:
        invoke('convert', out, '-o', back)
        assert [structure(n) for n in read(back, MAIN).iter(M+'oMath')] == [
            structure(n) for n in doc.iter(M+'oMath')]
    assert hashes == [sha256(p.read_bytes()).digest() for p in (tpl, mod)]
