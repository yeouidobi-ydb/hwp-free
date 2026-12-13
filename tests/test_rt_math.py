"""A prepared form permits only representable, in-place equation edits."""
from copy import deepcopy
from hashlib import sha256
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

from test_editable_math import M, formula, frac, run, docx_to_hwpx
from test_rt_row_objects import invoke
from hwp_docx_ai.hwpx_roundtrip import roundtrip

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MAIN = 'word/document.xml'
SECTION = 'Contents/section0.xml'


def read(path, name):
    with ZipFile(path) as z:
        return ET.fromstring(z.read(name))


def save(base, root, edited):
    with ZipFile(base) as src, ZipFile(edited, 'w') as dst:
        for entry in src.infolist():
            dst.writestr(entry, ET.tostring(root) if entry.filename == MAIN else src.read(entry))


@pytest.fixture
def form(tmp_path):
    seed, tpl, prepared, edit, out = [tmp_path / n for n in ('s.docx', 't.hwpx', 'p.docx', 'e.docx', 'out.hwpx')]
    d = Document()
    d.add_paragraph('100')
    p = d.add_paragraph('prefix')
    p._p.append(formula(run('a+b')))
    p.add_run('end')
    table = d.add_table(1, 2)
    for i, c in enumerate(table.rows[0].cells):
        c.text = 'equal'
        c.paragraphs[0]._p.append(formula(frac(run(str(i+1)), run('3'))))
    d.save(seed)
    assert docx_to_hwpx(seed, tpl, editable_equations=True)['ok']
    invoke('convert', tpl, '-o', prepared, '--roundtrip-anchors')
    return tpl, prepared, edit, out


@pytest.mark.parametrize('enabled', [False, True])
def test_unmodified_preserves_template(form, enabled):
    tpl, prepared, _, out = form
    assert roundtrip(prepared, tpl, out, editable_equations=enabled)['ok']
    assert tpl.read_bytes() == out.read_bytes()


@pytest.mark.parametrize('ordinary', ['none', 'prefix', 'before', 'after'])
@pytest.mark.parametrize('enabled', [False, True])
def test_position_follows_the_anchored_paragraph(form, ordinary, enabled):
    tpl, prepared, edit, out = form
    doc = read(prepared, MAIN)
    first, left, right = doc.iter(M + 'oMath')
    para = first.getparent()
    if ordinary == 'prefix':
        next(para.iter(W + 't')).text = 'longerprefix'
    elif ordinary in ('before', 'after'):
        new = ET.Element(W + 'p')
        ET.SubElement(ET.SubElement(new, W + 'r'), W + 't').text = 'extra'
        (para.addprevious if ordinary == 'before' else para.addnext)(new)
    if enabled:
        list(first.iter(M + 't'))[1].text = '-'
        next(right.iter(M + 't')).text = '75'
    save(prepared, doc, edit)
    hashes = [sha256(p.read_bytes()).digest() for p in (tpl, edit)]
    report = roundtrip(edit, tpl, out, editable_equations=enabled)
    assert report['ok'], report
    assert report['changes'].get('equations', 0) == (2 if enabled else 0)
    assert any(x['code'] == 'EQUATION_LAYOUT_UNVERIFIED' for x in report['warnings']) == enabled
    data = read(out, SECTION)
    scripts = [n.text for n in data.iter('{*}script')]
    assert scripts == ['a-b' if enabled else 'a+b', '{1} OVER {3}', '{75} OVER {3}' if enabled else '{2} OVER {3}']
    if ordinary in ('before', 'after'):
        inserted, = [p for p in data.iter('{*}p') if ''.join(p.itertext('{*}t')) == 'extra']
        assert inserted.find('.//{*}equation') is None
    assert hashes == [sha256(p.read_bytes()).digest() for p in (tpl, edit)]


@pytest.mark.parametrize('issue', ['shift', 'delete', 'clone', 'swap', 'noBar', 'other-cell', 'disabled'])
@pytest.mark.parametrize('partial', [False, True])
def test_unsupported_equation_rejected_before_publication(form, issue, partial):
    tpl, prepared, edit, out = form
    doc = read(prepared, MAIN)
    first, left, right = doc.iter(M + 'oMath')
    if issue == 'shift':
        first.getparent().append(first)
    elif issue == 'delete':
        left.getparent().remove(left)
    elif issue == 'clone':
        left.addnext(deepcopy(left))
    elif issue == 'swap':
        a, b = next(left.iter(M + 't')), next(right.iter(M + 't'))
        a.text, b.text = b.text, a.text
    elif issue == 'other-cell':
        right.addnext(left)
    elif issue == 'noBar':
        props = ET.Element(M + 'fPr')
        ET.SubElement(props, M + 'type', {M + 'val': 'noBar'})
        left.find(M + 'f').insert(0, props)
    else:
        list(first.iter(M + 't'))[1].text = '-'
    save(prepared, doc, edit)
    out.write_bytes(b'old')
    report = roundtrip(edit, tpl, out, overwrite=True, editable_equations=issue != 'disabled', allow_partial=partial)
    assert not report['ok'] and report['unapplied'][0]['reason'] == 'EQUATION_NOT_APPLIED'
    assert out.read_bytes() == b'old'


@pytest.mark.parametrize('issue', [None, 'num', 'den', 'noBar', 'move', 'box', 'revision', 'hidden'])
def test_word_default_fraction_font(form, issue):
    from hwp_docx_ai.verifier import verify

    tpl, prepared, edit, out = form
    doc = read(prepared, MAIN)
    _, left, _ = doc.iter(M + 'oMath')
    for node in list(left.iter(M + 'f', M + 'box', M + 'r')):
        props = ET.Element(W + 'rPr')
        ET.SubElement(props, W + 'rFonts', {W + 'ascii': 'Cambria Math', W + 'hAnsi': 'Cambria Math'})
        if node.tag == M + 'r':
            node.insert(0, props)
        else:
            control = ET.Element(node.tag + 'Pr')
            ET.SubElement(control, M + 'ctrlPr').append(props)
            node.insert(0, control)
    if issue in ('num', 'den'):
        next(left.find('.//' + M + issue).iter(M + 't')).text = '7'
    elif issue == 'noBar':
        next(left.iter(M + 'fPr')).insert(0, ET.Element(M + 'type', {M + 'val': 'noBar'}))
    elif issue == 'move':
        next(left.getparent().iter(W + 'r')).addprevious(left)
    elif issue == 'box':
        next(left.iter(M + 'boxPr')).insert(0, ET.Element(M + 'opEmu'))
    elif issue == 'revision':
        ET.SubElement(next(left.iter(M + 'ctrlPr')), W + 'del')
    elif issue == 'hidden':
        ET.SubElement(left.find('.//' + M + 'r/' + W + 'rPr'), W + 'vanish')
    save(prepared, doc, edit)
    report = verify(edit, tpl)
    result = roundtrip(edit, tpl, out)
    if issue is None:
        assert report['ok'] and result['ok']
        assert out.read_bytes() == tpl.read_bytes()
    else:
        assert not report['checks']['equation_positions']
        assert report['checks']['equation_structures'] == (issue == 'move')
        assert not result['ok'] and not out.exists()
        if issue == 'revision':
            assert result['error_code'] == 'TRACKED_CHANGES_PRESENT'
        else:
            assert result['unapplied'][0]['reason'] == 'EQUATION_NOT_APPLIED'
