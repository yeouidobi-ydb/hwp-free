"""A plain numeric grid can safely carry a bounded SUM descriptor across saves."""
from hashlib import sha256
from zipfile import ZipFile
import json

from lxml import etree as ET
import pytest

from test_word_sum import W, cli, make, last
from test_comment_threads import replace
from hwp_docx_ai.word_sum_bindings import SIDE, HPF, OPF, MARK

MAIN = 'word/document.xml'
FLAG = '--recalculate-sum'


def read(path):
    with ZipFile(path) as z:
        return ET.fromstring(z.read(MAIN))


def fields(path):
    return [f.get(W+'instr') for f in read(path).iter(W+'fldSimple')]


def edit(prep, dest, mutate):
    def apply(data):
        root = ET.fromstring(data)
        mutate(root)
        return ET.tostring(root)
    replace(prep, dest, MAIN, apply)


def project(tmp_path, formula='=SUM(ABOVE)'):
    seed, tpl, prep = (tmp_path/name for name in ('seed.docx', 't.hwpx', 'p.docx'))
    doc, _, _ = make(formula)
    doc.add_paragraph('unrelated')
    doc.save(seed)
    out = cli('docx-to-hwpx', seed, '-o', tpl, FLAG, '--verify')
    assert out['warnings'][0]['word_sum_preserved']
    cli('convert', tpl, '-o', prep, '--roundtrip-anchors', '--verify', FLAG)
    return seed, tpl, prep


@pytest.mark.parametrize('formula,canonical,cell,total', [
    (' = sum(above) ', '=SUM(ABOVE)', 2, '0.9'),
    ('=SUM(LEFT)', '=SUM(LEFT)', 6, '35.2'),
    (r'=SUM(A1 : B2) \# "#,##0.00"', r'=SUM(A1:B2) \# "#,##0.00"', 0, '0.75'),
])
def test_restore_recalculate_and_reopen(tmp_path, formula, canonical, cell, total):
    src, tpl, prep = project(tmp_path, formula)
    assert fields(prep) == [canonical]
    mod, out, back = [tmp_path/f for f in ('mod.docx', 'out.hwpx', 'back.docx')]
    edit(prep, mod, lambda root: setattr(next(list(root.iter(W+'tc'))[cell].iter(W+'t')), 'text', '0.7'))
    before = [sha256(f.read_bytes()).digest() for f in (src, tpl, prep, mod)]
    cli('roundtrip', mod, '--template', tpl, '-o', out, '--verify', FLAG)
    assert last(out) == total
    cli('convert', out, '-o', back, '--verify', FLAG)
    assert fields(back) == [canonical]
    assert ''.join(next(read(back).iter(W+'fldSimple')).itertext(W+'t')) == total
    assert before == [sha256(f.read_bytes()).digest() for f in (src, tpl, prep, mod)]


@pytest.mark.parametrize('case', ['missing', 'unknown', 'scope', 'order', 'operand', 'locked'])
def test_changed_sum_refused_even_when_partial(tmp_path, case):
    _, tpl, prep = project(tmp_path)
    mod, out = tmp_path/'edit.docx', tmp_path/'out.hwpx'

    def change(doc):
        field = next(doc.iter(W+'fldSimple'))
        if case == 'missing':
            field.addprevious(field[0])
            field.getparent().remove(field)
        elif case == 'unknown':
            field.set(W+'instr', 'PAGE')
        elif case == 'scope':
            field.set(W+'instr', '=SUM(LEFT)')
        elif case == 'order':
            a, b, _ = doc.iter(W+'tr')
            a.addprevious(b)
        elif case == 'operand':
            next(list(doc.iter(W+'tc'))[2].iter(W+'t')).text = 'err'
        else:
            field.set(W+'fldLock', '1')
    edit(prep, mod, change)
    out.write_bytes(b'old')
    result = cli('roundtrip', mod, '--template', tpl, '-o', out, '--overwrite', '--allow-partial', FLAG, ok=False)
    assert result['unapplied'][0]['reason'] == 'SUM_BINDING_UNSAFE'
    assert out.read_bytes() == b'old'


@pytest.mark.parametrize('case', ['unrelated', 'unchanged', 'stale'])
def test_plain_export_never_recreates_a_field_or_publishes_stale_sum(tmp_path, case):
    _, tpl, _ = project(tmp_path)
    plain, mod, out = [tmp_path/f for f in ('plain.docx', 'edit.docx', 'out.hwpx')]
    cli('convert', tpl, '-o', plain, '--roundtrip-anchors', '--verify')
    assert fields(plain) == []

    def change(doc):
        if case == 'unrelated':
            list(doc.iter(W+'t'))[-1].text = 'edited'
        if case == 'stale':
            next(list(doc.iter(W+'tc'))[2].iter(W+'t')).text = '99'
    edit(plain, mod, change)
    cli('roundtrip', mod, '--template', tpl, '-o', out, '--verify', ok=case != 'stale')
    assert out.exists() == (case != 'stale')
    if case == 'unchanged':
        assert out.read_bytes() == tpl.read_bytes()


@pytest.mark.parametrize('case', ['lost', 'tamper', 'marker', 'command', 'document'])
def test_stale_metadata_never_generates_a_field(tmp_path, case):
    src, tpl, _ = project(tmp_path)
    bad, prep, out = [tmp_path/f for f in ('bad.hwpx', 'b.docx', 'out.hwpx')]
    with ZipFile(tpl) as z:
        payload = json.loads(z.read(SIDE))
    if case == 'document':
        other = tmp_path/'other.hwpx'
        doc, _, _ = make('=SUM(ABOVE)')
        doc.add_paragraph('another source')
        doc.save(tmp_path/'other.docx')
        cli('docx-to-hwpx', tmp_path/'other.docx', '-o', other, FLAG)
        with ZipFile(other) as z:
            payload = json.loads(z.read(SIDE))
    if case in ('command', 'tamper'):
        payload[0][0][2] = 'ABOVE) PAGE (' if case == 'command' else 'LEFT'
    marked = tmp_path/'marked.hwpx'
    replace(tpl, marked, SIDE, lambda _: None if case == 'lost' else json.dumps(payload, separators=(',', ':')).encode())

    def remark(body):
        header = ET.fromstring(body)
        meta = header.find(f"{OPF}metadata/{OPF}meta[@name='{MARK}']")
        if case == 'marker':
            meta.text = '0' * 64
        if case == 'command':
            # Even a rewritten checksum is not permission to emit arbitrary fields.
            meta.text = sha256(json.dumps(payload[:2], separators=(',', ':')).encode()).hexdigest()
        return ET.tostring(header)
    replace(marked, bad, HPF, remark)
    cli('verify-hwpx', bad, '--source-docx', src, FLAG, ok=False)
    report = cli('convert', bad, '-o', prep, '--roundtrip-anchors', FLAG, '--verify')
    assert fields(prep) == []
    assert any(x['code'] == 'SUM_BINDING_IGNORED' for x in report['issues'])
    cli('roundtrip', prep, '--template', bad, '-o', out, FLAG, ok=False)
    assert not out.exists()


@pytest.mark.parametrize('case', ['paragraph', 'comment', 'hyperlink', 'label', 'many'])
def test_unrelated_complex_cell_keeps_static_recalculation(tmp_path, case):
    src, out = tmp_path/'a.docx', tmp_path/'out.hwpx'
    doc, table, _ = make('=SUM(ABOVE)')
    tc = table.cell(0, 0)
    if case == 'paragraph':
        tc.add_paragraph('extra')
    elif case == 'comment':
        doc.add_comment(tc.paragraphs[0].runs[0], 'unrelated', 'tester')
    elif case == 'hyperlink':
        p = tc.paragraphs[0]._p
        node = ET.SubElement(p, W+'hyperlink', {W+'anchor': 'E'})
        node.append(p.find(W+'r'))
    elif case == 'label':
        tc.text = 'price'
    else:
        doc.add_table(1, 1).cell(0, 0).text = 'extra'
    doc.save(src)
    result = cli('docx-to-hwpx', src, '-o', out, FLAG, '--verify')
    assert not next(x for x in result['warnings'] if x.get('code') == 'SUM_RECALCULATED')['word_sum_preserved']
    with ZipFile(out) as z:
        assert SIDE not in z.namelist()
        root = ET.fromstring(z.read('Contents/section0.xml'))
        assert ''.join(list(root.iter('{*}tc'))[8].itertext('{*}t')) == '0.3'
