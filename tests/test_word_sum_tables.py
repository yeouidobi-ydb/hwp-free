"""Labeled and multi-table SUM bindings across sequential Word edits."""
from hashlib import sha256

from docx import Document
import pytest
from test_word_sum import W, cli, field
from test_word_sum_bindings import FLAG, edit, fields, read


def project_tables(folder, kind, formula='=SUM(ABOVE)'):
    doc = Document()
    for idx in range(2 if kind in ('multiple', 'extra', 'text') else 1):
        if idx:
            doc.add_paragraph('다른 표')
            if kind in ('extra', 'text'):
                doc.add_table(1, 1).cell(0, 0).text = '5' if kind == 'extra' else 'extra'
                break
        table = doc.add_table(3, 2)
        labels = ['인건비', '재료비', '합계']
        if kind == 'mixed':
            labels[1] = '2'
        for i, label in enumerate(labels):
            table.cell(i, 0).text = label
        table.cell(0, 1).text = '100'
        table.cell(1, 1).text = '200'
        field(table.cell(2, 1).paragraphs[0]._p, formula if not idx else '=SUM(B1:B2)')
    src, tpl = folder/'source.docx', folder/'form.hwpx'
    doc.save(src)
    original = sha256(src.read_bytes()).digest()
    result = cli('docx-to-hwpx', src, '-o', tpl, FLAG, '--verify')
    assert sha256(src.read_bytes()).digest() == original
    static = kind in ('mixed', 'text')
    assert any(d.get('code') == 'SUM_STATIC_ONLY' for d in result['warnings']) == static
    sums = [d for d in result['warnings'] if d.get('code') == 'SUM_RECALCULATED']
    assert len(sums) == (2 if kind == 'multiple' else 1)
    assert all(d['word_sum_preserved'] != static for d in sums)
    cli('verify-hwpx', tpl, '--source-docx', src, FLAG)
    return tpl


def set_amount(root, value, col=1, table=0):
    tc = list(list(root.iter(W+'tbl'))[table].iter(W+'tc'))[col]
    next(tc.iter(W+'t')).text = value


@pytest.mark.parametrize('kind,formula', [
    ('label', '=SUM(ABOVE)'), ('label', '=SUM(B1:B2)'),
    ('multiple', '=SUM(ABOVE)'), ('extra', '=SUM(ABOVE)')])
def test_labeled_totals_reopen_twice(tmp_path, kind, formula):
    tpl = project_tables(tmp_path, kind, formula)
    expected = [formula] + (['=SUM(B1:B2)'] if kind == 'multiple' else [])
    for i in range(3):
        prep = tmp_path/f'p{i}.docx'
        cli('convert', tpl, '-o', prep, '--roundtrip-anchors', FLAG, '--verify')
        assert fields(prep) == expected
        rows = [[''.join(tc.itertext(W+'t')) for tc in t.iter(W+'tc')] for t in read(prep).iter(W+'tbl')]
        assert rows[0] == ['인건비', '700' if i else '100', '재료비', '200', '합계', '900' if i else '300']
        if kind == 'multiple':
            assert rows[1] == ['인건비', '-50' if i == 2 else '100', '재료비', '200', '합계', '150' if i == 2 else '300']
        if kind == 'extra':
            assert rows[1] == ['5']
        if i == 2:
            break
        updated, new = tmp_path/f'm{i}.docx', tmp_path/f'o{i}.hwpx'
        if not i:
            edit(prep, updated, lambda r: set_amount(r, '700'))
        elif kind == 'multiple':
            edit(prep, updated, lambda r: set_amount(r, '-50', table=1))
        else:
            updated = prep
        before = [sha256(f.read_bytes()).digest() for f in (tpl, updated)]
        cli('roundtrip', updated, '-o', new, '--template', tpl, FLAG, '--verify')
        assert before == [sha256(f.read_bytes()).digest() for f in (tpl, updated)]
        if updated == prep:
            assert new.read_bytes() == tpl.read_bytes()
        tpl = new


@pytest.mark.parametrize('case', ['swap', 'changed', 'missing', 'non_numeric'])
def test_independent_table_mapping_required(tmp_path, case):
    tpl = project_tables(tmp_path, 'multiple')
    prep, mod, out = tmp_path/'p.docx', tmp_path/'m.docx', tmp_path/'out.hwpx'
    cli('convert', tpl, '-o', prep, '--roundtrip-anchors', FLAG, '--verify')

    def change(root):
        a, b = root.iter(W+'tbl')
        if case == 'swap':
            a.addprevious(b)
        elif case == 'changed':
            next(b.iter(W+'fldSimple')).set(W+'instr', '=SUM(ABOVE)')
        elif case == 'missing':
            b.getparent().remove(b)
        else:
            set_amount(root, 'unknown', table=1)
    edit(prep, mod, change)
    out.write_bytes(b'prior')
    report = cli('roundtrip', mod, '-o', out, '--template', tpl, '--allow-partial',
                 '--overwrite', FLAG, '--verify', ok=False)
    assert report['unapplied'][0]['reason'] == 'SUM_BINDING_UNSAFE'
    assert out.read_bytes() == b'prior'


@pytest.mark.parametrize('kind', ['mixed', 'text'])
@pytest.mark.parametrize('flags', [(), (FLAG,)])
def test_static_total_prevents_stale_number_only(tmp_path, kind, flags):
    tpl = project_tables(tmp_path, kind)
    prep, mod, out = tmp_path/'p.docx', tmp_path/'m.docx', tmp_path/'out.hwpx'
    report = cli('convert', tpl, '-o', prep, '--roundtrip-anchors', *flags, '--verify')
    assert not fields(prep)
    if flags:
        assert any(d.get('code') == 'SUM_STATIC_ONLY' for d in report['issues'])
    edit(prep, mod, lambda root: set_amount(root, '700'))
    result = cli('roundtrip', mod, '-o', out, '--template', tpl, '--allow-partial', *flags, '--verify', ok=False)
    assert result['unapplied'][0]['reason'] == 'SUM_STATIC_EDIT_UNSAFE'
    assert not out.exists()
    edit(prep, mod, lambda root: set_amount(root, '기타비', col=0))
    cli('roundtrip', mod, '-o', out, '--template', tpl, *flags, '--verify')


@pytest.mark.parametrize('cache', ['99', '300'])
@pytest.mark.parametrize('flags', [(), (FLAG,)])
def test_unrecalculated_merged_sum_rejects_only_later_table_changes(tmp_path, cache, flags):
    src, tpl, prep, mod, out = [tmp_path/n for n in ('s.docx', 'a.hwpx', 'p.docx', 'm.docx', 'out.hwpx')]
    doc = Document()
    doc.add_paragraph('본문 100')
    table = doc.add_table(3, 2)
    table.cell(0, 0).merge(table.cell(1, 0)).text = '운영비'
    table.cell(2, 0).text = '합계'
    table.cell(0, 1).text = '100'
    table.cell(1, 1).text = '200'
    f = field(table.cell(2, 1).paragraphs[0]._p, '=SUM(ABOVE)')
    next(f.iter(W+'t')).text = cache
    doc.save(src)
    report = cli('docx-to-hwpx', src, '-o', tpl, FLAG, '--verify')
    skipped, = [d for d in report['warnings'] if d.get('code') == 'SUM_NOT_RECALCULATED']
    assert skipped['reason'] == 'ambiguous_grid'
    assert any(d.get('code') == 'SUM_STATIC_ONLY' for d in report['warnings'])
    cli('convert', tpl, '-o', prep, '--roundtrip-anchors', *flags, '--verify')
    assert not fields(prep)
    assert [''.join(tc.itertext(W+'t')) for tc in read(prep).iter(W+'tc')][1::2] == ['100', '200', cache]
    cli('roundtrip', prep, '-o', out, '--template', tpl, *flags, '--verify')
    assert tpl.read_bytes() == out.read_bytes()
    edit(prep, mod, lambda root: setattr(next(root.iter(W+'t')), 'text', '본문 700'))
    cli('roundtrip', mod, '-o', out, '--template', tpl, '--overwrite', *flags, '--verify')
    before = out.read_bytes()
    assert before != tpl.read_bytes()
    edit(prep, mod, lambda root: set_amount(root, '700'))
    report = cli('roundtrip', mod, '-o', out, '--template', tpl, '--allow-partial',
                 '--overwrite', *flags, '--verify', ok=False)
    assert report['unapplied'][0]['reason'] == 'SUM_STATIC_EDIT_UNSAFE'
    assert out.read_bytes() == before
