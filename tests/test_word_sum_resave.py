"""Recreate Word's whole-field bookmark relocation without Office metadata."""
from hashlib import sha256

from lxml import etree as ET
import pytest

from test_word_sum import W, cli, last
from test_word_sum_bindings import FLAG, edit, fields
from test_word_sum_tables import project_tables, set_amount


def resave(root, case):
    field = next(root.iter(W+'fldSimple'))
    p = field.getparent()
    cell = p.getparent()
    start = p.find(W+'bookmarkStart')
    end = p.find(W+'bookmarkEnd')
    cell.addprevious(start)
    for key in ('begin', 'instrText', 'separate', 'result', 'end'):
        if key == 'result':
            field.addprevious(field[0])
            continue
        run = ET.Element(W+'r')
        field.addprevious(run)
        if key == 'instrText':
            ET.SubElement(run, W+key).text = field.get(W+'instr')
        else:
            ET.SubElement(run, W+'fldChar', {W+'fldCharType': key})
    p.remove(field)
    if case != 'unchanged':
        set_amount(root, '700')
    if case == 'operand_missing':
        operand = list(root.iter(W+'tc'))[1].find(W+'p')
        for tag in ('bookmarkStart', 'bookmarkEnd'):
            operand.remove(operand.find(W+tag))
    elif case == 'wrong_cell':
        cell.getparent().find(W+'tc').addprevious(start)
    elif case == 'wrong_end':
        end.set(W+'id', '999')
    elif case == 'partial':
        p.find(W+'r').addnext(end)
    elif case == 'duplicate':
        cell.addnext(ET.Element(W+'bookmarkEnd', dict(end.attrib)))
    elif case == 'renamed':
        start.set(W+'name', 'DbOther')
    elif case == 'modified':
        next(p.iter(W+'instrText')).text = '=SUM(LEFT)'


@pytest.mark.parametrize('case', [
    'unchanged', 'amount', 'operand_missing', 'wrong_cell', 'wrong_end',
    'partial', 'duplicate', 'renamed', 'modified'])
def test_word_resaved_sum(tmp_path, case):
    template = project_tables(tmp_path, 'label')
    prep, mod, out, back = [tmp_path/n for n in ('p.docx', 'm.docx', 'out.hwpx', 'b.docx')]
    cli('convert', template, '-o', prep, '--roundtrip-anchors', FLAG, '--verify')
    edit(prep, mod, lambda root: resave(root, case))
    before = [sha256(f.read_bytes()).digest() for f in (template, prep, mod)]
    args = ['roundtrip', mod, '--template', template, '-o', out, FLAG, '--verify']
    if case in ('unchanged', 'amount'):
        cli(*args)
        assert last(out) == ('300' if case == 'unchanged' else '900')
        if case == 'unchanged':
            assert out.read_bytes() == template.read_bytes()
        cli('convert', out, '-o', back, FLAG, '--verify')
        assert fields(back) == ['=SUM(ABOVE)']
    else:
        out.write_bytes(b'prior')
        result = cli(*args, '--overwrite', '--allow-partial', ok=False)
        assert result['unapplied'][0]['reason'] == 'SUM_BINDING_UNSAFE'
        assert out.read_bytes() == b'prior'
    assert before == [sha256(f.read_bytes()).digest() for f in (template, prep, mod)]
