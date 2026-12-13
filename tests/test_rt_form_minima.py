"""Word minimum heights survive a second one-page form fit."""
import json
from zipfile import ZipFile

from lxml import etree as ET
import pytest

import test_rt_merged_rows as rows
from test_rt_merged_rows import w
from hwp_docx_ai.row_height_bindings import SIDE


def _height(row):
    return row.find(w('trPr') + '/' + w('trHeight'))


@pytest.mark.parametrize('rule', ['atLeast', 'exact', 'copied'])
def test_inserted_form_minimum(tmp_path, rule):
    case = rows.MergedRows()
    case.folder = tmp_path
    source = tmp_path / 'source.hwpx'
    case.template = tmp_path / 'form.hwpx'
    layout = [(r, c, 1, text) for r, pair in enumerate([('M0', '동의서'), ('A', 'B'), ('C', 'D')])
              for c, text in enumerate(pair)]
    rows.merged_template(source, layout=layout, heights=[3295, 32000, 27000])
    section = 'Contents/section0.xml'
    with ZipFile(source) as src, ZipFile(case.template, 'w') as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == section:
                root = ET.fromstring(data)
                root.remove(root[-1])  # the form ends this section
                data = ET.tostring(root)
            dst.writestr(name, data)

    def convert(path):
        docx = path.with_suffix('.docx')
        code, report = case.invoke('convert', path, '--roundtrip-anchors', '--verify', '-o', docx)
        assert code == 0, report
        with ZipFile(docx) as z:
            case.parts = {name: z.read(name) for name in z.namelist()}
        return list(ET.fromstring(case.parts[rows.MAIN]).iter(w('tr')))

    original = convert(case.template)
    assert _height(original[0]).get(w('val')) == '580'

    def insert(tbl):
        top = case.rows(tbl)[0]
        new = case.new_row(top, ['신규', '항목'])
        if rule != 'copied':
            _height(new).set(w('val'), '700')
            _height(new).set(w('hRule'), rule)
        top.addnext(new)

    report = case.edit(insert)
    assert report['ok'], report
    assert ('ROW_HEIGHT_RULE_NOT_PRESERVED' in {x['code'] for x in report['warnings']}) == (rule == 'exact')
    assert report['path'] == 'strict'
    if rule == 'copied':
        assert case.height('신규') == 3295
        assert _height(convert(case.out)[1]).get(w('val')) == '580'
        with ZipFile(case.out) as z:
            assert SIDE not in z.namelist()
        return
    assert case.height('신규') == 3500
    output = convert(case.out)
    assert _height(output[1]).get(w('val')) == '700'
    assert _height(output[1]).get(w('hRule')) == 'atLeast'
    assert [_height(x).attrib for x in output[:1] + output[2:]] == [_height(x).attrib for x in original]

    # A later verified text edit rebinds the same row to the updated section.
    case.template = tmp_path / 'resave.hwpx'
    case.out.rename(case.template)

    def edit_text(tbl):
        next(t for t in tbl.iter(w('t')) if t.text == '신규').text = '수정'

    assert case.edit(edit_text)['ok']
    case.out = case.out.rename(tmp_path / 'updated.hwpx')
    assert _height(convert(case.out)[1]).get(w('val')) == '700'

    for kind in ['duplicate', 'stale', 'wrong_height', 'wrong_row', 'missing']:
        path = tmp_path / (kind + '.hwpx')
        with ZipFile(case.out) as src, ZipFile(path, 'w') as dst:
            for name in src.namelist():
                data = src.read(name)
                if name == SIDE:
                    records = json.loads(data)
                    if kind == 'duplicate':
                        records *= 2
                    if kind == 'wrong_height':
                        records[0][-1] = '4000'
                    if kind == 'wrong_row':
                        records[0][-2] = 0
                    if kind == 'missing':
                        continue
                    data = json.dumps(records)
                if kind == 'stale' and name == section:
                    data += b'\n'
                dst.writestr(name, data)
        assert _height(convert(path)[1]).get(w('val')) == '616'
