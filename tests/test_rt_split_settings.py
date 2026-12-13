"""An inserted section break must not hide unsupported Word page settings."""
from copy import deepcopy
from zipfile import ZipFile

from lxml import etree as ET
import pytest

import test_docx_to_hwpx as cli
from test_rt_sections import section, w, hp
from hwp_docx_ai.hwpx_rt_sections import split_setting_changes


def test_compare_only_unwritten_section_settings():
    original = ET.Element(w('sectPr'))
    ET.SubElement(original, w('pgNumType'), {w('fmt'): 'upperRoman'})
    cols = ET.SubElement(original, w('cols'), {w('sep'): '1'})
    ET.SubElement(cols, w('col'), {w('w'): '2500'})
    ET.SubElement(original, w('vAlign'), {w('val'): 'center'})
    edited = deepcopy(original)
    edited.find(w('pgNumType')).set(w('start'), '7')
    edited.find(w('cols') + '/' + w('col')).set(w('w'), '3600')
    assert not split_setting_changes(original, edited)
    edited.find(w('pgNumType')).set(w('fmt'), 'decimal')
    edited.find(w('cols')).set(w('sep'), 'off')
    edited.remove(edited.find(w('vAlign')))
    assert split_setting_changes(original, edited) == ['cols', 'pgNumType', 'vAlign']


@pytest.mark.parametrize('index', [0, 1])
@pytest.mark.parametrize('setting', ['cols', 'pgNumType', 'vAlign', 'rtlGutter', 'lnNumType', 'docGrid', 'default'])
def test_split_setting_report(tmp_path, index, setting):
    template, prepared, edited, output = [tmp_path / n for n in
                                          ('form.hwpx', 'prepared.docx', 'edit.docx', 'saved.hwpx')]
    source = section(['앞', '뒤'])
    pkg = cli.HWPXPackage()
    pkg.register_section(ET.tostring(source), index=0)
    pkg.publish(template, verify=cli.verify_hwpx)
    invoke = cli.AnchorFixTests().invoke
    invoke('convert', template, '--roundtrip-anchors', '-o', prepared, '--verify')

    def change(root):
        body = root.find(w('body'))
        tail = body.find(w('sectPr'))
        head = deepcopy(tail)
        body.find(w('p') + '/' + w('pPr')).append(head)
        target = (head, tail)[index]
        cols = target.find(w('cols'))
        if setting == 'cols':
            cols.set(w('num'), '2')
            cols.set(w('sep'), '1')
        elif setting == 'pgNumType':
            cols.addprevious(ET.Element(w('pgNumType'), {w('fmt'): 'upperRoman', w('start'): '7'}))
        elif setting == 'vAlign':
            ET.SubElement(target, w(setting), {w('val'): 'center'})
        elif setting == 'rtlGutter':
            ET.SubElement(target, w(setting))
        elif setting == 'lnNumType':
            cols.addprevious(ET.Element(w(setting), {w('countBy'): '1'}))
        elif setting == 'docGrid':
            ET.SubElement(target, w(setting), {w('type'): 'lines', w('linePitch'): '360'})
        else:
            cols.set(w('sep'), 'false')
            cols.addprevious(ET.Element(w('pgNumType'), {w('fmt'): 'decimal'}))
            ET.SubElement(target, w('rtlGutter'), {w('val'): 'off'})

    cli.rewrite(prepared, edited, change)
    args = ('roundtrip', edited, '--template', template, '-o', output, '--verify')
    if setting == 'default':
        assert invoke(*args)['unapplied'] == []
    else:
        refused = invoke(*args, code=1)
        assert not output.exists()
        partial = invoke(*args, '--allow-partial')
        for report in (refused, partial):
            miss, = [x for x in report['unapplied'] if x['reason'] == 'SECTION_SETTING_NOT_APPLIED']
            assert miss['where'] == f'Section {index+1}'
            assert miss['detail'] == setting
    with ZipFile(output) as z:
        target = ET.fromstring(z.read(f'Contents/section{index}.xml'))
        assert ''.join(target.itertext(hp('t'))) == ('앞', '뒤')[index]
        if setting == 'cols':
            assert target.find('.//' + hp('colPr')).get('colCount') == '2'
        if setting == 'pgNumType':
            assert target.find('.//' + hp('startNum')).get('page') == '7'
