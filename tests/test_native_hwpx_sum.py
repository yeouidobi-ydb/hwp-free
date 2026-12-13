"""HWPX table formulas survive a DOCX projection that only displays their cache."""
from copy import deepcopy
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section
from hwp_docx_ai.hwpx_roundtrip import roundtrip
from hwp_docx_ai.converter_hwpx import convert_to_docx
from hwp_docx_ai.verify_hwpx import verify_hwpx

SECTION = 'Contents/section0.xml'
MAIN = 'word/document.xml'


def prepare(tmp_path, *, merged=False, suffix=False):
    source, base, edit, out = [tmp_path / n for n in ('src.hwpx','base.docx','edit.docx','out.hwpx')]
    root = ET.fromstring(minimal_section())
    run = root.find('{*}p/{*}run')
    hp = '{' + ET.QName(run).namespace + '}'
    table = ET.SubElement(run, hp+'tbl', id='77', rowCnt='1', colCnt='5', borderFillIDRef='1')
    ET.SubElement(table, hp+'sz', width='40000', height='2400')
    tr = ET.SubElement(table, hp+'tr')
    for col, value in enumerate(('item','1,000','200','','1,200')):
        tc = ET.SubElement(tr, hp+'tc', borderFillIDRef='1')
        sub = ET.SubElement(tc, hp+'subList')
        p = ET.SubElement(sub, hp+'p', id=str(col+1), paraPrIDRef='0', styleIDRef='0')
        r = ET.SubElement(p, hp+'run', charPrIDRef='0')
        if col == 4:
            field = ET.SubElement(ET.SubElement(r, hp+'ctrl'), hp+'fieldBegin',
                                  id='93', fieldid='37', type='FORMULA', dirty='0', editable='0')
            params = ET.SubElement(field, hp+'parameters', cnt='5')
            ET.SubElement(params, hp+'integerParam', name='Prop').text = '8'
            for k,v in [('Command','=SUM(B?:D?)??%g,;;1,200'), ('Formula','=SUM(B?:D?)'),
                        ('ResultFormat','%g,'), ('LastResult',value)]:
                ET.SubElement(params,hp+'stringParam',name=k).text = v
        ET.SubElement(r, hp+'t').text=value
        if col == 4:
            ET.SubElement(ET.SubElement(r, hp+'ctrl'), hp+'fieldEnd', beginIDRef='93', fieldid='37')
            ET.SubElement(r, hp+'t')
        ET.SubElement(tc, hp+'cellAddr', rowAddr='0', colAddr=str(col))
        ET.SubElement(tc, hp+'cellSpan', rowSpan='1', colSpan='1')
        ET.SubElement(tc, hp+'cellSz', width='8000', height='2400')
    if merged:
        cells=tr.findall(hp+'tc')
        tr.remove(cells[3])
        cells[2].find(hp+'cellSpan').set('colSpan','2')
        cells[2].find(hp+'cellSz').set('width','16000')
    if suffix:
        r[-1].text=' KRW'
    note=ET.SubElement(root,hp+'p',id='7',paraPrIDRef='0',styleIDRef='0')
    ET.SubElement(ET.SubElement(note,hp+'run',charPrIDRef='0'),hp+'t').text='note'
    if merged or suffix:
        extra=ET.SubElement(root,hp+'p',id='8',paraPrIDRef='0',styleIDRef='0')
        other=ET.SubElement(ET.SubElement(extra,hp+'run',charPrIDRef='0'),hp+'tbl',
                            id='78', rowCnt='1',colCnt='1',borderFillIDRef='1')
        ET.SubElement(other,hp+'sz',width='8000',height='2400')
        other_cell=deepcopy(tr.find(hp+'tc'))
        other_cell.find('.//'+hp+'t').text='label'
        ET.SubElement(other,hp+'tr').append(other_cell)
    pkg=HWPXPackage()
    pkg.register_section(ET.tostring(root),index=0)
    pkg.publish(source,verify=verify_hwpx)
    convert_to_docx(source,base,roundtrip_anchors=True)
    return source,base,edit,out


def mutate(base,edit,changes):
    with ZipFile(base) as src, ZipFile(edit,'w') as dst:
        for entry in src.infolist():
            data=src.read(entry)
            if entry.filename==MAIN:
                root=ET.fromstring(data)
                cells=list(root.iter('{*}tc'))
                for col,value in changes.items():
                    if col=='body':
                        next(t for t in root.iter('{*}t') if t.text=='note').text=value
                    else:
                        next(cells[col].iter('{*}t')).text=value
                data=ET.tostring(root)
            dst.writestr(entry,data)


@pytest.mark.parametrize('changes,recalc',[
    ({1:'2,000'},False), ({4:'2,200'},False), ({4:'2,200'},True),
    ({1:'2,000',4:'2,201'},True), ({1:'1,2'},True), ({2:'unknown'},True)])
def test_refuse_unverified_native_sum(tmp_path, changes, recalc):
    source,base,edit,out=prepare(tmp_path)
    mutate(base,edit,changes)
    out.write_bytes(b'prior')
    report=roundtrip(edit,source,out,recalculate_sum=recalc,allow_partial=True,overwrite=True)
    assert not report['ok'] and report['unapplied'][0]['reason']=='HWPX_SUM_EDIT_UNSAFE'
    assert out.read_bytes()==b'prior'


@pytest.mark.parametrize('changes,total',[
    ({1:'2,000'}, '2,200'), ({2:'-150',3:'30'}, '880'), ({1:'500',4:'700'}, '700')])
def test_refresh_native_sum_caches(tmp_path, changes, total):
    source,base,edit,out=prepare(tmp_path)
    mutate(base,edit,changes)
    original=source.read_bytes(),edit.read_bytes()
    result=roundtrip(edit,source,out,recalculate_sum=True)
    assert result['ok'],result
    assert any(w['code']=='HWPX_SUM_RECALCULATED' for w in result['warnings'])
    with ZipFile(out) as z:
        root=ET.fromstring(z.read(SECTION))
        cell=list(root.iter('{*}tc'))[-1]
        params={p.get('name'):p.text for p in cell.iter('{*}stringParam')}
        assert params=={'Command':'=SUM(B?:D?)??%g,;;'+total,'Formula':'=SUM(B?:D?)',
                        'LastResult':total,'ResultFormat':'%g,'}
        assert ''.join(cell.itertext('{*}t'))==total
    reopened=tmp_path/'reopened.docx'
    convert_to_docx(out,reopened)
    with ZipFile(reopened) as z:
        row=next(ET.fromstring(z.read(MAIN)).iter('{*}tr'))
        assert ''.join(row[-1].itertext('{*}t'))==total
    assert original==(source.read_bytes(),edit.read_bytes())


def test_unrelated_edit_preserves_native_sum(tmp_path):
    source,base,edit,out=prepare(tmp_path)
    assert roundtrip(base,source,out)['ok']
    assert out.read_bytes()==source.read_bytes()
    mutate(base,edit,{0:'other'})
    assert roundtrip(edit,source,out,overwrite=True)['ok']
    with ZipFile(out) as z:
        root=ET.fromstring(z.read(SECTION))
        assert [''.join(c.itertext('{*}t')) for c in root.iter('{*}tc')]==['other','1,000','200','','1,200']


@pytest.mark.parametrize('case',['merged','suffix'])
def test_ambiguous_range_only_blocks_affected_edits(tmp_path,case):
    source,base,edit,out=prepare(tmp_path,**{case:True})
    mutate(base,edit,{'body':'another note',-1:'different label'})
    report=roundtrip(edit,source,out,recalculate_sum=True)
    assert report['ok'],report
    with ZipFile(out) as z:
        assert b'another note' in z.read(SECTION) and b'different label' in z.read(SECTION)
    original=out.read_bytes()
    mutate(base,edit,{1:'3,000'})
    report=roundtrip(edit,source,out,recalculate_sum=True,overwrite=True)
    assert not report['ok'] and report['unapplied'][0]['reason']=='HWPX_SUM_EDIT_UNSAFE'
    assert original==out.read_bytes()
