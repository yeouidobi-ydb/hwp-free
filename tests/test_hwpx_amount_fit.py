"""Word can split the last digit of an amount in narrow fixed-width columns."""
from copy import deepcopy
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_native_hwpx_sum import MAIN, SECTION, convert_to_docx, mutate, prepare, roundtrip


def narrow_form(tmp_path, variant):
    original, _, edit, out = prepare(tmp_path)
    source, base = tmp_path / 'narrow.hwpx', tmp_path / 'narrow.docx'
    with ZipFile(original) as src, ZipFile(source, 'w') as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == SECTION:
                root = ET.fromstring(data)
                table = next(root.iter('{*}tbl'))
                table.set('rowCnt', '2')
                size = table.find('{*}sz')
                size.set('height', '4800')
                width = 8000 if variant == 'wide' else 6000
                size.set('width', str(width * 5))
                row = table.find('{*}tr')
                for cellsize in row.iter('{*}cellSz'):
                    cellsize.set('width', str(width))
                if variant == 'bad_cache':
                    next(n for n in row.iter('{*}stringParam') if n.get('name') == 'LastResult').text = '0'
                if variant == 'plain':
                    run = row[-1].find('.//{*}run')
                    for c in run.findall('{*}ctrl'):
                        run.remove(c)
                if variant in ('last_digit', 'bad_suffix', 'bad_end', 'outside'):
                    start = row[-1].find('.//{*}run')
                    tail = ET.SubElement(start.getparent(), start.tag, dict(start.attrib))
                    value = start[1]
                    value.text = '1,20'
                    ET.SubElement(tail, value.tag).text = '0'
                    for child in list(start)[2:]:
                        tail.append(child)
                    if variant == 'bad_suffix':
                        tail[-1].text = ' KRW'
                    if variant == 'bad_end':
                        tail.find('.//{*}fieldEnd').set('beginIDRef', '999')
                    if variant == 'outside':
                        tail.insert(0, tail[1])
                summary = ET.SubElement(table, row.tag)
                for i, text in enumerate(('900', '...', '', 'label', '10,000,000')):
                    cell = deepcopy(row[0])
                    addr = cell.find('{*}cellAddr')
                    addr.set('rowAddr', '1')
                    addr.set('colAddr', str(i))
                    next(cell.iter('{*}t')).text = text
                    next(cell.iter('{*}p')).set('id', str(10 + i))
                    summary.append(cell)
                data = ET.tostring(root)
            dst.writestr(info, data)
    convert_to_docx(source, base, roundtrip_anchors=True)
    return source, base, edit, out


@pytest.mark.parametrize('variant', ['amounts', 'plain', 'bad_cache', 'wide', 'last_digit', 'bad_suffix', 'outside', 'bad_end'])
def test_fit_only_narrow_verified_amount_columns(tmp_path, variant):
    src, base, _, out = narrow_form(tmp_path, variant)
    with ZipFile(base) as z:
        doc = ET.fromstring(z.read(MAIN))
        positions = [i for i, c in enumerate(doc.iter('{*}tc')) if c.find('{*}tcPr/{*}tcFitText') is not None]
    assert positions == ([1, 2, 3, 4, 6, 7, 9] if variant in ('amounts', 'last_digit') else [])
    assert roundtrip(base, src, out)['ok']
    assert out.read_bytes() == src.read_bytes()


def test_fit_does_not_authorize_table_property_changes(tmp_path):
    src, base, edit, out = narrow_form(tmp_path, 'amounts')
    with ZipFile(base) as z, ZipFile(edit, 'w') as dest:
        for info in z.infolist():
            data = z.read(info)
            if info.filename == MAIN:
                doc = ET.fromstring(data)
                mark = next(doc.iter('{*}tcFitText'))
                mark.getparent().remove(mark)
                data = ET.tostring(doc)
            dest.writestr(info, data)
    assert not roundtrip(edit, src, out)['ok']
    assert not out.exists()


def test_recalculate_after_word_fits_last_digit(tmp_path):
    src, base, edit, out = narrow_form(tmp_path, 'last_digit')
    mutate(base, edit, {1: '10,001'})
    result = roundtrip(edit, src, out, recalculate_sum=True)
    assert result['ok'], result
    with ZipFile(out) as z:
        table = next(ET.fromstring(z.read(SECTION)).iter('{*}tbl'))
        values = [n.text for n in table.find('{*}tr')[-1].iter('{*}t') if n.text]
        assert values == ['10,20', '1']
        params = {p.get('name'): p.text for p in table.iter('{*}stringParam')}
        assert params['LastResult'] == '10,201'
        assert params['Command'].endswith(';;10,201')
    reopened = tmp_path / 'reopened.docx'
    convert_to_docx(out, reopened, roundtrip_anchors=True)
    with ZipFile(reopened) as z:
        assert len(list(ET.fromstring(z.read(MAIN)).iter('{*}tcFitText'))) == 7
