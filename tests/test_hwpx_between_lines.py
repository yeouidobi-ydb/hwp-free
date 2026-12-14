from copy import deepcopy
from pathlib import Path
import sys
from zipfile import ZipFile

import pytest
from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.hwpx_package import HWPXPackage, _header, minimal_section, qn
from hwp_docx_ai.hwpx_xml import q
from hwp_docx_ai.converter_hwpx import Engine, convert_to_docx
from hwp_docx_ai.hwpx_roundtrip import roundtrip


def source_bytes():
    header = ET.fromstring(_header(1))
    chars = header.find('.//{*}charProperties')
    base = chars.find('{*}charPr')
    base.set('height', '1200')
    large = deepcopy(base)
    large.set('id', '1')
    large.set('height', '2000')
    chars.append(large)
    chars.set('itemCnt', str(len(chars)))
    line = header.find('.//{*}paraPr[@id="0"]/{*}lineSpacing')
    line.set('type', 'BETWEEN_LINES')
    line.set('value', '600')
    section = ET.fromstring(minimal_section())
    first = section.find('.//{*}p')
    first.find('.//{*}t').text = 'small'
    mixed = ET.SubElement(first, qn('hp', 'run'), charPrIDRef='1')
    ET.SubElement(mixed, qn('hp', 't')).text = 'large'
    for text, char in [('big', '1'), ('small2', '0')]:
        p = ET.SubElement(section, qn('hp', 'p'), id=str(len(section)), paraPrIDRef='0', styleIDRef='0')
        run = ET.SubElement(p, qn('hp', 'run'), charPrIDRef=char)
        ET.SubElement(run, qn('hp', 't')).text = text
    p = ET.SubElement(section, qn('hp', 'p'), id='99', paraPrIDRef='0', styleIDRef='0')
    ET.SubElement(ET.SubElement(p, qn('hp', 'run'), charPrIDRef='1'), qn('hp', 't'))
    p = ET.SubElement(section, qn('hp', 'p'), id='100', paraPrIDRef='0', styleIDRef='0')
    pkg = HWPXPackage()
    pkg.register_section(ET.tostring(section), index=0)
    return pkg.to_bytes(header=ET.tostring(header))


@pytest.mark.parametrize('legacy', [False, True])
def test_between_lines_and_prior_anchor_compatibility(tmp_path, monkeypatch, legacy):
    source, docx, restored = [tmp_path / n for n in ('in.hwpx', 'out.docx', 'back.hwpx')]
    source.write_bytes(source_bytes())
    real = Engine.convert
    def historical(self):
        self.legacy_layout = True
        return real(self)
    with monkeypatch.context() as patch:
        if legacy:
            patch.setattr(Engine, 'convert', historical)
        report = convert_to_docx(source, docx, roundtrip_anchors=True)
    with ZipFile(docx) as z:
        doc = ET.fromstring(z.read('word/document.xml'))
    paragraphs = doc.findall('.//'+q('w:body')+'/'+q('w:p'))
    lines = [p.find(q('w:pPr')+'/'+q('w:spacing')).get(q('w:line')) for p in paragraphs[:5]]
    assert lines == (['120'] * 5 if legacy else ['520', '520', '360', '520', '360'])
    assert any(i['code'] == 'between_lines_approximation' and i['severity'] == 'warning' for i in report['issues']) == (not legacy)
    result = roundtrip(docx, source, restored)
    assert result['ok'] and result['verification']['ok'], str(result)
    assert restored.read_bytes() == source.read_bytes()


def test_intermediate_layout_and_new_features_roundtrip(tmp_path, monkeypatch):
    import io
    from test_hwpx_form_layout import merged_package
    from hwp_docx_ai.hwpx_align import reconvert_package

    source, docx, edited, restored = [tmp_path / n for n in ('mixed.hwpx', 'mixed.docx', 'edited.docx', 'restored.hwpx')]
    data = io.BytesIO()
    with ZipFile(io.BytesIO(merged_package())) as original, ZipFile(data, 'w') as out:
        for item in original.infolist():
            value = original.read(item.filename)
            if item.filename.endswith('header.xml'):
                header = ET.fromstring(value)
                header.find('.//{*}charPr[@id="0"]').set('height', '1200')
                spacing = header.find('.//{*}paraPr[@id="0"]/{*}lineSpacing')
                spacing.set('type', 'BETWEEN_LINES')
                spacing.set('value', '600')
                value = ET.tostring(header)
            if item.filename.endswith('section0.xml'):
                section = ET.fromstring(value)
                before = ET.Element(qn('hp', 'p'), id='1000', paraPrIDRef='0', styleIDRef='0')
                ET.SubElement(ET.SubElement(before, qn('hp', 'run'), charPrIDRef='0'), qn('hp', 't')).text = 'Before edit'
                section.find('.//{*}p').addnext(before)
                table = section.find('.//{*}tbl')
                table.set('textWrap', 'SQUARE')
                table.set('textFlow', 'BOTH_SIDES')
                ET.SubElement(table, qn('hp', 'pos'), treatAsChar='0', flowWithText='1', allowOverlap='0',
                              horzRelTo='PAGE', vertRelTo='PAGE', horzAlign='LEFT', vertAlign='TOP',
                              horzOffset='5000', vertOffset='7000')
                value = ET.tostring(section)
            out.writestr(item, value)
    source.write_bytes(data.getvalue())
    real = Engine.convert
    def intermediate(self):
        self.legacy_float_spacing = True
        return real(self)
    with monkeypatch.context() as patch:
        patch.setattr(Engine, 'convert', intermediate)
        convert_to_docx(source, docx, roundtrip_anchors=True)
    with ZipFile(docx) as original, ZipFile(edited, 'w') as out:
        for item in original.infolist():
            value = original.read(item.filename)
            if item.filename == 'word/document.xml':
                root = ET.fromstring(value)
                p = next(p for p in root.iter(q('w:p')) if 'Before edit' in ''.join(p.itertext()))
                assert p.find(q('w:pPr')+'/'+q('w:spacing')).get(q('w:line')) == '120'
                assert root.find('.//'+q('w:tblpPr')) is None
                edges = [tr.find(q('w:tc')+'/'+q('w:tcPr')+'/'+q('w:tcBorders')+'/'+q('w:bottom')).get(q('w:val')) for tr in root.iter(q('w:tr'))]
                assert edges == ['single', 'single', 'double']
                for t in p.iter(q('w:t')):
                    if t.text and 'Before edit' in t.text:
                        t.text = t.text.replace('Before edit', 'After edit')
                        break
                value = ET.tostring(root)
            out.writestr(item, value)
    result = roundtrip(edited, source, restored)
    assert result['ok'] and result['verification']['ok'], str(result)
    with ZipFile(restored) as z:
        assert b'After edit' in z.read('Contents/section0.xml')
    regenerated = reconvert_package(restored.read_bytes(), legacy_float_spacing=True)
    body = ET.fromstring(regenerated['word/document.xml'])
    p = next(p for p in body.iter(q('w:p')) if 'After edit' in ''.join(p.itertext()))
    assert p.find(q('w:pPr')+'/'+q('w:spacing')).get(q('w:line')) == '120'
    assert body.find('.//'+q('w:tblpPr')) is None
    edges = [tr.find(q('w:tc')+'/'+q('w:tcPr')+'/'+q('w:tcBorders')+'/'+q('w:bottom')).get(q('w:val')) for tr in body.iter(q('w:tr'))]
    assert edges == ['single', 'single', 'double']
