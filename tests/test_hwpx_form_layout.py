"""Source-driven HWPX layout checks. No office installation or external files required."""
from pathlib import Path
from types import SimpleNamespace
from zipfile import ZipFile
import sys

import pytest
from lxml import etree as ET

root = Path(__file__).resolve().parents[1]
sys.path.insert(0, str((root if (root / 'scripts').is_dir() else root / 'candidate') / 'scripts'))
from hwp_docx_ai.hwpx_xml import q, w
from hwp_docx_ai.hwpx_form_layout import fit_pages, _old_margins
from hwp_docx_ai.hwpx_package import HWPXPackage, _header, minimal_section, qn
from hwp_docx_ai.converter_hwpx import Engine, convert_to_docx
from hwp_docx_ai.hwpx_roundtrip import roundtrip


def grid():
    tbl = ET.Element(q('w:tbl'))
    for i, label in enumerate(('가', '', '나', '다')):
        tr = w(tbl, 'tr')
        w(w(tr, 'trPr'), 'trHeight', val=500, hRule='exact' if i == 2 else 'atLeast')
        p = w(w(tr, 'tc'), 'p')
        w(w(p, 'pPr'), 'spacing', lineRule='auto', line=220)
        w(w(p, 'r'), 't').text = label
    return tbl


def record(tbl):
    p = ET.fromstring('<p pageBreak="1"><linesegarray><lineseg vertpos="0" vertsize="965"/></linesegarray></p>')
    return SimpleNamespace(page_records=[(p, [tbl])], src=SimpleNamespace(sections=[1]), text_height=1000,
                           stats={'multi_column_switches': 0}, legacy_layout=False, word_minima={tbl[3]})


def test_growth_and_writable_space():
    tbl = grid()
    ctx = record(tbl)
    fit_pages(ctx)
    assert ctx.layout_changed
    assert [h.get(q('w:hRule')) for h in tbl.iter(q('w:trHeight'))] == ['atLeast', 'atLeast', 'exact', 'atLeast']
    sizes = [int(h.get(q('w:val'))) for h in tbl.iter(q('w:trHeight'))]
    assert 240 <= sizes[0] < 500
    assert sizes[1:] == [500, 500, 500]
    assert ''.join(tbl.itertext(q('w:t'))) == '가나다'


@pytest.mark.parametrize('skip', ['image', 'nested', 'positioned', 'free_flow', 'short', 'multiple', 'legacy'])
def test_unverified_layouts_unchanged(skip):
    tbl = grid()
    ctx = record(tbl)
    p = ctx.page_records[0][0]
    if skip == 'free_flow':
        p.set('pageBreak', '0')
    elif skip == 'short':
        p[0][0].set('vertsize', '300')
    elif skip == 'legacy':
        ctx.legacy_layout = True
    elif skip == 'multiple':
        ctx.src.sections.append(2)
    else:
        w(tbl[0], {'image':'drawing', 'nested':'tbl', 'positioned':'tblpPr'}[skip])
    original = ET.tostring(tbl)
    fit_pages(ctx)
    assert ET.tostring(tbl) == original


def test_legacy_margin_requires_repeated_evidence():
    style = ET.fromstring('<paraPr><margin><prev value="400"/></margin></paraPr>')
    engine = SimpleNamespace(styles=SimpleNamespace(maps={'paraPr': {'0': style}}))
    tc = '<tc><subList><p paraPrIDRef="0"><linesegarray><lineseg vertpos="200"/></linesegarray></p></subList></tc>'
    src = ET.fromstring('<tbl>' + tc*3 + '</tbl>')
    assert _old_margins(engine, src)
    src[-1].find('.//lineseg').set('vertpos', '400')
    assert not _old_margins(engine, src)
    src[-1].find('.//lineseg').set('vertpos', '200')
    ET.SubElement(style, 'switch')
    assert not _old_margins(engine, src)


def merged_package():
    header = ET.fromstring(_header(1))
    header.find('.//{*}bottomBorder').attrib.update({'type':'DOUBLE_SLIM', 'width':'0.7 mm'})
    section = ET.fromstring(minimal_section())
    tbl = ET.SubElement(section.find('.//{*}run'), qn('hp','tbl'), rowCnt='3', colCnt='2', borderFillIDRef='1')
    ET.SubElement(tbl, qn('hp','sz'), width='10000', height='6000')
    for row in range(3):
        tr = ET.SubElement(tbl, qn('hp','tr'))
        for col in ([0,1] if not row else [1]):
            tc = ET.SubElement(tr, qn('hp','tc'), borderFillIDRef='1')
            p = ET.SubElement(ET.SubElement(tc, qn('hp','subList')), qn('hp','p'),
                              id=str(10+2*row+col), paraPrIDRef='0', styleIDRef='0')
            r = ET.SubElement(p, qn('hp','run'), charPrIDRef='0')
            ET.SubElement(r, qn('hp','t')).text = f'입력{row}{col}'
            ET.SubElement(tc, qn('hp','cellAddr'), rowAddr=str(row), colAddr=str(col))
            ET.SubElement(tc, qn('hp','cellSpan'), rowSpan='1' if col else '3', colSpan='1')
            ET.SubElement(tc, qn('hp','cellSz'), width='5000', height='2000' if col else '6000')
    package = HWPXPackage()
    package.register_section(ET.tostring(section), index=0)
    return package.to_bytes(header=ET.tostring(header))


@pytest.mark.parametrize('legacy', [False, True])
def test_merged_edges_and_prior_anchor_compatibility(tmp_path, monkeypatch, legacy):
    source, docx, restored = (tmp_path / name for name in ('source.hwpx', 'edit.docx', 'out.hwpx'))
    source.write_bytes(merged_package())
    real = Engine.convert
    def historical(self):
        self.legacy_layout = True
        return real(self)
    with monkeypatch.context() as patch:
        if legacy:
            patch.setattr(Engine, 'convert', historical)
        convert_to_docx(source, docx, roundtrip_anchors=True)
    with ZipFile(docx) as z:
        doc = ET.fromstring(z.read('word/document.xml'))
    edges = [tr.find('{*}tc/{*}tcPr/{*}tcBorders/{*}bottom').get(q('w:val')) for tr in doc.findall('.//{*}tr')]
    assert edges == (['double']*3 if legacy else ['single', 'single', 'double'])
    result = roundtrip(docx, source, restored)
    assert result['ok'] and result['verification']['ok'], result
    assert restored.read_bytes() == source.read_bytes()

@pytest.mark.parametrize('legacy_layout', [False, True])
@pytest.mark.parametrize('legacy_attachment', [False, True])
def test_attachment_policy_is_independent_of_grid_layout(tmp_path, legacy_layout, legacy_attachment):
    from test_attachment_pagination import attachment
    from hwp_docx_ai.hwpx_roundtrip import _hash, embed_anchors
    from hwp_docx_ai.hwpx_xml import Source
    from hwp_docx_ai.source_fonts import add_to_package
    src, dest, out = [tmp_path / name for name in ('form.hwpx','prepared.docx','restored.hwpx')]
    attachment(src)
    with ZipFile(src) as z:
        engine = Engine(Source(z), True, True, legacy_form_pagination=legacy_attachment)
        engine.legacy_layout = legacy_layout
        engine.convert()
        assert engine.layout_changed == (not legacy_layout)
        assert engine.form_pagination_changed == (not legacy_attachment)
        add_to_package(engine)
        embed_anchors(engine, _hash(src.read_bytes()))
        engine.pkg.save(dest)
    result = roundtrip(dest, src, out)
    assert result['ok'] and result['verification']['ok'], result
    assert out.read_bytes() == src.read_bytes()

@pytest.mark.parametrize("height", [1201, 3000, 8400])
def test_preserve_space_for_tall_placeholder_rows(height):
    tbl = grid()
    first = tbl[0].find(".//{*}trHeight")
    first.set(q("w:val"), str(height))
    fit_pages(record(tbl))
    assert height - 80 <= int(first.get(q("w:val"))) <= height
    assert first.get(q("w:hRule")) == "atLeast"
