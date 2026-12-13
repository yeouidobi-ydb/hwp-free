"""Near-page attachment frames and compatibility with earlier Word exports."""
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_hwpx_pagination import cell, seg
from hwp_docx_ai.converter_hwpx import Engine
from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section
from hwp_docx_ai.hwpx_roundtrip import _hash, embed_anchors, roundtrip
from hwp_docx_ai.hwpx_tables import fit_attachment_page
from hwp_docx_ai.hwpx_xml import Source, q
from hwp_docx_ai.source_fonts import add_to_package


def attachment(path, *, y=4100, next_page=False, text=''):
    root = ET.fromstring(minimal_section())
    ns = ET.QName(root[0]).namespace
    for idx, (width, height, label) in enumerate(((5000, 3000, 'Title'), (4000, 64000, 'Evidence'))):
        para = ET.fromstring(
            f'<p xmlns="{ns}" paraPrIDRef="0" pageBreak="{1-idx}"><run><tbl id="{idx}" colCnt="1" rowCnt="1">'
            f'<sz width="{width}" height="{height}"/><pos treatAsChar="1"/>'
            f'<tr>{cell(0, label, height).replace("4000",str(width),1)}</tr></tbl><t>{text}</t></run>'
            f'{seg(y if idx else 0, height+200)}</p>')
        root.append(para)
    if next_page:
        root.append(ET.fromstring(f'<p xmlns="{ns}"><run><t>more</t></run></p>'))
    pkg = HWPXPackage()
    pkg.register_section(ET.tostring(root), index=0)
    pkg.publish(path)


@pytest.mark.parametrize('legacy', [True, False])
def test_full_page_table_preserves_prior_projection(tmp_path, legacy):
    source, dest, out = (tmp_path/n for n in ('source.hwpx', 'prepared.docx', 'out.hwpx'))
    attachment(source)
    with ZipFile(source) as z:
        engine = Engine(Source(z), True, True, legacy_form_pagination=legacy)
        engine.convert()
        assert engine.form_pagination_changed == (not legacy)
        add_to_package(engine)
        embed_anchors(engine, _hash(source.read_bytes()))
        engine.pkg.save(dest)
    with ZipFile(dest) as z:
        body = ET.fromstring(z.read('word/document.xml')).find(q('w:body'))
        title, frame = body.findall(q('w:tbl'))
        assert ''.join(title.itertext(q('w:t'))) == 'Title'
        assert ''.join(frame.itertext(q('w:t'))) == 'Evidence'
        assert title.getprevious().find('.//'+q('w:pageBreakBefore')) is not None
        if legacy:
            assert frame.getnext().tag == q('w:sectPr')
        else:
            for p in [title.getprevious(), frame.getnext()]:
                space = p.find('.//'+q('w:spacing'))
                assert space.get(q('w:lineRule')) == 'exact' and space.get(q('w:line')) == '1'
    result = roundtrip(dest, source, out)
    assert result['ok'], result
    assert out.read_bytes() == source.read_bytes()


@pytest.mark.parametrize('options', [dict(y=8000), dict(next_page=True), dict(text='typed')])
def test_non_isolated_attachment_keeps_spacing(tmp_path, options):
    source = tmp_path/'source.hwpx'
    attachment(source, **options)
    with ZipFile(source) as z:
        engine = Engine(Source(z), True, True)
        engine.convert()
        assert not engine.form_pagination_changed


@pytest.mark.parametrize('width,flow,end,rule,fit', [
    (39800, 1, 39000, 'atLeast', True), (20000, 1, 39000, 'atLeast', False),
    (39800, 0, 39000, 'atLeast', False), (39800, 1, 58500, 'atLeast', False),
    (39800, 1, 39000, 'exact', False)])
def test_full_width_picture_with_room_for_end_mark(width, flow, end, rule, fit):
    p = ET.fromstring(
        f'<p><run><tbl colCnt="2"><pos treatAsChar="1"/><sz height="69000"/>'
        '<tr/><tr><tc><cellSpan colSpan="2"/><cellSz width="40000" height="59000"/>'
        f'<subList><p><run><pic textWrap="SQUARE"><sz width="{width}" height="29000"/>'
        f'<pos horzRelTo="PARA" vertRelTo="PARA" flowWithText="{flow}" treatAsChar="0"/>'
        f'</pic></run>{seg(0)}</p><p>{seg(29000)}</p><p>{seg(end)}</p></subList>'
        f'</tc></tr></tbl></run>{seg(0, 69300)}</p>')
    table = ET.Element(q('w:tbl'))
    ET.SubElement(table, q('w:tr'))
    row = ET.SubElement(table, q('w:tr'))
    h = ET.SubElement(ET.SubElement(row, q('w:trPr')), q('w:trHeight'),
                      {q('w:hRule'): rule, q('w:val'): '11800'})
    anchor = ET.SubElement(row, q('wp:anchor'), layoutInCell='0')
    assert fit_attachment_page(p, table, 70000) == fit
    assert anchor.get('layoutInCell') == ('1' if fit else '0')
    assert h.get(q('w:val')) == ('11600' if fit else '11800')
