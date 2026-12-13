"""Tall DOCX tables need a flow anchor in Hancom even with pageBreak=CELL."""
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from test_mode_a_tables import SECTION, docx_to_hwpx, h, table_xml, write_docx


def convert_body(tmp_path, body):
    source, out = tmp_path / 'body.docx', tmp_path / 'body.hwpx'
    write_docx(source, body)
    result = docx_to_hwpx(source, out)
    assert result['ok'], result
    with ZipFile(out) as archive:
        return list(ET.fromstring(archive.read(SECTION)).iter(h('tbl')))


def test_body_table_flows_with_unchanged_grid_and_heights(tmp_path):
    heights = [423, 10327, 20, 423, 10327]
    props = {i: f'<w:trHeight w:val="{v}" w:hRule="atLeast"/>' for i, v in enumerate(heights)}
    long, short = convert_body(tmp_path, table_xml(rows=5, row_pr=props) + '<w:p/>' + table_xml(rows=1))
    assert long.get('pageBreak') == 'CELL'
    assert long.find(h('pos')).get('treatAsChar') == '0'
    assert long.find(h('pos')).get('flowWithText') == '1'
    assert long.get('textWrap') == 'TOP_AND_BOTTOM'
    assert [int(r.find('./{*}tc/{*}cellSz').get('height')) for r in long.findall(h('tr'))] == [5*v for v in heights]
    assert short.find(h('pos')).get('treatAsChar') == '1'


def test_nested_table_stays_inside_cell(tmp_path):
    inner = table_xml(row_pr={i: '<w:trHeight w:val="8000"/>' for i in range(2)})
    body = table_xml().replace('</w:tc>', inner + '<w:p/></w:tc>', 1)
    outer, nested = convert_body(tmp_path, body)
    assert nested.find(h('pos')).get('treatAsChar') == '1'
    assert nested in list(outer.iter(h('tbl')))


def test_oversized_exact_row_warns_without_shrinking(tmp_path):
    source, out = tmp_path / 'exact.docx', tmp_path / 'exact.hwpx'
    write_docx(source, table_xml(rows=1, row_pr={0: '<w:trHeight w:val="20000" w:hRule="exact"/>'}))
    result = docx_to_hwpx(source, out)
    assert result['ok'], result
    warning = next(w for w in result['warnings'] if w.get('feature') == 'table_overflow')
    assert warning['oversized_rows'] == [0]
    with ZipFile(out) as archive:
        table = ET.fromstring(archive.read(SECTION)).find('.//{*}tbl')
    assert table.find(h('sz')).get('height') == '100000'


def test_flow_preserves_repeating_header_and_merged_address(tmp_path):
    rows = {i: '<w:trHeight w:val="5000"/>' for i in range(3)}
    rows[0] += '<w:tblHeader/>'
    cells = {(1, 0): '<w:vMerge w:val="restart"/>', (2, 0): '<w:vMerge/>'}
    body = table_xml(rows=3, row_pr=rows, cell_pr=cells).replace('r2c0', '')
    table, = convert_body(tmp_path, body)
    assert table.find(h('pos')).get('treatAsChar') == '0'
    assert table.get('repeatHeader') == '1'
    first, second, third = table.findall(h('tr'))
    assert all(c.get('header') == '1' for c in first.findall(h('tc')))
    assert second.find('./{*}tc/{*}cellSpan').get('rowSpan') == '2'
    assert third.find('./{*}tc/{*}cellAddr').attrib == {'rowAddr': '2', 'colAddr': '1'}
    assert ''.join(third.itertext()) == 'r2c1'


def test_minimum_height_does_not_bound_cell_text(tmp_path):
    props = {i: '<w:trHeight w:val="1" w:hRule="atLeast"/>' for i in range(2)}
    body = table_xml(row_pr=props).replace('r1c1', 'multiline ' * 400)
    table, = convert_body(tmp_path, body)
    assert table.find(h('sz')).get('height') == '10'
    assert table.find(h('pos')).get('treatAsChar') == '0'
    assert ''.join(table.itertext()).count('multiline') == 400
