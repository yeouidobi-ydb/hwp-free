import sys
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from test_mode_a_tables import table_xml, write_docx, h
from hwp_docx_ai.hwpx_writer import docx_to_hwpx


def test_floating_positions(tmp_path):
    cases = [
        ('<w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="-400" w:tblpY="600" w:leftFromText="40" w:bottomFromText="30"/><w:tblOverlap w:val="never"/>', 1, ('PARA', 'PAGE', '-2000', '3000', 'LEFT', 'TOP', '0'), ('200', '150'), False),
        ('<w:tblpPr w:vertAnchor="page" w:horzAnchor="text" w:tblpXSpec="center" w:tblpYSpec="bottom"/>', 2, ('PAPER', 'COLUMN', '0', '0', 'CENTER', 'BOTTOM', '1'), ('0', '0'), False),
        ('<w:tblpPr w:tblpXSpec="inside"/>', 1, ('PAGE', 'COLUMN', '0', '0', 'LEFT', 'TOP', '1'), ('0', '0'), True),
    ]
    for i, (props, rows, expected, margins, warning) in enumerate(cases):
        docx, hwpx = tmp_path / f'{i}.docx', tmp_path / f'{i}.hwpx'
        write_docx(docx, table_xml(tbl_pr=props, rows=rows))
        result = docx_to_hwpx(docx, hwpx, overwrite=True)
        assert result['ok'], result
        with ZipFile(hwpx) as archive:
            tbl = ET.fromstring(archive.read('Contents/section0.xml')).find('.//' + h('tbl'))
        pos, outer = tbl.find(h('pos')), tbl.find(h('outMargin'))
        assert pos.get('treatAsChar') == '0'
        assert tuple(pos.get(x) for x in ('vertRelTo', 'horzRelTo', 'horzOffset', 'vertOffset', 'horzAlign', 'vertAlign', 'allowOverlap')) == expected
        assert (outer.get('left'), outer.get('bottom')) == margins
        assert tbl.get('textWrap') == 'SQUARE'
        assert any(x.get('feature') == 'floating_table_alignment' for x in result['warnings']) == warning



def test_word_ignored_and_invalid_floating_positions(tmp_path):
    cases = [
        ('<w:tblpPr/>', '1', 'TOP_AND_BOTTOM', None),
        ('<w:tblpPr w:tblpX="0" w:tblpY="0" w:horzAnchor="text" w:vertAnchor="margin"/>', '1', 'TOP_AND_BOTTOM', None),
        ('<w:tblpPr w:tblpX="0" w:tblpY="0" w:horzAnchor="text" w:vertAnchor="margin" w:tblpXSpec="center"/>', '0', 'SQUARE', None),
        ('<w:tblpPr w:tblpX="garbage" w:tblpY="999999999999999999999999" w:leftFromText="999999999999999999999999"/>', '0', 'SQUARE', 'floating_table_position'),
    ]
    for i, (props, inline, wrap, warning) in enumerate(cases):
        docx, hwpx = tmp_path / f'ignored{i}.docx', tmp_path / f'ignored{i}.hwpx'
        write_docx(docx, table_xml(tbl_pr=props, rows=1))
        result = docx_to_hwpx(docx, hwpx, overwrite=True)
        assert result['ok'], result
        with ZipFile(hwpx) as archive:
            tbl = ET.fromstring(archive.read('Contents/section0.xml')).find('.//' + h('tbl'))
        pos = tbl.find(h('pos'))
        assert (pos.get('treatAsChar'), tbl.get('textWrap')) == (inline, wrap)
        if warning:
            assert any(entry.get('feature') == warning for entry in result['warnings'])
            assert (pos.get('horzOffset'), pos.get('vertOffset'), tbl.find(h('outMargin')).get('left')) == ('0', '0', '0')
        if i == 2:
            assert pos.get('horzAlign') == 'CENTER'
