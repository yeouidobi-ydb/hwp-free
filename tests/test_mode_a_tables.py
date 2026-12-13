"""Stage F2, Mode A (docx-to-hwpx): table properties the writer used to drop.

Each property is checked twice: in the hp:tbl the writer produces, and after
the forward reader (hwpx-to-docx) converts that HWPX back to Word, which is
the symmetry the writer aims for:

    cantSplit (all rows)  -> hp:tbl pageBreak (CANT_SPLIT_PAGE_BREAK)
    textDirection tbRl    -> hp:subList textDirection="VERTICAL"
    jc / tblInd           -> hp:pos horzAlign / horzOffset (+ host paragraph)
    tblCellSpacing        -> hp:tbl cellSpacing
"""
from __future__ import annotations

from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main
from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section, qn
from hwp_docx_ai.hwpx_write_styles import StylePool
from hwp_docx_ai import hwpx_write_tables as WT
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from hwp_docx_ai.verify_hwpx import verify_hwpx

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
SECTION = 'Contents/section0.xml'


def w(name):
    return '{%s}%s' % (W, name)


def h(name):
    return '{%s}%s' % (HP, name)


CONTENT_TYPES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                 '<Default Extension="xml" ContentType="application/xml"/>'
                 '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-'
                 'officedocument.wordprocessingml.document.main+xml"/></Types>')
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        'officeDocument" Target="word/document.xml"/></Relationships>')


def table_xml(*, tbl_pr='', rows=2, cols=2, row_pr=None, cell_pr=None, width=2000):
    """A Word table of rows x cols cells holding 'r{row}c{col}'."""
    out = ['<w:tbl><w:tblPr><w:tblW w:w="%d" w:type="dxa"/>%s<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'
           % (width * cols, tbl_pr)]
    out += ['<w:gridCol w:w="%d"/>' % width] * cols
    out.append('</w:tblGrid>')
    for r in range(rows):
        rp = (row_pr or {}).get(r, '')
        out.append('<w:tr>%s' % ('<w:trPr>%s</w:trPr>' % rp if rp else ''))
        for c in range(cols):
            cp = (cell_pr or {}).get((r, c), '')
            out.append('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s</w:tcPr><w:p><w:r><w:t>r%dc%d</w:t></w:r></w:p></w:tc>'
                       % (width, cp, r, c))
        out.append('</w:tr>')
    out.append('</w:tbl>')
    return ''.join(out)


def write_docx(path, body):
    document = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="%s"><w:body>'
                '<w:p><w:r><w:t>before</w:t></w:r></w:p>%s<w:p><w:r><w:t>after</w:t></w:r></w:p>'
                '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
                'w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>'
                % (W, body))
    with ZipFile(path, 'w', ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CONTENT_TYPES)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/document.xml', document)


def read_block(xml):
    """The docx_source table block of a single w:tbl."""
    from hwp_docx_ai.docx_source import read_docx
    with tempfile.TemporaryDirectory(prefix='f2_block_') as folder:
        path = Path(folder) / 'one.docx'
        write_docx(path, xml)
        document = read_docx(path)
    return next(b for b in document['sections'][0]['blocks'] if b.get('kind') == 'tbl'), document


class Writer(unittest.TestCase):
    """write_table output, without the rest of the writer."""

    def write(self, xml, host=False):
        block, document = read_block(xml)
        pool = StylePool(document)
        para = ET.Element(qn('hp', 'p'), {'paraPrIDRef': pool.para_id(None)})
        run = ET.SubElement(para, qn('hp', 'run'))
        tbl = WT.write_table(run, block, pool, lambda parent, blocks: None, host=para if host else None)
        return tbl, para, pool

    def test_defaults_keep_the_former_literals(self):
        tbl, para, pool = self.write(table_xml())
        self.assertEqual(tbl.get('pageBreak'), 'CELL')
        self.assertEqual(tbl.get('cellSpacing'), '0')
        pos = tbl.find(qn('hp', 'pos'))
        self.assertEqual((pos.get('horzAlign'), pos.get('horzOffset')), ('LEFT', '0'))
        self.assertEqual({s.get('textDirection') for s in tbl.iter(qn('hp', 'subList'))}, {'HORIZONTAL'})
        self.assertIsNone(WT.host_paragraph_properties(read_block(table_xml())[0]))
        self.assertEqual(para.get('paraPrIDRef'), pool.para_id(None))
        self.assertFalse([d for d in pool.diagnostics if d.get('feature') in ('row_cant_split', 'cell_text_direction')])

    def test_cant_split_on_every_row(self):
        tbl, _, _ = self.write(table_xml(row_pr={0: '<w:cantSplit/>', 1: '<w:cantSplit/>'}))
        self.assertEqual(tbl.get('pageBreak'), WT.CANT_SPLIT_PAGE_BREAK)
        self.assertNotEqual(WT.CANT_SPLIT_PAGE_BREAK, 'CELL')

    def test_cant_split_off_explicitly_is_cell(self):
        tbl, _, _ = self.write(table_xml(row_pr={0: '<w:cantSplit w:val="0"/>', 1: '<w:cantSplit w:val="false"/>'}))
        self.assertEqual(tbl.get('pageBreak'), 'CELL')

    def test_cant_split_on_some_rows_is_reported(self):
        tbl, _, pool = self.write(table_xml(rows=3, row_pr={0: '<w:cantSplit/>'}))
        self.assertEqual(tbl.get('pageBreak'), 'CELL')
        found = [d for d in pool.diagnostics if d.get('feature') == 'row_cant_split']
        self.assertEqual(len(found), 1)
        self.assertEqual((found[0]['rows'], found[0]['of']), (1, 3))

    def test_vertical_cell_text(self):
        tbl, _, pool = self.write(table_xml(cell_pr={(0, 1): '<w:textDirection w:val="tbRl"/>',
                                                     (1, 0): '<w:textDirection w:val="btLr"/>'}))
        cells = [tc for tr in tbl.findall(qn('hp', 'tr')) for tc in tr.findall(qn('hp', 'tc'))]
        directions = [tc.find(qn('hp', 'subList')).get('textDirection') for tc in cells]
        self.assertEqual(directions, ['HORIZONTAL', 'VERTICAL', 'HORIZONTAL', 'HORIZONTAL'])
        self.assertEqual([d['source_direction'] for d in pool.diagnostics if d.get('feature') == 'cell_text_direction'],
                         ['btLr'])

    def test_alignment_and_indent(self):
        tbl, para, pool = self.write(table_xml(tbl_pr='<w:jc w:val="center"/>'), host=True)
        pos = tbl.find(qn('hp', 'pos'))
        self.assertEqual((pos.get('horzAlign'), pos.get('horzOffset')), ('CENTER', '0'))
        self.assertNotEqual(para.get('paraPrIDRef'), pool.para_id(None))
        tbl, para, pool = self.write(table_xml(tbl_pr='<w:tblInd w:w="400" w:type="dxa"/>'), host=True)
        pos = tbl.find(qn('hp', 'pos'))
        self.assertEqual((pos.get('horzAlign'), pos.get('horzOffset')), ('LEFT', '2000'))
        host = WT.host_paragraph_properties(read_block(table_xml(tbl_pr='<w:tblInd w:w="400" w:type="dxa"/>'))[0])
        self.assertEqual(host.find(w('ind')).get(w('left')), '400')
        tbl, _, _ = self.write(table_xml(tbl_pr='<w:jc w:val="right"/><w:tblInd w:w="400" w:type="dxa"/>'))
        pos = tbl.find(qn('hp', 'pos'))
        self.assertEqual((pos.get('horzAlign'), pos.get('horzOffset')), ('RIGHT', '0'))

    def test_cell_spacing(self):
        tbl, _, _ = self.write(table_xml(tbl_pr='<w:tblCellSpacing w:w="40" w:type="dxa"/>'))
        self.assertEqual(tbl.get('cellSpacing'), '200')


class ForwardSymmetry(unittest.TestCase):
    """docx-to-hwpx, then hwpx-to-docx: the Word property comes back."""

    @classmethod
    def setUpClass(cls):
        cls._tmp = tempfile.TemporaryDirectory(prefix='f2_mode_a_')
        cls.dir = Path(cls._tmp.name)

    @classmethod
    def tearDownClass(cls):
        cls._tmp.cleanup()

    def round_trip(self, name, body):
        source, hwpx, back = (self.dir / (name + ext) for ext in ('.docx', '.hwpx', '.back.docx'))
        write_docx(source, body)
        result = docx_to_hwpx(source, hwpx, overwrite=True)
        self.assertTrue(result['ok'], result.get('error'))
        with ZipFile(hwpx) as z:
            section = ET.fromstring(z.read(SECTION))
        stdout = StringIO()
        with redirect_stdout(stdout):
            code = main(['convert', str(hwpx), '-o', str(back), '--overwrite', '--json'])
        self.assertEqual(code, 0, stdout.getvalue())
        with ZipFile(back) as z:
            document = ET.fromstring(z.read('word/document.xml'))
        return section.find('.//' + h('tbl')), document.find('.//' + w('tbl'))

    def test_word_full_width_grid_includes_outer_cell_padding(self):
        # The fixture section has 11906 - 2*1440 = 9026 twips of body text.
        margins = ('<w:tblCellMar><w:left w:w="108" w:type="dxa"/>'
                   '<w:right w:w="108" w:type="dxa"/></w:tblCellMar>')
        override = '<w:tcMar><w:right w:w="0" w:type="dxa"/></w:tcMar>'
        for name, width, props, cells, expected in (
                ('full', 4621, margins, {}, 4621),
                ('wider', 4622, margins, {}, 4513),
                ('plain', 4621, '', {}, 4513),
                ('override', 4621, margins, {(1, 1): override}, 4513),
                ('offset', 4621, margins + '<w:tblInd w:type="dxa" w:w="60"/>', {}, 4513)):
            with self.subTest(name):
                _, back = self.round_trip(name, table_xml(width=width, tbl_pr=props, cell_pr=cells))
                self.assertEqual([int(col.get(w('w'))) for col in back.find(w('tblGrid'))], [expected] * 2)
                self.assertEqual(int(back.find(w('tblPr') + '/' + w('tblW')).get(w('w'))), 2 * expected)
                self.assertEqual([int(tc.get(w('w'))) for tc in back.iter(w('tcW'))], [expected] * 4)

    def test_cant_split_round_trip(self):
        tbl, back = self.round_trip('cant', table_xml(row_pr={0: '<w:cantSplit/>', 1: '<w:cantSplit/>'}))
        self.assertEqual(tbl.get('pageBreak'), WT.CANT_SPLIT_PAGE_BREAK)
        rows = back.findall(w('tr'))
        self.assertTrue(all(r.find(w('trPr') + '/' + w('cantSplit')) is not None for r in rows))

    def test_rows_may_split_round_trip(self):
        tbl, back = self.round_trip('split', table_xml())
        self.assertEqual(tbl.get('pageBreak'), 'CELL')
        self.assertFalse([r for r in back.findall(w('tr')) if r.find(w('trPr') + '/' + w('cantSplit')) is not None])

    def test_vertical_text_round_trip(self):
        tbl, back = self.round_trip('vertical', table_xml(cell_pr={(1, 1): '<w:textDirection w:val="tbRl"/>'}))
        cells = [tc for tr in back.findall(w('tr')) for tc in tr.findall(w('tc'))]
        values = [(tc.find(w('tcPr') + '/' + w('textDirection')).get(w('val'))
                   if tc.find(w('tcPr') + '/' + w('textDirection')) is not None else None) for tc in cells]
        self.assertEqual(values, [None, None, None, 'tbRl'])

    def test_cell_spacing_round_trip(self):
        tbl, back = self.round_trip('spacing', table_xml(tbl_pr='<w:tblCellSpacing w:w="40" w:type="dxa"/>'))
        self.assertEqual(tbl.get('cellSpacing'), '200')
        spacing = back.find(w('tblPr') + '/' + w('tblCellSpacing'))
        self.assertIsNotNone(spacing)
        self.assertEqual(spacing.get(w('w')), '40')

    def test_alignment_reads_back_through_the_host_paragraph(self):
        """With host= the forward reader sees the alignment and indent (inline tables)."""
        for name, tbl_pr, jc, ind in (('center', '<w:jc w:val="center"/>', 'center', None),
                                      ('indent', '<w:tblInd w:w="400" w:type="dxa"/>', 'left', '400')):
            with self.subTest(name):
                block, document = read_block(table_xml(tbl_pr=tbl_pr))
                pool = StylePool(document)
                section = ET.fromstring(minimal_section())
                host = ET.SubElement(section, qn('hp', 'p'), {'id': '5', 'paraPrIDRef': pool.para_id(None),
                                                             'styleIDRef': pool.style_id(None)})
                run = ET.SubElement(host, qn('hp', 'run'), {'charPrIDRef': pool.char_id(None)})
                WT.write_table(run, block, pool, lambda parent, blocks: None, host=host)
                for tc in section.iter(qn('hp', 'subList')):
                    p = ET.SubElement(tc, qn('hp', 'p'), {'id': '6', 'paraPrIDRef': pool.para_id(None),
                                                         'styleIDRef': pool.style_id(None)})
                    ET.SubElement(ET.SubElement(p, qn('hp', 'run'), {'charPrIDRef': pool.char_id(None)}),
                                  qn('hp', 't')).text = 'x'
                path, back = self.dir / ('host_%s.hwpx' % name), self.dir / ('host_%s.docx' % name)
                package = HWPXPackage()
                package.register_section(section, index=0)
                path.write_bytes(package.to_bytes(header=pool.header(1)))
                self.assertTrue(verify_hwpx(path)['ok'])
                stdout = StringIO()
                with redirect_stdout(stdout):
                    self.assertEqual(main(['convert', str(path), '-o', str(back), '--overwrite', '--json']), 0,
                                     stdout.getvalue())
                with ZipFile(back) as z:
                    table = ET.fromstring(z.read('word/document.xml')).find('.//' + w('tbl'))
                pr = table.find(w('tblPr'))
                self.assertEqual(pr.find(w('jc')).get(w('val')), jc)
                indent = pr.find(w('tblInd'))
                self.assertEqual(indent.get(w('w')) if indent is not None else None, ind)


if __name__ == '__main__':
    unittest.main()
