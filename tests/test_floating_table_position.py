"""Conservative HWPX floating-table placement conversion."""
from pathlib import Path
import sys
from types import SimpleNamespace
import unittest
from zipfile import ZipFile

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai.hwpx_tables import _position_float
from hwp_docx_ai.hwpx_xml import q, w
from hwp_docx_ai.hwpx_package import HWPXPackage, _header, minimal_section, qn
from hwp_docx_ai.converter_hwpx import convert_to_docx
from hwp_docx_ai.cli import main


def test_floating_table_and_spacing_fresh_roundtrip(tmp_path):
    header = etree.fromstring(_header(1))
    header.find('.//{*}charPr[@id="0"]').set('height', '1200')
    spacing = header.find('.//{*}paraPr[@id="0"]/{*}lineSpacing')
    spacing.set('type', 'BETWEEN_LINES'); spacing.set('value', '600')
    section = etree.fromstring(minimal_section())
    section.find('.//{*}t').text = 'sample'
    p = etree.SubElement(section, qn('hp', 'p'), id='1', paraPrIDRef='0', styleIDRef='0')
    run = etree.SubElement(p, qn('hp', 'run'), charPrIDRef='0')
    table = etree.SubElement(run, qn('hp', 'tbl'), id='1', rowCnt='1', colCnt='1',
                             borderFillIDRef='1', textWrap='SQUARE', textFlow='BOTH_SIDES')
    etree.SubElement(table, qn('hp', 'sz'), width='10000', height='2000')
    etree.SubElement(table, qn('hp', 'pos'), treatAsChar='0', flowWithText='1', allowOverlap='0',
                     vertRelTo='PAGE', horzRelTo='PAGE', vertAlign='TOP', horzAlign='LEFT',
                     horzOffset='5000', vertOffset='7000')
    row = etree.SubElement(table, qn('hp', 'tr'))
    cell = etree.SubElement(row, qn('hp', 'tc'), borderFillIDRef='1')
    sub = etree.SubElement(cell, qn('hp', 'subList'))
    cp = etree.SubElement(sub, qn('hp', 'p'), id='2', paraPrIDRef='0', styleIDRef='0')
    cr = etree.SubElement(cp, qn('hp', 'run'), charPrIDRef='0')
    etree.SubElement(cr, qn('hp', 't')).text = 'cell'
    etree.SubElement(cell, qn('hp', 'cellAddr'), colAddr='0', rowAddr='0')
    etree.SubElement(cell, qn('hp', 'cellSpan'), colSpan='1', rowSpan='1')
    etree.SubElement(cell, qn('hp', 'cellSz'), width='10000', height='2000')
    package = HWPXPackage(); package.register_section(etree.tostring(section), index=0)
    source, docx, fresh = (tmp_path / name for name in ('source.hwpx', 'work.docx', 'fresh.hwpx'))
    source.write_bytes(package.to_bytes(header=etree.tostring(header)))
    convert_to_docx(source, docx)
    with ZipFile(docx) as archive:
        document = etree.fromstring(archive.read('word/document.xml'))
    para = next(p for p in document.iter(q('w:p')) if ''.join(p.itertext()) == 'sample')
    assert para.find('./' + q('w:pPr') + '/' + q('w:spacing')).get(q('w:line')) == '360'
    anchor = document.find('.//' + q('w:tblPr') + '/' + q('w:tblpPr'))
    assert (anchor.get(q('w:horzAnchor')), anchor.get(q('w:vertAnchor')),
            anchor.get(q('w:tblpX')), anchor.get(q('w:tblpY'))) == ('margin', 'margin', '1000', '1400')
    assert main(['docx-to-hwpx', str(docx), '-o', str(fresh), '--json']) == 0
    with ZipFile(fresh) as archive:
        restored_header = etree.fromstring(archive.read('Contents/header.xml'))
        restored_section = etree.fromstring(archive.read('Contents/section0.xml'))
    para = next(p for p in restored_section.iter(qn('hp', 'p'))
                if ''.join(t.text or '' for t in p.iter(qn('hp', 't'))) == 'sample')
    ref = para.get('paraPrIDRef')
    line = restored_header.find('.//{*}paraPr[@id="%s"]/{*}lineSpacing' % ref)
    assert (line.get('type'), line.get('value')) == ('AT_LEAST', '1800')
    pos = restored_section.find('.//{*}tbl/{*}pos')
    assert (pos.get('treatAsChar'), pos.get('horzRelTo'), pos.get('vertRelTo'),
            pos.get('horzOffset'), pos.get('vertOffset')) == ('0', 'PAGE', 'PAGE', '5000', '7000')


class FloatingTablePosition(unittest.TestCase):
    def setUp(self):
        self.source = etree.fromstring(b'''<tbl textWrap="SQUARE" textFlow="BOTH_SIDES">
          <sz height="2000"/><pos treatAsChar="0" flowWithText="1" allowOverlap="0"
          horzRelTo="PAGE" vertRelTo="PAGE" horzAlign="LEFT" vertAlign="TOP"
          horzOffset="5000" vertOffset="7000"/><outMargin left="100" right="200" top="300" bottom="400"/>
          </tbl>''')
        self.body = etree.Element("body")
        self.table = w(self.body, "tbl")
        self.pr = w(self.table, "tblPr")
        w(self.pr, "tblInd", w=100, type="dxa")
        self.notices = []
        self.engine = SimpleNamespace(body=self.body, text_height=50000, legacy_layout=False,
                                      layout_changed=False, notice=lambda *args: self.notices.append(args))

    def apply(self, depth=0, parent=None):
        _position_float(self.engine, self.source, self.table, depth, self.body if parent is None else parent)

    def test_coordinates_margins_and_overlap(self):
        self.apply()
        p = self.pr.find(q("w:tblpPr"))
        self.assertEqual({k.split('}')[-1]: v for k, v in p.attrib.items()},
                         dict(horzAnchor="margin", vertAnchor="margin", tblpX="1000", tblpY="1400",
                              leftFromText="20", rightFromText="40", topFromText="60", bottomFromText="80"))
        self.assertEqual(self.pr.find(q("w:tblOverlap")).get(q("w:val")), "never")
        self.assertIsNone(self.pr.find(q("w:tblInd")))
        self.assertTrue(self.engine.layout_changed)

    def test_alignment_and_signed_offset(self):
        pos = self.source.find("pos")
        pos.set("horzOffset", "0"); pos.set("horzAlign", "CENTER")
        pos.set("vertOffset", str(2**32 - 500))
        self.apply()
        p = self.pr.find(q("w:tblpPr"))
        self.assertEqual(p.get(q("w:tblpXSpec")), "center")
        self.assertEqual(p.get(q("w:tblpY")), "-100")

    def test_zero_square_and_paragraph_anchor(self):
        pos = self.source.find("pos")
        pos.set("horzOffset", "0"); pos.set("vertOffset", "0")
        pos.set("horzRelTo", "PARA"); pos.set("vertRelTo", "PARA")
        self.apply()
        p = self.pr.find(q("w:tblpPr"))
        self.assertEqual(p.get(q("w:horzAnchor")), "text")
        self.assertEqual(p.get(q("w:vertAnchor")), "text")
        self.assertEqual(p.get(q("w:tblpXSpec")), "left")
        self.assertEqual(p.get(q("w:tblpYSpec")), "top")
        self.assertEqual(self.notices[0][0], "floating_table_paragraph_anchor_approximated")

    def test_zero_top_bottom_remains_flowing(self):
        pos = self.source.find("pos")
        pos.set("horzOffset", "0"); pos.set("vertOffset", "0")
        self.source.set("textWrap", "TOP_AND_BOTTOM")
        self.apply()
        self.assertIsNone(self.pr.find(q("w:tblpPr")))
        self.assertFalse(self.notices)

    def test_unsupported_and_legacy(self):
        for change in ("nested", "wrap", "height", "legacy", "inline", "ambiguous", "existing", "legacy_float_spacing"):
            with self.subTest(change=change):
                self.setUp()
                pos = self.source.find("pos")
                if change == "wrap": self.source.set("textWrap", "TOP_AND_BOTTOM")
                if change == "height": self.source.find("sz").set("height", "50000")
                if change == "legacy": self.engine.legacy_layout = True
                if change == "inline": pos.set("treatAsChar", "1")
                if change == "ambiguous":
                    pos.set("horzOffset", "0"); pos.set("vertOffset", "0"); del pos.attrib["horzRelTo"]
                if change == "legacy_float_spacing": self.engine.legacy_float_spacing = True
                if change == "existing": w(self.pr, "tblpPr", tblpX=123)
                self.apply(depth=1 if change == "nested" else 0)
                self.assertFalse(self.engine.layout_changed)
                self.assertEqual(len(self.pr.findall(q("w:tblpPr"))), int(change == "existing"))
                self.assertEqual(bool(self.notices), change in ("nested", "wrap", "height"))


if __name__ == "__main__":
    unittest.main()
