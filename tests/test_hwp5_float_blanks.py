"""Regression checks for empty source lines beside adjacent floating tables."""
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / 'scripts'), str(ROOT / 'tests')]
import hwp5_builder as h
from hwp_docx_ai import converter_hwp5, hwp5_records as hw, verifier
from hwp_docx_ai.hwp5_float_blanks import overlapped_blank_runs
from test_hwp5_floating_tables import W, marker, table


def source(blank_ys=(12500, 14500, 16500, 18500), second_x=22000, second_y=500, wrap=3, after='title'):
    host = h.paragraph(marker()*2, 0, 10000)
    host += table('LEFT', x=0, y=1200, width=20000, height=11000, wrap=0)
    host += table('RIGHT', x=second_x, y=second_y, width=20000, height=11000, wrap=wrap)
    tail = (h.paragraph(marker(), 0, 22000) + table('NEXT', y=600, wrap=1, width=9600, height=1800)
            if after=='title' else h.paragraph(after, 0, 24000))
    return host + b''.join(h.paragraph('', 0, y) for y in blank_ys) + tail


def convert(raw):
    with tempfile.TemporaryDirectory() as d:
        src, dst = Path(d)/'input.hwp', Path(d)/'output.docx'
        src.write_bytes(h.compound_file({'FileHeader': h.file_header(), 'DocInfo': h.doc_info([], [(0, 0)]),
                                        'BodyText/Section0': h.pad_stream(raw)}))
        converter_hwp5.convert_to_docx(src, dst)
        result = verifier.verify(dst, src)
        if not result['ok']:
            raise AssertionError(result)
        with zipfile.ZipFile(dst) as z:
            return ET.fromstring(z.read('word/document.xml')).find(W+'body')


class OverlappedBlankLines(unittest.TestCase):
    def test_pair_preserves_paragraphs_and_compresses_height(self):
        body = convert(source())
        tables = body.findall(W+'tbl')
        self.assertEqual([''.join(t.itertext()) for t in tables], ['LEFT', 'RIGHT', 'NEXT'])
        self.assertTrue(all(t.find(W+'tblPr/'+W+'tblpPr') is not None for t in tables[:2]))
        after = list(body).index(tables[1]) + 1
        blanks = list(body)[after:after+4]
        self.assertEqual(len(blanks), 4)
        for p in blanks:
            self.assertEqual(p.tag, W+'p')
            self.assertEqual(p.find(W+'pPr/'+W+'spacing').get(W+'line'), '1')
            self.assertIsNotNone(p.find(W+'pPr/'+W+'rPr/'+W+'sz'))
        clearance = list(body)[after+4]
        self.assertEqual(clearance.find(W+'r/'+W+'br').get(W+'clear'), 'all')
        self.assertEqual(list(body)[after+5], tables[2])

    def test_unsafe_geometry_and_nonmonotone_are_not_compacted(self):
        for raw in (source(second_x=18000), source(second_x=20500, wrap=1),
                    source(blank_ys=(12500, 14500, 8000, 18500)),
                    source(blank_ys=(12500, 14500, 16500, 72000))):
            with self.subTest(raw=raw[:16]):
                nodes = hw.paragraphs(hw.tree(raw))
                shapes = hw.DocInfo(h.doc_info([], [(0,0)])).paras
                matches = overlapped_blank_runs(nodes, shapes, 42520, 70000)
                if 8000 in [hw.read('i', c.data, 4)[0] for n in nodes for c in n.children if c.tag==0x45]:
                    self.assertLessEqual(len(matches), 2)
                elif 72000 in [hw.read('i', c.data, 4)[0] for n in nodes for c in n.children if c.tag==0x45]:
                    self.assertLessEqual(len(matches), 3)
                else:
                    self.assertEqual(matches, ())

    def test_numbered_and_visible_paragraphs_not_compacted(self):
        raw = source(blank_ys=(12500, 14500)) + h.paragraph('visible', 0, 26000)
        nodes = hw.paragraphs(hw.tree(raw))
        shapes = hw.DocInfo(h.doc_info([], [(0,0)])).paras
        shapes[0]['heading'] = 1
        self.assertEqual(overlapped_blank_runs(nodes, shapes, 42520, 70000), ())

    def test_following_plain_text_is_not_compacted(self):
        body = convert(source(after='AFTER'))
        tables = body.findall(W+'tbl')
        after = list(body).index(tables[1]) + 1
        self.assertTrue(all(p.find(W+'pPr/'+W+'spacing').get(W+'line') != '1'
                            for p in list(body)[after:after+4]))

    def test_following_paired_floating_title_does_not_compact_without_clear(self):
        empty = h.paragraph('', 0, 24000)
        raw = source(after='')[:-len(empty)]
        raw += h.paragraph(marker()*2, 0, 22000)
        raw += table('NEXT', y=600, wrap=1, width=9600, height=1800)
        raw += table('PEER', x=20000, y=600, wrap=0, width=9600, height=1800)
        body = convert(raw)
        tables = body.findall(W+'tbl')
        self.assertTrue(all(t.find(W+'tblPr/'+W+'tblpPr') is not None for t in tables))
        after = list(body).index(tables[1]) + 1
        self.assertTrue(all(p.find(W+'pPr/'+W+'spacing').get(W+'line') != '1'
                            for p in list(body)[after:after+4]))

if __name__ == '__main__':
    unittest.main()
