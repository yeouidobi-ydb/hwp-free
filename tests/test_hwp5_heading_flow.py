"""Pagination of small title tables followed by a body paragraph."""
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / 'scripts'), str(ROOT / 'tests')]
import hwp5_builder as h
from test_hwp5_floating_tables import W, marker, table
from hwp_docx_ai import converter_hwp5, verifier


class HeadingFlow(unittest.TestCase):
    def converted(self, following='NEXT', break_next=False, width=9000, height=1900, label='Heading', next_y=5100, column_break=False):
        after = bytearray(h.paragraph(following, 0, next_y))
        if break_next:
            after[15] = 4
        if column_break:
            after[15] = 8
        body = h.paragraph(marker(), 0, 2400) + table(label, wrap=1, width=width, height=height) + bytes(after)
        with tempfile.TemporaryDirectory() as temp:
            src, dst = Path(temp) / 'in.hwp', Path(temp) / 'out.docx'
            src.write_bytes(h.compound_file({'FileHeader': h.file_header(), 'DocInfo': h.doc_info([], [(0, 0)]),
                                             'BodyText/Section0': h.pad_stream(body)}))
            converter_hwp5.convert_to_docx(src, dst)
            assert verifier.verify(dst, src)['ok']
            with zipfile.ZipFile(dst) as z:
                return ET.fromstring(z.read('word/document.xml')).find(W+'body')

    def heading_keep(self, body):
        p = body.find(W+'tbl/'+W+'tr/'+W+'tc/'+W+'p')
        keep = p.find(W+'pPr/'+W+'keepNext')
        return keep is not None and keep.get(W+'val', '1') not in ('0', 'false')

    def test_small_heading_keeps_with_next_paragraph(self):
        self.assertTrue(self.heading_keep(self.converted()))

    def test_explicit_page_break_stays_authoritative(self):
        self.assertFalse(self.heading_keep(self.converted(break_next=True)))
        self.assertFalse(self.heading_keep(self.converted(column_break=True)))
        self.assertFalse(self.heading_keep(self.converted(next_y=0)))

    def test_ordinary_tables_and_empty_following_paragraph_are_not_kept(self):
        for kw in ({'width': 36000}, {'height': 14000}, {'label': ''}, {'following': ''}):
            with self.subTest(**kw):
                self.assertFalse(self.heading_keep(self.converted(**kw)))


if __name__ == '__main__':
    unittest.main()
