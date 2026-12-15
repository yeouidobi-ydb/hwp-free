"""Paragraph margins on HWP 5 table-only hosts, in synthetic documents."""
import struct
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / 'scripts'), str(ROOT / 'tests')]
from test_hwp5_floating_tables import W, marker, table
import hwp5_builder as h
from hwp_docx_ai import converter_hwp5, hwp5_records as hw, verifier
from hwp_docx_ai.hwpx_writer import docx_to_hwpx


def doc_info():
    records = []
    shape = 0
    for tag, level, data in hw.records(h.doc_info([], [(0, 0), (0, 0)])):
        if tag == 0x19:
            if shape == 1:
                data = bytearray(data)
                struct.pack_into('<ii', data, 16, 1270, 1930)
            shape += 1
        records.append(h.record(tag, data, level))
    return b''.join(records)


class TableSpacing(unittest.TestCase):
    def convert(self, tables, prefix='', suffix='', previous=b'', reverse=False):
        host = h.paragraph(prefix + marker() * len(tables) + suffix, 1, 8200)
        raw = previous + host + b''.join(tables) + h.paragraph('END', 0, 16800)
        with tempfile.TemporaryDirectory() as tmp:
            src, dst = Path(tmp)/'input.hwp', Path(tmp)/'output.docx'
            src.write_bytes(h.compound_file({'FileHeader': h.file_header(), 'DocInfo': doc_info(),
                                             'BodyText/Section0': h.pad_stream(raw)}))
            converter_hwp5.convert_to_docx(src, dst)
            result = verifier.verify(dst, src)
            self.assertTrue(result['ok'], result)
            if reverse:
                out = dst.with_suffix('.hwpx')
                result = docx_to_hwpx(dst, out)
                self.assertTrue(result['ok'], result)
                with zipfile.ZipFile(out) as z:
                    self.assertNotIn(b'lineBreak', z.read('Contents/section0.xml'))
            with zipfile.ZipFile(dst) as z:
                return ET.fromstring(z.read('word/document.xml')).find(W+'body')

    def margin_hosts(self, body):
        hosts = []
        for p in body.findall(W+'p'):
            spacing = p.find(W+'pPr/'+W+'spacing')
            if spacing is None:
                continue
            margins = tuple(spacing.get(W+k, '0') for k in ('before', 'after'))
            if margins != ('0', '0'):
                self.assertEqual(margins, ('127', '193'))
                hosts.append(p)
        return hosts

    def test_margins_with_or_without_offset(self):
        for y in (0, 2150):
            with self.subTest(y=y):
                body = self.convert([table('A', wrap=1, y=y)])
                self.assertEqual(self.margin_hosts(body), [body[0]])
                self.assertEqual(body[0].find(W+'pPr/'+W+'spacing').get(W+'line'), str(max(1, y//5)))
                self.assertEqual(body[1].tag, W+'tbl')
                self.assertEqual(''.join(body[2].itertext()), 'END')

    def test_single_inline_table_keeps_host_margins(self):
        body = self.convert([table('INLINE', inline=True)])
        self.assertEqual(self.margin_hosts(body), [body[0]])
        self.assertEqual(body[1].tag, W+'tbl')

    def test_margins_once_for_multiple_tables_and_reordered_title(self):
        for title in (False, True):
            with self.subTest(title=title):
                first = table('A', inline=title, wrap=1, height=1850)
                body = self.convert([table('B', wrap=1, y=5475, height=7600), first])
                self.assertEqual([''.join(t.itertext()) for t in body.findall(W+'tbl')], ['A', 'B'])
                self.assertEqual(self.margin_hosts(body), [body[0]])
                self.assertEqual(body[list(body).index(body.findall(W+'tbl')[1])-1]
                                 .find(W+'pPr/'+W+'spacing').get(W+'line'), '725')

    def test_content_owns_its_own_margins(self):
        for prefix, suffix in [('TEXT', ''), ('', 'TEXT')]:
            with self.subTest(prefix=prefix, suffix=suffix):
                body = self.convert([table('A', wrap=1, y=2950)], prefix, suffix)
                self.assertEqual([''.join(p.itertext()) for p in self.margin_hosts(body)], ['TEXT'])

    def test_clearance_with_margins_remains_layout_only(self):
        prev = h.paragraph(marker(), 0) + table('FLOAT', y=1325, height=6550)
        body = self.convert([table('BLOCK', wrap=1, y=875)], previous=prev, reverse=True)
        self.assertEqual(self.margin_hosts(body), [body[1]])
        self.assertEqual(body[1].find(W+'r/'+W+'br').get(W+'clear'), 'all')
