"""Source table captions must retain their own paragraph marks and text."""
import struct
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
from test_hwp5_floating_tables import W, marker, table


def captioned_table(captions, side=3):
    record = table('CELL', inline=True, width=15000, height=3000)
    # The caption list precedes the TABLE record and uses separate paragraphs.
    caption = h.record(0x48, struct.pack('<3I12x', len(captions), 0, side), 2)
    for text in captions:
        caption += b''.join(h.record(tag, data, level + 2)
                            for tag, level, data in hw.records(h.paragraph(text, 0)))
    return record[:44] + caption + record[44:]


class CaptionParagraphs(unittest.TestCase):
    def convert(self, captions, side=3, body_blanks=0, char_size=None):
        raw = h.paragraph(marker(), 0) + captioned_table(captions, side)
        raw += b''.join(h.paragraph('', 0) for _ in range(body_blanks))
        raw += h.paragraph('AFTER', 0)
        info = []
        for tag, level, data in hw.records(h.doc_info([], [(0, 0)])):
            if tag == 0x15 and char_size is not None:
                data = bytearray(data)
                struct.pack_into('<i', data, 42, char_size)
            info.append(h.record(tag, data, level))
        with tempfile.TemporaryDirectory() as d:
            src, dst = Path(d) / 'input.hwp', Path(d) / 'output.docx'
            src.write_bytes(h.compound_file({
                'FileHeader': h.file_header(),
                'DocInfo': h.pad_stream(b''.join(info)),
                'BodyText/Section0': h.pad_stream(raw),
            }))
            converter_hwp5.convert_to_docx(src, dst)
            self.assertTrue(verifier.verify(dst, src)['ok'])
            with zipfile.ZipFile(dst) as z:
                body = ET.fromstring(z.read('word/document.xml')).find(W + 'body')
        return list(body)

    def test_four_empty_bottom_caption_paragraphs_are_source_paragraphs(self):
        nodes = self.convert(['', '', '', ''], body_blanks=1)
        table_index = next(i for i, node in enumerate(nodes) if node.tag == W + 'tbl')
        caption_and_body = nodes[table_index + 1:table_index + 6]
        self.assertEqual(len(caption_and_body), 5)
        for node in caption_and_body:
            self.assertEqual(node.tag, W + 'p')
            self.assertFalse(''.join(node.itertext()).strip())
            self.assertIsNotNone(node.find(W + 'pPr/' + W + 'spacing'))
            self.assertIsNotNone(node.find(W + 'pPr/' + W + 'rPr/' + W + 'sz'))
        self.assertEqual(''.join(nodes[table_index + 6].itertext()), 'AFTER')

    def test_nonempty_and_top_captions_are_preserved(self):
        for side in (2, 3):
            with self.subTest(side=side):
                nodes = self.convert(['CAPTION', '', 'TAIL'], side=side)
                body_text = [''.join(p.itertext()) for p in nodes if p.tag == W + 'p']
                self.assertIn('CAPTION', body_text)
                self.assertIn('TAIL', body_text)
                self.assertIn('AFTER', body_text)
                self.assertLess(body_text.index('CAPTION'), body_text.index('TAIL'))

    def test_empty_caption_uses_its_small_source_character_size(self):
        nodes = self.convert(['', '', '', ''], char_size=300)
        table_index = next(i for i, node in enumerate(nodes) if node.tag == W + 'tbl')
        for node in nodes[table_index + 1:table_index + 5]:
            mark = node.find(W + 'pPr/' + W + 'rPr/' + W + 'sz')
            self.assertEqual(mark.get(W + 'val'), '6')
            spacing = node.find(W + 'pPr/' + W + 'spacing')
            self.assertEqual(spacing.get(W + 'before'), '0')
            self.assertEqual(spacing.get(W + 'after'), '0')


if __name__ == '__main__':
    unittest.main()
