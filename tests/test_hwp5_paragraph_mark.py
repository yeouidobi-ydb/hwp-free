"""HWP paragraph mark character shape should survive Word conversion."""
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

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def info():
    records = []
    for tag, level, raw in hw.records(h.doc_info([], [(0, 0)])):
        if tag == 0x3ff:
            break
        records.append(h.record(tag, raw, level))
        if tag == 0x15:
            second = bytearray(raw)
            struct.pack_into('<i', second, 42, 1600)
            struct.pack_into('<I', second, 52, 0x0000aa)
            records.append(h.record(tag, second, level))
    return h.pad_stream(b''.join(records))


def source(text, runs):
    node = h.paragraph(text, 0)
    output = []
    for tag, level, data in hw.records(node):
        if tag == 0x44:
            data = b''.join(struct.pack('<II', *run) for run in runs)
        output.append(h.record(tag, data, level))
    return b''.join(output)


def convert(raw):
    with tempfile.TemporaryDirectory() as tmp:
        src, dst = Path(tmp)/'input.hwp', Path(tmp)/'output.docx'
        src.write_bytes(h.compound_file({'FileHeader': h.file_header(), 'DocInfo': info(),
                                        'BodyText/Section0': h.pad_stream(raw)}))
        converter_hwp5.convert_to_docx(src, dst)
        assert verifier.verify(dst, src)['ok']
        with zipfile.ZipFile(dst) as z:
            return ET.fromstring(z.read('word/document.xml')).find(W+'body/'+W+'p')


class ParagraphMark(unittest.TestCase):
    def test_empty_looking_space_uses_mark_shape(self):
        p = convert(source(' ', [(0, 0), (1, 1)]))
        self.assertEqual(p.find(W+'pPr/'+W+'rPr/'+W+'sz').get(W+'val'), '32')
        self.assertEqual(p.find(W+'pPr/'+W+'rPr/'+W+'color').get(W+'val'), 'AA0000')
        self.assertEqual(p.find(W+'r/'+W+'rPr/'+W+'sz').get(W+'val'), '20')

    def test_run_after_end_is_ignored(self):
        p = convert(source(' ', [(0, 0), (1, 1), (9, 0)]))
        self.assertEqual(p.find(W+'pPr/'+W+'rPr/'+W+'sz').get(W+'val'), '32')

    def test_visible_text_retains_existing_paragraph_format(self):
        p = convert(source('text', [(0, 0), (4, 1)]))
        self.assertEqual(p.find(W+'pPr/'+W+'rPr/'+W+'sz').get(W+'val'), '20')
        self.assertEqual(p.find(W+'r/'+W+'rPr/'+W+'sz').get(W+'val'), '20')

    def test_invalid_end_shape_keeps_previous_fallback(self):
        p = convert(source(' ', [(0, 0), (1, 9)]))
        self.assertEqual(p.find(W+'pPr/'+W+'rPr/'+W+'sz').get(W+'val'), '20')

    def test_empty_and_missing_shape_record(self):
        p = convert(source('', [(0, 1)]))
        self.assertEqual(p.find(W+'pPr/'+W+'rPr/'+W+'sz').get(W+'val'), '32')
        p = convert(source('', []))
        self.assertEqual(p.find(W+'pPr/'+W+'rPr/'+W+'sz').get(W+'val'), '20')


if __name__ == '__main__':
    unittest.main()
