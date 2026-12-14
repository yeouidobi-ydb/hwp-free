"""Synthetic HWP 5 drawing hosts and caption boundaries."""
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
from hwp_docx_ai import converter_hwp5, hwp5_records as hw

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MARKER = struct.pack('<H4s8xH', 11, b' osg', 11).decode('utf-16le')


def nested(text, level):
    return b''.join(h.record(t, v, l + level) for t, l, v in hw.records(h.paragraph(text, 0)))


def drawing(label, caption=None):
    header = struct.pack('<4sIiiII', b' osg', 3 << 21, 0, 0, 5000, 3000) + bytes(16)
    comp = bytearray(128)
    struct.pack_into('<8s', comp, 0, b'cer$cer$')
    struct.pack_into('<4i', comp, 20, 5000, 3000, 5000, 3000)
    struct.pack_into('<6d', comp, 52, 1, 0, 0, 0, 1, 0)
    data = h.record(0x47, header, 1)
    if caption is not None:
        data += h.record(0x48, bytes(24), 2) + nested(caption, 2)
    return data + h.record(0x4c, comp, 2) + h.record(0x48, bytes(24), 3) + nested(label, 3)


def doc_info():
    records = []
    for tag, level, data in hw.records(h.doc_info([0x2022], [(0, 0), (3, 1)])):
        if tag == 0x19:
            data = bytearray(data)
            struct.pack_into('<3i', data, 12, -2000, 1200, 1700)
        records.append(h.record(tag, data, level))
    return b''.join(records)


class ShapeHosts(unittest.TestCase):
    def convert(self, raw):
        with tempfile.TemporaryDirectory() as tmp:
            src, dst = Path(tmp)/'input.hwp', Path(tmp)/'output.docx'
            src.write_bytes(h.compound_file({'FileHeader': h.file_header(), 'DocInfo': doc_info(),
                                             'BodyText/Section0': h.pad_stream(raw)}))
            converter_hwp5.convert_to_docx(src, dst)
            with zipfile.ZipFile(dst) as z:
                body = ET.fromstring(z.read('word/document.xml')).find(W+'body')
            return body.findall(W+'p')

    def check_host(self, p):
        pp = p.find(W+'pPr')
        self.assertIsNotNone(pp)
        self.assertIsNotNone(pp.find(W+'spacing'))
        self.assertIsNotNone(pp.find(W+'rPr/'+W+'sz'))
        self.assertEqual(pp.find(W+'ind').get(W+'hanging'), '200')

    def test_shared_host(self):
        labels = ['A', '', 'C', 'D']
        raw = h.paragraph(MARKER * len(labels), 0) + b''.join(map(drawing, labels))
        ps = self.convert(raw + h.paragraph('', 0))
        self.assertEqual(len(ps), 2)
        self.check_host(ps[0])
        self.check_host(ps[1])
        boxes = ps[0].findall('.//'+W+'txbxContent')
        self.assertEqual([''.join(b.itertext()) for b in boxes], labels)
        self.assertEqual(len(ps[1].findall('.//'+W+'pict')), 0)

    def test_mixed_text_split(self):
        header = bytearray(h.paragraph('lead' + MARKER, 1))
        header[15] = 4  # page break in PARA_HEADER
        ps = self.convert(bytes(header) + drawing('note'))
        self.assertEqual([''.join(p.itertext()) for p in ps], ['lead', 'note'])
        self.check_host(ps[1])
        self.assertIsNotNone(ps[0].find(W+'pPr/'+W+'numPr'))
        margins = [tuple(p.find(W+'pPr/'+W+'spacing').get(W+k) for k in ('before', 'after')) for p in ps]
        self.assertEqual(margins, [('120', '170'), ('0', '0')])
        self.assertIsNone(ps[1].find(W+'pPr/'+W+'numPr'))
        self.assertEqual([p.find(W+'pPr/'+W+'pageBreakBefore').get(W+'val') for p in ps], ['1', '0'])

    def test_caption_stays_separate(self):
        ps = self.convert(h.paragraph(MARKER * 2, 0) + drawing('A') + drawing('B', 'caption'))
        self.assertEqual([''.join(p.itertext()) for p in ps], ['A', 'B', 'caption'])
        for p in ps:
            self.check_host(p)


if __name__ == '__main__':
    unittest.main()
