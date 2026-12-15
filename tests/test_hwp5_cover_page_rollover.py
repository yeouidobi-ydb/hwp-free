"""Stored page rollover after a full-page inline table."""
import sys
import struct
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT=Path(__file__).resolve().parents[1]
sys.path[:0]=[str(ROOT/'scripts'),str(ROOT/'tests')]
from test_hwp5_floating_tables import W, marker, table
import hwp5_builder as h
from hwp_docx_ai import converter_hwp5

class CoverRollover(unittest.TestCase):
    def convert(self, height=60000, prior_y=0, next_y=0, inline=True, columns=1, page=None):
        column_marker=struct.pack('<H4s8xH',2,b'dloc',2).decode('utf-16le') if columns>1 else ''
        column_control=h.record(0x47,b'dloc'+struct.pack('<HH',columns<<2,0)+bytes(12),1) if columns>1 else b''
        section_marker=struct.pack('<H4s8xH',2,b'dces',2).decode('utf-16le') if page else ''
        section_control=(h.record(0x47,b'dces'+bytes(36),1)+h.record(0x49,struct.pack('<10I',*page),2)) if page else b''
        raw=(h.paragraph(section_marker+column_marker+marker(),0,prior_y)+section_control+column_control+table('COVER',inline=inline,width=30000,height=height)
             +h.paragraph('NEXT',0,next_y))
        with tempfile.TemporaryDirectory() as tmp:
            src,dst=Path(tmp)/'in.hwp',Path(tmp)/'out.docx'
            src.write_bytes(h.compound_file({'FileHeader':h.file_header(),'DocInfo':h.doc_info([],[(0,0)]),
                                            'BodyText/Section0':h.pad_stream(raw)}))
            converter_hwp5.convert_to_docx(src,dst)
            with zipfile.ZipFile(dst) as z:
                root=ET.fromstring(z.read('word/document.xml'))
        return next(p for p in root.iter(W+'p') if ''.join(p.itertext())=='NEXT')

    def test_page_sized_cover_with_saved_top(self):
        p=self.convert()
        self.assertIsNotNone(p.find(W+'pPr/'+W+'pageBreakBefore'))
        self.assertNotEqual(p.find(W+'pPr/'+W+'pageBreakBefore').get(W+'val'),'0')

    def test_small_table_does_not_force_page(self):
        p=self.convert(height=12000)
        br=p.find(W+'pPr/'+W+'pageBreakBefore')
        self.assertTrue(br is None or br.get(W+'val')=='0')

    def test_nonzero_next_position_does_not_force_page(self):
        p=self.convert(next_y=23000)
        br=p.find(W+'pPr/'+W+'pageBreakBefore')
        self.assertTrue(br is None or br.get(W+'val')=='0')

    def test_floating_cover_does_not_force_page(self):
        p=self.convert(inline=False)
        br=p.find(W+'pPr/'+W+'pageBreakBefore')
        self.assertTrue(br is None or br.get(W+'val')=='0')

    def test_column_rollover_does_not_force_page(self):
        p=self.convert(columns=2)
        br=p.find(W+'pPr/'+W+'pageBreakBefore')
        self.assertTrue(br is None or br.get(W+'val')=='0')

    def test_uses_current_section_height_for_small_page(self):
        p=self.convert(height=43000,page=(50000,70000,1000,1000,5000,5000,5000,5000,0,0))
        br=p.find(W+'pPr/'+W+'pageBreakBefore')
        self.assertTrue(br is not None and br.get(W+'val')!='0')

    def test_uses_current_section_height_for_large_page(self):
        p=self.convert(height=60000,page=(50000,90000,1000,1000,3500,3500,3500,3500,0,0))
        br=p.find(W+'pPr/'+W+'pageBreakBefore')
        self.assertTrue(br is None or br.get(W+'val')=='0')
