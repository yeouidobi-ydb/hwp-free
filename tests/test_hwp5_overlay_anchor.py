import sys,struct,unittest,tempfile,zipfile
from pathlib import Path
from xml.etree import ElementTree as E
ROOT=Path(__file__).resolve().parents[1];sys.path[:0]=[str(ROOT/'scripts'),str(ROOT/'tests')]
import hwp5_builder as h
from test_hwp5_shape_hosts import drawing, MARKER
from test_hwp5_floating_tables import table,marker
from hwp_docx_ai import converter_hwp5,hwp5_records as hw
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
V='{urn:schemas-microsoft-com:vml}'

def sample(x=9800,y=19800, shape_height=1800, text=''):
    # Synthetic content origin top 7000; first line 12000.
    section=h.paragraph(struct.pack('<H4s8xH',2,b'dces',2).decode('utf-16le'),0)+h.record(0x47,b'dces'+bytes(36),1)+h.record(0x49,struct.pack('<10I',59500,84200,6000,6000,5000,5000,2000,2000,0,0),2)
    raw=bytearray(drawing('TEXT'))
    struct.pack_into('<IiiII',raw,8,3<<21,y,x,5000,shape_height)
    return section+h.paragraph(text+MARKER+marker(),0,12000)+bytes(raw)+table('CELL',inline=True,width=30000,height=11000)

class ShapeAnchor(unittest.TestCase):
    def convert(self,raw):
        with tempfile.TemporaryDirectory() as d:
            src=Path(d)/'a.hwp';dst=Path(d)/'a.docx'
            src.write_bytes(h.compound_file({'FileHeader':h.file_header(),'DocInfo':h.doc_info([],[(0,0)]),'BodyText/Section0':h.pad_stream(raw)}))
            converter_hwp5.convert_to_docx(src,dst)
            with zipfile.ZipFile(dst) as z:return E.fromstring(z.read('word/document.xml')).find(W+'body')
    def test_overlay_is_anchored_to_table_host(self):
        body=self.convert(sample())
        shp=body.find('.//'+V+'rect'); style=shp.get('style')
        self.assertIn('position:absolute',style)
        self.assertIn('mso-position-horizontal-relative:page',style)
        self.assertIn('margin-left:98.000pt',style)
        self.assertIn('mso-position-vertical-relative:line',style)
        self.assertIn('margin-top:8.000pt',style)
        p=next(e for e in body if e.find('.//'+V+'rect') is not None)
        self.assertIsNotNone(p.find(W+'pPr/'+W+'keepNext'))
        self.assertEqual(list(body)[list(body).index(p)+1].tag,W+'tbl')
    def test_standalone_or_nonoverlap_is_unchanged(self):
        for raw in (sample(x=48000), sample(y=8000), sample(text='visible')):
            with self.subTest(raw=raw[:8]):
                body=self.convert(raw);self.assertNotIn('position:absolute',body.find('.//'+V+'rect').get('style'))
if __name__=='__main__':unittest.main()
