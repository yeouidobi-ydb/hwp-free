import sys, struct, tempfile, unittest, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT=Path(__file__).resolve().parents[1]
sys.path[:0]=[str(ROOT/'scripts'),str(ROOT/'tests')]
from hwp_docx_ai import converter_hwp5
import hwp5_builder as h
from hwp_docx_ai import hwp5_records as hw

def marker():
    return struct.pack('<H4s8xH',11,b' lbt',11).decode('utf-16le')

def table(label,inline=False,x=0,y=0,wrap=0):
    ctrl=bytearray(40)
    flags=int(inline)|(wrap<<21)|(2<<3)|(2<<8)
    struct.pack_into('<4sIiiII',ctrl,0,b' lbt',flags,y,x,10000,2000)
    data=struct.pack('<I3H4H',0,1,1,0,0,0,0,0)+struct.pack('<HHH',0,1,0)
    cell=bytearray(40)
    struct.pack_into('<4H2I',cell,8,0,0,1,1,10000,2000)
    struct.pack_into('<H',cell,32,1)
    children=h.record(0x4d,data,2)+h.record(0x48,cell,2)
    for tag,level,payload in hw.records(h.paragraph(label,0)):
        children+=h.record(tag,payload,level+2)
    return h.record(0x47,ctrl,1)+children
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

class FloatingTables(unittest.TestCase):
    def convert(self, tables, blanks=0):
        body=h.paragraph('HOST'+marker()*len(tables),0)+b''.join(tables)
        body+=b''.join(h.paragraph('',0,1600*(i+1)) for i in range(blanks))
        body+=h.paragraph('AFTER',0,1600*(blanks+1))
        with tempfile.TemporaryDirectory() as d:
            src=Path(d)/'x.hwp'; dst=Path(d)/'x.docx'
            src.write_bytes(h.compound_file({'FileHeader':h.file_header(),'DocInfo':h.doc_info([],[(0,0)]),'BodyText/Section0':h.pad_stream(body)}))
            report=converter_hwp5.convert_to_docx(src,dst)
            with zipfile.ZipFile(dst) as z: root=ET.fromstring(z.read('word/document.xml'))
        return root.find(W+'body'),report
    def test_multiple_offsets_and_inline_order(self):
        body,report=self.convert([table('LEFT',x=-500,y=7200,wrap=1),table('RIGHT',x=19500,y=7200,wrap=3),table('INLINE',inline=True)],6)
        tables=body.findall(W+'tbl')
        self.assertEqual([''.join(t.itertext()) for t in tables],['LEFT','RIGHT','INLINE'])
        poses=[t.find(W+'tblPr/'+W+'tblpPr') for t in tables]
        self.assertEqual([(p.get(W+'tblpX'),p.get(W+'tblpY')) for p in poses[:2]],[('-100','1440'),('3900','1440')])
        self.assertIsNone(poses[2])
        self.assertTrue(all(t.find(W+'tblPr/'+W+'tblInd') is None for t in tables[:2]))
        self.assertEqual(sum(i['code']=='floating_table_wrap_approximation' for i in report['issues']),2)
        self.assertGreaterEqual(len(body.findall(W+'p')),7)
    def test_external_margins_and_overlap_restriction(self):
        floats=[]
        for restriction in (False,True):
            raw=bytearray(table('OBJECT',x=500))
            flags=struct.unpack_from('<I',raw,8)[0] | (1<<14) | ((1<<13) if restriction else 0)
            struct.pack_into('<I',raw,8,flags)
            struct.pack_into('<4H',raw,32,50,100,150,200)
            floats.append(bytes(raw))
        body,_=self.convert(floats)
        tables=body.findall(W+'tbl')
        pos=tables[0].find(W+'tblPr/'+W+'tblpPr')
        self.assertEqual([pos.get(W+n) for n in ('leftFromText','rightFromText','topFromText','bottomFromText')],['10','20','30','40'])
        self.assertEqual([t.find(W+'tblPr/'+W+'tblOverlap').get(W+'val') for t in tables],['overlap','never'])

    def test_normal_top_bottom_flow_and_ambiguous_offsets(self):
        plain=table('FLOW',wrap=1)
        ambiguous=bytearray(table('AMBIGUOUS',x=500))
        struct.pack_into('<I',ambiguous,8,0)
        body,report=self.convert([plain,bytes(ambiguous)])
        self.assertTrue(all(t.find(W+'tblPr/'+W+'tblpPr') is None for t in body.findall(W+'tbl')))
        self.assertIn('floating_table_unsupported',[i['code'] for i in report['issues']])

    def test_zero_default_and_large_are_not_floated(self):
        raw=bytearray(table('DEFAULT'))
        struct.pack_into('<I',raw,8,0)
        large=bytearray(table('LARGE'))
        struct.pack_into('<I',large,24,999999)
        body,report=self.convert([bytes(raw),bytes(large)])
        self.assertTrue(all(t.find(W+'tblPr/'+W+'tblpPr') is None for t in body.findall(W+'tbl')))
        self.assertIn('floating_table_unsupported',[i['code'] for i in report['issues']])

if __name__=='__main__': unittest.main()
