import sys, struct, tempfile, unittest, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT=Path(__file__).resolve().parents[1]
sys.path[:0]=[str(ROOT/'scripts'),str(ROOT/'tests')]
from hwp_docx_ai import converter_hwp5, verifier
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
import hwp5_builder as h
from hwp_docx_ai import hwp5_records as hw

def marker():
    return struct.pack('<H4s8xH',11,b' lbt',11).decode('utf-16le')

def table(label,inline=False,x=0,y=0,wrap=0,width=10000,height=2000):
    ctrl=bytearray(40)
    flags=int(inline)|(wrap<<21)|(2<<3)|(2<<8)
    struct.pack_into('<4sIiiII',ctrl,0,b' lbt',flags,y,x,width,height)
    data=struct.pack('<I3H4H',0,1,1,0,0,0,0,0)+struct.pack('<HHH',0,1,0)
    cell=bytearray(40)
    struct.pack_into('<4H2I',cell,8,0,0,1,1,width,height)
    struct.pack_into('<H',cell,32,1)
    children=h.record(0x4d,data,2)+h.record(0x48,cell,2)
    for tag,level,payload in hw.records(h.paragraph(label,0)):
        children+=h.record(tag,payload,level+2)
    return h.record(0x47,ctrl,1)+children
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

class FloatingTables(unittest.TestCase):
    def convert(self, tables, blanks=0, host='HOST', verify=False):
        body=h.paragraph(host+marker()*len(tables),0)+b''.join(tables)
        body+=b''.join(h.paragraph('',0,1600*(i+1)) for i in range(blanks))
        body+=h.paragraph('AFTER',0,1600*(blanks+1))
        with tempfile.TemporaryDirectory() as d:
            src=Path(d)/'x.hwp'; dst=Path(d)/'x.docx'
            src.write_bytes(h.compound_file({'FileHeader':h.file_header(),'DocInfo':h.doc_info([],[(0,0)]),'BodyText/Section0':h.pad_stream(body)}))
            report=converter_hwp5.convert_to_docx(src,dst)
            if verify:
                result=verifier.verify(dst,src)
                self.assertTrue(result['ok'],result)
            with zipfile.ZipFile(dst) as z: root=ET.fromstring(z.read('word/document.xml'))
        return root.find(W+'body'),report

    def test_top_bottom_box_follows_inline_heading_and_reserves_only_remaining_gap(self):
        body,report=self.convert([table('BOX',wrap=1,x=825,y=4800,width=18400,height=7600),
                                  table('TITLE',inline=True,width=9600,height=2800)],host='',verify=True)
        title,box=body.findall(W+'tbl')
        self.assertEqual([''.join(t.itertext()) for t in (title,box)],['TITLE','BOX'])
        self.assertIsNone(body.find('.//'+W+'tblpPr'))
        self.assertEqual(box.find(W+'tblPr/'+W+'tblInd').get(W+'w'),'165')
        self.assertNotIn(title.find('.//'+W+'keepNext').get(W+'val'),('0','false'))
        gap=body[list(body).index(box)-1].find(W+'pPr')
        self.assertIsNotNone(gap.find(W+'keepNext'))
        self.assertEqual(gap.find(W+'spacing').get(W+'line'),'400')
        self.assertIn('top_bottom_table_flow',[i['code'] for i in report['issues']])

    def test_negative_float_does_not_rise_into_its_own_flow_heading(self):
        body,report=self.convert([table('TITLE',wrap=1,y=1250),table('BOX',wrap=0,y=-1650,height=8400)],
                                 host='',verify=True)
        title,box=body.findall(W+'tbl')
        self.assertIsNone(title.find(W+'tblPr/'+W+'tblpPr'))
        self.assertEqual(box.find(W+'tblPr/'+W+'tblpPr').get(W+'tblpY'),'0')
        self.assertIn('floating_table_below_title',[i['code'] for i in report['issues']])

    def test_flow_order_does_not_cross_text_or_assume_tiny_offsets_are_below_a_title(self):
        for host,y in (('HOST',4500),('',45)):
            with self.subTest(host=host,y=y):
                body,_=self.convert([table('BOX',wrap=1,y=y),table('TITLE',inline=True)],host=host,verify=True)
                self.assertEqual([''.join(t.itertext()) for t in body.findall(W+'tbl')],['BOX','TITLE'])

    def test_negative_top_bottom_offset_stays_in_flow(self):
        body,_=self.convert([table('BOX',wrap=1,y=-3750)],host='',verify=True)
        self.assertIsNone(body.find('.//'+W+'tblpPr'))
        self.assertEqual(body[0].tag,W+'tbl')

    def test_order_and_clearance_after_same_host_pair(self):
        body,_=self.convert([table('NEXT',wrap=1,y=6800),table('LEFT',wrap=1,y=1400,height=4500),
                             table('RIGHT',wrap=1,x=19000,y=1400)],host='',verify=True)
        tables=body.findall(W+'tbl')
        self.assertEqual([''.join(t.itertext()) for t in tables],['LEFT','RIGHT','NEXT'])
        spacer=body[list(body).index(tables[-1])-1]
        self.assertEqual(spacer.find(W+'pPr/'+W+'spacing').get(W+'line'),'180')
        self.assertEqual(spacer.find(W+'r/'+W+'br').get(W+'clear'),'all')

    def test_only_layout_break_is_ignored_across_empty_paragraphs(self):
        raw=h.paragraph(marker()*2,0)+table('LEFT',y=2350)+table('RIGHT',wrap=3,x=16800,y=2350)
        raw+=b''.join(h.paragraph('',0,1600*i) for i in range(1,4))
        raw+=h.paragraph(marker(),0,6400)+table('TITLE',wrap=1)
        with tempfile.TemporaryDirectory() as d:
            src=Path(d)/'x.hwp'; dst=Path(d)/'x.docx'
            src.write_bytes(h.compound_file({'FileHeader':h.file_header(),'DocInfo':h.doc_info([],[(0,0)]),'BodyText/Section0':h.pad_stream(raw)}))
            converter_hwp5.convert_to_docx(src,dst)
            with zipfile.ZipFile(dst) as z:
                parts={name:z.read(name) for name in z.namelist()}
            xml=parts['word/document.xml']
            self.assertEqual(xml.count(b'w:clear="all"'),1)
            for name,new,expected in [('layout',xml,0),('ordinary',xml.replace(b' w:clear="all"',b''),1),
                                      ('styled',xml.replace(b'w:before="0" w:after="0"',b'w:before="1" w:after="0"'),1)]:
                with self.subTest(name=name):
                    edited=Path(d)/(name+'.docx')
                    with zipfile.ZipFile(edited,'w') as z:
                        for part,data in parts.items():
                            z.writestr(part,new if part=='word/document.xml' else data)
                    self.assertEqual(verifier.verify(edited,src)['ok'],not expected)
                    out=edited.with_suffix('.hwpx')
                    result=docx_to_hwpx(edited,out)
                    self.assertTrue(result['ok'],result)
                    with zipfile.ZipFile(out) as z:
                        self.assertEqual(z.read('Contents/section0.xml').count(b'lineBreak'),expected)

    def test_non_paragraph_or_aligned_top_bottom_still_floats(self):
        for bits in (0,1<<3,(2<<3)|(1<<5)):
            raw=bytearray(table('OBJECT',wrap=1,y=500))
            struct.pack_into('<I',raw,8,(1<<21)|(2<<8)|bits)
            body,_=self.convert([bytes(raw)],host='',verify=True)
            self.assertIsNotNone(body.find('.//'+W+'tblpPr'))

    def test_horizontal_position_must_be_representable_in_flow(self):
        cases=[(0,0,2000,4200,'page','400'),(1,0,1000,4200,'margin','200'),
               (2,3,0,4200,'text','inside'),(2,4,0,4200,'text','outside'),
               (3,0,-500,4200,'text','-100'),(2,1,0,4200,None,'center'),
               (3,2,0,4200,None,'right'),(0,0,0,0,None,'left'),(1,0,0,0,None,'left')]
        for rel,align,x,y,anchor,expected in cases:
            with self.subTest(rel=rel,align=align,x=x,y=y):
                raw=bytearray(table('BOX',wrap=1,y=y,x=x))
                struct.pack_into('<I',raw,8,(1<<21)|(2<<3)|(rel<<8)|(align<<10))
                body,_=self.convert([bytes(raw)],host='',verify=True)
                pr=body.find(W+'tbl/'+W+'tblPr')
                pos=pr.find(W+'tblpPr')
                if anchor:
                    self.assertEqual(pos.get(W+'horzAnchor'),anchor)
                    self.assertEqual(pos.get(W+('tblpXSpec' if align else 'tblpX')),expected)
                    self.assertIsNone(pr.find(W+'tblInd'))
                    self.assertEqual(body[0].tag,W+'tbl')
                else:
                    self.assertIsNone(pos)
                    self.assertEqual(pr.find(W+'jc').get(W+'val'),expected)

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
