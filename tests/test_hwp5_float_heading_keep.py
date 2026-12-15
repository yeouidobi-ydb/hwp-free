"""Pagination for a small title and subsequent floating table groups."""
import struct
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile
from lxml import etree

ROOT=Path(__file__).resolve().parents[1]
sys.path[:0]=[str(ROOT/'scripts'),str(ROOT/'tests')]
import hwp5_builder as h
from test_hwp5_floating_tables import marker, table, W
from hwp_docx_ai import converter_hwp5, hwp5_records as hw, verifier


def multi_table():
    ctrl=bytearray(40)
    struct.pack_into('<4sIiiII',ctrl,0,b' lbt',(2<<3)|(2<<8),1800,0,18000,9000)
    data=struct.pack('<I3H4H',0,5,1,0,0,0,0,0)+struct.pack('<HHH',0,1,0)+bytes(8)
    children=h.record(0x4d,data,2)
    for row in range(5):
        cell=bytearray(40)
        struct.pack_into('<4H2I',cell,8,0,row,1,1,18000,1800)
        struct.pack_into('<H',cell,32,1)
        children+=h.record(0x48,cell,2)
        for tag,level,payload in hw.records(h.paragraph('ROW'+str(row),0)):
            children+=h.record(tag,payload,level+2)
    return h.record(0x47,ctrl,1)+children


def convert(body):
    with tempfile.TemporaryDirectory() as d:
        src,dst=Path(d)/'input.hwp',Path(d)/'output.docx'
        src.write_bytes(h.compound_file({'FileHeader':h.file_header(),'DocInfo':h.doc_info([],[(0,0)]),
                                       'BodyText/Section0':h.pad_stream(body)}))
        converter_hwp5.convert_to_docx(src,dst)
        assert verifier.verify(dst,src)['ok']
        with ZipFile(dst) as z:
            return etree.fromstring(z.read('word/document.xml')),etree.fromstring(z.read('word/settings.xml'))


def grouped(extra=b''):
    heading=table('TITLE',wrap=1,y=400,width=10000,height=1800)
    peer=table('PEER',wrap=3,x=20500,y=250,width=18000,height=9000)
    return h.paragraph(marker()*3,0,3000)+heading+multi_table()+peer+extra+h.paragraph('END',0,16000)


def test_compact_group_enables_nosplit_compat():
    root,settings=convert(grouped())
    assert settings.find(W+'compat/'+W+'doNotBreakWrappedTables') is not None
    assert [''.join(t.itertext()) for t in root.findall('.//'+W+'body/'+W+'tbl')]==['TITLE','ROW0ROW1ROW2ROW3ROW4','PEER']


def test_large_float_disables_document_compat():
    large=h.paragraph(marker(),0,20000)+table('LARGE',wrap=0,width=18000,height=40000)
    _,settings=convert(grouped(large))
    assert settings.find(W+'compat/'+W+'doNotBreakWrappedTables') is None


def test_following_float_is_linked_and_page_start_is_respected():
    title=h.paragraph(marker(),0,2000)+table('TITLE',wrap=1,width=10000,height=1800)
    for y,expected in ((5000,True),(0,False)):
        body,_=convert(title+h.paragraph(marker(),0,y)+table('FLOAT',wrap=0,width=18000,height=9000))
        blocks=list(body.find(W+'body'))
        tab=next(i for i,x in enumerate(blocks) if x.tag==W+'tbl' and ''.join(x.itertext())=='TITLE')
        row=blocks[tab].find(W+'tr')
        val=row.find('.//'+W+'keepNext').get(W+'val','1')
        assert (val not in ('0','false'))==expected
        if expected:
            assert blocks[tab+1].find(W+'pPr/'+W+'keepNext').get(W+'val','1') not in ('0','false')
