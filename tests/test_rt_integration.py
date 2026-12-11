"""Stage C/D/E integration: Word relationships, formatting, lists, links, pictures and new tables.

Each test edits the prepared DOCX the way Word would and runs the real
roundtrip command; the alignment path's conservation gate checks the content.
"""
from __future__ import annotations

import hashlib
import struct
import unittest
import zlib
from zipfile import ZipFile

from lxml import etree as ET

import test_roundtrip_v2 as V2
from test_roundtrip_v2 import h, para, w, SECTION

from hwp_docx_ai.hwpx_rt_formatting import TemplateHeaderAppender

HH = 'http://www.hancom.co.kr/hwpml/2011/head'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'


def png_bytes():
    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data) & 0xffffffff)
    return (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', 2, 2, 8, 2, 0, 0, 0)) +
            chunk(b'IDAT', zlib.compress(b'\x00\xff\x00\x00\x00\xff\x00' * 2)) + chunk(b'IEND', b''))


def drawing(rid):
    d = ET.Element(w('drawing'))
    inline = ET.SubElement(d, '{%s}inline' % WP)
    ET.SubElement(inline, '{%s}extent' % WP, cx='914400', cy='457200')
    ET.SubElement(inline, '{%s}docPr' % WP, id='99', name='Picture 99')
    data = ET.SubElement(ET.SubElement(inline, '{%s}graphic' % A), '{%s}graphicData' % A, uri=PIC)
    pic = ET.SubElement(data, '{%s}pic' % PIC)
    names = ET.SubElement(pic, '{%s}nvPicPr' % PIC)
    ET.SubElement(names, '{%s}cNvPr' % PIC, id='0', name='inserted.png')
    ET.SubElement(names, '{%s}cNvPicPr' % PIC)
    fill = ET.SubElement(pic, '{%s}blipFill' % PIC)
    ET.SubElement(fill, '{%s}blip' % A, {'{%s}embed' % R: rid})
    ET.SubElement(ET.SubElement(fill, '{%s}stretch' % A), '{%s}fillRect' % A)
    shape = ET.SubElement(pic, '{%s}spPr' % PIC)
    xfrm = ET.SubElement(shape, '{%s}xfrm' % A)
    ET.SubElement(xfrm, '{%s}off' % A, x='0', y='0')
    ET.SubElement(xfrm, '{%s}ext' % A, cx='914400', cy='457200')
    ET.SubElement(shape, '{%s}prstGeom' % A, prst='rect')
    return d


class StageCDE(unittest.TestCase):
    setUp = V2.RoundtripV2.setUp
    invoke = V2.RoundtripV2.invoke
    edit = V2.RoundtripV2.edit
    section = V2.RoundtripV2.section
    assertAligned = V2.RoundtripV2.assertAligned

    # ----------------------------------------------------------------- package helpers
    def add_relationship(self, ident, rel_type, target, external=False):
        root = ET.fromstring(self.parts['word/_rels/document.xml.rels'])
        attrs = {'Id': ident, 'Type': rel_type, 'Target': target}
        if external:
            attrs['TargetMode'] = 'External'
        ET.SubElement(root, '{%s}Relationship' % PKG, attrs)
        self.parts['word/_rels/document.xml.rels'] = ET.tostring(root, encoding='UTF-8', xml_declaration=True)

    def add_part(self, name, data, content_type=None, extension=None):
        self.parts[name] = data
        root = ET.fromstring(self.parts['[Content_Types].xml'])
        if extension and not any(x.get('Extension', '').lower() == extension for x in root.findall('{%s}Default' % CT)):
            ET.SubElement(root, '{%s}Default' % CT, Extension=extension, ContentType=content_type)
        elif not extension:
            ET.SubElement(root, '{%s}Override' % CT, PartName='/' + name, ContentType=content_type)
        self.parts['[Content_Types].xml'] = ET.tostring(root, encoding='UTF-8', xml_declaration=True)

    def output(self, name):
        with ZipFile(self.out) as z:
            return z.read(name)

    def template_entries_kept(self):
        with ZipFile(self.template) as z:
            before = TemplateHeaderAppender(z.read('Contents/header.xml'))._snapshot
        after = TemplateHeaderAppender(self.output('Contents/header.xml'))._snapshot
        return all(after.get(k, [])[:len(v)] == v for k, v in before.items())

    def char_pr(self, ident):
        header = ET.fromstring(self.output('Contents/header.xml'))
        return next(x for x in header.iter('{%s}charPr' % HH) if x.get('id') == ident)

    def target(self, text):
        return next(p for p in self.section().iter(h('p')) if V2.hwpx_tokens(p) == text)

    # ----------------------------------------------------------------- relationships
    def test_standard_word_object_is_itemized_not_untrusted(self):
        self.add_part('word/charts/chart1.xml', b'<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
                      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
        self.add_relationship('rIdChart9', REL + 'chart', 'charts/chart1.xml')
        code, result = self.edit(lambda root: None)
        self.assertEqual(result.get('error_code'), 'PARTIAL_APPLY_BLOCKED', result)
        self.assertIn('OBJECT_ADDED_NOT_APPLIED', [x.get('reason') for x in result['unapplied']])
        self.assertTrue(all(x.get('guidance') for x in result['unapplied']))

    def test_unknown_relationship_type_is_still_untrusted(self):
        self.add_part('word/custom/x.xml', b'<x/>', 'application/xml')
        self.add_relationship('rIdOdd9', 'http://example.invalid/relationships/chart', 'custom/x.xml')
        code, result = self.edit(lambda root: None)
        self.assertEqual(result.get('error_code'), 'ANCHORS_LOST', result)

    # ----------------------------------------------------------------- stage E
    def test_bold_on_anchored_paragraph_is_applied(self):
        def bold(root):
            for run in para(root, '마지막 문단').findall(w('r')):
                props = run.find(w('rPr'))
                if props is None:
                    props = ET.Element(w('rPr')); run.insert(0, props)
                ET.SubElement(props, w('b'))
        code, result = self.edit(bold)
        self.assertAligned(result)
        self.assertIn('bold', result['formatting_applied'])
        runs = [r for r in self.target('마지막 문단').findall(h('run')) if r.find(h('t')) is not None]
        self.assertTrue(runs and all(self.char_pr(r.get('charPrIDRef')).find('{%s}bold' % HH) is not None for r in runs))
        self.assertTrue(self.template_entries_kept())

    def test_alignment_is_applied_to_a_new_paragraph_format(self):
        def center(root):
            p = para(root, '마지막 문단')
            props = p.find(w('pPr'))
            if props is None:
                props = ET.Element(w('pPr')); p.insert(0, props)
            for old in props.findall(w('jc')):
                props.remove(old)
            ET.SubElement(props, w('jc'), {w('val'): 'center'})
        code, result = self.edit(center)
        self.assertAligned(result)
        self.assertIn('alignment', result['formatting_applied'])
        header = ET.fromstring(self.output('Contents/header.xml'))
        ident = self.target('마지막 문단').get('paraPrIDRef')
        props = next(x for x in header.iter('{%s}paraPr' % HH) if x.get('id') == ident)
        self.assertEqual(next(props.iter('{%s}align' % HH)).get('horizontal'), 'CENTER')
        self.assertTrue(self.template_entries_kept())

    def test_bold_typed_text_is_applied_to_that_text_only(self):
        def typed(root):
            p = para(root, '마지막 문단')
            run = ET.Element(w('r'))
            ET.SubElement(ET.SubElement(run, w('rPr')), w('b'))
            ET.SubElement(run, w('t')).text = 'BOLDNEW'
            p.find(w('bookmarkEnd')).addprevious(run)
        code, result = self.edit(typed)
        self.assertAligned(result)
        self.assertIn('bold', result['formatting_applied'])
        runs = self.target('마지막 문단BOLDNEW').findall(h('run'))
        bold = {''.join(t.text or '' for t in r.findall(h('t'))): self.char_pr(r.get('charPrIDRef')).find('{%s}bold' % HH) is not None
                for r in runs if r.find(h('t')) is not None}
        self.assertEqual(bold.get('BOLDNEW'), True, bold)
        self.assertFalse(any(v for k, v in bold.items() if k != 'BOLDNEW'), bold)

    def test_external_link_becomes_a_hyperlink_field(self):
        self.add_relationship('rIdLink9', REL + 'hyperlink', 'https://example.com/form', external=True)

        def link(root):
            p = para(root, '마지막 문단')
            node = ET.Element(w('hyperlink'), {'{%s}id' % R: 'rIdLink9'})
            ET.SubElement(ET.SubElement(node, w('r')), w('t')).text = '링크'
            p.find(w('bookmarkEnd')).addprevious(node)
        code, result = self.edit(link)
        self.assertAligned(result)
        begins = [x for x in self.target('마지막 문단링크').iter(h('fieldBegin')) if x.get('type') == 'HYPERLINK']
        self.assertEqual(len(begins), 1)
        self.assertIn('example.com/form', ET.tostring(begins[0], encoding='unicode'))

    def test_internal_bookmark_link_is_reported(self):
        def link(root):
            p = para(root, '마지막 문단')
            node = ET.Element(w('hyperlink'), {w('anchor'): 'somewhere'})
            ET.SubElement(ET.SubElement(node, w('r')), w('t')).text = '링크'
            p.find(w('bookmarkEnd')).addprevious(node)
        code, result = self.edit(link)
        self.assertEqual(result.get('error_code'), 'PARTIAL_APPLY_BLOCKED', result)
        self.assertIn('FIELD_NOT_APPLIED', [x.get('reason') for x in result['unapplied']])

    # ----------------------------------------------------------------- stage D
    def test_picture_added_to_anchored_paragraph_is_applied(self):
        data = png_bytes()
        self.add_part('word/media/inserted9.png', data, 'image/png', extension='png')
        self.add_relationship('rIdPic9', REL + 'image', 'media/inserted9.png')

        def picture(root):
            run = ET.Element(w('r')); run.append(drawing('rIdPic9'))
            para(root, '마지막 문단').find(w('bookmarkEnd')).addprevious(run)
        code, result = self.edit(picture)
        self.assertAligned(result)
        self.assertEqual(len(list(self.target('마지막 문단').iter(h('pic')))), 1)
        with ZipFile(self.out) as z:
            digests = {hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if n.startswith('BinData/')}
        self.assertIn(hashlib.sha256(data).hexdigest(), digests)
        self.assertTrue(self.template_entries_kept())

    def test_table_added_between_paragraphs_is_applied(self):
        def table(root):
            tbl = ET.Element(w('tbl'))
            props = ET.SubElement(tbl, w('tblPr'))
            ET.SubElement(props, w('tblW'), {w('w'): '4000', w('type'): 'dxa'})
            grid = ET.SubElement(tbl, w('tblGrid'))
            for _ in range(2):
                ET.SubElement(grid, w('gridCol'), {w('w'): '2000'})
            row = ET.SubElement(tbl, w('tr'))
            for value in ('NEWA1', 'NEWA2'):
                cell = ET.SubElement(row, w('tc'))
                ET.SubElement(ET.SubElement(cell, w('tcPr')), w('tcW'), {w('w'): '2000', w('type'): 'dxa'})
                ET.SubElement(ET.SubElement(ET.SubElement(cell, w('p')), w('r')), w('t')).text = value
            # Between two paragraphs: Word joins a table typed next to another table.
            para(root, '☐ 승인').addprevious(tbl)
        code, result = self.edit(table)
        self.assertAligned(result)
        tables = list(self.section().iter(h('tbl')))
        self.assertEqual(len(tables), 2)
        texts = [''.join(t.text or '' for t in tbl.iter(h('t'))) for tbl in tables]
        self.assertIn('NEWA1NEWA2', texts)
        self.assertTrue(self.template_entries_kept())


if __name__ == '__main__':
    unittest.main()
