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

    def assert_tracked_refused(self, change):
        for partial in (False, True):
            with self.subTest(partial=partial):
                code, result = self.edit(change, partial=partial)
                self.assertNotEqual(code, 0, result)
                self.assertEqual(result.get('error_code'), 'TRACKED_CHANGES_PRESENT', result)
                self.assertFalse(result['published'])
                self.assertFalse(self.out.exists())

    def test_tracked_properties_block_even_partial_before_normalization(self):
        for host, prop, mark in (('r', 'rPr', 'rPrChange'), ('p', 'pPr', 'pPrChange'),
                                 ('tr', 'trPr', 'trPrChange'), ('tc', 'tcPr', 'cellDel'),
                                 ('tr', 'trPr', 'ins'), ('tr', 'trPr', 'del'), ('p', 'pPr', 'del')):
            with self.subTest(mark=mark):
                def change(root):
                    node = next(root.iter(w(host)))
                    pr = node.find(w(prop))
                    if pr is None:
                        pr = ET.Element(w(prop))
                        node.insert(0, pr)
                    if mark == 'del' and host == 'p':
                        pr = ET.SubElement(pr, w('rPr'))
                    revision = ET.SubElement(pr, w(mark), {w('author'): 'T', w('id'): '4'})
                    if mark.endswith('Change'):
                        ET.SubElement(revision, w(prop))
                self.assert_tracked_refused(change)

    def test_tracked_story_blocks_even_partial(self):
        initial = self.parts
        for kind, tag in (('header', 'hdr'), ('footer', 'ftr'), ('footnotes', 'footnotes'),
                          ('endnotes', 'endnotes'), ('comments', 'comments')):
            with self.subTest(kind=kind):
                self.parts = dict(initial)
                root = ET.Element(w(tag))
                story = root if kind in ('header', 'footer') else ET.SubElement(root, w(kind[:-1]), {w('id'): '1'})
                rev = ET.SubElement(ET.SubElement(story, w('p')), w('ins'), {w('author'): 'T', w('id'): '4'})
                ET.SubElement(ET.SubElement(rev, w('r')), w('t')).text = 'Tracked'
                path = 'stories/' + kind + '.xml'
                self.add_part('word/' + path, ET.tostring(root),
                              'application/vnd.openxmlformats-officedocument.wordprocessingml.' + kind + '+xml')
                self.add_relationship('story', REL + kind, path)
                self.assert_tracked_refused(lambda root: None)

    def test_tracking_setting_and_non_word_names_are_not_revisions(self):
        key = 'word/settings.xml'
        settings = ET.fromstring(self.parts[key])
        ET.SubElement(settings, w('trackRevisions'))
        self.parts[key] = ET.tostring(settings)
        def change(root):
            run = next(root.iter(w('r')))
            pr = run.find(w('rPr'))
            if pr is None:
                pr = ET.Element(w('rPr'))
                run.insert(0, pr)
            ET.SubElement(pr, '{urn:other}ins')
        code, result = self.edit(change)
        self.assertEqual(code, 0, result)
        self.assertTrue(result['published'])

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
    def test_notes_are_joined_by_reference_and_only_planned_additions_are_explained(self):
        from docx import Document

        doc = Document()
        for label in ('Before', 'First', 'After'):
            doc.add_paragraph(label)
        seed = self.folder / 'seed.docx'
        doc.save(seed)
        blank = self.folder / 'blank.hwpx'
        code, result = self.invoke('docx-to-hwpx', seed, '-o', blank)
        self.assertEqual(code, 0, result)

        def prepare():
            code, result = self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx, '--overwrite')
            self.assertEqual(code, 0, result)
            with ZipFile(self.docx) as archive:
                return {k: archive.read(k) for k in archive.namelist()}

        def add(root, label, ident, body):
            if part not in self.parts:
                self.add_part(part, ET.tostring(ET.Element(w(kind + 's'))),
                              f'application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml')
                self.add_relationship('newNotes', REL + kind + 's', kind + 's.xml')
            notes = ET.fromstring(self.parts[part])
            note = ET.SubElement(notes, w(kind), {w('id'): ident})
            p = para(root, label)
            if kind == 'comment':
                note.set(w('author'), 'Reviewer')
                first = p.find(w('r'))
                first.addprevious(ET.Element(w('commentRangeStart'), {w('id'): ident}))
                first.addnext(ET.Element(w('commentRangeEnd'), {w('id'): ident}))
            ref = ET.Element(w('r'))
            ET.SubElement(ref, w(kind + 'Reference'), {w('id'): ident})
            p.find(w('bookmarkEnd')).addprevious(ref)
            np = ET.SubElement(note, w('p'))
            if kind != 'comment':
                ET.SubElement(ET.SubElement(np, w('r')), w(kind + 'Ref'))
            ET.SubElement(ET.SubElement(np, w('r')), w('t')).text = body
            self.parts[part] = ET.tostring(notes)

        def texts():
            return [''.join(t.text or '' for t in n.iter(h('t'))) for n in self.section().iter(h(control))]

        for kind, control in (('footnote', 'footNote'), ('endnote', 'endNote'), ('comment', 'fieldBegin')):
            part = 'word/' + kind + 's.xml'
            self.template.write_bytes(blank.read_bytes())
            initial = prepare()
            with self.subTest(kind=kind, case='reverse'):
                self.parts = dict(initial)
                def reverse(root):
                    add(root, 'After', '32', 'C  D')
                    add(root, 'Before', '87', 'A B')
                code, result = self.edit(reverse)
                self.assertEqual(code, 0, result)
                self.assertEqual(texts(), ['A B', 'C  D'])
            self.parts = dict(initial)
            code, result = self.edit(lambda root: add(root, 'First', '37', 'A B'))
            self.assertEqual(code, 0, result)
            self.template.write_bytes(self.out.read_bytes())
            original = prepare()
            for case in ('insert', 'space', 'value', 'style', 'relation', 'author' if kind == 'comment' else 'separator'):
                with self.subTest(kind=kind, case=case):
                    self.parts = dict(original)
                    def change(root):
                        notes = ET.fromstring(self.parts[part])
                        old, = [n for n in notes if n.get(w('type')) in (None, 'normal')]
                        if case in ('space', 'value'):
                            next(old.iter(w('t'))).text = 'AB' if case == 'space' else 'AX'
                        elif case == 'style':
                            run = next(old.iter(w('t'))).getparent()
                            props = run.find(w('rPr'))
                            if props is None:
                                props = ET.Element(w('rPr'))
                                run.insert(0, props)
                            ET.SubElement(props, w('b'))
                        elif case == 'relation':
                            key = 'word/_rels/document.xml.rels'
                            links = ET.fromstring(self.parts[key])
                            link = next(x for x in links if x.get('Type') == REL + kind + 's')
                            links.remove(link)
                            self.parts[key] = ET.tostring(links)
                        elif case == 'separator':
                            notes[0].set(w('id'), '-9')
                        elif case == 'author':
                            old.set(w('author'), 'Changed')
                        self.parts[part] = ET.tostring(notes)
                        add(root, 'Before', '88', 'C  D')
                    code, result = self.edit(change)
                    if case == 'insert':
                        self.assertEqual(code, 0, result)
                        self.assertEqual(result['unapplied'], [])
                        self.assertEqual(texts(), ['C  D', 'A B'])
                    else:
                        self.assertNotEqual(code, 0, result)
                        self.assertFalse(result['published'])
                        self.assertIn('UNREPRESENTED_PART_CHANGE', [x['reason'] for x in result['unapplied']])

    def test_fixed_table_width_uses_all_moved_edges_under_a_merged_heading(self):
        from docx import Document
        from docx.shared import Twips
        doc = Document()
        table = doc.add_table(rows=2, cols=4)
        table.autofit = False
        for i, column in enumerate(table.columns):
            column.width = Twips(1500)
            for j, cell in enumerate(column.cells):
                cell.width = Twips(1500)
                cell.text = str(4*j+i)
        table.cell(0, 0).merge(table.cell(0, 1)).text = '합계'
        seed = self.folder / 'seed.docx'
        doc.save(seed)
        for args in [('docx-to-hwpx', seed, '-o', self.template), ('convert', self.template, '--roundtrip-anchors', '-o', self.docx)]:
            code, result = self.invoke(*args, '--overwrite', '--verify')
            self.assertEqual(code, 0, result)
        with ZipFile(self.docx) as z:
            self.parts = {k: z.read(k) for k in z.namelist()}
        for delta in ((10, 390, -400, 0), (30, 30, -60, 0), (-30, -30, 60, 0), (-60, 30, 30, 0),
                      (30, -60, 30, 0), (20, 20, -20, -20), (30, 0, -30, 0)):
            with self.subTest(delta=delta):
                widths = [1500 + d for d in delta]
                def change(root):
                    top, bottom = root.iter(w('tr'))
                    for cols, values in [(root.iter(w('gridCol')), widths),
                                         (top.iter(w('tcW')), [sum(widths[:2]), *widths[2:]]),
                                         (bottom.iter(w('tcW')), widths)]:
                        for col, twips in zip(cols, values, strict=True):
                            col.set(w('w'), str(twips))
                code, result = self.edit(change)
                self.assertEqual(code, 0, result)
                self.assertEqual(result['unapplied'], [])
                self.assertNotIn('CELL_PREFERRED_WIDTH_NOT_APPLIED', [item['code'] for item in result['warnings']])
                tbl = next(self.section().iter(h('tbl')))
                self.assertEqual(tbl.find(h('sz')).get('width'), '30000')
                expected = [7500] * 4 if delta == (30, 0, -30, 0) else [5*x for x in widths]
                top, bottom = tbl.findall(h('tr'))
                self.assertEqual(next(top.iter(h('cellSpan'))).get('colSpan'), '2')
                self.assertEqual([int(x.get('width')) for x in top.iter(h('cellSz'))],
                                 [sum(expected[:2]), *expected[2:]])
                self.assertEqual([int(x.get('width')) for x in bottom.iter(h('cellSz'))], expected)

        def preferred_only(root):
            top, bottom = root.iter(w('tr'))
            next(top.iter(w('tcW'))).set(w('w'), '2800')
            next(bottom.iter(w('tcW'))).set(w('w'), '1531')
            next(bottom.iter(w('t'))).text = 'Updated'
        for partial in (False, True):
            code, result = self.edit(preferred_only, partial=partial)
            self.assertEqual(code, 0, result)
            self.assertEqual(result['unapplied'], [])
            warning, = [w for w in result['warnings'] if w['code'] == 'CELL_PREFERRED_WIDTH_NOT_APPLIED']
            self.assertEqual(warning['count'], 2)
            from mac_convert import warning_messages
            self.assertIn('셀 너비', warning_messages([warning])[0])
            top, bottom = self.section().iter(h('tr'))
            self.assertEqual(next(top.iter(h('cellSz'))).get('width'), '15000')
            self.assertEqual(next(bottom.iter(h('cellSz'))).get('width'), '7500')
            self.assertEqual(next(bottom.iter(h('t'))).text, 'Updated')

    def prepare_cell_notes(self):
        from docx import Document

        doc = Document()
        doc.add_paragraph('Neighbor')
        for i, cell in enumerate(doc.add_table(1, 2).rows[0].cells):
            p = cell.paragraphs[0]
            doc.add_comment(p.add_run('대상'), text=f'Memo {i}', author='Tester', initials=None)
            p.add_run('대상')
        seed = self.folder / 'seed.docx'
        doc.save(seed)
        with ZipFile(seed) as z:
            self.parts = {k: z.read(k) for k in z.namelist()}
        root = ET.fromstring(self.parts[V2.MAIN])
        for kind in ('footnote', 'endnote'):
            notes = ET.Element(w(kind + 's'))
            for i, cell in enumerate(root.iter(w('tc')), 1):
                attrs = {w('id'): str(i)}
                run = ET.Element(w('r'))
                ET.SubElement(run, w(kind + 'Reference'), attrs)
                cell.find(w('p'))[-1].addprevious(run)
                if kind == 'footnote':
                    spacer = ET.Element(w('r'))
                    ET.SubElement(spacer, w('t')).text = '|'
                    run.addnext(spacer)
                note = ET.SubElement(notes, w(kind), attrs)
                p = ET.SubElement(note, w('p'))
                ET.SubElement(ET.SubElement(p, w('r')), w(kind + 'Ref'))
                ET.SubElement(ET.SubElement(p, w('r')), w('t')).text = f'{kind} {i}'
            self.add_part(f'word/{kind}s.xml', ET.tostring(notes),
                          f'application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml')
            self.add_relationship(kind, REL + kind + 's', kind + 's.xml')
        self.parts[V2.MAIN] = ET.tostring(root)
        with ZipFile(seed, 'w') as z:
            for name, payload in self.parts.items():
                z.writestr(name, payload)
        for args in [('docx-to-hwpx', seed, '-o', self.template), ('convert', self.template, '--roundtrip-anchors', '-o', self.docx)]:
            code, result = self.invoke(*args, '--overwrite', '--verify')
            self.assertEqual(code, 0, result)
        with ZipFile(self.docx) as z:
            self.parts = {k: z.read(k) for k in z.namelist()}
        with ZipFile(self.template) as z:
            original = ET.fromstring(z.read(SECTION)).find('.//' + h('tbl'))
        return original

    def test_only_bijective_note_id_changes_are_harmless(self):
        from copy import deepcopy
        original = self.prepare_cell_notes()
        prepared = dict(self.parts)
        for kind in ('footnote', 'endnote', 'comment'):
            part = f'word/{kind}s.xml'
            harmless = ['renumber', 'reorder', 'renumber_reorder', 'cycle', 'neighbor']
            cases = harmless + ['duplicate', 'orphan', 'space', 'style', 'swap']
            cases += ['author', 'range'] if kind == 'comment' else ['separator']
            for case in cases:
                with self.subTest(kind=kind, case=case):
                    self.parts = dict(prepared)
                    def change(root):
                        notes = ET.fromstring(prepared[part])
                        entries = [n for n in notes if n.get(w('type')) in (None, 'normal')]
                        ids = [n.get(w('id')) for n in entries]
                        mapping = dict(zip(ids, ('65', '65' if case == 'duplicate' else '81')))
                        if case in ('reorder', 'cycle'):
                            mapping = dict(zip(ids, ids if case == 'reorder' else reversed(ids)))
                        if case == 'neighbor':
                            next(para(root, 'Neighbor').iter(w('t'))).text = 'Longer neighbor'
                        tags = [w(kind + 'Reference')]
                        if kind == 'comment':
                            tags.extend([w('commentRangeStart'), w('commentRangeEnd')])
                        for node in root.iter(*tags):
                            if case != 'range' or node.tag != w('commentRangeEnd'):
                                node.set(w('id'), mapping[node.get(w('id'))])
                        for node in entries:
                            node.set(w('id'), mapping[node.get(w('id'))])
                        a, b = entries
                        if case in ('reorder', 'renumber_reorder'):
                            a.addprevious(b)
                        elif case == 'orphan':
                            extra = deepcopy(a)
                            extra.set(w('id'), '122')
                            notes.append(extra)
                        elif case == 'space':
                            next(a.iter(w('t'))).text += ' '
                        elif case == 'style':
                            ET.SubElement(next(a.iter(w('r'))), w('rPr')).append(ET.Element(w('b')))
                        elif case == 'swap':
                            a.set(w('id'), '81')
                            b.set(w('id'), '65')
                        elif case == 'separator':
                            notes[0].set(w('id'), '-3')
                        elif case == 'author':
                            a.set(w('author'), 'Changed')
                        self.parts[part] = ET.tostring(notes)
                    code, result = self.edit(change)
                    if case not in harmless:
                        self.assertNotEqual(code, 0, result)
                        self.assertFalse(result['published'])
                        if case in ('style', 'space'):
                            items = [i for i in result['unapplied'] if i.get('note_kind') == kind.replace('comment', 'memo')]
                            self.assertEqual(len(items), 2, result)
                            for item in items:
                                self.assertIn('positions match', item['detail'])
                        continue
                    for partial in (False, True):
                        if partial:
                            code, result = self.edit(change, partial=True)
                        self.assertEqual(code, 0, result)
                        self.assertEqual(result['unapplied'], [])
                        if case == 'neighbor':
                            self.assertIn('Longer neighbor', ''.join(self.section().itertext()))
                        self.assertEqual(ET.tostring(self.section().find('.//' + h('tbl'))), ET.tostring(original))

    def test_existing_note_references_follow_their_cell_and_text_offsets(self):
        from copy import deepcopy
        original = self.prepare_cell_notes()
        for kind in ('footnote', 'endnote', 'comment'):
            for case in ('split', 'move', 'swap'):
                with self.subTest(kind=kind, case=case):
                    def change(root):
                        next(para(root, 'Neighbor').iter(w('t'))).text = 'Longer neighbor'
                        a, b = root.iter(w(kind + 'Reference'))
                        p = next(root.iter(w('tc'))).find(w('p'))
                        if case == 'split':
                            first = next(p.iter(w('t')))
                            first.text = '대'
                            other = deepcopy(first.getparent())
                            other.find(w('t')).text = '상'
                            first.getparent().addnext(other)
                        elif case == 'swap':
                            a_id, b_id = a.get(w('id')), b.get(w('id'))
                            a.set(w('id'), b_id)
                            b.set(w('id'), a_id)
                        elif kind == 'comment':
                            p.append(p.find(w('commentRangeEnd')))
                        elif kind == 'footnote':
                            next(p.iter(w('endnoteReference'))).getparent().addprevious(a.getparent())
                        else:
                            p.append(a.getparent())
                    code, result = self.edit(change)
                    if case == 'split':
                        self.assertEqual(result['unapplied'], [], result)
                    else:
                        self.assertNotEqual(code, 0, result)
                        self.assertFalse(result['published'])
                        reason = 'MEMO_RANGE_NOT_APPLIED' if kind == 'comment' else 'NOTE_REFERENCE_NOT_APPLIED'
                        expected = [reason] * (2 if case == 'swap' else 1)
                        self.assertEqual([i['reason'] for i in result['unapplied']], expected)
                        for item in result['unapplied']:
                            self.assertIn('positions match' if case == 'swap' else 'positions or counts differ', item['detail'])
                        code, result = self.edit(change, partial=True)
                        self.assertEqual([i['reason'] for i in result['unapplied']], expected)
                    self.assertEqual(code, 0, result)
                    self.assertIn('Longer neighbor', ''.join(self.section().itertext()))
                    self.assertEqual(ET.tostring(self.section().find('.//' + h('tbl'))), ET.tostring(original))

    def test_existing_chart_bindings_and_new_chart_order(self):
        from copy import deepcopy
        from xml.etree import ElementTree as StdET
        from hwp_docx_ai.hwpx_rt_charts import chart_switch
        from test_rt_objects import CHART, C

        chart_tag, rid = '{%s}chart' % C, '{%s}id' % R
        def data(value):
            root = ET.fromstring(CHART)
            for tag in ('spPr', 'externalData'):
                el = next(root.iter('{%s}%s' % (C, tag)))
                el.getparent().remove(el)
            cache = next(root.iter('{%s}numCache' % C))
            cache.find('{*}pt/{*}v').text = value
            return ET.tostring(root)

        with ZipFile(self.template) as z:
            template = {k: z.read(k) for k in z.namelist()}
        section = ET.fromstring(template[SECTION])
        for i, cell in enumerate(section.iter(h('tc')), 1):
            path = f'Chart/chart{i}.xml'
            template[path] = data(str(-i))
            switch = chart_switch(6000, 3500, path, i + 100)
            next(cell.iter(h('run'))).append(ET.fromstring(StdET.tostring(switch)))
        for i in range(8):
            p = deepcopy(section.findall(h('p'))[-1])
            p.set('id', str(i + 90))
            next(p.iter(h('t'))).text = f'추가 {i}'
            section.append(p)
        template[SECTION] = ET.tostring(section)
        with ZipFile(self.template, 'w') as z:
            for k, v in template.items():
                z.writestr(k, v)
        code, result = self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx, '--overwrite')
        self.assertEqual(code, 0, result)
        with ZipFile(self.docx) as z:
            original = {k: z.read(k) for k in z.namelist()}

        def insert(root, label, relation, index=0):
            run = ET.Element(w('r'))
            holder = ET.SubElement(ET.SubElement(run, w('drawing')), '{%s}inline' % WP)
            ET.SubElement(holder, '{%s}extent' % WP, cx='914400', cy='914400')
            ET.SubElement(holder, '{%s}docPr' % WP, id=str(97 + index), name=f'Chart {97 + index}')
            graphic = ET.SubElement(holder, '{%s}graphic' % A)
            ET.SubElement(ET.SubElement(graphic, '{%s}graphicData' % A, uri=C), chart_tag, {rid: relation})
            para(root, label).find(w('bookmarkEnd')).addprevious(run)

        for case in ('swap', 'targets', 'renumber', 'before', 'after', 'swap_after', 'ten', 'reuse', 'reuse_edit'):
            with self.subTest(case=case):
                self.parts = dict(original)
                count = 8 if case == 'ten' else int(case in ('before', 'after', 'swap_after'))
                for i in range(count):
                    self.add_part(f'word/charts/chart{97+i}.xml', data(str(i)),
                                  'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
                    self.add_relationship(f'newChart{i}', REL + 'chart', f'charts/chart{97+i}.xml')
                if case == 'reuse_edit':
                    self.parts['word/charts/chart1.xml'] = data('9')
                unchanged = dict(self.parts)
                def change(root):
                    a, b = root.iter(chart_tag)
                    ida, idb = a.get(rid), b.get(rid)
                    if case.startswith('swap'):
                        a.set(rid, idb)
                        b.set(rid, ida)
                    if case in ('targets', 'renumber'):
                        key = 'word/_rels/document.xml.rels'
                        rels = ET.fromstring(self.parts[key])
                        x, y = [next(n for n in rels if n.get('Id') == ident) for ident in (ida, idb)]
                        if case == 'targets':
                            old = x.get('Target')
                            x.set('Target', y.get('Target'))
                            y.set('Target', old)
                        else:
                            x.set('Id', idb)
                            y.set('Id', ida)
                            a.set(rid, idb)
                            b.set(rid, ida)
                        self.parts[key] = ET.tostring(rels)
                    for i in range(count):
                        label = f'추가 {i}' if case == 'ten' else '☐ 승인' if case == 'before' else '마지막 문단'
                        insert(root, label, f'newChart{i}', i)
                    if case.startswith('reuse'):
                        insert(root, '☐ 승인', ida)
                code, result = self.edit(change)
                if case in ('swap', 'targets', 'swap_after', 'reuse_edit'):
                    self.assertNotEqual(code, 0, result)
                    self.assertFalse(result['published'])
                    expected = ['UNREPRESENTED_PART_CHANGE'] if case == 'reuse_edit' else ['CHART_REFERENCE_NOT_APPLIED'] * 2
                    self.assertEqual([item['reason'] for item in result['unapplied']], expected)
                    self.parts = unchanged
                    code, result = self.edit(change, partial=True)
                    self.assertEqual([item['reason'] for item in result['unapplied']], expected)
                else:
                    self.assertFalse(result['unapplied'], result)
                self.assertEqual(code, 0, result)
                names = [chart.get('chartIDRef') for chart in self.section().iter(h('chart'))]
                values = [next(ET.fromstring(self.output(name)).iter('{%s}numCache' % C)).findtext('{*}pt/{*}v')
                          for name in names]
                original_values = ['-1', '-2']
                if case.startswith('reuse'):
                    self.assertEqual(values, ['9' if case == 'reuse_edit' else '-1'] + original_values)
                elif case == 'before':
                    self.assertEqual(values, ['0'] + original_values)
                else:
                    self.assertEqual(values, original_values + [str(i) for i in range(count)])

    def test_existing_inline_pictures_are_compared_at_each_table_cell(self):
        from io import BytesIO
        from docx import Document
        from docx.shared import Mm
        from PIL import Image

        doc = Document()
        doc.add_paragraph('Original')
        row = doc.add_table(rows=1, cols=2).rows[0]
        for cell, color in zip(row.cells, ('red', 'blue')):
            image = BytesIO()
            Image.new('RGB', (10, 10), color).save(image, 'PNG')
            cell.paragraphs[0].add_run().add_picture(image, width=Mm(10), height=Mm(10))
        doc.add_paragraph('Trailing')
        source = self.folder / 'images.docx'
        doc.save(source)
        for command in [('docx-to-hwpx', source, '-o', self.template, '--overwrite'),
                        ('convert', self.template, '--roundtrip-anchors', '-o', self.docx, '--overwrite')]:
            code, result = self.invoke(*command)
            self.assertEqual(code, 0, result)
        with ZipFile(self.docx) as z:
            self.parts = {name: z.read(name) for name in z.namelist()}
        with ZipFile(self.template) as z:
            original = ET.fromstring(z.read(SECTION))
        def pictures(section):
            return [ET.tostring(pic) for pic in section.iter(h('pic'))]
        original_parts = self.parts
        for case in ('swap', 'outer', 'inner', 'both', 'omit', 'round', 'renumber',
                     'insert', 'insert_swap', 'insert_size', 'reuse', 'reuse_swap', 'reuse_size',
                     'zero_crop', 'crop', 'insert_crop', 'reuse_crop',
                     'omit_flips', 'omit_with_format', 'zero_transform', 'rot', 'flipH', 'flipV', 'insert_rot', 'reuse_rot'):
            with self.subTest(case=case):
                self.parts = dict(original_parts)
                if case.startswith('insert'):
                    self.add_part('word/media/inserted.png', png_bytes(), 'image/png', extension='png')
                    self.add_relationship('newImage', REL + 'image', 'media/inserted.png')
                def change(root):
                    first, second = root.iter('{%s}blip' % A)
                    rid = '{%s}embed' % R
                    if case == 'renumber':
                        key = 'word/_rels/document.xml.rels'
                        rels = ET.fromstring(self.parts[key])
                        for i, blip in enumerate((first, second)):
                            rel = next(r for r in rels if r.get('Id') == blip.get(rid))
                            rel.set('Id', f'renumbered{i}')
                            blip.set(rid, rel.get('Id'))
                        self.parts[key] = ET.tostring(rels)
                    if case.endswith('swap'):
                        a, b = first.get(rid), second.get(rid)
                        self.assertNotEqual(a, b)
                        first.set(rid, b)
                        second.set(rid, a)
                    inline = next(root.iter('{%s}inline' % WP))
                    outer = inline.find('{%s}extent' % WP)
                    inner = inline.find('.//{%s}xfrm/{%s}ext' % (A, A))
                    if case in ('both', 'inner'):
                        inner.set('cx', '432000')
                    if case in ('both', 'outer', 'insert_size', 'reuse_size'):
                        outer.set('cx', '432000')
                    if case.endswith('crop'):
                        second.addnext(ET.Element('{%s}srcRect' % A, l='0' if case == 'zero_crop' else '25000',
                                                  t='0%', r='0'))
                    if case in ('omit_flips', 'omit_with_format'):
                        xf = second.getparent().getparent().find('{%s}spPr/{%s}xfrm' % (PIC, A))
                        for attr in ('flipH', 'flipV'):
                            self.assertEqual(xf.attrib.pop(attr), '0')
                        if case == 'omit_with_format':
                            run = next(para(root, 'Original').iter(w('r')))
                            rp = run.find(w('rPr'))
                            if rp is None:
                                rp = ET.Element(w('rPr'))
                                run.insert(0, rp)
                            ET.SubElement(rp, w('shadow'))
                    if case == 'zero_transform':
                        inner.getparent().attrib.update({'rot': '-21600000', 'flipH': 'false', 'flipV': '0'})
                    if case.endswith('rot'):
                        inner.getparent().set('rot', '5400000')
                    if case in ('flipH', 'flipV'):
                        inner.getparent().set(case, 'true')
                    if case == 'omit':
                        inner.getparent().remove(inner)
                    if case == 'round':
                        outer.set('cx', str(int(outer.get('cx')) + 1))
                    if case.startswith(('insert', 'reuse')):
                        reuse = case.startswith('reuse')
                        run = ET.Element(w('r'))
                        run.append(drawing(first.get(rid) if reuse else 'newImage'))
                        para(root, 'Trailing' if reuse else 'Original').find(w('bookmarkEnd')).addprevious(run)
                    next(t for t in root.iter(w('t')) if t.text == 'Original').text = 'Updated'
                code, result = self.edit(change)
                if case in ('omit_flips', 'omit_with_format'):
                    self.assertEqual(code, 0, result)
                    self.assertEqual(result['unapplied'], [])
                    self.assertEqual('FORMATTING_CHANGE_NOT_APPLIED' in [w['code'] for w in result['warnings']],
                                     case == 'omit_with_format')
                elif case in ('omit', 'round', 'renumber', 'insert', 'reuse', 'zero_crop', 'zero_transform'):
                    self.assertEqual(code, 0, result)
                    self.assertEqual(result['unapplied'], [])
                else:
                    self.assertNotEqual(code, 0, result)
                    self.assertFalse(result['published'])
                    if case.endswith('rot') or case in ('flipH', 'flipV'):
                        expected = ['PICTURE_TRANSFORM_NOT_APPLIED']
                        self.assertIn('cell 1', result['unapplied'][0]['where'])
                    elif case.endswith('crop'):
                        expected = ['PICTURE_CROP_NOT_APPLIED']
                        self.assertIn('cell 2', result['unapplied'][0]['where'])
                    else:
                        expected = ['PICTURE_CONTENT_NOT_APPLIED'] * 2 if case.endswith('swap') else ['PICTURE_SIZE_NOT_APPLIED']
                    self.assertEqual([item['reason'] for item in result['unapplied']], expected)
                    code, result = self.edit(change, partial=True)
                    self.assertEqual(code, 0, result)
                    self.assertEqual([item['reason'] for item in result['unapplied']], expected)
                    self.assertEqual(len({item['where'] for item in result['unapplied']}), len(expected))
                self.assertIn('Updated', ''.join(self.section().itertext()))
                if case.startswith(('insert', 'reuse')):
                    self.assertEqual(len(pictures(self.section())), 3)
                if case.startswith('insert'):
                    with ZipFile(self.out) as z:
                        self.assertIn(png_bytes(), [z.read(n) for n in z.namelist() if n.startswith('BinData/')])
                self.assertEqual(pictures(self.section().find('.//' + h('tbl'))), pictures(original))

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

    def test_new_picture_orientation_warning(self):
        self.add_part('word/media/inserted9.png', png_bytes(), 'image/png', extension='png')
        self.add_relationship('rIdPic9', REL + 'image', 'media/inserted9.png')
        for attrs, axes in (({}, []), (dict(rot='21600000'), []), (dict(rot='0', flipH='false', flipV='0'), []),
                            (dict(rot='5400000'), ['rot']), (dict(flipH='true'), ['flipH']),
                            (dict(flipV='1'), ['flipV']), (dict(rot='-5400000', flipV='true'), ['rot', 'flipV'])):
            with self.subTest(attrs=attrs):
                def picture(root):
                    pic = drawing('rIdPic9')
                    pic.find('.//{%s}xfrm' % A).attrib.update(attrs)
                    run = ET.Element(w('r'))
                    run.append(pic)
                    para(root, '마지막 문단').find(w('bookmarkEnd')).addprevious(run)
                code, result = self.edit(picture)
                self.assertAligned(result)
                self.assertEqual(len(list(self.target('마지막 문단').iter(h('pic')))), 1)
                alerts = [item for item in result['warnings'] if item.get('code') == 'IMAGE_TRANSFORM_NOT_APPLIED']
                self.assertEqual([item['attributes'] for item in alerts], [axes] if axes else [])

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
