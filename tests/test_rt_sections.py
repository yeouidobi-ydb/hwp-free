"""Stage F3: page, column and section breaks (hwpx_rt_sections)."""
from __future__ import annotations

import copy
import io
import json
import re
import sys
import unittest
import base64
import zlib
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as LX

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from hwp_docx_ai import hwpx_rt_sections as X  # noqa: E402

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HS = 'http://www.hancom.co.kr/hwpml/2011/section'
HH = 'http://www.hancom.co.kr/hwpml/2011/head'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
OPF = 'http://www.idpf.org/2007/opf/'
MANIFEST_NS = 'urn:hwp-free:hwpx-roundtrip:1'


def w(name): return '{%s}%s' % (W, name)
def hp(name): return '{%s}%s' % (HP, name)


def doc(body_xml):
    return LX.fromstring('<w:document xmlns:w="%s"><w:body>%s</w:body></w:document>' % (W, body_xml))


def body(root):
    return root.find(w('body'))


def text(node):
    return ''.join(t.text or '' for t in node.iter(w('t')))


def para(xml):
    """A template paragraph inside a section."""
    root = LX.fromstring('<hs:sec xmlns:hs="%s" xmlns:hp="%s"><hp:p id="7" paraPrIDRef="3" styleIDRef="0" '
                         'pageBreak="0" columnBreak="0" merged="0">%s</hp:p></hs:sec>' % (HS, HP, xml))
    return root[0]


SEC_PR = ('<hp:secPr id="" textDirection="HORIZONTAL"><hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" '
          'equation="0"/><hp:pagePr landscape="WIDELY" width="59528" height="84188" gutterType="LEFT_ONLY">'
          '<hp:margin header="2834" footer="2834" gutter="0" left="5669" right="5669" top="4251" bottom="4251"/>'
          '</hp:pagePr></hp:secPr><hp:ctrl><hp:colPr id="" type="NEWSPAPER" layout="LEFT" colCount="1" '
          'sameSz="1" sameGap="0"/></hp:ctrl>')


def section(texts, *, header=False):
    """A template section: first paragraph holds secPr/colPr (and optionally a header control)."""
    extra = ('<hp:ctrl><hp:header id="" applyPageType="BOTH"><hp:subList><hp:p id="0"><hp:run charPrIDRef="0">'
             '<hp:t>H</hp:t></hp:run></hp:p></hp:subList></hp:header></hp:ctrl>') if header else ''
    paras = ['<hp:p id="%d" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
             '<hp:run charPrIDRef="0">%s<hp:t>%s</hp:t></hp:run></hp:p>'
             % (i, (SEC_PR + extra) if i == 0 else '', t) for i, t in enumerate(texts)]
    return LX.fromstring('<hs:sec xmlns:hs="%s" xmlns:hp="%s">%s</hs:sec>' % (HS, HP, ''.join(paras)))


# --------------------------------------------------------------------------- shared helpers

def forward_parts(data):
    """Forward-convert HWPX bytes with the frozen converter; return {part: bytes}."""
    # Frozen forward modules only (hwpx_roundtrip is being edited elsewhere).
    from hwp_docx_ai.converter_hwpx import Engine
    from hwp_docx_ai.hwpx_xml import Source

    def _part_bytes(pkg, name):
        if name in pkg.trees:
            return LX.tostring(pkg.trees[name], encoding='UTF-8', xml_declaration=True, standalone=True)
        return pkg.parts[name]
    with ZipFile(io.BytesIO(data)) as archive:
        engine = Engine(Source(archive), True, True)
        engine.convert()
        names = engine.pkg.parts.keys() | engine.pkg.trees.keys()
        return {n: _part_bytes(engine.pkg, n) for n in names}


def forward_document(data):
    return LX.fromstring(forward_parts(data)['word/document.xml'])


class StubResources:
    """Contract stub of F4 `TemplateResources.restructure_sections(order, roots)`.

    It rewrites the section items of the manifest and spine and `secCnt`, and
    rebuilds the package with the given section roots.
    """

    def __init__(self, raw):
        self.archive = ZipFile(io.BytesIO(raw))
        self.hpf = LX.fromstring(self.archive.read('Contents/content.hpf'))
        self.header = LX.fromstring(self.archive.read('Contents/header.xml'))
        self.calls = []
        self.order = None
        self.roots = None

    def restructure_sections(self, order, roots):
        self.calls.append((list(order), dict(roots)))
        manifest = self.hpf.find('{%s}manifest' % OPF)
        spine = self.hpf.find('{%s}spine' % OPF)
        for item in list(manifest):
            if re.fullmatch(r'Contents/section\d+\.xml', item.get('href', '')):
                manifest.remove(item)
        for ref in list(spine):
            if re.fullmatch(r'section\d+', ref.get('idref', '')):
                spine.remove(ref)
        for i, name in enumerate(order):
            LX.SubElement(manifest, '{%s}item' % OPF, id='section%d' % i, href=name,
                          **{'media-type': 'application/xml'})
            LX.SubElement(spine, '{%s}itemref' % OPF, idref='section%d' % i, linear='yes')
        self.header.set('secCnt', str(len(order)))
        self.order, self.roots = list(order), dict(roots)

    def to_bytes(self):
        out = io.BytesIO()
        with ZipFile(out, 'w') as dest:
            for info in self.archive.infolist():
                name = info.filename
                if re.fullmatch(r'Contents/section\d+\.xml', name):
                    continue
                if name == 'Contents/content.hpf':
                    data = LX.tostring(self.hpf, xml_declaration=True, encoding='UTF-8')
                elif name == 'Contents/header.xml':
                    data = LX.tostring(self.header, xml_declaration=True, encoding='UTF-8')
                else:
                    data = self.archive.read(name)
                dest.writestr(info, data)
            for name in self.order:
                dest.writestr(name, LX.tostring(self.roots[name], xml_declaration=True, encoding='UTF-8'))
        return out.getvalue()


def rebuild(raw, sections):
    """Template bytes with the given section roots replaced."""
    out = io.BytesIO()
    with ZipFile(io.BytesIO(raw)) as source, ZipFile(out, 'w') as dest:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename in sections:
                data = LX.tostring(sections[info.filename], xml_declaration=True, encoding='UTF-8')
            dest.writestr(info, data)
    return out.getvalue()


def plain_paragraph(root, minimum=6):
    """First top-level template paragraph with one plain-text run (no controls)."""
    for p in root.findall(hp('p')):
        runs = p.findall(hp('run'))
        if (len(runs) == 1 and [c.tag for c in runs[0]] == [hp('t')] and not len(runs[0][0])
                and len(runs[0][0].text or '') >= minimum and p is not root.find(hp('p'))):
            return p
    raise AssertionError('no plain paragraph in the fixture')


# --------------------------------------------------------------------------- normalize_breaks

class NormalizeBreaksTest(unittest.TestCase):
    def test_word_page_break_paragraph_becomes_page_break_before(self):
        # Page-break shape: the anchor runs from "□" over the break paragraph to the rest.
        root = doc('<w:p><w:bookmarkStart w:id="30" w:name="DbA"/><w:r><w:t>□</w:t></w:r></w:p>'
                   '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
                   '<w:p><w:r><w:t> 신청</w:t></w:r><w:bookmarkEnd w:id="30"/></w:p>')
        marks = X.normalize_breaks(root)
        self.assertEqual([(m.kind, m.anchor, m.offset, m.shape) for m in marks],
                         [('page', 'DbA', 1, 'empty_paragraph')])
        paragraphs = body(root).findall(w('p'))
        self.assertEqual([text(p) for p in paragraphs], ['□', ' 신청'])
        self.assertIsNotNone(paragraphs[1].find(w('pPr')).find(w('pageBreakBefore')))
        self.assertIs(marks[0].paragraph, paragraphs[1])
        self.assertFalse(list(root.iter(w('br'))))

    def test_mid_paragraph_page_break_splits_paragraph(self):
        root = doc('<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:bookmarkStart w:id="DbB" w:name="DbB"/>'
                   '<w:r><w:t>ab</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>cd</w:t></w:r>'
                   '<w:bookmarkEnd w:id="DbB"/></w:p>')
        marks = X.normalize_breaks(root)
        self.assertEqual([(m.kind, m.anchor, m.offset, m.shape) for m in marks], [('page', 'DbB', 2, 'mid_paragraph')])
        first, second = body(root).findall(w('p'))
        self.assertEqual((text(first), text(second)), ('ab', 'cd'))
        self.assertIsNotNone(second.find(w('pPr')).find(w('pageBreakBefore')))
        self.assertIsNotNone(second.find(w('pPr')).find(w('jc')))   # paragraph properties are kept
        self.assertEqual(second[-1].tag, w('bookmarkEnd'))

    def test_column_break_takes_forward_form_and_is_idempotent(self):
        root = doc('<w:p><w:bookmarkStart w:id="1" w:name="DbC"/><w:r><w:t>ab</w:t></w:r>'
                   '<w:r><w:br w:type="column"/></w:r><w:r><w:t>cd</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>')
        marks = X.normalize_breaks(root)
        self.assertEqual([(m.kind, m.anchor, m.offset) for m in marks], [('column', 'DbC', 2)])
        second = body(root).findall(w('p'))[1]
        self.assertEqual(second.find(w('r')).find(w('br')).get(w('type')), 'column')
        before = LX.tostring(root)
        self.assertEqual(X.normalize_breaks(root), [])
        self.assertEqual(LX.tostring(root), before)

    def test_leading_and_trailing_page_breaks(self):
        root = doc('<w:p><w:bookmarkStart w:id="DbL" w:name="DbL"/><w:r><w:br w:type="page"/></w:r>'
                   '<w:r><w:t>lead</w:t></w:r><w:bookmarkEnd w:id="DbL"/></w:p>'
                   '<w:p><w:bookmarkStart w:id="DbT" w:name="DbT"/><w:r><w:t>tail</w:t></w:r>'
                   '<w:r><w:br w:type="page"/></w:r><w:bookmarkEnd w:id="DbT"/></w:p>'
                   '<w:p><w:bookmarkStart w:id="DbN" w:name="DbN"/><w:r><w:t>next</w:t></w:r>'
                   '<w:bookmarkEnd w:id="DbN"/></w:p>')
        marks = X.normalize_breaks(root)
        self.assertEqual([(m.anchor, m.offset, m.shape) for m in marks],
                         [('DbL', 0, 'leading'), ('DbN', 0, 'trailing')])
        self.assertTrue(all(p.find(w('pPr')) is None or p.find(w('pPr')).find(w('pageBreakBefore')) is None
                            for p in body(root).findall(w('p'))[1:2]))

    def test_unrecognized_shapes_are_left_for_the_report(self):
        cases = [
            # break shares its run with text
            '<w:p><w:r><w:t>a</w:t><w:br w:type="page"/><w:t>b</w:t></w:r></w:p>',
            # a break-only paragraph at the end of the body
            '<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p>',
            # a break-only paragraph that holds a bookmark
            '<w:p><w:bookmarkStart w:id="1" w:name="DbX"/><w:r><w:br w:type="page"/></w:r>'
            '<w:bookmarkEnd w:id="1"/></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p>',
            # a page break inside a table cell
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r><w:r><w:br w:type="page"/></w:r>'
            '<w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
            # the next paragraph already starts a page (two breaks = a blank page)
            '<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>'
            '<w:r><w:t>b</w:t></w:r></w:p>',
        ]
        for xml in cases:
            root = doc(xml)
            before = LX.tostring(root)
            self.assertEqual(X.normalize_breaks(root), [], xml)
            self.assertEqual(LX.tostring(root), before, xml)

    def test_every_removed_break_has_a_mark(self):
        root = doc('<w:p><w:r><w:t>a</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>b</w:t></w:r>'
                   '<w:r><w:br w:type="column"/></w:r><w:r><w:t>c</w:t></w:r></w:p>'
                   '<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:t>d</w:t></w:r></w:p>')
        before = sum(1 for x in root.iter(w('br')))
        marks = X.normalize_breaks(root)
        self.assertEqual([m.kind for m in marks], ['page', 'column', 'page'])
        page_marks = sum(1 for p in body(root).iter(w('pageBreakBefore')))
        columns = sum(1 for x in root.iter(w('br')) if x.get(w('type')) == 'column')
        self.assertEqual(before, page_marks + columns)
        self.assertEqual([text(p) for p in body(root).findall(w('p'))], ['a', 'b', 'c', 'd'])


class NormalizeSectionBreaksTest(unittest.TestCase):
    def test_paragraph_section_break_is_removed_with_a_mark(self):
        # Section-break shape: "□" ends section 1; the anchor continues in the next paragraph.
        root = doc('<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>'
                   '<w:bookmarkStart w:id="30" w:name="DbS"/><w:r><w:t>□</w:t></w:r></w:p>'
                   '<w:p><w:r><w:t> rest</w:t></w:r><w:bookmarkEnd w:id="30"/></w:p>'
                   '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>')
        marks = X.normalize_section_breaks(root)
        self.assertEqual([(m.index, m.anchor, m.offset) for m in marks], [(0, 'DbS', 1)])
        self.assertIsNone(body(root).find(w('p')).find(w('pPr')))
        self.assertEqual(marks[0].sect_pr.find(w('pgSz')).get(w('w')), '11906')
        self.assertIs(marks[0].next_paragraph, body(root).findall(w('p'))[1])

    def test_section_break_inside_a_cell_is_untouched(self):
        root = doc('<w:tbl><w:tr><w:tc><w:p><w:pPr><w:sectPr/></w:pPr></w:p></w:tc></w:tr></w:tbl>')
        self.assertEqual(X.normalize_section_breaks(root), [])
        self.assertEqual(len(list(root.iter(w('sectPr')))), 1)


# --------------------------------------------------------------------------- Word page settings

class SectionPropsTest(unittest.TestCase):
    def sect(self, xml):
        return LX.fromstring('<w:sectPr xmlns:w="%s">%s</w:sectPr>' % (W, xml))

    def test_units_and_landscape_follow_docx_to_hwpx(self):
        props = X.section_props_from_word(self.sect(
            '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
            '<w:pgMar w:top="1417" w:right="1134" w:bottom="1000" w:left="1134" w:header="850" w:footer="567" '
            'w:gutter="0"/><w:pgNumType w:start="3"/><w:cols w:num="2" w:space="425"/>'))
        self.assertEqual((props['width'], props['height'], props['landscape']), (59530, 84190, 'NARROWLY'))
        self.assertEqual(props['margin'], {'top': 4250, 'header': 2835, 'bottom': 2835, 'footer': 2165,
                                           'left': 5670, 'right': 5670, 'gutter': 0})
        self.assertEqual(props['start_page'], 3)
        self.assertEqual(props['col'], {'colCount': 2, 'sameSz': 1, 'sameGap': 2125, 'colSz': []})

    def test_refused_values(self):
        with self.assertRaises(X.SectionRefused):
            X.section_props_from_word(self.sect('<w:pgMar w:top="100" w:header="200" w:bottom="1" w:footer="1"/>'))
        with self.assertRaises(X.SectionRefused):
            X.section_props_from_word(self.sect('<w:cols w:num="2" w:equalWidth="0"><w:col w:w="10"/></w:cols>'))

    def test_section_change_classification(self):
        base = self.sect('<w:headerReference w:type="default" r:id="rId1" '
                         'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
                         '<w:pgSz w:w="11906" w:h="16838"/><w:cols w:space="0"/>')
        same = copy.deepcopy(base)
        self.assertEqual(X.section_change(base, same), ('same', {}))
        wide = copy.deepcopy(base)
        wide.find(w('pgSz')).set(w('orient'), 'landscape')
        wide.find(w('pgSz')).set(w('w'), '16838')
        wide.find(w('pgSz')).set(w('h'), '11906')
        kind, props = X.section_change(base, wide)
        self.assertEqual(kind, 'props')
        self.assertEqual(props['landscape'], 'NARROWLY')
        self.assertNotIn('col', props)
        refs = copy.deepcopy(base)
        LX.SubElement(refs, w('titlePg'))
        self.assertEqual(X.section_change(base, refs), ('refused', ['titlePg']))
        # Word renumbers relationship ids on save: same reference types are the same section.
        renumbered = copy.deepcopy(base)
        renumbered.find(w('headerReference')).set('{%s}id' % R, 'rId10')
        self.assertEqual(X.section_change(base, renumbered), ('same', {}))
        added = copy.deepcopy(base)
        added.insert(0, LX.fromstring('<w:headerReference xmlns:w="%s" xmlns:r="%s" w:type="first" r:id="rId3"/>'
                                      % (W, R)))
        self.assertEqual(X.section_change(base, added), ('refused', ['headerReference']))


# --------------------------------------------------------------------------- HWPX paragraphs and sections

class ParagraphBreakTest(unittest.TestCase):
    def test_plan_op_and_validation(self):
        self.assertEqual(X.plan_page_break('DbA', 1, 'page'),
                         {'op': 'para_break', 'name': 'DbA', 'offset': 1, 'kind': 'page'})
        for args in (('DbA', -1, 'page'), ('DbA', 1, 'section'), (None, 0, 'page'), ('DbA', True, 'page')):
            with self.assertRaises(X.SectionRefused):
                X.plan_page_break(*args)

    def test_split_keeps_text_styles_and_objects(self):
        p = para('<hp:run charPrIDRef="1"><hp:t>ab<hp:tab/>c</hp:t></hp:run>'
                 '<hp:run charPrIDRef="2"><hp:ctrl><hp:fieldBegin id="9"/></hp:ctrl><hp:t>de</hp:t></hp:run>'
                 '<hp:linesegarray><hp:lineseg/></hp:linesegarray>')
        tail = X.apply_para_break(p, 3, 'page', next_id=lambda: 42)
        self.assertEqual((X.hwpx_text(p), X.hwpx_text(tail)), ('abc', 'de'))
        self.assertEqual((tail.get('pageBreak'), tail.get('id'), p.get('pageBreak')), ('1', '42', '0'))
        self.assertIsNotNone(p.find(hp('run')).find(hp('t')).find(hp('tab')))   # tab stays before the split
        self.assertEqual([r.get('charPrIDRef') for r in tail.findall(hp('run'))], ['2'])
        self.assertIsNotNone(tail.find('.//' + hp('fieldBegin')))   # an object at the split goes with the tail
        self.assertIsNone(p.find('.//' + hp('fieldBegin')))
        self.assertIsNone(p.find(hp('linesegarray')))
        self.assertIs(p.getnext(), tail)

    def test_split_inside_one_text_node_and_column_flag(self):
        p = para('<hp:run charPrIDRef="5"><hp:t>hello world</hp:t></hp:run>')
        tail = X.apply_para_break(p, 5, 'column')
        self.assertEqual((X.hwpx_text(p), X.hwpx_text(tail)), ('hello', ' world'))
        self.assertEqual((tail.get('columnBreak'), tail.get('pageBreak')), ('1', '0'))
        self.assertEqual(tail.get('id'), '8')

    def test_offset_zero_sets_the_flag_in_place(self):
        p = para('<hp:run charPrIDRef="1"><hp:t>x</hp:t></hp:run>')
        self.assertIs(X.apply_para_break(p, 0, 'page'), p)
        self.assertEqual(p.get('pageBreak'), '1')

    def test_section_head_stays_in_the_first_part(self):
        root = section(['ab', 'c'])
        first = root.find(hp('p'))
        tail = X.split_paragraph(first, 1)
        self.assertIsNotNone(first.find('.//' + hp('secPr')))
        self.assertIsNotNone(first.find('.//' + hp('colPr')))
        self.assertIsNone(tail.find('.//' + hp('secPr')))
        self.assertEqual(X.hwpx_text(tail), 'b')

    def test_refusals(self):
        p = para('<hp:run charPrIDRef="1"><hp:t>abc</hp:t></hp:run>')
        with self.assertRaises(X.SectionRefused):
            X.apply_para_break(p, 4, 'page')
        boxed = para('<hp:run charPrIDRef="1"><hp:t>ab</hp:t><hp:tbl><hp:tr><hp:tc><hp:subList><hp:p>'
                      '<hp:run><hp:t>in</hp:t></hp:run></hp:p></hp:subList></hp:tc></hp:tr></hp:tbl></hp:run>')
        with self.assertRaises(X.SectionRefused) as caught:
            X.apply_para_break(boxed, 1, 'page')
        self.assertEqual(caught.exception.reason, 'PAGE_BREAK_NOT_APPLIED')


class SectionSplitTest(unittest.TestCase):
    def roots(self):
        return {'Contents/section0.xml': section(['a']),
                'Contents/section1.xml': section(['b0', 'b1', 'b2'], header=True),
                'Contents/section2.xml': section(['c'])}

    def test_split_moves_paragraphs_and_renumbers_later_sections(self):
        roots = self.roots()
        order = sorted(roots)
        third = roots['Contents/section2.xml']
        split = roots['Contents/section1.xml'].findall(hp('p'))[1]
        tail_props = {'landscape': 'NARROWLY', 'width': 59528, 'height': 84188,
                      'col': {'colCount': 2, 'sameSz': 1, 'sameGap': 100, 'colSz': []}}
        new_order, new_roots, new_part = X.split_section_roots(order, roots, 'Contents/section1.xml', split,
                                                               tail_props=tail_props)
        self.assertEqual(new_order, ['Contents/section%d.xml' % i for i in range(4)])
        self.assertEqual(new_part, 'Contents/section2.xml')
        self.assertIs(new_roots['Contents/section3.xml'], third)
        moved = new_roots['Contents/section2.xml']
        self.assertEqual([X.hwpx_text(p) for p in moved.findall(hp('p'))], ['b1', 'b2'])
        self.assertEqual([X.hwpx_text(p) for p in new_roots['Contents/section1.xml'].findall(hp('p'))], ['b0'])
        head = moved.find(hp('p')).find(hp('run'))
        self.assertEqual([c.tag for c in head][:2], [hp('secPr'), hp('ctrl')])
        self.assertIsNone(moved.find('.//' + hp('header')))   # header controls are not copied
        self.assertEqual(moved.find('.//' + hp('pagePr')).get('landscape'), 'NARROWLY')
        self.assertEqual(moved.find('.//' + hp('colPr')).get('colCount'), '2')
        self.assertEqual(new_roots['Contents/section1.xml'].find('.//' + hp('pagePr')).get('landscape'), 'WIDELY')

    def test_refusals(self):
        roots = self.roots()
        first = roots['Contents/section1.xml'].find(hp('p'))
        with self.assertRaises(X.SectionRefused):
            X.split_section_roots(sorted(roots), roots, 'Contents/section1.xml', first)
        odd = {'Contents/section0.xml': section(['a']), 'Contents/section5.xml': section(['b', 'c'])}
        with self.assertRaises(X.SectionRefused):
            X.split_section_roots(sorted(odd), odd, 'Contents/section5.xml',
                                  odd['Contents/section5.xml'].findall(hp('p'))[1])

    def test_apply_section_split_uses_the_packager_contract(self):
        class Stub:
            def __init__(self):
                self.calls = []

            def restructure_sections(self, order, roots):
                self.calls.append((list(order), sorted(roots)))
        roots = self.roots()
        stub = Stub()
        split = roots['Contents/section2.xml'].find(hp('p'))
        split = X.split_paragraph(split, 0)
        nested = roots['Contents/section1.xml'].findall(hp('p'))[2]
        part, new_roots = X.apply_section_split(stub, roots, 'Contents/section1.xml', nested)
        self.assertEqual(part, 'Contents/section2.xml')
        self.assertEqual(stub.calls, [(['Contents/section%d.xml' % i for i in range(4)],
                                       ['Contents/section%d.xml' % i for i in range(4)])])
        with self.assertRaises(X.SectionRefused):
            X.apply_section_split(object(), self.roots(), 'Contents/section1.xml',
                                  self.roots()['Contents/section1.xml'].findall(hp('p'))[1])

    def test_apply_section_props_edits_secpr_and_colpr(self):
        root = section(['a', 'b'])
        X.apply_section_props(root, {'width': 1, 'height': 2, 'landscape': 'NARROWLY', 'start_page': 4,
                                     'margin': {'left': 10}, 'col': {'colCount': 3, 'sameSz': 0, 'sameGap': 5,
                                                                     'colSz': [(100, 5), (200, 5), (300, 0)]}})
        page = root.find('.//' + hp('pagePr'))
        self.assertEqual((page.get('width'), page.get('height'), page.get('landscape')), ('1', '2', 'NARROWLY'))
        self.assertEqual(page.find(hp('margin')).get('left'), '10')
        self.assertEqual(page.find(hp('margin')).get('top'), '4251')
        self.assertEqual(root.find('.//' + hp('startNum')).get('page'), '4')
        col = root.find('.//' + hp('colPr'))
        self.assertEqual([c.get('width') for c in col.findall(hp('colSz'))], ['100', '200', '300'])


class GateTest(unittest.TestCase):
    def test_break_gate(self):
        current = doc('<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p>'
                      '<w:p><w:r><w:t>b</w:t></w:r></w:p>')
        output = doc('<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>'
                     '<w:r><w:t>b</w:t></w:r></w:p>')
        self.assertEqual(X.break_gate(output, current), [])
        missing = doc('<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p>')
        self.assertEqual(X.break_gate(missing, current)[0]['reason'], 'PAGE_BREAK_NOT_CONSERVED')

    def test_section_gate_tolerates_one_twip(self):
        current = doc('<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>'
                      '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
                      '<w:pgMar w:top="1417" w:right="1134" w:bottom="1417" w:left="1134" w:header="850" '
                      'w:footer="850" w:gutter="0"/></w:sectPr>')
        output = copy.deepcopy(current)
        output.find('.//' + w('pgMar')).set(w('top'), '1418')
        self.assertEqual(X.section_gate(output, current), [])
        output.find('.//' + w('pgMar')).set(w('top'), '1420')
        self.assertEqual(X.section_gate(output, current)[0]['property'], 'pgMar')
        single = doc('<w:sectPr/>')
        self.assertEqual(X.section_gate(single, current)[0]['reason'], 'SECTION_NOT_CONSERVED')


# --------------------------------------------------------------------------- forward reconversion (tracked fixture)


# --------------------------------------------------------------------------- real Word cases (local fixtures)


if __name__ == '__main__':
    unittest.main()
