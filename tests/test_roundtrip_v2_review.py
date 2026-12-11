"""Roundtrip v2 (content alignment): defects found by an adversarial review.

Every expectation on output text uses `raw_texts`, which reads hp:t directly
from the output section and never goes through the content model.
"""
from __future__ import annotations

from copy import deepcopy
import unittest
from unittest import mock

from lxml import etree as ET

from test_docx_to_hwpx import MAIN, W, w
import test_roundtrip_v2 as v2
from test_roundtrip_v2 import h, para, set_runs, new_para, text_of

from hwp_docx_ai import hwpx_align
from hwp_docx_ai.hwpx_roundtrip import _parse


def raw_texts(root):
    """Text of every hp:p in document order, read from raw hp:t (own runs only)."""
    out = []
    for p in root.iter(h('p')):
        pieces = []
        for run in p.findall(h('run')):
            for t in run.findall(h('t')):
                pieces.append(t.text or '')
                for child in t:
                    pieces.append({'tab': '\t', 'lineBreak': '\n'}.get(ET.QName(child).localname, ''))
                    pieces.append(child.tail or '')
        out.append(''.join(pieces))
    return out


def reasons(result):
    return [x.get('reason') for x in result.get('unapplied', [])]


def _only_own_tests(cls):
    """Drop the inherited RoundtripV2 tests (they run in test_roundtrip_v2)."""
    for name in [n for n in dir(v2.RoundtripV2) if n.startswith('test_')]:
        setattr(cls, name, None)
    return cls


@_only_own_tests
class ReviewBase(v2.RoundtripV2):
    """Helpers of RoundtripV2 (prepared template, edit, section)."""

    def assertHardRefusal(self, edit, reason):
        """Refused without and with --allow-partial; nothing is written."""
        for partial in (False, True):
            code, result = self.edit(edit, partial=partial)
            self.assertFalse(result.get('ok'), result)
            self.assertIn(reason, reasons(result), result)
            self.assertTrue(all(x.get('kind') and x.get('where') and x.get('guidance') for x in result['unapplied']), result)
            self.assertFalse(self.out.exists())
        return result


class CoverageCensus(ReviewBase):
    """F0: text the content model does not read is never dropped silently."""

    def test_census_flags_text_the_model_does_not_read(self):
        root = ET.fromstring(
            '<w:document xmlns:w="%s"><w:body><w:p><w:r><w:t>seen</w:t></w:r>'
            '<w:r><w:ruby><w:rubyBase><w:r><w:t>hidden</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>'
            '<w:tbl><w:sdt><w:sdtContent><w:tr><w:tc><w:p><w:r><w:t>wrapped row</w:t></w:r></w:p></w:tc></w:tr>'
            '</w:sdtContent></w:sdt></w:tbl></w:body></w:document>' % W)
        consumed = []
        hwpx_align.docx_model(root, consumed)
        items = hwpx_align.coverage_census(root, consumed)
        self.assertEqual([x['excerpt'] for x in items], ['hidden', 'wrapped row'])
        self.assertTrue(all(x['reason'] == 'CONTENT_NOT_MODELLED' for x in items))
        self.assertIn('phonetic guide', items[0]['where'])
        self.assertIn('table 1', items[1]['where'])
        # read twice is refused too
        self.assertEqual(hwpx_align.coverage_census(root, consumed + consumed[:1])[0]['detail'], 'read 2 times')

    def test_page_number_result_counts_as_read(self):
        root = ET.fromstring(
            '<w:document xmlns:w="%s"><w:body><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
            '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p></w:body></w:document>' % W)
        consumed = []
        hwpx_align.docx_model(root, consumed)
        self.assertEqual(hwpx_align.coverage_census(root, consumed), [])
        self.assertEqual(hwpx_align.docx_chars(root, consumed), {})

    def test_unread_text_refuses_in_both_modes(self):
        def ruby(root):
            p = para(root, '원래 행')
            set_runs(p, '원래', '\t', '행')   # leaves the strict path
            r = ET.SubElement(p, w('r'))
            base = ET.SubElement(ET.SubElement(r, w('ruby')), w('rubyBase'))
            ET.SubElement(ET.SubElement(base, w('r')), w('t')).text = 'RUBY-TEXT'
        result = self.assertHardRefusal(ruby, 'CONTENT_NOT_MODELLED')
        item = next(x for x in result['unapplied'] if x['reason'] == 'CONTENT_NOT_MODELLED')
        self.assertEqual(item['excerpt'], 'RUBY-TEXT')

    def test_raw_text_check_catches_what_both_models_miss(self):
        # Simulate a blind spot shared by planner and gate: the edit is planned
        # away and the gate sees nothing. Only the raw hp:t check is left.
        def edit(root):
            set_runs(para(root, '원래 행'), 'LOST', '\t', 'EDIT')
        with mock.patch.object(hwpx_align.Planner, 'pair', lambda self, b, c, loc: None), \
                mock.patch.object(hwpx_align, 'gate_compare', lambda current, output: []):
            for partial in (False, True):
                code, result = self.edit(edit, partial=partial)
                self.assertFalse(result.get('ok'), result)
                self.assertIn('TEXT_NOT_CONSERVED', reasons(result))
                item = next(x for x in result['unapplied'] if x['reason'] == 'TEXT_NOT_CONSERVED')
                self.assertIn('LOST', item['excerpt'])
                self.assertFalse(self.out.exists())

    def test_raw_text_check_accepts_correct_output(self):
        code, result = self.edit(lambda root: set_runs(para(root, '원래 행'), 'A', '\t', 'B'))
        self.assertTrue(result['ok'], result)
        self.assertEqual(result['path'], 'aligned')
        self.assertIn('A\tB', raw_texts(self.section()))

    def test_unexpected_failure_is_a_clean_refusal(self):
        def boom(*args, **kwargs):
            raise TypeError('boom')
        with mock.patch.object(hwpx_align, 'apply_ops', boom):
            for partial in (False, True):
                code, result = self.edit(lambda root: set_runs(para(root, '원래 행'), 'A', '\t', 'B'), partial=partial)
                self.assertFalse(result['ok'], result)
                self.assertEqual(reasons(result)[0], 'ALIGNMENT_FAILED')
                self.assertNotIn('alignment_error', result)
                item = result['unapplied'][0]
                self.assertEqual((item['kind'], item['where']), ('document', 'document'))


def _wrap(node, tag):
    """Wrap `node` in a content control (sdt) or a custom XML element, in place."""
    wrapper = ET.Element(w(tag))
    if tag == 'sdt':
        ET.SubElement(wrapper, w('sdtPr'))
        holder = ET.SubElement(wrapper, w('sdtContent'))
    else:
        wrapper.set(w('element'), 'x'); holder = wrapper
    node.addprevious(wrapper)
    holder.append(node)
    return wrapper


def _strip_marks(node):
    for mark in list(node.iter(w('bookmarkStart'), w('bookmarkEnd'))):
        mark.getparent().remove(mark)


class Wrappers(ReviewBase):
    """F1: rows, cells and paragraphs inside content controls or custom XML."""

    def rows(self):
        rows, table = self.cells()
        return [r[0] for r in rows], table

    def test_new_row_in_content_control_is_inserted(self):
        for tag in ('sdt', 'customXml'):
            def add(root):
                table = next(root.iter(w('tbl')))
                row = deepcopy(table.findall(w('tr'))[-1]); _strip_marks(row)
                set_runs(next(row.iter(w('p'))), '새 행 ' + tag)
                table.append(row); _wrap(row, tag)
            code, result = self.edit(add)
            self.assertAligned(result)
            rows, table = self.rows()
            self.assertEqual(rows, [['항목'], ['원래 행'], ['새 행 ' + tag]])
            self.assertEqual(table.get('rowCnt'), '3')

    def test_existing_row_in_content_control_is_kept_and_edited(self):
        def wrap(root):
            p = para(root, '원래 행')
            set_runs(p, '수정', '\t', '행')
            _wrap(next(p.iterancestors(w('tr'))), 'sdt')
        code, result = self.edit(wrap)
        self.assertAligned(result)
        self.assertEqual(result['applied']['rows_deleted'], 0)
        rows, table = self.rows()
        self.assertEqual(rows, [['항목'], ['수정\t행']])

    def test_cell_and_paragraph_wrappers(self):
        def wrap(root):
            p = para(root, '원래 행')
            set_runs(p, '셀', '\t', '안')
            _wrap(p, 'customXml')
            _wrap(next(p.iterancestors(w('tc'))), 'sdt')
        code, result = self.edit(wrap)
        self.assertAligned(result)
        rows, _ = self.rows()
        self.assertEqual(rows[1], ['셀\t안'])

    def test_checkbox_content_control_around_a_row_is_not_unwrapped(self):
        def wrap(root):
            p = para(root, '원래 행')
            set_runs(p, '수정', '\t', '행')
            sdt = _wrap(next(p.iterancestors(w('tr'))), 'sdt')
            ET.SubElement(sdt.find(w('sdtPr')), '{http://schemas.microsoft.com/office/word/2010/wordml}checkbox')
        self.assertHardRefusal(wrap, 'CONTENT_NOT_MODELLED')


class MergedCells(unittest.TestCase):
    """F4: the gate compares continuation cells too."""

    def test_gate_sees_continuation_cell_text(self):
        def document(text):
            return ET.fromstring(
                '<w:document xmlns:w="%s"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>'
                '<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>top</w:t></w:r></w:p></w:tc></w:tr>'
                '<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p>%s</w:p></w:tc></w:tr>'
                '</w:tbl></w:body></w:document>' % (W, '<w:r><w:t>%s</w:t></w:r>' % text if text else ''))
        mismatches = hwpx_align.gate_compare(document('TYPED'), document(''))
        self.assertEqual([m['expected'] for m in mismatches], ['TYPED'])
        self.assertEqual(hwpx_align.gate_compare(document(''), document('')), [])


class Deletions(unittest.TestCase):
    """F5: a deleted table without anchors is a table deletion, and anchored
    blocks next to an unmatched block are still handled."""

    def document(self, *blocks):
        root = ET.Element(w('document')); body = ET.SubElement(root, w('body'))
        for block in blocks:
            if isinstance(block, str):
                body.append(new_para(block))
            else:
                body.append(v2._table([[(x, None)] for x in block], grid=(1000,)))
        return root

    def test_unanchored_table_deleted(self):
        planner = hwpx_align.Planner(hwpx_align.docx_model(self.document('a', ['x', 'y'], 'b')),
                                     hwpx_align.docx_model(self.document('a', 'b')), {}, {}, {}).run()
        self.assertEqual([(x['reason'], x['kind'], x['excerpt']) for x in planner.unapplied],
                         [('TABLE_DELETED_NOT_APPLIED', 'table', 'x / y')])

    def test_itemize_lists_every_mismatch(self):
        mismatches = [{'kind': 'changed', 'locator': ['body'], 'where': 'body', 'expected': 'one', 'actual': 'x', '_scopes': [['body']]},
                      {'kind': 'missing', 'locator': ['tbl', 2, 'row', 0, 'cell', 0], 'where': 'table 3, row 1, cell 1',
                       'expected': 'two', 'actual': '', '_scopes': [['body'], ['tbl', 2], ['tbl', 2, 'row', 0, 'cell', 0]]},
                      {'kind': 'missing', 'locator': ['tbl', 5], 'where': 'table 6', 'expected': 'three', 'actual': '',
                       '_scopes': [['tbl', 5]]}]
        unapplied = [{'reason': 'CONTENT_MOVED_NOT_APPLIED', 'locator': ['body'], 'excerpt': '', 'guidance': 'g',
                      '_scope': ['body']}]
        left, entries = hwpx_align.itemize(mismatches, unapplied, [])
        self.assertEqual([(e['reason'], e['excerpt']) for e in entries],
                         [('CONTENT_MOVED_NOT_APPLIED', 'one'), ('CONTENT_MOVED_NOT_APPLIED', 'two')])
        self.assertEqual([m['expected'] for m in left], ['three'])   # unrelated: stays a conservation failure


class PartialLists(ReviewBase):
    """F5: --allow-partial lists each edit it drops, with the user's text."""

    def test_every_lost_edit_has_its_own_entry(self):
        def edit(root):
            set_runs(para(root, '검토 대상'), '검토 수정', '\t', '끝')
            last = para(root, '마지막 문단')
            last.addnext(deepcopy(last))          # duplicated anchor: the body is not planned
            set_runs(para(root, '원래 행'), '행', '\t', '수정')   # the table is planned on its own
        code, result = self.edit(edit, partial=True)
        self.assertTrue(result['ok'], result)
        listed = [(x['reason'], x['excerpt']) for x in result['not_applied']]
        # The body was not planned (duplicated anchor), so neither the body edit
        # nor the edit in the body's table is applied; each is listed.
        self.assertIn(('ANCHOR_DUPLICATED', '검토 수정 끝'), listed)
        self.assertIn(('ANCHOR_DUPLICATED', '행 수정'), listed)
        self.assertTrue(all(x['excerpt'] and x['where'] and x['kind'] for x in result['not_applied']), listed)
        texts = raw_texts(self.section())
        self.assertIn('검토 대상', texts)
        self.assertIn('원래 행', texts)
        self.assertNotIn('검토 수정\t끝', texts)


class StoryFields(unittest.TestCase):
    """F3: header and footer fields may differ only in computed page numbers."""

    def footer(self, field):
        return ('<w:ftr xmlns:w="%s"><w:p><w:r><w:t>- </w:t></w:r>%s<w:r><w:t xml:space="preserve"> -</w:t></w:r></w:p></w:ftr>'
                % (W, field)).encode()

    def complex_field(self, instr, result):
        return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>%s</w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>%s</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r>' % (instr, result))

    def resolve(self, before, after):
        issue = {'reason': 'UNREPRESENTED_PART_CHANGE', 'part': 'word/footer1.xml'}
        kept, cleared = hwpx_align.resolve_story_issues([issue], {'word/footer1.xml': before}, {'word/footer1.xml': after}, _parse)
        return bool(cleared)

    def test_page_number_representation_is_cleared(self):
        simple = self.footer('<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>')
        self.assertTrue(self.resolve(simple, self.footer(self.complex_field(' PAGE   \\* MERGEFORMAT ', '7'))))
        self.assertTrue(self.resolve(self.footer('<w:fldSimple w:instr=" PAGE "/>'), self.footer(self.complex_field(' PAGE ', '12'))))

    def test_text_typed_in_page_field_is_kept(self):
        simple = self.footer('<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>')
        typed = self.footer('<w:fldSimple w:instr=" PAGE "><w:r><w:t>1 (CONFIDENTIAL)</w:t></w:r></w:fldSimple>')
        self.assertFalse(self.resolve(simple, typed))
        self.assertFalse(self.resolve(simple, self.footer(self.complex_field(' PAGE ', '1 대외비'))))

    def test_changed_field_kind_is_kept(self):
        simple = self.footer('<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>')
        self.assertFalse(self.resolve(simple, self.footer('<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>1</w:t></w:r></w:fldSimple>')))

    def test_typed_text_in_body_page_field_is_an_object_change(self):
        def para_(result):
            return ET.fromstring('<w:p xmlns:w="%s">%s</w:p>' % (W, self.complex_field(' PAGE ', result)))
        digits = hwpx_align.paragraph_content(para_('3'), {})
        self.assertEqual(digits[:2], hwpx_align.paragraph_content(para_('12'), {})[:2])
        self.assertNotEqual(digits[1], hwpx_align.paragraph_content(para_('3 typed'), {})[1])


class TextBoxes(unittest.TestCase):
    """F2: text boxes are modelled paragraph by paragraph."""

    def drawing(self, *paragraphs):
        body = ''.join('<w:p><w:r><w:t>%s</w:t></w:r></w:p>' % x for x in paragraphs)
        return ET.fromstring('<w:p xmlns:w="%s" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
                             '<w:r><w:drawing><wps:txbx><w:txbxContent>%s</w:txbxContent></wps:txbx></w:drawing></w:r></w:p>'
                             % (W, body))

    def test_split_and_tabs_change_the_text_box(self):
        one = hwpx_align.paragraph_content(self.drawing('ab'), {})[1]
        split = hwpx_align.paragraph_content(self.drawing('a', 'b'), {})[1]
        self.assertEqual([x[1] for x in one], ['textbox'])
        self.assertNotEqual(one, split)
        boxes = []
        hwpx_align.paragraph_content(self.drawing('a', 'b'), {}, None, boxes)
        self.assertEqual([[p.tokens for p in box] for box in boxes], [['a', 'b']])

    def test_fallback_with_different_line_breaks_is_reported(self):
        mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
        node = ET.Element('{%s}AlternateContent' % mc)
        for branch, items in (('Choice', ('a', '\t', 'b')), ('Fallback', ('a', 'b'))):
            part = ET.SubElement(node, '{%s}%s' % (mc, branch))
            box = ET.SubElement(ET.SubElement(part, w('pict')), w('txbxContent'))
            p = new_para('')
            set_runs(p, *items)
            box.append(p)
        # same text, but a tab only in the Word variant
        self.assertEqual(hwpx_align._object_extra(node)[1], 'variants_differ')


def review_template(path):
    """Template with blank body lines and adjacent plain paragraphs."""
    import xml.etree.ElementTree as XET
    from test_docx_to_hwpx import HWPXPackage, minimal_section, qn, verify_hwpx, NS
    section = XET.fromstring(minimal_section())
    section.find('.//hp:t', NS).text = '검토 대상'
    ident = [1]

    def paragraph(parent, value):
        p = XET.SubElement(parent, qn('hp', 'p'), id=str(ident[0]), paraPrIDRef='0', styleIDRef='0')
        ident[0] += 1
        r = XET.SubElement(p, qn('hp', 'run'), charPrIDRef='0')
        if value is not None:
            XET.SubElement(r, qn('hp', 't')).text = value
        return r
    paragraph(section, 'A 문단')
    paragraph(section, None)           # blank lines: a run without text
    paragraph(section, None)
    paragraph(section, 'B 문단')
    paragraph(section, 'C 문단')
    host = paragraph(section, '')
    tbl = XET.SubElement(host, qn('hp', 'tbl'), rowCnt='1', colCnt='1', borderFillIDRef='1')
    XET.SubElement(tbl, qn('hp', 'sz'), width='10000', height='2000')
    row = XET.SubElement(tbl, qn('hp', 'tr'))
    cell = XET.SubElement(row, qn('hp', 'tc'), borderFillIDRef='1')
    paragraph(XET.SubElement(cell, qn('hp', 'subList')), '셀')
    XET.SubElement(cell, qn('hp', 'cellAddr'), colAddr='0', rowAddr='0')
    XET.SubElement(cell, qn('hp', 'cellSpan'), colSpan='1', rowSpan='1')
    XET.SubElement(cell, qn('hp', 'cellSz'), width='10000', height='2000')
    paragraph(section, '마지막 문단')
    pkg = HWPXPackage()
    pkg.register_section(section, index=0)
    pkg.publish(path, verify=verify_hwpx)


class BodyParagraphs(ReviewBase):
    """F6 (above the first paragraph), F7 (joined paragraphs), F8 (blank lines)."""

    def setUp(self):
        import tempfile
        from pathlib import Path
        from zipfile import ZipFile
        temp = tempfile.TemporaryDirectory(prefix='roundtrip_v2_review_')
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.template = self.folder / 'template.hwpx'
        self.docx = self.folder / 'anchored.docx'
        review_template(self.template)
        self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx)
        with ZipFile(self.docx) as z:
            self.parts = {i.filename: z.read(i) for i in z.infolist()}

    def body_texts(self):
        return [t for t in raw_texts(self.section()) if t != '셀']

    @staticmethod
    def blanks(root):
        return [p for p in root.find(w('body')).findall(w('p'))
                if not text_of(p) and p.find(w('bookmarkStart')) is None and p.find('.//' + w('drawing')) is None]

    def test_blank_lines_are_unanchored(self):
        root = ET.fromstring(self.parts[MAIN])
        self.assertGreaterEqual(len(self.blanks(root)), 2)

    def test_typing_on_a_blank_line(self):
        def type_(root):
            ET.SubElement(ET.SubElement(self.blanks(root)[1], w('r')), w('t')).text = 'TYPED-ON-BLANK'
        code, result = self.edit(type_)
        self.assertAligned(result)
        body = self.body_texts()
        self.assertEqual(body[:5], ['검토 대상', 'A 문단', '', 'TYPED-ON-BLANK', 'B 문단'])

    def test_deleting_a_blank_line(self):
        def delete(root):
            blank = self.blanks(root)[0]; blank.getparent().remove(blank)
        code, result = self.edit(delete)
        self.assertAligned(result)
        self.assertEqual(result['applied']['paragraphs_deleted'], 1)
        self.assertEqual(self.body_texts()[:4], ['검토 대상', 'A 문단', '', 'B 문단'])

    def test_ambiguous_blank_line_change_is_explained(self):
        def replace(root):
            first, second = self.blanks(root)[:2]
            ET.SubElement(ET.SubElement(first, w('r')), w('t')).text = 'ONE LINE'
            second.getparent().remove(second)
        code, result = self.edit(replace)
        self.assertRefused(result, 'BLANK_LINE_CHANGED')
        item = next(x for x in result['unapplied'] if x['reason'] == 'BLANK_LINE_CHANGED')
        self.assertEqual(item['excerpt'], 'ONE LINE')

    def test_joined_paragraphs_with_both_bookmarks(self):
        def join(root):
            b, c = para(root, 'B 문단'), para(root, 'C 문단')
            for child in list(c):
                if child.tag != w('pPr'):
                    b.append(child)
            c.getparent().remove(c)
        for partial in (False, True):
            code, result = self.edit(join, partial=partial)
            self.assertAligned(result)
            body = self.body_texts()
            self.assertIn('B 문단C 문단', body)
            self.assertNotIn('C 문단', body)

    def first_paragraph(self):
        section = self.section()
        first = section.find(h('p'))
        return first, first.find(h('run'))

    def test_paragraph_above_the_first_paragraph(self):
        for value in ('NEW-FIRST', ''):
            def insert(root):
                body = root.find(w('body'))
                body.insert(0, new_para(value))
            code, result = self.edit(insert)
            self.assertAligned(result)
            self.assertEqual(self.body_texts()[:3], [value, '검토 대상', 'A 문단'])
            first, run = self.first_paragraph()
            self.assertIsNotNone(run.find(h('secPr')))
            self.assertIsNotNone(run.find(h('ctrl')))
            second = first.getnext()
            self.assertIsNone(second.find('.//' + h('secPr')))
            self.assertEqual(raw_texts(second)[0], '검토 대상')

    def test_first_paragraph_without_movable_section_properties(self):
        p = ET.fromstring('<hp:p xmlns:hp="%s"><hp:run><hp:t>x</hp:t></hp:run>'
                          '<hp:run><hp:secPr/></hp:run></hp:p>' % v2.HP)
        self.assertIsNone(hwpx_align._section_head(p))


class UserFormatting(unittest.TestCase):
    """F9: only formatting the user changed is reported, not Word's restyling."""

    STYLES = ('<w:styles xmlns:w="%s"><w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="0"/></w:pPr></w:pPrDefault>'
              '<w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>'
              '<w:style w:type="paragraph" w:default="1" w:styleId="%s"><w:name w:val="HWP Body"/>'
              '<w:pPr><w:jc w:val="both"/></w:pPr></w:style></w:styles>')

    def document(self, ppr, rpr, style):
        return ET.fromstring('<w:document xmlns:w="%s"><w:body><w:p><w:pPr><w:pStyle w:val="%s"/>%s</w:pPr>'
                             '<w:bookmarkStart w:id="1" w:name="DbA"/><w:r><w:rPr>%s</w:rPr><w:t>text</w:t></w:r>'
                             '<w:bookmarkEnd w:id="1"/></w:p></w:body></w:document>' % (W, style, ppr, rpr))

    def kinds(self, before, after, bstyle='HStyle0', cstyle='HWPBody'):
        return hwpx_align.user_formatting_kinds(before, after, {'DbA'}, ET.fromstring(self.STYLES % (W, bstyle)),
                                                ET.fromstring(self.STYLES % (W, cstyle)))

    def test_word_restyling_is_not_reported(self):
        # Word renames the style id, drops zero values and values equal to the style's.
        before = self.document('<w:spacing w:before="0" w:after="0"/><w:ind w:left="0" w:right="0"/><w:jc w:val="both"/>',
                               '<w:sz w:val="20"/>', 'HStyle0')
        after = self.document('', '', 'HWPBody')
        self.assertEqual(self.kinds(before, after), [])

    def test_user_changes_are_reported(self):
        before = self.document('', '', 'HStyle0')
        after = self.document('<w:jc w:val="center"/>', '<w:b/><w:color w:val="FF0000"/>', 'HWPBody')
        self.assertEqual(self.kinds(before, after), ['alignment', 'bold', 'colour'])

    def test_without_style_sheets_nothing_is_reported(self):
        before = self.document('', '', 'HStyle0'); after = self.document('', '<w:b/>', 'HStyle0')
        self.assertEqual(hwpx_align.user_formatting_kinds(before, after, {'DbA'}, None, None), [])


if __name__ == '__main__':
    unittest.main()
