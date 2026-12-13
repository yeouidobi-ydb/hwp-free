"""Stage C: rows added or deleted inside and next to vertically merged cells.

Template table (5 rows x 3 columns, every row 1000 high):

    r0 | A0      | A1      | A2
    r1 | M0 (3)  | B1      | B2
    r2 |   .     | N1 (2)  | C2
    r3 |   .     |   .     | D2
    r4 | E0      | E1      | E2

M0 spans rows 1-3 and N1 rows 2-3. Each test edits the prepared DOCX the
way Word does (a continuation cell in each covered row) and runs the real
roundtrip command.
"""
from __future__ import annotations

from contextlib import redirect_stdout
from copy import deepcopy
from io import StringIO
import json
from pathlib import Path
import sys
import tempfile
import unittest
from xml.etree import ElementTree as STD
from zipfile import ZipFile

from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main
from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section, qn
from hwp_docx_ai.verify_hwpx import verify_hwpx
from hwp_docx_ai import hwpx_align

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
MAIN = 'word/document.xml'
SECTION = 'Contents/section0.xml'


def w(name):
    return '{%s}%s' % (W, name)


def h(name):
    return '{%s}%s' % (HP, name)


LAYOUT = [  # (row, col, rowSpan, text)
    (0, 0, 1, 'A0'), (0, 1, 1, 'A1'), (0, 2, 1, 'A2'),
    (1, 0, 3, 'M0'), (1, 1, 1, 'B1'), (1, 2, 1, 'B2'),
    (2, 1, 2, 'N1'), (2, 2, 1, 'C2'),
    (3, 2, 1, 'D2'),
    (4, 0, 1, 'E0'), (4, 1, 1, 'E1'), (4, 2, 1, 'E2'),
]


# A single three-row merge whose middle row starts nothing (for a middle-row deletion).
SIMPLE = [(0, 0, 1, 'A0'), (0, 1, 1, 'A1'),
          (1, 0, 3, 'M0'), (1, 1, 1, 'B1'),
          (2, 1, 1, 'C1'),
          (3, 1, 1, 'D1')]


def merged_template(path, nested=False, layout=None, heights=None, named=False):
    layout = layout or LAYOUT
    rows_count = max(r + s for r, _, s, _ in layout)
    heights = heights or [1000] * rows_count
    cols_count = max(c for _, c, _, _ in layout) + 1
    section = STD.fromstring(minimal_section())
    section.find('.//{%s}t' % HP).text = '표 앞'
    ident = [10]

    def paragraph(parent, value):
        p = STD.SubElement(parent, qn('hp', 'p'), id=str(ident[0]), paraPrIDRef='0', styleIDRef='0')
        ident[0] += 1
        r = STD.SubElement(p, qn('hp', 'run'), charPrIDRef='0')
        STD.SubElement(r, qn('hp', 't')).text = value
        return r
    host = paragraph(section, None)
    tbl = STD.SubElement(host, qn('hp', 'tbl'), rowCnt=str(rows_count), colCnt=str(cols_count), borderFillIDRef='1')
    STD.SubElement(tbl, qn('hp', 'sz'), width=str(3000 * cols_count), height=str(sum(heights)))
    rows = [STD.SubElement(tbl, qn('hp', 'tr')) for _ in range(rows_count)]
    for row, col, span, value in layout:
        cell = STD.SubElement(rows[row], qn('hp', 'tc'), borderFillIDRef='1')
        sub = STD.SubElement(cell, qn('hp', 'subList'))
        if named:
            cell.set('name', 'Field-%s' % value)
            sub.attrib.update(id=str(ident[0]), linkListIDRef='12', linkListNextIDRef='13',
                              hasTextRef='1', hasNumRef='1')
        run = paragraph(sub, value)
        if nested and value in ('C2', 'D2'):
            inner = STD.SubElement(run, qn('hp', 'tbl'), rowCnt='1', colCnt='1', borderFillIDRef='1')
            STD.SubElement(inner, qn('hp', 'sz'), width='2000', height='800')
            icell = STD.SubElement(STD.SubElement(inner, qn('hp', 'tr')), qn('hp', 'tc'), borderFillIDRef='1')
            paragraph(STD.SubElement(icell, qn('hp', 'subList')), '안쪽')
            STD.SubElement(icell, qn('hp', 'cellAddr'), colAddr='0', rowAddr='0')
            STD.SubElement(icell, qn('hp', 'cellSpan'), colSpan='1', rowSpan='1')
            STD.SubElement(icell, qn('hp', 'cellSz'), width='2000', height='800')
        STD.SubElement(cell, qn('hp', 'cellAddr'), colAddr=str(col), rowAddr=str(row))
        STD.SubElement(cell, qn('hp', 'cellSpan'), colSpan='1', rowSpan=str(span))
        STD.SubElement(cell, qn('hp', 'cellSz'), width='3000', height=str(sum(heights[row:row + span])))
    paragraph(section, '표 뒤')
    pkg = HWPXPackage()
    pkg.register_section(section, index=0)
    pkg.publish(path, verify=verify_hwpx)


def cell_text(tc):
    return ''.join(t.text or '' for t in tc.iter(w('t')))


class MergedRows(unittest.TestCase):
    nested = False
    grid_layout = None

    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix='merged_rows_')
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.template = self.folder / 'template.hwpx'
        self.docx = self.folder / 'anchored.docx'
        merged_template(self.template, nested=self.nested, layout=self.grid_layout)
        self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx)
        with ZipFile(self.docx) as z:
            self.parts = {i.filename: z.read(i) for i in z.infolist()}

    def invoke(self, *args):
        stdout = StringIO()
        with redirect_stdout(stdout):
            code = main([str(x) for x in args] + ['--json'])
        return code, json.loads(stdout.getvalue())

    def edit(self, callback, *, partial=False):
        root = ET.fromstring(self.parts[MAIN])
        callback(next(t for t in root.iter(w('tbl')) if 'M0' in cell_text(t)))
        edited = self.folder / 'edited.docx'
        with ZipFile(edited, 'w') as z:
            for name, data in self.parts.items():
                z.writestr(name, ET.tostring(root, encoding='UTF-8', xml_declaration=True) if name == MAIN else data)
        self.out = self.folder / 'out.hwpx'
        args = ['roundtrip', edited, '--template', self.template, '-o', self.out, '--overwrite']
        if partial:
            args.append('--allow-partial')
        return self.invoke(*args)[1]

    # ------------------------------------------------------------------ Word-side edits
    @staticmethod
    def rows(tbl):
        return tbl.findall(w('tr'))

    @staticmethod
    def new_row(like, texts, continues=()):
        """A copy of a Word row with new text; cells listed in `continues` become merge continuations."""
        row = deepcopy(like)
        for mark in list(row.iter(w('bookmarkStart'), w('bookmarkEnd'))):
            mark.getparent().remove(mark)
        for k, tc in enumerate(row.findall(w('tc'))):
            props = tc.find(w('tcPr'))
            if props is None:
                props = ET.SubElement(tc, w('tcPr')); tc.remove(props); tc.insert(0, props)
            for old in props.findall(w('vMerge')):
                props.remove(old)
            for p in tc.findall(w('p')):
                for r in p.findall(w('r')):
                    p.remove(r)
            if k in continues:
                ET.SubElement(props, w('vMerge'))
            else:
                ET.SubElement(ET.SubElement(tc.find(w('p')), w('r')), w('t')).text = texts[k]
        return row

    @staticmethod
    def merge_mark(tc, value):
        props = tc.find(w('tcPr'))
        for old in props.findall(w('vMerge')):
            props.remove(old)
        if value is not None:
            ET.SubElement(props, w('vMerge'), {w('val'): value} if value else {})

    # ------------------------------------------------------------------ output helpers
    def table(self):
        with ZipFile(self.out) as z:
            section = ET.fromstring(z.read(SECTION))
        return next(t for t in section.iter(h('tbl')) if next(t.iterancestors(h('tbl')), None) is None)

    def layout(self):
        out = []
        for ri, tr in enumerate(self.table().findall(h('tr'))):
            for tc in tr.findall(h('tc')):
                addr, span = tc.find(h('cellAddr')), tc.find(h('cellSpan'))
                text = ''.join(t.text or '' for t in tc.find(h('subList')).iter(h('t')))
                out.append((int(addr.get('rowAddr')), int(addr.get('colAddr')), int(span.get('rowSpan')), text))
                self.assertEqual(int(addr.get('rowAddr')), ri)
        return out

    def height(self, value):
        tc = next(tc for tc in self.table().iter(h('tc'))
                  if ''.join(t.text or '' for t in tc.find(h('subList')).iter(h('t'))) == value)
        return int(tc.find(h('cellSz')).get('height'))

    def assertPublished(self, result):
        self.assertTrue(result.get('ok'), result)
        self.assertEqual(result.get('path'), 'aligned', result)
        self.assertEqual(result.get('unapplied'), [], result)
        self.assertTrue(result['verification']['ok'])
        table = self.table()
        self.assertIsNotNone(hwpx_align._grid(table, table.findall(h('tr'))), 'grid not exact')

    def assertRefused(self, result, reason):
        self.assertFalse(result.get('ok'), result)
        self.assertIn(reason, [x.get('reason') for x in result.get('unapplied', [])], result)
        self.assertTrue(all(x.get('guidance') for x in result['unapplied']), result)

    # ------------------------------------------------------------------ tests
    def test_contradictory_merge_controls_are_never_applied(self):
        def edit(tbl):
            rows = self.rows(tbl)
            row = self.new_row(rows[1], ['', 'NEWB', 'NEWC'], continues=(0,))
            props = row.find(w('tc') + '/' + w('tcPr'))
            ET.SubElement(props, w('vMerge'), {w('val'): 'restart'})
            rows[1].addnext(row)
        for partial in (False, True):
            with self.subTest(partial=partial):
                self.assertRefused(self.edit(edit, partial=partial), 'VERTICAL_MERGE_STRUCTURE_MISMATCH')
                self.assertFalse(self.out.exists())

    def test_insert_inside_a_merge_grows_it(self):
        def edit(tbl):
            rows = self.rows(tbl)
            rows[1].addnext(self.new_row(rows[1], ['', 'NEWB', 'NEWC'], continues=(0,)))
        result = self.edit(edit)
        self.assertPublished(result)
        self.assertEqual(self.layout(), [
            (0, 0, 1, 'A0'), (0, 1, 1, 'A1'), (0, 2, 1, 'A2'),
            (1, 0, 4, 'M0'), (1, 1, 1, 'B1'), (1, 2, 1, 'B2'),
            (2, 1, 1, 'NEWB'), (2, 2, 1, 'NEWC'),
            (3, 1, 2, 'N1'), (3, 2, 1, 'C2'),
            (4, 2, 1, 'D2'),
            (5, 0, 1, 'E0'), (5, 1, 1, 'E1'), (5, 2, 1, 'E2')])
        self.assertEqual(self.height('M0'), 4000)
        self.assertEqual(self.table().get('rowCnt'), '6')
        self.assertEqual(self.table().find(h('sz')).get('height'), '6000')

    def test_insert_inside_two_overlapping_merges_grows_both(self):
        def edit(tbl):
            rows = self.rows(tbl)
            rows[2].addnext(self.new_row(rows[2], ['', '', 'NEWC'], continues=(0, 1)))
        result = self.edit(edit)
        self.assertPublished(result)
        layout = self.layout()
        self.assertIn((1, 0, 4, 'M0'), layout)
        self.assertIn((2, 1, 3, 'N1'), layout)
        self.assertIn((3, 2, 1, 'NEWC'), layout)
        self.assertEqual((self.height('M0'), self.height('N1')), (4000, 3000))

    def test_insert_below_the_end_of_merges_adds_a_full_row(self):
        def edit(tbl):
            rows = self.rows(tbl)
            rows[3].addnext(self.new_row(rows[3], ['X0', 'X1', 'X2']))
        result = self.edit(edit)
        self.assertPublished(result)
        layout = self.layout()
        self.assertIn((1, 0, 3, 'M0'), layout)
        self.assertIn((2, 1, 2, 'N1'), layout)
        self.assertEqual([x for x in layout if x[0] == 4], [(4, 0, 1, 'X0'), (4, 1, 1, 'X1'), (4, 2, 1, 'X2')])
        self.assertEqual(self.height('X0'), 1000)

    def test_delete_inside_merges_shrinks_them(self):
        def edit(tbl):
            rows = self.rows(tbl)
            tbl.remove(rows[3])
            self.merge_mark(rows[2].findall(w('tc'))[1], None)   # Word drops the mark of a one-row merge
        result = self.edit(edit)
        self.assertPublished(result)
        self.assertEqual(self.layout(), [
            (0, 0, 1, 'A0'), (0, 1, 1, 'A1'), (0, 2, 1, 'A2'),
            (1, 0, 2, 'M0'), (1, 1, 1, 'B1'), (1, 2, 1, 'B2'),
            (2, 1, 1, 'N1'), (2, 2, 1, 'C2'),
            (3, 0, 1, 'E0'), (3, 1, 1, 'E1'), (3, 2, 1, 'E2')])
        self.assertEqual((self.height('M0'), self.height('N1')), (2000, 1000))
        self.assertEqual(self.table().find(h('sz')).get('height'), '4000')

    def test_delete_of_a_merge_origin_row_is_refused(self):
        def edit(tbl):
            rows = self.rows(tbl)
            tbl.remove(rows[1])
            self.merge_mark(rows[2].findall(w('tc'))[0], 'restart')   # Word moves the merge start down
        self.assertRefused(self.edit(edit), 'VERTICAL_MERGE_ORIGIN_DELETED')
        self.assertFalse(self.out.exists())

    def test_two_new_rows_inside_a_merge_grow_it_twice(self):
        def edit(tbl):
            rows = self.rows(tbl)
            first = self.new_row(rows[1], ['', 'NEW1B', 'NEW1C'], continues=(0,))
            second = self.new_row(rows[1], ['', 'NEW2B', 'NEW2C'], continues=(0,))
            rows[1].addnext(first); first.addnext(second)
        result = self.edit(edit)
        self.assertPublished(result)
        layout = self.layout()
        self.assertIn((1, 0, 5, 'M0'), layout)
        self.assertEqual([x for x in layout if x[0] in (2, 3)],
                         [(2, 1, 1, 'NEW1B'), (2, 2, 1, 'NEW1C'), (3, 1, 1, 'NEW2B'), (3, 2, 1, 'NEW2C')])
        self.assertEqual(self.height('M0'), 5000)
        self.assertEqual(self.table().find(h('sz')).get('height'), '7000')

    def test_merge_text_lost_in_a_new_row_is_refused_not_dropped(self):
        def edit(tbl):
            rows = self.rows(tbl)
            row = self.new_row(rows[1], ['', 'NEWB', 'NEWC'], continues=(0,))
            ET.SubElement(ET.SubElement(row.find(w('tc')).find(w('p')), w('r')), w('t')).text = 'TYPED'
            rows[1].addnext(row)
        self.assertRefused(self.edit(edit), 'MERGED_CELL_TEXT_NOT_APPLIED')
        self.assertFalse(self.out.exists())

    def test_structure_gate_refuses_a_wrong_result(self):
        table = ET.fromstring(b'<hp:tbl xmlns:hp="%s" rowCnt="2" colCnt="1"><hp:tr><hp:tc><hp:cellAddr colAddr="0" rowAddr="0"/>'
                              b'<hp:cellSpan colSpan="1" rowSpan="2"/></hp:tc></hp:tr><hp:tr/></hp:tbl>' % HP.encode())
        self.assertIsNotNone(hwpx_align._grid(table, table.findall(h('tr'))))
        word = hwpx_align.Table(None, 0, [hwpx_align.Row(ET.Element(w('tr')), [hwpx_align.Cell(None, [], False, 1)]),
                                          hwpx_align.Row(ET.Element(w('tr')), [hwpx_align.Cell(None, [], False, 1)])])
        items = hwpx_align._merge_structure_gate([(table, word)])
        self.assertEqual([x['reason'] for x in items], ['VERTICAL_MERGE_STRUCTURE_MISMATCH'])
        overlap = ET.fromstring(b'<hp:tbl xmlns:hp="%s" rowCnt="2" colCnt="1"><hp:tr><hp:tc><hp:cellAddr colAddr="0" rowAddr="0"/>'
                                b'<hp:cellSpan colSpan="1" rowSpan="2"/></hp:tc></hp:tr><hp:tr><hp:tc><hp:cellAddr colAddr="0" rowAddr="1"/>'
                                b'<hp:cellSpan colSpan="1" rowSpan="1"/></hp:tc></hp:tr></hp:tbl>' % HP.encode())
        self.assertIsNone(hwpx_align._grid(overlap, overlap.findall(h('tr'))))


class MergedRowsNested(MergedRows):
    """The same template with a table nested in C2 (row 2) and D2 (row 3)."""
    nested = True

    def test_delete_inside_merges_shrinks_them(self):
        def edit(tbl):
            rows = self.rows(tbl)
            tbl.remove(rows[3])
            self.merge_mark(rows[2].findall(w('tc'))[1], None)
        self.assertRefused(self.edit(edit), 'NESTED_TABLE_ROW_UNSUPPORTED')

    def test_insert_inside_two_overlapping_merges_grows_both(self):
        # Inside both merges between rows 2 and 3: the new row's own cell would be
        # cloned from C2 (row above) or D2 (row below), and both hold a table.
        def edit(tbl):
            rows = self.rows(tbl)
            row = self.new_row(rows[2], ['', '', 'NEWC'], continues=(0, 1))
            for inner in list(row.iter(w('tbl'))):
                inner.getparent().remove(inner)   # the new Word row itself is text only
            rows[2].addnext(row)
        self.assertRefused(self.edit(edit), 'NESTED_TABLE_ROW_UNSUPPORTED')
        self.assertFalse(self.out.exists())

    # The other edits copy Word rows that now hold a table, or do not touch rows 2-3.
    test_insert_below_the_end_of_merges_adds_a_full_row = None
    test_insert_inside_a_merge_grows_it = None
    test_two_new_rows_inside_a_merge_grow_it_twice = None
    test_merge_text_lost_in_a_new_row_is_refused_not_dropped = None
    test_structure_gate_refuses_a_wrong_result = None
    test_delete_of_a_merge_origin_row_is_refused = None


class MergedMiddleRow(MergedRows):
    """One three-row merge (M0, rows 1-3); its middle row starts no merge."""
    grid_layout = SIMPLE

    def test_delete_origin_promotes_same_cell_and_preserves_remaining_height(self):
        for count in (2, 3):
            heights = [1001, 2002, 3003][:count]
            for mode in ('bookmarked', 'unmarked', 'blank'):
                with self.subTest(count=count, mode=mode):
                    text = '' if mode == 'blank' else 'M0'
                    layout = [(0, 0, count, text)] + [(i, 1, 1, 'M0-%d' % i) for i in range(count)]
                    self.template = self.folder / ('origin-%d-%s.hwpx' % (count, mode))
                    merged_template(self.template, layout=layout, heights=heights)
                    self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx, '--overwrite')
                    with ZipFile(self.docx) as z:
                        self.parts = {name: z.read(name) for name in z.namelist()}

                    def edit(tbl):
                        top, next_row = self.rows(tbl)[:2]
                        cell = next_row.find(w('tc'))
                        if mode != 'blank':
                            origin = top.find(w('tc'))
                            next_row.replace(cell, origin)
                            cell = origin
                        if mode == 'unmarked':
                            for mark in list(cell.iter(w('bookmarkStart'), w('bookmarkEnd'))):
                                mark.getparent().remove(mark)
                        self.merge_mark(cell, 'restart' if count == 3 else None)
                        tbl.remove(top)

                    self.assertPublished(self.edit(edit))
                    self.assertEqual(self.layout(), [(0, 0, count - 1, text)] +
                                     [(i - 1, 1, 1, 'M0-%d' % i) for i in range(1, count)])
                    self.assertEqual(self.height(text), sum(heights[1:]))
                    self.assertEqual(int(self.table().find(h('sz')).get('height')), sum(heights[1:]))
                    with ZipFile(self.template) as z:
                        original = ET.fromstring(z.read(SECTION)).find('.//' + h('tc'))
                    current = self.table().find('.//' + h('tc'))
                    for tag in ('p', 'run'):
                        self.assertEqual(current.find('.//' + h(tag)).attrib, original.find('.//' + h(tag)).attrib)

    def test_orphan_continue_cannot_inherit_the_origin(self):
        def edit(tbl):
            tbl.remove(self.rows(tbl)[1])
        self.assertFalse(self.edit(edit).get('ok'))
        self.assertFalse(self.out.exists())

    def test_multiple_merge_origins_move_to_the_first_surviving_row(self):
        layout = [(0, 0, 3, 'M0'), (3, 0, 3, 'M3')] + [(i, 1, 1, str(i)) for i in range(6)]
        heights = [1001 * (i + 1) for i in range(6)]
        self.template = self.folder / 'two-origins.hwpx'
        merged_template(self.template, layout=layout, heights=heights)
        self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx, '--overwrite')
        with ZipFile(self.docx) as z:
            self.parts = {name: z.read(name) for name in z.namelist()}
        for removed in (1, 2):
            with self.subTest(removed=removed):
                def edit(tbl):
                    rows = self.rows(tbl)
                    for i in (0, 3):
                        cell = rows[i].find(w('tc'))
                        survivor = rows[i + removed]
                        survivor.replace(survivor.find(w('tc')), cell)
                        self.merge_mark(cell, 'restart' if removed == 1 else None)
                        if i == 3:
                            next(cell.iter(w('t'))).text = '-1.00'
                        for row in rows[i:i + removed]:
                            tbl.remove(row)

                self.assertPublished(self.edit(edit))
                span = 3 - removed
                expected = []
                for i, text in ((0, 'M0'), (3, '-1.00')):
                    first = 0 if i == 0 else span
                    expected.append((first, 0, span, text))
                    expected.extend((first + k, 1, 1, str(i + removed + k)) for k in range(span))
                    self.assertEqual(self.height(text), sum(heights[i + removed:i + 3]))
                self.assertEqual(self.layout(), expected)
                self.assertEqual(int(self.table().find(h('sz')).get('height')), self.height('M0') + self.height('-1.00'))

    def test_promoted_edit_must_keep_its_anchor_and_nonempty_content(self):
        for replacement in ('', '  ', 'changed-without-bookmark'):
            with self.subTest(replacement=replacement):
                def edit(tbl):
                    top, survivor = self.rows(tbl)[1:3]
                    cell = top.find(w('tc'))
                    survivor.replace(survivor.find(w('tc')), cell)
                    next(cell.iter(w('t'))).text = replacement
                    if replacement.strip():
                        for mark in list(cell.iter(w('bookmarkStart'), w('bookmarkEnd'))):
                            mark.getparent().remove(mark)
                    tbl.remove(top)

                self.assertFalse(self.edit(edit).get('ok'))
                self.assertFalse(self.out.exists())

    def test_delete_middle_row_of_a_merge(self):
        def edit(tbl):
            tbl.remove(self.rows(tbl)[2])
        result = self.edit(edit)
        self.assertPublished(result)
        self.assertEqual(self.layout(), [(0, 0, 1, 'A0'), (0, 1, 1, 'A1'), (1, 0, 2, 'M0'), (1, 1, 1, 'B1'),
                                         (2, 1, 1, 'D1')])
        self.assertEqual(self.height('M0'), 2000)
        self.assertEqual(self.table().find(h('sz')).get('height'), '3000')

    def test_inserted_cells_do_not_inherit_names_or_text_container_links(self):
        for merged in (False, True):
            with self.subTest(merged=merged):
                layout = [(0, 0, 2 if merged else 1, 'M0'), (0, 1, 1, 'A'), (1, 1, 1, 'B')]
                if not merged:
                    layout.insert(2, (1, 0, 1, 'M1'))
                self.template = self.folder / ('named-%s.hwpx' % merged)
                merged_template(self.template, layout=layout, named=True)
                self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx, '--overwrite')
                with ZipFile(self.docx) as z:
                    self.parts = {name: z.read(name) for name in z.namelist()}

                def insert(tbl):
                    top = self.rows(tbl)[0]
                    top.addnext(self.new_row(top, ['' if merged else 'X', 'Y'], (0,) if merged else ()))

                result = self.edit(insert)
                self.assertTrue(result.get('ok'), result)
                self.assertEqual(result['path'], 'aligned' if merged else 'strict')
                self.assertEqual(result['unapplied'], [])
                self.assertTrue(result['verification']['ok'])
                def identities(row):
                    return [(c.get('name'), dict(c.find(h('subList')).attrib)) for c in row.findall(h('tc'))]
                with ZipFile(self.template) as z:
                    before = ET.fromstring(z.read(SECTION)).find('.//' + h('tbl')).findall(h('tr'))
                top, new, bottom = self.table().findall(h('tr'))
                self.assertEqual([identities(top), identities(bottom)], [identities(r) for r in before])
                clean = ('', dict(id='', linkListIDRef='0', linkListNextIDRef='0', hasTextRef='0', hasNumRef='0'))
                self.assertEqual(identities(new), [clean] if merged else [clean, clean])

    def test_explicit_height_on_inserted_rows(self):
        for merged in (True, False):
            layout = [(0, 0, 2 if merged else 1, 'M0'), (0, 1, 1, 'A'), (1, 1, 1, 'B')]
            if not merged:
                layout.insert(2, (1, 0, 1, 'M1'))
            template = self.folder / ('uneven-%s.hwpx' % merged)
            merged_template(template, layout=layout, heights=[1001, 3002])
            self.template = template
            prepared = template.with_suffix('.docx')
            self.invoke('convert', template, '--roundtrip-anchors', '-o', prepared)
            with ZipFile(prepared) as z:
                self.parts = {name: z.read(name) for name in z.namelist()}
            for rule in ('exact', 'atLeast', 'default', 'auto', None):
                with self.subTest(merged=merged, rule=rule):
                    def insert(tbl):
                        top = self.rows(tbl)[0]
                        row = self.new_row(top, ['', 'NEW'] if merged else ['X', 'NEW'], (0,) if merged else ())
                        size = row.find(w('trPr') + '/' + w('trHeight'))
                        if rule is None:
                            size.getparent().remove(size)
                        else:
                            size.set(w('val'), '400')
                            if rule == 'default':
                                size.attrib.pop(w('hRule'), None)
                            else:
                                size.set(w('hRule'), rule)
                        top.addnext(row)
                    result = self.edit(insert)
                    self.assertTrue(result.get('ok'), result)
                    self.assertEqual(result['path'], 'aligned' if merged else 'strict')
                    self.assertEqual(result['unapplied'], [])
                    self.assertTrue(result['verification']['ok'])
                    height = 1001 if rule in ('auto', None) else 2000
                    self.assertEqual([self.height(t) for t in ('A', 'NEW', 'B')], [1001, height, 3002])
                    self.assertEqual(int(self.table().find(h('sz')).get('height')), 4003 + height)
                    self.assertEqual(self.height('M0' if merged else 'X'), 4003 + height if merged else height)
                    self.assertEqual('ROW_HEIGHT_RULE_NOT_PRESERVED' in {x['code'] for x in result['warnings']},
                                     rule == 'exact')

    # The tests of the 5x3 layout do not apply to this table.
    test_insert_inside_a_merge_grows_it = None
    test_insert_inside_two_overlapping_merges_grows_both = None
    test_insert_below_the_end_of_merges_adds_a_full_row = None
    test_two_new_rows_inside_a_merge_grow_it_twice = None
    test_delete_inside_merges_shrinks_them = None
    test_delete_of_a_merge_origin_row_is_refused = None
    test_merge_text_lost_in_a_new_row_is_refused_not_dropped = None
    test_structure_gate_refuses_a_wrong_result = None


if __name__ == '__main__':
    unittest.main()
