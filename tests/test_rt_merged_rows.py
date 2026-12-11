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


def merged_template(path, nested=False, layout=None):
    layout = layout or LAYOUT
    rows_count = max(r + s for r, _, s, _ in layout)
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
    STD.SubElement(tbl, qn('hp', 'sz'), width=str(3000 * cols_count), height=str(1000 * rows_count))
    rows = [STD.SubElement(tbl, qn('hp', 'tr')) for _ in range(rows_count)]
    for row, col, span, value in layout:
        cell = STD.SubElement(rows[row], qn('hp', 'tc'), borderFillIDRef='1')
        sub = STD.SubElement(cell, qn('hp', 'subList'))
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
        STD.SubElement(cell, qn('hp', 'cellSz'), width='3000', height=str(1000 * span))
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

    def test_delete_middle_row_of_a_merge(self):
        def edit(tbl):
            tbl.remove(self.rows(tbl)[2])
        result = self.edit(edit)
        self.assertPublished(result)
        self.assertEqual(self.layout(), [(0, 0, 1, 'A0'), (0, 1, 1, 'A1'), (1, 0, 2, 'M0'), (1, 1, 1, 'B1'),
                                         (2, 1, 1, 'D1')])
        self.assertEqual(self.height('M0'), 2000)
        self.assertEqual(self.table().find(h('sz')).get('height'), '3000')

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
