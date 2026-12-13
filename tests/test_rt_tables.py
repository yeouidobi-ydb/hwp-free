"""Stage F2, Mode B (fill-back): table structure and table properties.

Unit tests of `hwpx_rt_tables` on small synthetic tables: planning, applying,
the comparison with Word's table (`table_gate`) and the table property
re-classification.

Synthetic template (HWPUNIT widths 10000 / 15000, Word grid 2000 / 3000):

    r0 | A0 | A1
    r1 | B0 | B1

Every cell paragraph carries the anchor bookmark 'Db' + its text in Word.
"""
from __future__ import annotations

from collections import Counter
from contextlib import redirect_stdout
import hashlib
from io import StringIO
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai import hwpx_rt_tables as T
from hwp_docx_ai.hwpx_write_tables import CANT_SPLIT_PAGE_BREAK

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HS = 'http://www.hancom.co.kr/hwpml/2011/section'


def w(name):
    return '{%s}%s' % (W, name)


def h(name):
    return '{%s}%s' % (HP, name)


# --------------------------------------------------------------------------- builders

def template(widths=(10000, 15000), rows=(('A0', 'A1'), ('B0', 'B1')), spans=None, row_span=None):
    """hs:sec holding one paragraph with an hp:tbl; returns (section, table)."""
    sec = ET.Element('{%s}sec' % HS, nsmap={'hs': HS, 'hp': HP})
    host = ET.SubElement(sec, h('p'), id='1', paraPrIDRef='0', styleIDRef='0', pageBreak='0', columnBreak='0', merged='0')
    run = ET.SubElement(host, h('run'), charPrIDRef='0')
    tbl = ET.SubElement(run, h('tbl'), id='7', pageBreak='CELL', repeatHeader='0', rowCnt=str(len(rows)),
                        colCnt=str(len(widths)), cellSpacing='0', borderFillIDRef='3', noAdjust='0')
    ET.SubElement(tbl, h('sz'), width=str(sum(widths)), widthRelTo='ABSOLUTE', height=str(1000 * len(rows)),
                  heightRelTo='ABSOLUTE', protect='0')
    ET.SubElement(tbl, h('inMargin'), left='510', right='510', top='141', bottom='141')
    pid = [100]
    for ri, texts in enumerate(rows):
        tr = ET.SubElement(tbl, h('tr'))
        col = 0
        for k, text in enumerate(texts):
            span = (spans or {}).get((ri, k), 1)
            rs = (row_span or {}).get((ri, k), 1)
            tc = ET.SubElement(tr, h('tc'), name='', header='0', hasMargin='0', protect='0', editable='0',
                               dirty='0', borderFillIDRef='3')
            sub = ET.SubElement(tc, h('subList'), id='', textDirection='HORIZONTAL', lineWrap='BREAK',
                                vertAlign='CENTER', linkListIDRef='0', linkListNextIDRef='0', textWidth='0',
                                textHeight='0', hasTextRef='0', hasNumRef='0')
            for value in ([text] if isinstance(text, str) else list(text)):
                p = ET.SubElement(sub, h('p'), id=str(pid[0]), paraPrIDRef='1', styleIDRef='0', pageBreak='0',
                                  columnBreak='0', merged='0')
                pid[0] += 1
                r = ET.SubElement(p, h('run'), charPrIDRef='2')
                ET.SubElement(r, h('t')).text = value or None
                lines = ET.SubElement(p, h('linesegarray'))
                ET.SubElement(lines, h('lineseg'), textpos='0', vertpos='0')
            ET.SubElement(tc, h('cellAddr'), colAddr=str(col), rowAddr=str(ri))
            ET.SubElement(tc, h('cellSpan'), colSpan=str(span), rowSpan=str(rs))
            ET.SubElement(tc, h('cellSz'), width=str(sum(widths[col:col + span])), height=str(1000 * rs))
            ET.SubElement(tc, h('cellMargin'), left='510', right='510', top='141', bottom='141')
            col += span
    ET.SubElement(ET.SubElement(sec, h('p'), id='2', paraPrIDRef='0', styleIDRef='0'), h('run'), charPrIDRef='0')
    return sec, tbl


def cell(*paras, span=1, pr='', anchors=True, extra=''):
    """Word cell spec: paragraphs (text, or (text, anchor name) / raw '<w:r>..' xml)."""
    return {'paras': paras, 'span': span, 'pr': pr, 'anchors': anchors, 'extra': extra}


def word(grid, rows, tbl_pr='', row_pr=None):
    out = ['<w:tbl xmlns:w="%s"><w:tblPr><w:tblW w:w="%d" w:type="dxa"/>%s</w:tblPr><w:tblGrid>' % (W, sum(grid), tbl_pr)]
    out += ['<w:gridCol w:w="%d"/>' % g for g in grid]
    out.append('</w:tblGrid>')
    mark = [0]
    col = 0
    for ri, cells in enumerate(rows):
        rp = (row_pr or {}).get(ri, '')
        out.append('<w:tr>' + ('<w:trPr>%s</w:trPr>' % rp if rp else ''))
        col = 0
        for c in cells:
            width = sum(grid[col:col + c['span']])
            col += c['span']
            out.append('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s%s</w:tcPr>'
                       % (width, '<w:gridSpan w:val="%d"/>' % c['span'] if c['span'] > 1 else '', c['pr']))
            for para in c['paras']:
                if isinstance(para, tuple):
                    text, name = para
                else:
                    text, name = para, ('Db' + para if c['anchors'] and para and not para.startswith('<') else None)
                body = text if text.startswith('<') else ('<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text if text else '')
                if name:
                    mark[0] += 1
                    body = '<w:bookmarkStart w:id="%d" w:name="%s"/>%s<w:bookmarkEnd w:id="%d"/>' % (mark[0], name, body, mark[0])
                out.append('<w:p>%s</w:p>' % body)
            out.append(c['extra'] + '</w:tc>')
        out.append('</w:tr>')
    out.append('</w:tbl>')
    return ET.fromstring(''.join(out))


BASE = [[cell('A0'), cell('A1')], [cell('B0'), cell('B1')]]


def base():
    return word([2000, 3000], BASE)


def layout(tbl):
    out = []
    for tr in tbl.findall(h('tr')):
        row = []
        for tc in tr.findall(h('tc')):
            text = '|'.join(''.join(x.text or '' for x in p.iter(h('t'))) for p in tc.find(h('subList')).findall(h('p')))
            row.append((int(tc.find(h('cellAddr')).get('colAddr')), int(tc.find(h('cellSpan')).get('colSpan')),
                        int(tc.find(h('cellSz')).get('width')), text))
        out.append(row)
    return out


class StubPool:
    def __init__(self, ident='9'):
        self.ident, self.calls = ident, []

    def border_id(self, borders=None, shading=None, fallback=None):
        self.calls.append((borders, shading))
        return self.ident


# --------------------------------------------------------------------------- regrid

class VerticalRegrid(unittest.TestCase):
    """A1:B2 is one HWPX cell, represented by two rows of Word markup."""

    def setUp(self):
        self.sec, self.tbl = template(widths=(5000, 7000, 9000),
                                      rows=(('AB', 'C1'), ('C2',), ('A3', 'B3', 'C3')),
                                      spans={(0, 0): 2}, row_span={(0, 0): 2})
        # The small template builder starts each physical row at column zero.
        c2 = self.tbl.findall(h('tr'))[1].find(h('tc'))
        c2.find(h('cellAddr')).set('colAddr', '2')
        c2.find(h('cellSz')).set('width', '9000')
        c2.find(h('cellSz')).set('height', '1400')
        self.owner = self.tbl.find(h('tr')).find(h('tc'))
        self.owner.find(h('cellSz')).set('height', '2400')
        self.tbl.find(h('sz')).set('height', '3400')
        self.rows = [[cell('AB', span=2, pr='<w:vMerge w:val="restart"/>'), cell('C1')],
                     [cell('', span=2, pr='<w:vMerge/>'), cell('C2')],
                     [cell('A3'), cell('B3'), cell('C3')]]
        self.grid = [1000, 1400, 1800]
        self.baseline = word(self.grid, self.rows)

    def insert(self, at, anchors=False):
        rows = [list(r) for r in self.rows]
        for i, row in enumerate(rows):
            row.insert(at - int(i < 2 and at >= 2), cell('N%d' % i, anchors=anchors))
        return word(self.grid[:at] + [800] + self.grid[at:], rows)

    def test_insert_then_delete(self):
        initial = layout(self.tbl)
        for at in (0, 2, 3):
            with self.subTest(at=at):
                plan = T.plan_regrid(self.tbl, self.baseline, self.insert(at))
                self.assertEqual(plan.kind, 'add_col')
                self.assertEqual(T.apply_regrid(self.tbl, plan)['cells_added'], 3)
                self.assertEqual(self.owner.find(h('cellAddr')).get('colAddr'), '1' if at == 0 else '0')
                self.assertEqual(self.owner.find(h('cellSpan')).get('rowSpan'), '2')
                self.assertEqual(self.owner.find(h('cellSz')).get('height'), '2400')
                for i, row in enumerate(self.tbl.findall(h('tr'))):
                    added, = [c for c in row.findall(h('tc')) if c.find(h('cellAddr')).get('colAddr') == str(at)]
                    self.assertEqual(added.find(h('cellSpan')).get('rowSpan'), '1')
                    self.assertEqual(added.find(h('cellSz')).get('height'), ['1000', '1400', '1000'][i])
                    self.assertEqual(added.find('.//' + h('t')).text, 'N%d' % i)
                self.assertEqual(T.verify_table_widths({'Contents/section0.xml': self.sec}), [])
                undo = T.plan_regrid(self.tbl, self.insert(at, anchors=True), self.baseline)
                self.assertEqual(undo.kind, 'del_col')
                self.assertEqual(T.apply_regrid(self.tbl, undo)['cells_removed'], 3)
                self.assertEqual(layout(self.tbl), initial)

    def test_width_inside_merge(self):
        changed = word([1200, 1200, 1800], self.rows)
        plan = T.plan_regrid(self.tbl, self.baseline, changed)
        self.assertEqual(plan.kind, 'width_only')
        T.apply_regrid(self.tbl, plan)
        first, second, last = layout(self.tbl)
        self.assertEqual(first[0], (0, 2, 12000, 'AB'))
        self.assertEqual(second, [(2, 1, 9000, 'C2')])
        self.assertEqual([x[2] for x in last], [6000, 6000, 9000])

    def test_refuse_broken_or_edited_continuation_and_staggered_insertion(self):
        initial = ET.tostring(self.tbl)
        for case in ('restart', 'contents', 'span', 'stagger'):
            with self.subTest(case=case):
                current = self.insert(2)
                row = current.findall(w('tr'))[1]
                cont, added, last = row.findall(w('tc'))
                if case == 'restart':
                    cont.find('.//' + w('vMerge')).set(w('val'), 'restart')
                elif case == 'contents':
                    ET.SubElement(ET.SubElement(cont.find(w('p')), w('r')), w('t')).text = 'hidden'
                elif case == 'span':
                    cont.find('.//' + w('gridSpan')).set(w('val'), '1')
                    ET.SubElement(added.find(w('tcPr')), w('gridSpan'), {w('val'): '2'})
                else:
                    last.addnext(added)
                plan = T.plan_regrid(self.tbl, self.baseline, current)
                self.assertIsInstance(plan, T.Refusal)
                self.assertEqual(ET.tostring(self.tbl), initial)


class Regrid(unittest.TestCase):
    def plan(self, current, *, tmpl=None, **kw):
        sec, tbl = tmpl or template()
        result = T.plan_regrid(tbl, kw.pop('baseline', None) if 'baseline' in kw else base(), current, **kw)
        return tbl, result

    def test_add_column(self):
        current = word([2000, 3000, 3000], [[cell('A0'), cell('A1'), cell('X', anchors=False)],
                                            [cell('B0'), cell('B1'), cell('Y', anchors=False)]])
        tbl, plan = self.plan(current)
        self.assertIsInstance(plan, T.RegridPlan)
        self.assertEqual((plan.kind, plan.widths), ('add_col', [10000, 15000, 15000]))
        stats = T.apply_regrid(tbl, plan)
        self.assertEqual(layout(tbl), [[(0, 1, 10000, 'A0'), (1, 1, 15000, 'A1'), (2, 1, 15000, 'X')],
                                       [(0, 1, 10000, 'B0'), (1, 1, 15000, 'B1'), (2, 1, 15000, 'Y')]])
        self.assertEqual((tbl.get('colCnt'), tbl.find(h('sz')).get('width')), ('3', '40000'))
        self.assertEqual(stats['cells_added'], 2)
        new = tbl.findall(h('tr'))[0].findall(h('tc'))[2]
        self.assertEqual((new.get('borderFillIDRef'), new.find(h('subList')).get('vertAlign')), ('3', 'CENTER'))
        self.assertIsNone(new.find('.//' + h('linesegarray')))
        old = tbl.findall(h('tr'))[0].findall(h('tc'))[0]
        self.assertIsNotNone(old.find('.//' + h('linesegarray')), 'unchanged cells keep their layout')

    def test_add_column_at_the_left_copies_the_right_neighbour(self):
        current = word([3000, 2000, 3000], [[cell('N', anchors=False), cell('A0'), cell('A1')],
                                            [cell('M', anchors=False), cell('B0'), cell('B1')]])
        tbl, plan = self.plan(current)
        self.assertEqual(plan.kind, 'add_col')
        self.assertIs(plan.rows[0][0]['prototype'], plan.rows[0][1]['sources'][0])
        T.apply_regrid(tbl, plan)
        self.assertEqual([c[3] for c in layout(tbl)[0]], ['N', 'A0', 'A1'])
        self.assertEqual(layout(tbl)[0][1][:2], (1, 1))

    def test_split_cell_keeps_the_table_width(self):
        current = word([2000, 1500, 1500], [[cell('A0'), cell('A1'), cell('X', anchors=False)],
                                            [cell('B0'), cell('B1', span=2)]])
        tbl, plan = self.plan(current)
        self.assertEqual((plan.kind, plan.widths), ('split_h', [10000, 7500, 7500]))
        T.apply_regrid(tbl, plan)
        self.assertEqual(layout(tbl), [[(0, 1, 10000, 'A0'), (1, 1, 7500, 'A1'), (2, 1, 7500, 'X')],
                                       [(0, 1, 10000, 'B0'), (1, 2, 15000, 'B1')]])
        self.assertIsNone(tbl.findall(h('tr'))[0].findall(h('tc'))[1].find('.//' + h('linesegarray')),
                          'a narrower cell loses its stale layout cache')

    def test_delete_column(self):
        tbl, plan = self.plan(word([2000], [[cell('A0')], [cell('B0')]]))
        self.assertEqual((plan.kind, plan.widths, len(plan.removed)), ('del_col', [10000], 2))
        T.apply_regrid(tbl, plan)
        self.assertEqual(layout(tbl), [[(0, 1, 10000, 'A0')], [(0, 1, 10000, 'B0')]])
        self.assertEqual((tbl.get('colCnt'), tbl.find(h('sz')).get('width')), ('1', '10000'))

    def test_deleted_column_crossed_empty_bookmarks(self):
        baseline = word([2000, 3000], [BASE[0], [cell(('', 'DbL')), cell(('', 'DbR'))]])
        records = [{'name': n, 'kind': 'empty'} for n in ('DbL', 'DbR')]
        for mode in ('word', 'blank-run', 'reversed', 'text', 'bad-id', 'width', 'only-left',
                     'nonempty-source', 'missing-record', 'duplicate'):
            with self.subTest(mode=mode):
                current = word([3000], [[cell('A1')], [cell(('', 'DbR'))]])
                p = current.findall(w('tr'))[-1].find('.//' + w('p'))
                start = ET.Element(w('bookmarkStart'), {w('name'): 'DbL', w('id'): '45'})
                end = ET.Element(w('bookmarkEnd'), {w('id'): '45'})
                p.insert(0, start)
                p.insert(2, end)
                if mode == 'reversed':
                    p.remove(start)
                    p.insert(1, start)
                elif mode in ('text', 'blank-run'):
                    run = ET.Element(w('r'))
                    ET.SubElement(run, w('t')).text = 'modified' if mode == 'text' else None
                    p.insert(2, run)
                elif mode == 'bad-id':
                    end.set(w('id'), '12')
                elif mode == 'width':
                    current.find('.//' + w('gridCol')).set(w('w'), '2999')
                elif mode == 'only-left':
                    p.remove(p[-1])
                    p.remove(p[1])
                elif mode == 'duplicate':
                    p.insert(0, ET.fromstring(ET.tostring(start)))
                b = ET.fromstring(ET.tostring(baseline))
                if mode == 'nonempty-source':
                    ET.SubElement(ET.SubElement(b.findall(w('tr'))[-1].find('.//' + w('p')),
                                               w('r')), w('t')).text = 'value'
                T.recover_deleted_column_marks(b, current, records[:1] if mode == 'missing-record' else records)
                _, tbl = template(rows=(('A0', 'A1'), ('', '')))
                plan = T.plan_regrid(tbl, b, current)
                if mode in ('word', 'blank-run'):
                    self.assertEqual(plan.kind, 'del_col')
                    self.assertIs(plan.rows[1][0]['sources'][0], tbl.findall(h('tr'))[-1].findall(h('tc'))[-1])
                    self.assertEqual(plan.widths, [15000])
                else:
                    self.assertIsInstance(plan, T.Refusal)

    def test_merge_moves_the_paragraphs_in_order(self):
        current = word([2000, 3000], [[cell('A0', 'A1', span=2)], [cell('B0'), cell('B1')]])
        tbl, plan = self.plan(current)
        self.assertEqual(plan.kind, 'merge_h')
        T.apply_regrid(tbl, plan)
        self.assertEqual(layout(tbl)[0], [(0, 2, 25000, 'A0|A1')])
        self.assertEqual(len(tbl.findall(h('tr'))[0].findall(h('tc'))), 1)

    def test_merge_with_an_empty_cell_keeps_only_the_text(self):
        tmpl = template(rows=(('A0', ''), ('B0', 'B1')))
        current = word([2000, 3000], [[cell('A0', span=2)], [cell('B0'), cell('B1')]])
        baseline = word([2000, 3000], [[cell('A0'), cell('', anchors=False)], [cell('B0'), cell('B1')]])
        tbl, plan = self.plan(current, tmpl=tmpl, baseline=baseline)
        self.assertEqual(plan.kind, 'merge_h')
        T.apply_regrid(tbl, plan)
        self.assertEqual(layout(tbl)[0], [(0, 2, 25000, 'A0')])

    def test_merge_of_an_empty_first_cell_takes_the_second_cells_text(self):
        tmpl = template(rows=(('', 'A1'), ('B0', 'B1')))
        current = word([2000, 3000], [[cell('A1', span=2)], [cell('B0'), cell('B1')]])
        baseline = word([2000, 3000], [[cell('', anchors=False), cell('A1')], [cell('B0'), cell('B1')]])
        tbl, plan = self.plan(current, tmpl=tmpl, baseline=baseline)
        self.assertEqual(plan.kind, 'merge_h')
        T.apply_regrid(tbl, plan)
        self.assertEqual(layout(tbl)[0], [(0, 2, 25000, 'A1')])

    def test_width_only_keeps_unchanged_template_widths(self):
        tmpl = template(widths=(10003, 14998))
        baseline = word([2001, 3000], BASE)
        tbl, plan = self.plan(word([2001, 3000], BASE), tmpl=tmpl, baseline=baseline)
        self.assertEqual((plan.kind, plan.widths), ('unchanged', [10003, 14998]))
        tmpl = template(widths=(10003, 14998))
        tbl, plan = self.plan(word([2010, 3500], BASE), tmpl=tmpl, baseline=baseline)
        self.assertEqual((plan.kind, plan.widths), ('width_only', [10003, 17500]))
        T.apply_regrid(tbl, plan)
        self.assertEqual([c[2] for c in layout(tbl)[0]], [10003, 17500])
        self.assertEqual(tbl.find(h('sz')).get('width'), '27503')

    def test_redistributing_a_fixed_width_preserves_scale_and_template_rounding(self):
        rows = [[cell('A'), cell('B'), cell('C')]]
        for factor in (1, 2):
            with self.subTest(factor=factor):
                original = [7500 * factor - 2, 10000 * factor + 4, 12500 * factor - 2]
                tmpl = template(widths=original, rows=[('A', 'B', 'C')])
                tbl, plan = self.plan(word([1510, 2390, 2100], rows), tmpl=tmpl,
                                      baseline=word([1500, 2000, 2500], rows))
                self.assertEqual(plan.widths, [x + factor * d for x, d in zip(original, (50, 1950, -2000))])
                T.apply_regrid(tbl, plan)
                self.assertEqual(int(tbl.find(h('sz')).get('width')), sum(original))

    def test_scaled_table_changes_in_proportion(self):
        """The reader narrowed the table to the text area; a changed column keeps that ratio."""
        tmpl = template(widths=(20000, 30000))
        tbl, plan = self.plan(word([2000, 4500], BASE), tmpl=tmpl)
        self.assertEqual((plan.kind, plan.widths), ('width_only', [20000, 45000]))

    def test_new_cell_text_with_tabs_breaks_and_paragraphs(self):
        tab = '<w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r>'
        current = word([2000, 3000, 3000], [[cell('A0'), cell('A1'), cell((tab, None), ('second', None))],
                                            [cell('B0'), cell('B1'), cell('', anchors=False)]])
        tbl, plan = self.plan(current)
        self.assertEqual(plan.rows[0][2]['texts'], ['a\tb\nc', 'second'])
        self.assertEqual(plan.rows[1][2]['texts'], [''])
        T.apply_regrid(tbl, plan)
        new = tbl.findall(h('tr'))[0].findall(h('tc'))[2]
        paragraphs = new.find(h('subList')).findall(h('p'))
        self.assertEqual(len(paragraphs), 2)
        t = paragraphs[0].find('.//' + h('t'))
        self.assertEqual([ET.QName(x).localname for x in t], ['tab', 'lineBreak'])
        self.assertEqual((t.text, t[0].tail, t[1].tail), ('a', 'b', 'c'))

    def test_write_text_and_paragraph_ids(self):
        current = word([2000, 3000, 3000], [[cell('A0'), cell('A1'), cell('X', anchors=False)],
                                            [cell('B0'), cell('B1'), cell('Y', anchors=False)]])
        tbl, plan = self.plan(current)
        seen = []

        class Resources:
            ident = 900

            def next_paragraph_id(self):
                Resources.ident += 1
                return Resources.ident

        def writer(p, text):
            seen.append(text)
            return T._write_plain(p, text.upper())
        T.apply_regrid(tbl, plan, Resources(), write_text=writer)
        self.assertEqual(seen, ['X', 'Y'])
        new = [tr.findall(h('tc'))[2].find(h('subList')).find(h('p')) for tr in tbl.findall(h('tr'))]
        self.assertEqual([p.get('id') for p in new], ['901', '902'])

    def test_anchor_cells_argument(self):
        current = word([2000, 3000, 3000], [[cell('A0', anchors=False), cell('A1', anchors=False), cell('X', anchors=False)],
                                            [cell('B0', anchors=False), cell('B1', anchors=False), cell('Y', anchors=False)]])
        where = {'DbA0': (0, 0), 'DbA1': (0, 1), 'DbB0': (1, 0), 'DbB1': (1, 1)}
        tbl, plan = self.plan(current, anchor_cells=where)
        self.assertEqual(plan.kind, 'add_col')
        tbl, plan = self.plan(current, anchor_cells={'DbA0': (0, 1), 'DbA1': (0, 0)})
        self.assertEqual(plan.reason, T.TABLE_REGRID_AMBIGUOUS)

    def test_width_warning(self):
        current = word([2000, 3000, 3000], [[cell('A0'), cell('A1'), cell('X', anchors=False)],
                                            [cell('B0'), cell('B1'), cell('Y', anchors=False)]])
        _, plan = self.plan(current, text_width=30000)
        self.assertEqual([x['reason'] for x in plan.warnings], [T.TABLE_WIDTH_EXCEEDS_TEXT_AREA])
        self.assertEqual((plan.warnings[0]['width'], plan.warnings[0]['text_width']), (40000, 30000))
        _, plan = self.plan(current, text_width=40000)
        self.assertEqual(plan.warnings, [])

    def test_refusals(self):
        X = cell('X', anchors=False)
        cases = {
            'vertical merge in the template': (dict(tmpl=template(rows=(('A0', 'A1'), ('B1',)), row_span={(0, 0): 2})),
                                               base(), T.TABLE_REGRID_UNSUPPORTED),
            'vertical merge in Word': ({}, word([2000, 3000], [[cell('A0', pr='<w:vMerge w:val="restart"/>'), cell('A1')],
                                                                [cell('B0', pr='<w:vMerge/>'), cell('B1')]]),
                                       T.TABLE_REGRID_UNSUPPORTED),
            'add and delete together': ({}, word([2000, 3000], [[cell('A0'), X], [cell('B0'), cell('B1')]]),
                                        T.TABLE_REGRID_UNSUPPORTED),
            'row added': ({}, word([2000, 3000], BASE + [[X, X]]), T.TABLE_REGRID_UNSUPPORTED),
            'grid left uncovered': ({}, word([2000, 3000, 1000], BASE), T.TABLE_REGRID_UNSUPPORTED),
            'new cell holds a picture': ({}, word([2000, 3000, 3000], [
                [cell('A0'), cell('A1'), cell(('<w:r><w:drawing/></w:r>', None))],
                [cell('B0'), cell('B1'), X]]), T.TABLE_REGRID_UNSUPPORTED),
            'new cell holds a table': ({}, word([2000, 3000, 3000], [
                [cell('A0'), cell('A1'), cell('X', anchors=False, extra='<w:tbl/>')],
                [cell('B0'), cell('B1'), X]]), T.TABLE_REGRID_UNSUPPORTED),
            'cells swapped': ({}, word([3000, 2000], [[cell('A1'), cell('A0')], [cell('B0'), cell('B1')]]),
                              T.TABLE_REGRID_AMBIGUOUS),
            'text moved to another row': ({}, word([2000, 3000], [[cell('A0'), cell('B1')], [cell('B0'), cell('A1')]]),
                                          T.TABLE_REGRID_AMBIGUOUS),
            'one cell spread over two': ({}, word([2000, 1500, 1500], [
                [cell('A0'), cell(('A1', 'DbA1')), cell(('A1b', 'DbA1'))], [cell('B0'), cell('B1', span=2)]]),
                T.TABLE_REGRID_AMBIGUOUS),
            'unanchored cells do not line up': (
                dict(tmpl=template(rows=(('', ''), ('B0', 'B1'))),
                     baseline=word([2000, 3000], [[cell('', anchors=False), cell('', anchors=False)], [cell('B0'), cell('B1')]])),
                word([2000, 1500, 1500], [[X, X, X], [cell('B0'), cell('B1', span=2)]]), T.TABLE_REGRID_AMBIGUOUS),
            'no original cell left in a row': ({}, word([2000, 3000, 3000, 3000], [
                [X, X, X, X], [cell('B0'), cell('B1'), X, X]]), T.TABLE_REGRID_UNSUPPORTED),
        }
        for name, (kw, current, reason) in cases.items():
            with self.subTest(name):
                _, result = self.plan(current, **kw)
                self.assertIsInstance(result, T.Refusal, result)
                self.assertEqual(result.reason, reason, result.detail)
                self.assertFalse(result.ok)

    def test_cell_zones_block_column_edits_but_not_widths(self):
        sec, tbl = template()
        zones = ET.Element(h('cellzoneList'))
        ET.SubElement(zones, h('cellzone'), startRowAddr='0', startColAddr='1', endRowAddr='1', endColAddr='1',
                      borderFillIDRef='3')
        tbl.find(h('inMargin')).addnext(zones)
        result = T.plan_regrid(tbl, base(), word([2000], [[cell('A0')], [cell('B0')]]))
        self.assertEqual(result.reason, T.TABLE_REGRID_UNSUPPORTED)
        self.assertEqual(T.plan_regrid(tbl, base(), word([2000, 3500], BASE)).kind, 'width_only')

    def test_baseline_must_match_the_template(self):
        _, result = self.plan(base(), baseline=word([2000, 3000], [[cell('A0', span=2)], [cell('B0'), cell('B1')]]))
        self.assertEqual(result.reason, T.TABLE_REGRID_UNSUPPORTED)

    def test_plan_belongs_to_its_table(self):
        current = word([2000], [[cell('A0')], [cell('B0')]])
        _, plan = self.plan(current)
        other = template()[1]
        with self.assertRaises(ValueError):
            T.apply_regrid(other, plan)

    def test_nested_table_cell_is_known_by_its_anchors(self):
        nested = cell(('', None), anchors=False, extra='<w:tbl><w:tr><w:tc><w:p><w:bookmarkStart w:id="90" '
                      'w:name="DbIN"/><w:r><w:t>in</w:t></w:r><w:bookmarkEnd w:id="90"/></w:p></w:tc></w:tr></w:tbl>')
        baseline = word([2000, 3000], [[cell('A0'), nested], [cell('B0'), cell('B1')]])
        current = word([3000], [[nested], [cell('B1')]])
        tbl, plan = self.plan(current, baseline=baseline)
        self.assertEqual(plan.kind, 'del_col')
        self.assertEqual([len(r) for r in plan.rows], [1, 1])
        self.assertIs(plan.rows[0][0]['sources'][0], tbl.findall(h('tr'))[0].findall(h('tc'))[1])


# --------------------------------------------------------------------------- table deletion

class DeleteTable(unittest.TestCase):
    def section(self, first_head=True, text_after=False, extra_paragraph=True):
        sec = ET.Element('{%s}sec' % HS, nsmap={'hs': HS, 'hp': HP})
        p = ET.SubElement(sec, h('p'), id='1')
        if first_head:
            head = ET.SubElement(p, h('run'), charPrIDRef='0')
            ET.SubElement(head, h('secPr'))
            ET.SubElement(ET.SubElement(head, h('ctrl')), h('colPr'))
        run = ET.SubElement(p, h('run'), charPrIDRef='5')
        tbl = ET.SubElement(run, h('tbl'))
        ET.SubElement(run, h('t')).text = 'tail' if text_after else None
        ET.SubElement(ET.SubElement(p, h('linesegarray')), h('lineseg'))
        if extra_paragraph:
            ET.SubElement(ET.SubElement(ET.SubElement(sec, h('p'), id='2'), h('run')), h('t')).text = 'next'
        return sec, p, run, tbl

    def test_section_head_stays_empty(self):
        sec, p, run, tbl = self.section()
        op = T.plan_delete_table(p, tbl)
        self.assertEqual((op['remove_run'], op['paragraph_action']), (True, 'keep_empty'))
        warnings = T.apply_delete_table(op)
        self.assertEqual([x['reason'] for x in warnings], [T.PARAGRAPH_KEPT_EMPTY])
        self.assertEqual([[ET.QName(c).localname for c in r] for r in p], [['secPr', 'ctrl']])
        self.assertIsNone(p.find(h('linesegarray')))

    def test_plain_paragraph_is_removed(self):
        sec, p, run, tbl = self.section()
        second = ET.SubElement(sec, h('p'), id='3')
        r2 = ET.SubElement(second, h('run'), charPrIDRef='5')
        t2 = ET.SubElement(r2, h('tbl'))
        ET.SubElement(r2, h('t'))
        op = T.plan_delete_table(second, t2)
        self.assertEqual(op['paragraph_action'], 'delete')
        self.assertEqual(T.apply_delete_table(op), [])
        self.assertEqual([x.get('id') for x in sec.findall(h('p'))], ['1', '2'])

    def test_text_after_the_table_stays(self):
        sec, p, run, tbl = self.section(first_head=False, text_after=True)
        op = T.plan_delete_table(p, tbl)
        self.assertEqual((op['remove_run'], op['paragraph_action']), (False, 'keep'))
        self.assertEqual(T.apply_delete_table(op), [])
        self.assertEqual([ET.QName(c).localname for c in run], ['t'])
        self.assertEqual(run.find(h('t')).text, 'tail')

    def test_only_paragraph_of_a_cell_stays_with_an_empty_run(self):
        sec, p, run, tbl = self.section(first_head=False, extra_paragraph=False)
        op = T.plan_delete_table(p, tbl)
        self.assertEqual(op['paragraph_action'], 'keep_empty')
        self.assertEqual([x['reason'] for x in T.apply_delete_table(op)], [T.PARAGRAPH_KEPT_EMPTY])
        runs = p.findall(h('run'))
        self.assertEqual(len(runs), 1)
        self.assertEqual(runs[0].get('charPrIDRef'), '5')
        self.assertIsNotNone(runs[0].find(h('t')))

    def test_table_outside_the_paragraph_is_refused(self):
        sec, p, run, tbl = self.section()
        other = sec.findall(h('p'))[1]
        result = T.plan_delete_table(other, tbl)
        self.assertIsInstance(result, T.Refusal)
        self.assertEqual(result.reason, T.TABLE_DELETE_UNSUPPORTED)


# --------------------------------------------------------------------------- properties

def props_table(cells=None, rows=None, tbl_pr=''):
    """2x2 Word table with tcPr extras per (row, col) and trPr per row."""
    spec = [[cell('A0', pr=(cells or {}).get((0, 0), '')), cell('A1', pr=(cells or {}).get((0, 1), ''))],
            [cell('B0', pr=(cells or {}).get((1, 0), '')), cell('B1', pr=(cells or {}).get((1, 1), ''))]]
    return word([2000, 3000], spec, tbl_pr=tbl_pr, row_pr=rows)


class Properties(unittest.TestCase):
    def ops(self, baseline, current, **kw):
        sec, tbl = template()
        ops, unmapped = T.table_property_ops(baseline, current, tbl, **kw)
        return tbl, ops, unmapped

    def test_cell_settings_are_mapped(self):
        current = props_table({(0, 0): '<w:vAlign w:val="bottom"/>', (0, 1): '<w:textDirection w:val="tbRl"/>',
                               (1, 0): '<w:tcMar><w:left w:w="100" w:type="dxa"/></w:tcMar>'})
        tbl, ops, unmapped = self.ops(props_table(), current)
        self.assertEqual(unmapped, [])
        self.assertEqual(sorted((o['row'], o['cell'], o['kind'], str(o['value'])) for o in ops),
                         [(0, 0, 'vAlign', 'BOTTOM'), (0, 1, 'textDirection', 'VERTICAL'),
                          (1, 0, 'cellMargin', "{'left': 500}")])
        self.assertEqual(T.apply_table_property_ops(ops), 3)
        cells = [tc for tr in tbl.findall(h('tr')) for tc in tr.findall(h('tc'))]
        self.assertEqual(cells[0].find(h('subList')).get('vertAlign'), 'BOTTOM')
        self.assertEqual(cells[1].find(h('subList')).get('textDirection'), 'VERTICAL')
        self.assertEqual(cells[2].get('hasMargin'), '1')
        self.assertEqual(dict(cells[2].find(h('cellMargin')).attrib),
                         {'left': '500', 'right': '510', 'top': '141', 'bottom': '141'})

    def test_margin_sides_word_does_not_list_take_the_table_margins(self):
        sec, tbl = template()
        first = tbl.find(h('tr')).find(h('tc'))
        first.find(h('cellMargin')).attrib.update({'left': '1', 'right': '2', 'top': '3', 'bottom': '4'})   # dormant: hasMargin 0
        current = props_table({(0, 0): '<w:tcMar><w:top w:w="40" w:type="dxa"/></w:tcMar>'})
        ops, _ = T.table_property_ops(props_table(), current, tbl)
        T.apply_table_property_ops(ops)
        self.assertEqual(dict(first.find(h('cellMargin')).attrib),
                         {'left': '510', 'right': '510', 'top': '200', 'bottom': '141'})

    def test_border_fill_through_the_mode_a_style_pool(self):
        from hwp_docx_ai.hwpx_write_styles import StylePool
        from hwp_docx_ai.hwpx_package import qn
        current = props_table({(0, 1): '<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/>'
                                        '<w:tcBorders><w:left w:val="double" w:sz="12" w:color="00FF00"/></w:tcBorders>'})
        pool = StylePool({})
        tbl, ops, _ = self.ops(props_table(), current, pool=pool)
        T.apply_table_property_ops(ops)
        ident = tbl.find(h('tr')).findall(h('tc'))[1].get('borderFillIDRef')
        entry = next(e for e in pool.root.iter(qn('hh', 'borderFill')) if e.get('id') == ident)
        self.assertEqual(entry.find(qn('hh', 'leftBorder')).get('type'), 'DOUBLE_SLIM')
        brush = entry.find('.//' + qn('hc', 'winBrush'))
        self.assertEqual(brush.get('faceColor').upper(), '#FF0000')

    def test_margin_removed(self):
        baseline = props_table({(0, 0): '<w:tcMar><w:left w:w="100" w:type="dxa"/></w:tcMar>'})
        tbl, ops, _ = self.ops(baseline, props_table())
        self.assertEqual([(o['kind'], o['value']) for o in ops], [('cellMargin', {})])
        T.apply_table_property_ops(ops)
        self.assertEqual(tbl.find(h('tr')).find(h('tc')).get('hasMargin'), '0')

    def test_shading_makes_a_new_border_fill(self):
        current = props_table({(1, 1): '<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/>'},
                              tbl_pr='<w:tblBorders><w:bottom w:val="single" w:sz="8"/></w:tblBorders>')
        baseline = props_table(tbl_pr='<w:tblBorders><w:bottom w:val="single" w:sz="8"/></w:tblBorders>')
        pool = StubPool('42')
        tbl, ops, unmapped = self.ops(baseline, current, pool=pool)
        self.assertEqual(([o['kind'] for o in ops], unmapped), (['borderFill'], []))
        T.apply_table_property_ops(ops)
        self.assertEqual(tbl.findall(h('tr'))[1].findall(h('tc'))[1].get('borderFillIDRef'), '42')
        borders, shading = pool.calls[0]
        self.assertEqual(shading.get(w('fill')), 'FF0000')
        self.assertEqual(borders.find(w('bottom')).get(w('sz')), '8', 'table outer edge applies to the last row')
        with self.assertRaises(ValueError):
            T.apply_table_property_ops(self.ops(baseline, current)[1])

    def test_header_rows(self):
        tbl, ops, _ = self.ops(props_table(), props_table(rows={0: '<w:tblHeader/>'}))
        self.assertEqual(sorted(o['kind'] for o in ops), ['header', 'repeatHeader'])
        T.apply_table_property_ops(ops)
        self.assertEqual(tbl.get('repeatHeader'), '1')
        self.assertEqual([tc.get('header') for tc in tbl.findall(h('tr'))[0].findall(h('tc'))], ['1', '1'])
        self.assertEqual([tc.get('header') for tc in tbl.findall(h('tr'))[1].findall(h('tc'))], ['0', '0'])

    def test_rows_cant_split(self):
        both = {0: '<w:cantSplit/>', 1: '<w:cantSplit/>'}
        _, ops, unmapped = self.ops(props_table(), props_table(rows=both))
        self.assertEqual([(o['kind'], o['value']) for o in ops], [('pageBreak', CANT_SPLIT_PAGE_BREAK)])
        _, ops, unmapped = self.ops(props_table(rows=both), props_table())
        self.assertEqual([(o['kind'], o['value']) for o in ops], [('pageBreak', 'CELL')])
        _, ops, unmapped = self.ops(props_table(), props_table(rows={0: '<w:cantSplit/>'}))
        self.assertEqual((ops, unmapped), ([], ['cantSplit:mixed']))
        _, ops, unmapped = self.ops(props_table(rows={0: '<w:cantSplit/>'}), props_table(rows={0: '<w:cantSplit/>'}))
        self.assertEqual((ops, unmapped), ([], []), 'an unchanged mixed table is not reported')

    def test_unmapped_settings_are_listed(self):
        current = props_table({(0, 0): '<w:noWrap/>', (0, 1): '<w:textDirection w:val="btLr"/>'},
                              rows={1: '<w:trHeight w:val="900"/>'}, tbl_pr='<w:jc w:val="center"/>')
        _, ops, unmapped = self.ops(props_table(), current)
        self.assertEqual(ops, [])
        self.assertEqual(sorted(unmapped), ['tblPr:jc', 'tcPr:noWrap', 'tcPr:textDirection', 'trPr:trHeight'])

    def test_word_resave_noise_is_not_reported(self):
        baseline = props_table({(0, 0): '<w:tcBorders><w:top w:val="single" w:sz="4" w:color="000000"/></w:tcBorders>'
                                         '<w:shd w:val="clear" w:fill="F3F3F3"/>'},
                               rows={0: '<w:trHeight w:val="469" w:hRule="atLeast"/>'},
                               tbl_pr='<w:jc w:val="left"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/>'
                                      '<w:left w:w="102" w:type="dxa"/></w:tblCellMar>')
        current = props_table({(0, 0): '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                                        '</w:tcBorders><w:shd w:val="clear" w:color="auto" w:fill="F3F3F3"/>'
                                        '<w:cnfStyle w:val="001000000000"/>'},
                              rows={0: '<w:trHeight w:val="469"/><w:jc w:val="left"/>'},
                              tbl_pr='<w:tblCellMar><w:left w:w="102" w:type="dxa"/></w:tblCellMar>'
                                     '<w:tblLook w:val="04A0"/>')
        self.assertEqual(self.ops(baseline, current)[1:], ([], []))

    def test_structure_mismatch(self):
        current = word([5000], [[cell('A0')], [cell('B0')]])
        self.assertEqual(self.ops(props_table(), current)[1:], ([], ['table:structure']))

    def test_ops_follow_a_regrid_plan(self):
        sec, tbl = template()
        current = word([2000, 3000, 3000], [[cell('A0'), cell('A1'), cell('X', anchors=False, pr='<w:vAlign w:val="bottom"/>')],
                                            [cell('B0'), cell('B1'), cell('Y', anchors=False)]])
        plan = T.plan_regrid(tbl, base(), current)
        ops, unmapped = T.table_property_ops(base(), current, tbl, plan=plan)
        self.assertEqual([(o['row'], o['cell'], o['kind'], o['value']) for o in ops], [(0, 2, 'vAlign', 'BOTTOM')])
        T.apply_regrid(tbl, plan)
        T.apply_table_property_ops(ops)
        self.assertEqual(tbl.findall(h('tr'))[0].findall(h('tc'))[2].find(h('subList')).get('vertAlign'), 'BOTTOM')
        self.assertEqual(tbl.findall(h('tr'))[0].findall(h('tc'))[1].find(h('subList')).get('vertAlign'), 'CENTER')


class Classification(unittest.TestCase):
    def test_preferred_width_warning_requires_material_dxa_drift_and_an_unchanged_grid(self):
        for previous, current, expected in ((2000, 2030, 0), (2000, 2031, 1), (2000, 1969, 1),
                                            (2100, 2030, 0), (2100, 2120, 0), (0, 2200, 0),
                                            (2000, 0, 0), (2000, -1, 0)):
            with self.subTest(previous=previous, current=current):
                a, b = base(), base()
                next(a.iter(w('tcW'))).set(w('w'), str(previous))
                next(b.iter(w('tcW'))).set(w('w'), str(current))
                self.assertEqual(T.preferred_width_changes(a, b), expected)
        for kind in ('pct', 'auto', 'nil', None):
            for index in (0, 1):
                a, b = base(), base()
                next(b.iter(w('tcW'))).set(w('w'), '2300')
                prop = next((a, b)[index].iter(w('tcW')))
                if kind:
                    prop.set(w('type'), kind)
                else:
                    prop.attrib.pop(w('type'))
                self.assertEqual(T.preferred_width_changes(a, b), 0)
        b = word([2001, 3000], BASE)
        next(b.iter(w('tcW'))).set(w('w'), '2400')
        self.assertEqual(T.preferred_width_changes(base(), b), 0)

    def test_rtf_border_quantization_is_noise(self):
        def border(sz):
            return {(0, 0): '<w:tcBorders><w:top w:val="single" w:sz="%d"/></w:tcBorders>' % sz}
        for before, after, kind in ((9, 8, 'noise'), (3, 2, 'noise'), (6, 6, None), (12, 8, 'real'), (4, 2, 'real')):
            with self.subTest(before=before, after=after):
                result = T.classify_property_changes(props_table(border(before)), props_table(border(after)))
                if kind is None:
                    self.assertEqual((result['noise'], result['real']), (Counter(), Counter()))
                else:
                    self.assertEqual(result[kind], Counter({'tcPr:tcBorders': 1}))

    def test_row_alignment_and_merge_marks(self):
        result = T.classify_property_changes(props_table(tbl_pr='<w:jc w:val="center"/>'),
                                             props_table(rows={0: '<w:jc w:val="center"/>'}, tbl_pr='<w:jc w:val="center"/>'))
        self.assertEqual((result['noise'], result['real']), (Counter({'trPr:jc': 1}), Counter()))
        result = T.classify_property_changes(props_table(rows={0: '<w:jc w:val="right"/>'}), props_table())
        self.assertEqual(result['real'], Counter({'trPr:jc': 1}))
        result = T.classify_property_changes(props_table({(1, 0): '<w:vMerge w:val="continue"/>'}),
                                             props_table({(1, 0): '<w:vMerge/>'}))
        self.assertEqual((result['noise'], result['real']), (Counter({'tcPr:vMerge': 1}), Counter()))
        result = T.classify_property_changes(props_table({(1, 0): '<w:vMerge w:val="continue"/>'}),
                                             props_table({(1, 0): '<w:vMerge w:val="restart"/>'}))
        self.assertEqual(result['real'], Counter({'tcPr:vMerge': 1}))


# --------------------------------------------------------------------------- gate and package check

class Gate(unittest.TestCase):
    def test_conserved(self):
        self.assertEqual(T.table_gate(props_table(), props_table()), [])

    def test_differences(self):
        def features(out, cur):
            return [x['feature'] for x in T.table_gate(out, cur)]
        self.assertEqual(features(word([2000, 3100], BASE), base()), ['column_width'])
        self.assertEqual(features(word([2000, 3020], BASE), base()), [])
        self.assertEqual(features(word([1600, 2400], BASE), base()), [], 'narrowed to the text area')
        self.assertEqual(features(word([5000], [[cell('A0')], [cell('B0')]]), base()), ['column_count'])
        self.assertEqual(features(word([2000, 3000], [[cell('A0', span=2)], [cell('B0'), cell('B1')]]),
                                  word([2000, 3000], BASE)), ['occupancy'])
        self.assertEqual(features(props_table({(0, 1): '<w:vAlign w:val="center"/>'}), props_table()), ['vAlign'])
        self.assertEqual(features(props_table(), props_table({(1, 1): '<w:textDirection w:val="tbRl"/>'})),
                         ['textDirection'])
        self.assertEqual(features(props_table(), props_table({(0, 0): '<w:tcMar><w:top w:w="60" w:type="dxa"/></w:tcMar>'})),
                         ['tcMar'])
        self.assertEqual(features(props_table(), props_table(rows={0: '<w:tblHeader/>'})), ['header_row'])
        self.assertEqual(features(props_table(rows={0: '<w:cantSplit/>'}), props_table()), ['cant_split'])
        both = {0: '<w:cantSplit/>', 1: '<w:cantSplit/>'}
        self.assertEqual(features(props_table(), props_table(rows=both)), ['cant_split'])
        self.assertEqual(features(props_table(rows={0: '<w:cantSplit/>'}), props_table(rows=both)), [],
                         'the reader leaves tall rows splittable')
        self.assertEqual(features(props_table(), props_table({(1, 0): '<w:shd w:val="clear" w:fill="FF0000"/>'})),
                         ['shading'])
        self.assertEqual(features(props_table({(1, 0): '<w:shd w:val="clear" w:color="auto" w:fill="ff0000"/>'}),
                                  props_table({(1, 0): '<w:shd w:val="clear" w:fill="FF0000"/>'})), [])

    def test_narrowed_output_must_match_the_text_width(self):
        narrowed = word([1600, 2400], BASE)
        self.assertEqual(T.table_gate(narrowed, base(), available=4000), [])
        self.assertEqual([x['feature'] for x in T.table_gate(narrowed, base(), available=4500)],
                         ['table_width', 'column_width', 'column_width'])


class WidthCheck(unittest.TestCase):
    def test_consistent_and_inconsistent(self):
        sec, tbl = template()
        self.assertEqual(T.verify_table_widths(None, {'Contents/section0.xml': sec}), [])
        self.assertEqual(T.verify_table_widths({'Contents/section0.xml': sec}), [])
        tbl.findall(h('tr'))[1].findall(h('tc'))[1].find(h('cellSz')).set('width', '9000')
        messages = T.verify_table_widths(None, {'Contents/section0.xml': sec, 'Contents/header.xml': ET.Element('x')})
        self.assertEqual(len(messages), 1)
        self.assertIn('table 0 row 1', messages[0])
        self.assertEqual(T.verify_table_widths({'Contents/section0.xml': sec}, tolerance=10 ** 6), [])

    def test_small_hancom_rounding_is_tolerated(self):
        sec, tbl = template()
        tbl.findall(h('tr'))[1].findall(h('tc'))[1].find(h('cellSz')).set('width', str(15000 - 400))   # 1.6 %
        self.assertEqual(T.verify_table_widths({'Contents/section0.xml': sec}), [])

    def test_row_spanning_cells_count_in_every_row(self):
        sec, tbl = template(rows=(('M', 'A1'), ('B1',)), row_span={(0, 0): 2})
        tr = tbl.findall(h('tr'))[1]
        tc = tr.find(h('tc'))
        tc.find(h('cellAddr')).set('colAddr', '1')
        tc.find(h('cellSz')).set('width', '15000')
        self.assertEqual(T.verify_table_widths({'Contents/section0.xml': sec}), [])

    def test_section_text_width(self):
        sec = ET.Element('{%s}sec' % HS)
        pr = ET.SubElement(ET.SubElement(ET.SubElement(sec, h('p')), h('run')), h('secPr'))
        page = ET.SubElement(pr, h('pagePr'), landscape='WIDELY', width='59528', height='84188')
        ET.SubElement(page, h('margin'), left='8504', right='8504', gutter='0')
        self.assertEqual(T.section_text_width(sec), 42520)
        page.set('landscape', 'NARROWLY')
        self.assertEqual(T.section_text_width(sec), 84188 - 17008)


# --------------------------------------------------------------------------- real Word cases


if __name__ == '__main__':
    unittest.main()
