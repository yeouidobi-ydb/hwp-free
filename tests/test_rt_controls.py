"""Stage F3: Word check-box content controls over template check boxes (hwpx_rt_controls)."""
from __future__ import annotations

import base64
import json
import sys
import unittest
import zlib
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as LX

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from hwp_docx_ai import hwpx_rt_controls as C  # noqa: E402

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
MANIFEST_NS = 'urn:hwp-free:hwpx-roundtrip:1'


def w(name): return '{%s}%s' % (W, name)
def hp(name): return '{%s}%s' % (HP, name)


def doc(body):
    return LX.fromstring('<w:document xmlns:w="%s" xmlns:w14="%s"><w:body>%s</w:body></w:document>'
                         % (W, W14, body))


def text(node):
    return ''.join(t.text or '' for t in node.iter(w('t')))


def sdt(glyph='☒', checked='1', ident='-17', rpr=True):
    state = '' if checked is None else '<w14:checked w14:val="%s"/>' % checked
    return ('<w:sdt><w:sdtPr>%s<w:id w:val="%s"/><w14:checkbox>%s<w14:checkedState w14:val="2612"/>'
            '<w14:uncheckedState w14:val="2610"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:rPr>'
            '<w:rFonts w:ascii="MS Gothic"/></w:rPr><w:t>%s</w:t></w:r></w:sdtContent></w:sdt>'
            % ('<w:rPr><w:rStyle w:val="HRun22"/></w:rPr>' if rpr else '', ident, state, glyph))


def view_sdt(glyph='☒', ident='-17'):
    # The comparison view drops w14 attributes and run properties.
    return ('<w:sdt><w:sdtPr><w:id w:val="%s"/><w14:checkbox><w14:checked/><w14:checkedState/>'
            '<w14:uncheckedState/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>%s</w:t></w:r>'
            '</w:sdtContent></w:sdt>' % (ident, glyph))


def row(second_cell, first_anchor='DbA'):
    return ('<w:tbl><w:tblPr><w:tblW w:w="100"/></w:tblPr><w:tblGrid><w:gridCol w:w="50"/><w:gridCol w:w="50"/>'
            '</w:tblGrid><w:tr><w:tc><w:p><w:bookmarkStart w:id="%s" w:name="%s"/><w:r><w:t>left</w:t></w:r>'
            '<w:bookmarkEnd w:id="%s"/></w:p></w:tc>%s</w:tr></w:tbl>'
            % (first_anchor, first_anchor, first_anchor, second_cell))


BASELINE = doc(row('<w:tc><w:p><w:bookmarkStart w:id="DbBOX" w:name="DbBOX"/><w:r><w:t>☐ Caption</w:t></w:r>'
                   '<w:bookmarkEnd w:id="DbBOX"/></w:p></w:tc>'))
RECORDS = [{'name': 'DbA', 'text': 'left', 'segments': []},
           {'name': 'DbBOX', 'text': '☐ Caption', 'kind': 'checkbox', 'check_positions': [0], 'segments': []}]


def displaced(glyph='☒', checked='1', caption=' Caption', view_ident='-17', raw_ident='-17'):
    """Word moved the start in front of the cell and replaced the glyph by a control."""
    current = doc(row('<w:bookmarkStart w:id="332" w:name="DbBOX"/><w:tc><w:p>%s<w:r><w:t>%s</w:t></w:r>'
                      '<w:bookmarkEnd w:id="332"/></w:p></w:tc>' % (view_sdt(glyph, view_ident), caption)))
    raw = doc(row('<w:bookmarkStart w:id="332" w:name="DbBOX"/><w:tc><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
                  '%s<w:r><w:rPr><w:rStyle w:val="HRun22"/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>'
                  '<w:bookmarkEnd w:id="332"/></w:p></w:tc>' % (sdt(glyph, checked, raw_ident), caption)))
    return current, raw


def paragraph_of(root, name):
    mark = next(m for m in root.iter(w('bookmarkStart')) if m.get(w('name')) == name)
    return next(a for a in mark.iterancestors() if a.tag == w('p'))


def template_paragraph(value='UNCHECKED'):
    return LX.fromstring('<hp:p xmlns:hp="%s" id="0"><hp:run charPrIDRef="1"><hp:checkBtn caption="Caption" '
                         'value="%s"/></hp:run></hp:p>' % (HP, value))


class NormalizeCheckboxTest(unittest.TestCase):
    def test_displaced_bookmark_and_checked_control(self):
        current, raw = displaced()
        self.assertEqual(C.normalize_checkbox_controls(BASELINE, current, raw, RECORDS), ['DbBOX'])
        view_p = paragraph_of(current, 'DbBOX')
        self.assertEqual(text(view_p), '☑ Caption')
        self.assertFalse(list(current.iter(w('sdt'))))
        self.assertEqual(view_p[0].tag, w('bookmarkStart'))
        self.assertEqual((view_p[0].get(w('id')), view_p[-1].get(w('id'))), ('DbBOX', 'DbBOX'))
        raw_p = paragraph_of(raw, 'DbBOX')
        self.assertEqual([c.tag for c in raw_p][:2], [w('pPr'), w('bookmarkStart')])
        self.assertEqual(raw_p[1].get(w('id')), '332')   # raw ids are not renamed
        glyph_run = raw_p[2]
        self.assertEqual(text(glyph_run), '☑')
        self.assertEqual(glyph_run.find(w('rPr')).find(w('rStyle')).get(w('val')), 'HRun22')
        self.assertIsNone(glyph_run.find(w('rPr')).find(w('rFonts')))   # Word's check-box font is dropped
        self.assertFalse(list(raw.iter(w('sdt'))))

    def test_unchecked_control_and_bookmark_left_in_place(self):
        current = doc(row('<w:tc><w:p><w:bookmarkStart w:id="DbBOX" w:name="DbBOX"/>%s<w:r><w:t> Caption</w:t></w:r>'
                          '<w:bookmarkEnd w:id="DbBOX"/></w:p></w:tc>' % view_sdt('☐')))
        raw = doc(row('<w:tc><w:p><w:bookmarkStart w:id="5" w:name="DbBOX"/>%s<w:r><w:t> Caption</w:t></w:r>'
                      '<w:bookmarkEnd w:id="5"/></w:p></w:tc>' % sdt('☐', '0')))
        self.assertEqual(C.normalize_checkbox_controls(BASELINE, current, raw, RECORDS), ['DbBOX'])
        self.assertEqual(text(paragraph_of(current, 'DbBOX')), '☐ Caption')
        self.assertEqual(text(paragraph_of(raw, 'DbBOX')), '☐ Caption')

    def test_missing_start_recovered_from_baseline_position(self):
        current = doc(row('<w:tc><w:p>%s<w:r><w:t> Caption</w:t></w:r><w:bookmarkEnd w:id="77"/></w:p></w:tc>'
                          % view_sdt()))
        raw = doc(row('<w:tc><w:p>%s<w:r><w:t> Caption</w:t></w:r><w:bookmarkEnd w:id="77"/></w:p></w:tc>'
                      % sdt()))
        self.assertEqual(C.normalize_checkbox_controls(BASELINE, current, raw, RECORDS), ['DbBOX'])
        self.assertEqual(paragraph_of(raw, 'DbBOX')[0].get(w('id')), '77')
        self.assertEqual(text(paragraph_of(current, 'DbBOX')), '☑ Caption')

    def test_unsupported_shapes_are_left_for_the_report(self):
        cases = {
            'state disagrees with glyph': displaced(checked='0'),
            'caption also edited': displaced(caption=' Changed'),
            'no matching raw control': displaced(raw_ident='-99'),
            'unknown glyph': displaced(glyph='X'),
        }
        for label, (current, raw) in cases.items():
            before = (LX.tostring(current), LX.tostring(raw))
            self.assertEqual(C.normalize_checkbox_controls(BASELINE, current, raw, RECORDS), [], label)
            self.assertEqual((LX.tostring(current), LX.tostring(raw)), before, label)
        # Text between the displaced start and the cell: not the displaced shape.
        current, raw = displaced()
        for root in (current, raw):
            start = next(m for m in root.iter(w('bookmarkStart')) if m.get(w('name')) == 'DbBOX')
            start.addnext(LX.fromstring('<w:tc xmlns:w="%s"><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc>' % W))
        self.assertEqual(C.normalize_checkbox_controls(BASELINE, current, raw, RECORDS), [])
        # A record that is not a template check box, and no raw document.
        current, raw = displaced()
        plain = [dict(RECORDS[1], kind='text')]
        self.assertEqual(C.normalize_checkbox_controls(BASELINE, current, raw, plain), [])
        self.assertEqual(C.normalize_checkbox_controls(BASELINE, current, None, RECORDS), [])

    def test_non_checkbox_content_control_is_untouched(self):
        current = doc(row('<w:tc><w:p><w:bookmarkStart w:id="DbBOX" w:name="DbBOX"/><w:sdt><w:sdtPr>'
                          '<w:id w:val="1"/></w:sdtPr><w:sdtContent><w:r><w:t>☑</w:t></w:r></w:sdtContent>'
                          '</w:sdt><w:r><w:t> Caption</w:t></w:r><w:bookmarkEnd w:id="DbBOX"/></w:p></w:tc>'))
        raw = LX.fromstring(LX.tostring(current))
        self.assertEqual(C.normalize_checkbox_controls(BASELINE, current, raw, RECORDS), [])

    def test_normalized_text_sets_the_template_check_button(self):
        # The aligned path's set op ends in hwpx_roundtrip._replace_source_text (kind == 'checkbox').
        from hwp_docx_ai.hwpx_roundtrip import _replace_source_text
        current, raw = displaced()
        C.normalize_checkbox_controls(BASELINE, current, raw, RECORDS)
        target = template_paragraph()
        self.assertTrue(_replace_source_text(target, RECORDS[1], text(paragraph_of(current, 'DbBOX'))))
        self.assertEqual(target.find('.//' + hp('checkBtn')).get('value'), 'CHECKED')
        # A template box that starts checked and is cleared in Word.
        records = [RECORDS[0], dict(RECORDS[1], text='☑ Caption')]
        baseline = LX.fromstring(LX.tostring(BASELINE, encoding='unicode').replace('☐', '☑'))
        current, raw = displaced(glyph='☐', checked='0')
        self.assertEqual(C.normalize_checkbox_controls(baseline, current, raw, records), ['DbBOX'])
        target = template_paragraph('CHECKED')
        self.assertTrue(_replace_source_text(target, records[1], text(paragraph_of(current, 'DbBOX'))))
        self.assertEqual(target.find('.//' + hp('checkBtn')).get('value'), 'UNCHECKED')


class CheckboxGateTest(unittest.TestCase):
    def test_checked_word_glyph_equals_forward_glyph(self):
        current, raw = displaced()
        names = C.normalize_checkbox_controls(BASELINE, current, raw, RECORDS)
        output = doc(row('<w:tc><w:p><w:bookmarkStart w:id="DbBOX" w:name="DbBOX"/><w:r><w:t>☑ Caption</w:t>'
                         '</w:r><w:bookmarkEnd w:id="DbBOX"/></w:p></w:tc>'))
        self.assertEqual(C.checkbox_gate(output, current, names), [])
        unchanged = BASELINE
        self.assertEqual(C.checkbox_gate(unchanged, current, names)[0]['reason'], 'CHECKBOX_NOT_CONSERVED')
        word = doc('<w:p><w:bookmarkStart w:id="DbBOX" w:name="DbBOX"/><w:r><w:t>☒ Caption</w:t></w:r>'
                   '<w:bookmarkEnd w:id="DbBOX"/></w:p>')
        self.assertEqual(C.checkbox_gate(output, word, ['DbBOX']), [])


if __name__ == '__main__':
    unittest.main()
