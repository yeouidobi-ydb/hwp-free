"""Stage E: append-only header formatting, hyperlink runs and DOCX formatting deltas.

Synthetic headers and sections are built here. No Word renderer is invoked.
"""
from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.hwpx_package import HWPXPackage, _header, minimal_section
from hwp_docx_ai.hwpx_rt_formatting import (
    TemplateHeaderAppender, build_hyperlink_runs, char_overrides, detect_formatting_deltas,
    escape_command, next_field_id, para_overrides)
from hwp_docx_ai.hyperlinks import command_target, external_uri
from hwp_docx_ai.verify_hwpx import verify_hwpx
from hwp_docx_ai.converter_hwpx import convert_to_docx

HH = 'http://www.hancom.co.kr/hwpml/2011/head'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HC = 'http://www.hancom.co.kr/hwpml/2011/core'
HS = 'http://www.hancom.co.kr/hwpml/2011/section'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def hh(n): return '{%s}%s' % (HH, n)
def hp(n): return '{%s}%s' % (HP, n)
def hc(n): return '{%s}%s' % (HC, n)
def w(n): return '{%s}%s' % (W, n)


# Hancom-style paraPr with case/default branches (default holds doubled HWPUNIT).
SWITCH_PARA = (
    '<hh:paraPr xmlns:hh="%s" xmlns:hp="%s" xmlns:hc="%s" id="7" tabPrIDRef="0" condense="0" '
    'fontLineHeight="0" snapToGrid="1" suppressLineNumbers="0" checked="0">'
    '<hh:align horizontal="JUSTIFY" vertical="BASELINE"/><hh:heading type="NONE" idRef="0" level="0"/>'
    '<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="KEEP_WORD" widowOrphan="0" '
    'keepWithNext="0" keepLines="0" pageBreakBefore="0" lineWrap="BREAK"/>'
    '<hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
    '<hp:switch><hp:case hp:required-namespace="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar">'
    '<hh:margin><hc:intent value="-816" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/>'
    '<hc:right value="500" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/>'
    '</hh:margin><hh:lineSpacing type="PERCENT" value="140" unit="HWPUNIT"/></hp:case>'
    '<hp:default><hh:margin><hc:intent value="-1632" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/>'
    '<hc:right value="1000" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="0" unit="HWPUNIT"/>'
    '</hh:margin><hh:lineSpacing type="PERCENT" value="140" unit="HWPUNIT"/></hp:default></hp:switch>'
    '<hh:border borderFillIDRef="1" offsetLeft="0" offsetRight="0" offsetTop="0" offsetBottom="0" '
    'connect="0" ignoreMargin="0"/></hh:paraPr>') % (HH, HP, HC)


def template_header():
    """Writer header plus non-contiguous ids, a switch paraPr, an italic charPr and one numbering."""
    root = etree.fromstring(_header(1))
    refs = root.find(hh('refList'))
    chars = refs.find(hh('charProperties'))
    italic = etree.fromstring(etree.tostring(chars[0]))
    italic.set('id', '5')
    italic.insert(5, etree.Element(hh('italic')))
    chars.append(italic)
    chars.set('itemCnt', '2')
    paras = refs.find(hh('paraProperties'))
    paras.append(etree.fromstring(SWITCH_PARA))
    paras.set('itemCnt', '2')
    numberings = etree.Element(hh('numberings'), itemCnt='1')
    numbering = etree.SubElement(numberings, hh('numbering'), id='3', start='0')
    for level in (1, 2):
        head = etree.SubElement(numbering, hh('paraHead'), start='1', level=str(level), align='LEFT',
                                useInstWidth='1', autoIndent='1', widthAdjust='0', textOffsetType='PERCENT',
                                textOffset='50', numFormat='DIGIT', charPrIDRef='4294967295', checkable='0')
        head.text = '^%d.' % level
    paras.addprevious(numberings)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def entry(app, pool, ident):
    for item in app.refs.find(hh(pool)):
        if item.get('id') == str(ident):
            return item
    raise AssertionError('%s %s missing' % (pool, ident))


def section_with(paragraphs):
    """minimal_section() with extra hp:p elements after the secPr paragraph."""
    root = etree.fromstring(minimal_section())
    for p in paragraphs:
        root.append(p)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def paragraph(para_id, runs, pid=1):
    p = etree.Element(hp('p'), nsmap={'hp': HP}, id=str(pid), paraPrIDRef=str(para_id), styleIDRef='0',
                      pageBreak='0', columnBreak='0', merged='0')
    for run in runs:
        p.append(run)
    return p


def text_run(char_id, text):
    run = etree.Element(hp('run'), nsmap={'hp': HP}, charPrIDRef=str(char_id))
    etree.SubElement(run, hp('t')).text = text
    return run


def docx_p(xml):
    return etree.fromstring('<w:p xmlns:w="%s">%s</w:p>' % (W, xml))


def styles(xml):
    return etree.fromstring('<w:styles xmlns:w="%s">%s</w:styles>' % (W, xml))


class AppenderPreservationTests(unittest.TestCase):
    def test_existing_entries_untouched_and_counts_updated(self):
        data = template_header()
        app = TemplateHeaderAppender(data)
        before = {name: [etree.tostring(x) for x in app.refs.find(hh(name))]
                  for name in ('charProperties', 'paraProperties', 'numberings', 'borderFills', 'styles')}
        app.ensure_char_pr('5', {'bold': True, 'font_name': '바탕'})
        app.ensure_para_pr('7', {'alignment': 'CENTER', 'prev': 400})
        app.ensure_bullet('•')
        app.ensure_numbering('upperRoman', '%1)')
        self.assertTrue(app.template_entries_unchanged())
        out = etree.fromstring(app.to_bytes())
        refs = out.find(hh('refList'))
        for name, items in before.items():
            self.assertEqual([etree.tostring(x) for x in refs.find(hh(name))][:len(items)], items, name)
        for pool, kind in (('charProperties', 'charPr'), ('paraProperties', 'paraPr'),
                           ('numberings', 'numbering'), ('bullets', 'bullet')):
            p = refs.find(hh(pool))
            self.assertEqual(p.get('itemCnt'), str(len(p.findall(hh(kind)))), pool)
        for face in refs.find(hh('fontfaces')):
            self.assertEqual(face.get('fontCnt'), str(len(face)))
        self.assertEqual(refs.find(hh('fontfaces')).get('itemCnt'), '7')

    def test_tampering_is_detected(self):
        app = TemplateHeaderAppender(template_header())
        entry(app, 'charProperties', 5).set('height', '1200')
        self.assertFalse(app.template_entries_unchanged())

    def test_in_place_element_and_type_checks(self):
        root = etree.fromstring(template_header())
        app = TemplateHeaderAppender(root)
        ident = app.ensure_char_pr('0', {'bold': True})
        self.assertIsNotNone(root.find('.//%s[@id="%s"]' % (hh('charPr'), ident)))
        with self.assertRaises(TypeError):
            TemplateHeaderAppender(object())
        with self.assertRaises(ValueError):
            TemplateHeaderAppender(b'<root/>')


class CharPrTests(unittest.TestCase):
    def setUp(self):
        self.app = TemplateHeaderAppender(template_header())

    def test_ids_follow_max_not_length(self):
        self.assertEqual(self.app.ensure_char_pr('0', {'bold': True}), '6')
        self.assertEqual(self.app.ensure_char_pr('0', {'italic': True, 'bold': True}), '7')

    def test_flags_order_and_removal(self):
        ident = self.app.ensure_char_pr('5', {'bold': True})
        node = entry(self.app, 'charProperties', ident)
        names = [etree.QName(c).localname for c in node]
        self.assertLess(names.index('italic'), names.index('bold'))
        self.assertLess(names.index('bold'), names.index('underline'))
        plain = entry(self.app, 'charProperties', self.app.ensure_char_pr('5', {'italic': False}))
        self.assertIsNone(plain.find(hh('italic')))

    def test_values(self):
        ident = self.app.ensure_char_pr('0', {'text_color': 'ff0000', 'height_pt': 12.5, 'underline': 'double',
                                              'highlight_color': 'yellow', 'strike': True})
        node = entry(self.app, 'charProperties', ident)
        self.assertEqual(node.get('textColor'), '#FF0000')
        self.assertEqual(node.get('height'), '1250')
        self.assertEqual(node.get('shadeColor'), '#FFFF00')
        self.assertEqual((node.find(hh('underline')).get('type'), node.find(hh('underline')).get('shape')),
                         ('BOTTOM', 'DOUBLE'))
        self.assertEqual(node.find(hh('strikeout')).get('shape'), 'CONTINUOUS')
        cleared = entry(self.app, 'charProperties', self.app.ensure_char_pr(ident, {
            'underline': 'none', 'highlight_color': 'none', 'text_color': 'auto', 'strike': False}))
        self.assertEqual(cleared.find(hh('underline')).get('type'), 'NONE')
        self.assertEqual(cleared.get('shadeColor'), 'none')
        self.assertEqual(cleared.get('textColor'), '#000000')
        self.assertEqual(cleared.find(hh('strikeout')).get('shape'), 'NONE')
        self.assertEqual(entry(self.app, 'charProperties', self.app.ensure_char_pr('0', {'shade_color': '#00ff00'}))
                         .get('shadeColor'), '#00FF00')

    def test_font_registration_in_all_groups(self):
        ident = self.app.ensure_char_pr('0', {'font_name': '맑은 고딕'})
        refs = entry(self.app, 'charProperties', ident).find(hh('fontRef'))
        for face in self.app.refs.find(hh('fontfaces')):
            slot = face.get('lang').lower()
            fonts = {f.get('id'): f.get('face') for f in face}
            self.assertEqual(fonts[refs.get(slot)], '맑은 고딕')
            self.assertEqual(face.get('fontCnt'), '2')
        self.assertEqual(self.app.ensure_font('Arial')['latin'], '0')   # existing face reused
        self.assertEqual(self.app.ensure_font('맑은 고딕')['hangul'], '1')
        self.assertEqual(len(self.app.appended['font']), 7)

    def test_dedup_noop_and_errors(self):
        first = self.app.ensure_char_pr('0', {'bold': True})
        self.assertEqual(self.app.ensure_char_pr('0', {'bold': True}), first)
        count = self.app.refs.find(hh('charProperties')).get('itemCnt')
        self.assertEqual(self.app.ensure_char_pr('0', {'bold': False}), '0')   # no change: base id
        self.assertEqual(self.app.ensure_char_pr('5', {}), '5')
        self.assertEqual(self.app.refs.find(hh('charProperties')).get('itemCnt'), count)
        with self.assertRaises(KeyError):
            self.app.ensure_char_pr('99', {'bold': True})
        with self.assertRaises(ValueError):
            self.app.ensure_char_pr('0', {'blink': True})
        with self.assertRaises(ValueError):
            self.app.ensure_char_pr('0', {'text_color': 'red'})
        with self.assertRaises(ValueError):
            self.app.ensure_char_pr('0', {'height_pt': 0})


class ParaPrTests(unittest.TestCase):
    def setUp(self):
        self.app = TemplateHeaderAppender(template_header())

    def test_alignment_values(self):
        for value, expected in (('CENTER', 'CENTER'), ('both', 'JUSTIFY'), ('end', 'RIGHT'), ('Left', 'LEFT')):
            node = entry(self.app, 'paraProperties', self.app.ensure_para_pr('7', {'alignment': value}))
            self.assertEqual(node.find(hh('align')).get('horizontal'), expected)
        with self.assertRaises(ValueError):
            self.app.ensure_para_pr('7', {'alignment': 'middle'})

    def test_switch_branches_get_doubled_hwpunit(self):
        ident = self.app.ensure_para_pr('7', {'prev': 400, 'next': 200, 'left': 1000, 'intent': -500})
        node = entry(self.app, 'paraProperties', ident)
        case = node.find('%s/%s/%s' % (hp('switch'), hp('case'), hh('margin')))
        default = node.find('%s/%s/%s' % (hp('switch'), hp('default'), hh('margin')))
        self.assertEqual([case.find(hc(n)).get('value') for n in ('prev', 'next', 'left', 'intent', 'right')],
                         ['400', '200', '1000', '-500', '500'])
        self.assertEqual([default.find(hc(n)).get('value') for n in ('prev', 'next', 'left', 'intent', 'right')],
                         ['800', '400', '2000', '-1000', '1000'])

    def test_line_spacing(self):
        node = entry(self.app, 'paraProperties', self.app.ensure_para_pr('7', {'line_spacing': 1800,
                                                                               'line_spacing_type': 'FIXED'}))
        values = [(x.get('type'), x.get('value')) for x in node.iter(hh('lineSpacing'))]
        self.assertEqual(values, [('FIXED', '1800'), ('FIXED', '3600')])
        node = entry(self.app, 'paraProperties', self.app.ensure_para_pr('7', {'line_spacing': 200}))
        self.assertEqual([x.get('value') for x in node.iter(hh('lineSpacing'))], ['200', '200'])
        node = entry(self.app, 'paraProperties', self.app.ensure_para_pr('7', {'line_spacing_scale': 1.5}))
        self.assertEqual([x.get('value') for x in node.iter(hh('lineSpacing'))], ['210', '210'])
        direct = entry(self.app, 'paraProperties', self.app.ensure_para_pr('0', {'line_spacing': 130, 'prev': 10}))
        self.assertEqual(direct.find(hh('lineSpacing')).get('value'), '130')
        self.assertEqual(direct.find('%s/%s' % (hh('margin'), hc('prev'))).get('value'), '10')
        with self.assertRaises(ValueError):
            self.app.ensure_para_pr('7', {'line_spacing_type': 'FIXED'})

    def test_heading_references(self):
        bullet = self.app.ensure_bullet('•')
        node = entry(self.app, 'paraProperties', self.app.ensure_para_pr('7', {
            'heading': {'type': 'BULLET', 'id_ref': bullet, 'level': 0}}))
        self.assertEqual(dict(node.find(hh('heading')).attrib), {'type': 'BULLET', 'idRef': bullet, 'level': '0'})
        node = entry(self.app, 'paraProperties', self.app.ensure_para_pr('7', {
            'heading': {'type': 'NUMBER', 'id_ref': '3', 'level': 1}}))
        self.assertEqual(node.find(hh('heading')).get('level'), '1')
        with self.assertRaises(ValueError):    # numbering 3 has two levels only
            self.app.ensure_para_pr('7', {'heading': {'type': 'NUMBER', 'id_ref': '3', 'level': 2}})
        with self.assertRaises(KeyError):
            self.app.ensure_para_pr('7', {'heading': {'type': 'BULLET', 'id_ref': '42'}})

    def test_dedup_and_noop(self):
        a = self.app.ensure_para_pr('7', {'alignment': 'CENTER'})
        self.assertEqual(a, '8')
        self.assertEqual(self.app.ensure_para_pr('7', {'alignment': 'CENTER'}), a)
        self.assertEqual(self.app.ensure_para_pr('7', {'alignment': 'JUSTIFY'}), '7')
        with self.assertRaises(ValueError):
            self.app.ensure_para_pr('7', {'tabs': 1})


class ListPoolTests(unittest.TestCase):
    def test_bullet_pool_created_in_schema_order(self):
        app = TemplateHeaderAppender(template_header())
        self.assertIsNone(app.refs.find(hh('bullets')))
        first = app.ensure_bullet('•')
        self.assertEqual(first, '1')
        self.assertEqual(app.ensure_bullet('•'), '1')
        self.assertEqual(app.ensure_bullet('◦'), '2')
        order = [etree.QName(c).localname for c in app.refs]
        self.assertLess(order.index('numberings'), order.index('bullets'))
        self.assertLess(order.index('bullets'), order.index('paraProperties'))
        bullet = entry(app, 'bullets', '2')
        self.assertEqual(bullet.get('char'), '◦')
        self.assertEqual(bullet.find(hh('paraHead')).get('charPrIDRef'), '4294967295')
        self.assertEqual(app.refs.find(hh('bullets')).get('itemCnt'), '2')
        with self.assertRaises(ValueError):
            app.ensure_bullet('ab')

    def test_numbering_ids_and_text(self):
        app = TemplateHeaderAppender(template_header())
        ident = app.ensure_numbering('lowerRoman', '%1)')
        self.assertEqual(ident, '4')
        self.assertEqual(app.ensure_numbering('ROMAN_SMALL', '^1)'), ident)
        head = entry(app, 'numberings', ident).find(hh('paraHead'))
        self.assertEqual((head.get('numFormat'), head.get('level'), head.text), ('ROMAN_SMALL', '1', '^1)'))
        self.assertEqual(app.refs.find(hh('numberings')).get('itemCnt'), '2')
        with self.assertRaises(ValueError):
            app.ensure_numbering('bogus', '%1.')

    def test_numbering_pool_created_when_missing(self):
        app = TemplateHeaderAppender(_header(1))
        self.assertEqual(app.ensure_numbering(), '1')
        order = [etree.QName(c).localname for c in app.refs]
        self.assertLess(order.index('numberings'), order.index('paraProperties'))


class HyperlinkTests(unittest.TestCase):
    def test_structure_and_command_round_trip(self):
        url = 'https://example.com/a;b?q=1:2'
        runs = build_hyperlink_runs(url, '예시 링크', '0', field_id=77)
        self.assertEqual(len(runs), 3)
        begin = runs[0].find('%s/%s' % (hp('ctrl'), hp('fieldBegin')))
        self.assertEqual((begin.get('type'), begin.get('id')), ('HYPERLINK', '77'))
        params = {p.get('name'): p.text for p in begin.find(hp('parameters'))}
        self.assertEqual(begin.find(hp('parameters')).get('cnt'), str(len(params)))
        self.assertEqual(command_target(params['Command']), external_uri(url))
        self.assertEqual(params['Path'], external_uri(url))
        self.assertEqual(runs[1].find(hp('t')).text, '예시 링크')
        end = runs[2].find('%s/%s' % (hp('ctrl'), hp('fieldEnd')))
        self.assertEqual(end.get('beginIDRef'), '77')
        # Hancom's HYPERLINK type code (0x25686C6B), identical on begin and end.
        self.assertEqual((begin.get('fieldid'), end.get('fieldid')), ('627600491', '627600491'))
        self.assertTrue(all(r.get('charPrIDRef') == '0' for r in runs))
        self.assertEqual(build_hyperlink_runs(url, 'x', '0', field_id=1, text_char_pr_id='6')[1].get('charPrIDRef'), '6')

    def test_escape(self):
        self.assertEqual(escape_command('a\\b:c;d'), 'a\\\\b\\:c\\;d')
        self.assertEqual(command_target(escape_command('a\\b:c;d') + ';1;0;0;'), 'a\\b:c;d')

    def test_rejects_invalid(self):
        for bad in ('', 'not a url', 'javascript', '#bookmark'):
            with self.assertRaises(ValueError):
                build_hyperlink_runs(bad, 'x', '0', field_id=1)
        with self.assertRaises(ValueError):
            build_hyperlink_runs('https://example.com', '', '0', field_id=1)
        with self.assertRaises(ValueError):
            build_hyperlink_runs('https://example.com', 'x', '0', field_id=0)

    def test_next_field_id(self):
        root = etree.fromstring(section_with([paragraph(0, build_hyperlink_runs('https://a.example', 'a', 0,
                                                                                    field_id=2093816096))]))
        self.assertEqual(next_field_id(root), 2093816097)
        self.assertEqual(next_field_id(etree.fromstring(section_with([paragraph(0, build_hyperlink_runs(
            'https://a.example', 'a', 0, field_id=5))]))), 6)   # fieldid type code is not an instance id
        self.assertEqual(next_field_id(etree.fromstring(minimal_section())), 1)


class DeltaTests(unittest.TestCase):
    def test_no_change(self):
        xml = '<w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>같은 글</w:t></w:r>'
        result = detect_formatting_deltas(docx_p(xml), docx_p(xml))
        self.assertEqual(result['kinds'], [])
        self.assertFalse(result['changed'])

    def test_run_kinds_and_spans(self):
        before = docx_p('<w:r><w:t>Hello world</w:t></w:r>')
        after = docx_p('<w:r><w:t>Hello </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="바탕"/>'
                       '<w:b/><w:i/><w:strike/><w:color w:val="ff0000"/><w:sz w:val="28"/><w:u w:val="single"/>'
                       '<w:highlight w:val="yellow"/></w:rPr><w:t>world</w:t></w:r>')
        result = detect_formatting_deltas(before, after)
        self.assertEqual(result['kinds'], sorted(['bold', 'italic', 'strike', 'color', 'size', 'font',
                                                  'underline', 'highlight']))
        self.assertEqual(len(result['runs']), 1)
        span = result['runs'][0]
        self.assertEqual((span['start'], span['end'], span['text']), (6, 11, 'world'))
        self.assertEqual(span['changes']['color'], {'before': 'auto', 'after': 'FF0000'})
        self.assertEqual(span['changes']['size'], {'before': None, 'after': 28})
        overrides, unmapped = char_overrides(span['changes'])
        self.assertEqual(unmapped, [])
        self.assertEqual(overrides, {'bold': True, 'italic': True, 'strike': True, 'text_color': 'FF0000',
                                     'height_pt': 14.0, 'underline': 'single', 'highlight_color': 'yellow',
                                     'font_name': {'latin': 'Arial', 'hangul': '바탕', 'hanja': '바탕',
                                                   'japanese': '바탕'}})
        app = TemplateHeaderAppender(template_header())
        node = entry(app, 'charProperties', app.ensure_char_pr('0', overrides))
        refs = node.find(hh('fontRef'))
        faces = {f.get('lang').lower(): {x.get('id'): x.get('face') for x in f} for f in app.refs.find(hh('fontfaces'))}
        self.assertEqual({lang: faces[lang][refs.get(lang)] for lang in faces},
                         {'hangul': '바탕', 'latin': 'Arial', 'hanja': '바탕', 'japanese': '바탕', 'other': 'Arial',
                          'symbol': 'Arial', 'user': 'Arial'})
        self.assertEqual(len(faces['symbol']), 1)   # untouched groups get no new font

    def test_font_mapping_changes_only_changed_slots(self):
        def font_change(before, after):
            return {'font': {'before': before, 'after': after}}
        latin_only = {'ascii': 'Arial', 'hAnsi': 'Arial', 'eastAsia': '바탕', 'cs': None}
        self.assertEqual(char_overrides(font_change({'ascii': 'Calibri', 'hAnsi': 'Calibri', 'eastAsia': '바탕',
                                                     'cs': None}, latin_only)),
                         ({'font_name': {'latin': 'Arial'}}, []))
        everything = dict.fromkeys(('ascii', 'hAnsi', 'eastAsia', 'cs'), '돋움')
        self.assertEqual(char_overrides(font_change({}, everything)), ({'font_name': '돋움'}, []))
        split = {'ascii': 'Arial', 'hAnsi': 'Times New Roman', 'eastAsia': None, 'cs': None}
        self.assertEqual(char_overrides(font_change({}, split)), ({}, ['font']))
        removed = {'ascii': None}
        self.assertEqual(char_overrides(font_change({'ascii': 'Arial'}, removed)), ({}, ['font']))

    def test_unbold_inside_forward_run_style_needs_styles(self):
        # The forward converter keeps charPr values in HRun styles; un-bolding is a direct w:b val=0.
        sheet = styles('<w:style w:type="character" w:styleId="HRun1"><w:name w:val="HWP run 1"/>'
                       '<w:rPr><w:b w:val="1"/></w:rPr></w:style>')
        before = docx_p('<w:r><w:rPr><w:rStyle w:val="HRun1"/></w:rPr><w:t>제목</w:t></w:r>')
        after = docx_p('<w:r><w:rPr><w:rStyle w:val="HRun1"/><w:b w:val="0"/></w:rPr><w:t>제목</w:t></w:r>')
        resolved = detect_formatting_deltas(before, after, baseline_styles=sheet, current_styles=sheet)
        self.assertEqual(resolved['runs'][0]['changes'], {'bold': {'before': True, 'after': False}})
        self.assertEqual(detect_formatting_deltas(before, after)['kinds'], [])   # why styles are required

    def test_run_style_change_is_reported(self):
        sheet = styles('<w:style w:type="character" w:styleId="A"><w:name w:val="Alpha"/></w:style>'
                       '<w:style w:type="character" w:styleId="B"><w:name w:val="Beta"/></w:style>')
        before = docx_p('<w:r><w:rPr><w:rStyle w:val="A"/></w:rPr><w:t>x</w:t></w:r>')
        after = docx_p('<w:r><w:rPr><w:rStyle w:val="B"/></w:rPr><w:t>x</w:t></w:r>')
        result = detect_formatting_deltas(before, after, baseline_styles=sheet, current_styles=sheet)
        self.assertEqual(result['runs'][0]['changes'], {'style': {'before': 'alpha', 'after': 'beta'}})
        self.assertEqual(char_overrides(result['runs'][0]['changes']), ({}, ['style']))

    def test_shading_counts_as_highlight(self):
        result = detect_formatting_deltas(docx_p('<w:r><w:t>a</w:t></w:r>'),
                                          docx_p('<w:r><w:rPr><w:shd w:val="clear" w:fill="00ff00"/></w:rPr>'
                                                 '<w:t>a</w:t></w:r>'))
        self.assertEqual(result['runs'][0]['changes'], {'highlight': {'before': 'none', 'after': '#00FF00'}})

    def test_paragraph_kinds(self):
        before = docx_p('<w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:t>문단</w:t></w:r>')
        after = docx_p('<w:pPr><w:pStyle w:val="Title"/><w:jc w:val="center"/>'
                       '<w:spacing w:before="120" w:after="60"/><w:numPr><w:ilvl w:val="0"/>'
                       '<w:numId w:val="4"/></w:numPr></w:pPr><w:r><w:t>문단</w:t></w:r>')
        result = detect_formatting_deltas(before, after)
        self.assertEqual(result['kinds'], ['alignment', 'list', 'spacing', 'style'])
        self.assertEqual(result['paragraph']['alignment'], {'before': 'left', 'after': 'center'})
        self.assertEqual(result['paragraph']['list']['after'], {'numId': '4', 'ilvl': 0})
        self.assertEqual(result['paragraph']['spacing']['after']['before'], 120)
        overrides, unmapped = para_overrides(result['paragraph'])
        self.assertEqual(overrides, {'alignment': 'center', 'prev': 600, 'next': 300})
        self.assertEqual(sorted(unmapped), ['list', 'style'])
        app = TemplateHeaderAppender(template_header())
        node = entry(app, 'paraProperties', app.ensure_para_pr('7', overrides))
        self.assertEqual(node.find(hh('align')).get('horizontal'), 'CENTER')

    def test_list_renumbering_is_not_a_change_and_indent_ignored(self):
        before = docx_p('<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'
                        '<w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t>항목</w:t></w:r>')
        after = docx_p('<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr>'
                       '<w:r><w:t>항목</w:t></w:r>')
        self.assertEqual(detect_formatting_deltas(before, after)['kinds'], [])
        deeper = docx_p('<w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="9"/></w:numPr></w:pPr>'
                        '<w:r><w:t>항목</w:t></w:r>')
        self.assertEqual(detect_formatting_deltas(before, deeper)['kinds'], ['list'])

    def test_style_resolution_hides_word_rewrites(self):
        # Word moved bold from the run into the character style and renamed the style id.
        base_styles = styles('<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/>'
                             '</w:style>')
        cur_styles = styles('<w:style w:type="character" w:styleId="a1"><w:name w:val="Strong"/>'
                            '<w:rPr><w:b/></w:rPr></w:style>')
        before = docx_p('<w:r><w:rPr><w:rStyle w:val="Strong"/><w:b/></w:rPr><w:t>굵게</w:t></w:r>')
        after = docx_p('<w:r><w:rPr><w:rStyle w:val="a1"/></w:rPr><w:t>굵게</w:t></w:r>')
        raw = detect_formatting_deltas(before, after)
        self.assertEqual(raw['kinds'], ['bold', 'style'])   # unresolved: the renamed id looks like a change
        self.assertFalse(raw['resolved_styles'])
        resolved = detect_formatting_deltas(before, after, baseline_styles=base_styles, current_styles=cur_styles)
        self.assertEqual(resolved['kinds'], [])
        self.assertTrue(resolved['resolved_styles'])

    def test_text_edits_compare_matching_characters_only(self):
        before = docx_p('<w:r><w:t>가나다</w:t></w:r>')
        after = docx_p('<w:r><w:t>가나다라</w:t></w:r>')
        result = detect_formatting_deltas(before, after)
        self.assertTrue(result['text_changed'])
        self.assertEqual(result['kinds'], [])

    def test_hanging_indent_maps_to_hwpx_left(self):
        # Forward conversion of HWPX left 0 / intent -815 gives Word left 163, hanging 163.
        result = detect_formatting_deltas(
            docx_p('<w:pPr><w:ind w:left="163" w:hanging="163"/></w:pPr><w:r><w:t>a</w:t></w:r>'),
            docx_p('<w:pPr><w:ind w:left="363" w:hanging="163"/></w:pPr><w:r><w:t>a</w:t></w:r>'))
        self.assertEqual(para_overrides(result['paragraph']), ({'left': 1000}, []))
        deeper = detect_formatting_deltas(
            docx_p('<w:pPr><w:ind w:left="163" w:hanging="163"/></w:pPr><w:r><w:t>a</w:t></w:r>'),
            docx_p('<w:pPr><w:ind w:left="263" w:hanging="263"/></w:pPr><w:r><w:t>a</w:t></w:r>'))
        self.assertEqual(para_overrides(deeper['paragraph']), ({'intent': -1315, 'left': 0}, []))

    def test_line_spacing_mapping(self):
        result = detect_formatting_deltas(
            docx_p('<w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:t>a</w:t></w:r>'),
            docx_p('<w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:t>a</w:t></w:r>'))
        self.assertEqual(para_overrides(result['paragraph']), ({'line_spacing_scale': 1.5}, []))
        exact = detect_formatting_deltas(
            docx_p('<w:r><w:t>a</w:t></w:r>'),
            docx_p('<w:pPr><w:spacing w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>a</w:t></w:r>'))
        self.assertEqual(para_overrides(exact['paragraph']),
                         ({'line_spacing': 1500, 'line_spacing_type': 'FIXED'}, []))

    def test_nested_textbox_paragraph_runs_are_excluded(self):
        before = docx_p('<w:r><w:t>본문</w:t></w:r>')
        after = docx_p('<w:r><w:t>본문</w:t></w:r><w:r><w:pict><w:txbxContent><w:p><w:r><w:rPr><w:b/></w:rPr>'
                       '<w:t>상자</w:t></w:r></w:p></w:txbxContent></w:pict></w:r>')
        self.assertEqual(detect_formatting_deltas(before, after)['kinds'], [])


def _forward(hwpx_path, out_dir):
    docx = Path(out_dir) / (Path(hwpx_path).stem + '.docx')
    report = convert_to_docx(hwpx_path, docx)
    with ZipFile(docx) as z:
        document = etree.fromstring(z.read('word/document.xml'))
        rels = etree.fromstring(z.read('word/_rels/document.xml.rels'))
        numbering = etree.fromstring(z.read('word/numbering.xml')) if 'word/numbering.xml' in z.namelist() else None
        style_root = etree.fromstring(z.read('word/styles.xml'))
    return report, document, {r.get('Id'): r for r in rels}, numbering, style_root


def _run_props(run, style_root):
    """Run properties after its character style (the converter puts charPr values in HRun styles)."""
    props = {}
    rpr = run.find(w('rPr'))
    ref = rpr.find(w('rStyle')) if rpr is not None else None
    if ref is not None:
        style = style_root.find('%s[@%s="%s"]' % (w('style'), w('styleId'), ref.get(w('val'))))
        if style is not None and style.find(w('rPr')) is not None:
            props.update({etree.QName(c).localname: c for c in style.find(w('rPr'))})
    if rpr is not None:
        props.update({etree.QName(c).localname: c for c in rpr if c.tag != w('rStyle')})
    return props


def _paragraph_with(document, text):
    for p in document.iter(w('p')):
        if text in ''.join(t.text or '' for t in p.iter(w('t'))):
            return p
    raise AssertionError('paragraph %r not found' % text)


class PackageRoundTripTests(unittest.TestCase):
    URL = 'https://example.com/경로?q=1'

    def _assert_forward(self, report, document, rels, numbering, style_root, bold_text, link_text):
        codes = {i['code'] for i in report['issues']}
        self.assertFalse(codes & {'malformed_hyperlink_skipped', 'missing_bullet', 'empty_number_template'}, codes)
        p = _paragraph_with(document, bold_text)
        self.assertEqual(p.find('%s/%s' % (w('pPr'), w('jc'))).get(w('val')), 'center')
        # The converter splits text into runs by script; every visible piece carries the charPr.
        pieces = [r for r in p.iter(w('r')) if ''.join(t.text or '' for t in r.iter(w('t'))).strip()]
        self.assertEqual(''.join(t.text or '' for r in pieces for t in r.iter(w('t'))).replace(' ', ''),
                         bold_text.replace(' ', ''))
        for run in pieces:
            props = _run_props(run, style_root)
            self.assertEqual(props['b'].get(w('val')), '1')
            self.assertEqual(props['color'].get(w('val')), 'C00000')
            self.assertEqual(props['sz'].get(w('val')), '28')
            self.assertEqual(props['shd'].get(w('fill')), 'FFFF00')
        link_p = _paragraph_with(document, link_text)
        links = link_p.findall('.//' + w('hyperlink'))
        self.assertTrue(links)
        self.assertEqual(''.join(t.text or '' for link in links for t in link.iter(w('t'))), link_text)
        for link in links:
            rel = rels[link.get('{%s}id' % R)]
            self.assertEqual(rel.get('Target'), external_uri(self.URL))
            self.assertEqual(rel.get('TargetMode'), 'External')
        outside = [t.text for t in link_p.iter(w('t')) if not any(a.tag == w('hyperlink') for a in t.iterancestors())]
        self.assertEqual(''.join(outside), '참고: ')
        for marker in ('글머리', '번호'):
            listed = _paragraph_with(document, marker)
            self.assertIsNotNone(listed.find('%s/%s' % (w('pPr'), w('numPr'))), marker)
        self.assertIsNotNone(numbering)
        formats = {e.get(w('val')) for e in numbering.iter(w('numFmt'))}
        self.assertIn('upperRoman', formats)

    def _content(self, app, base_char, base_para, section_root=None):
        bold = app.ensure_char_pr(base_char, {'bold': True, 'text_color': '#C00000', 'height_pt': 14,
                                              'highlight_color': 'yellow'})
        center = app.ensure_para_pr(base_para, {'alignment': 'CENTER'})
        bullet = app.ensure_para_pr(base_para, {'heading': {'type': 'BULLET', 'id_ref': app.ensure_bullet('•')}})
        number = app.ensure_para_pr(base_para, {'heading': {'type': 'NUMBER',
                                                            'id_ref': app.ensure_numbering('upperRoman', '%1.')}})
        fid = next_field_id(section_root) if section_root is not None else 1
        link_runs = [text_run(base_char, '참고: ')] + build_hyperlink_runs(self.URL, '링크 본문', base_char,
                                                                         field_id=fid)
        return [paragraph(center, [text_run(bold, '굵은 가운데')], 9001),
                paragraph(base_para, link_runs, 9002),
                paragraph(bullet, [text_run(base_char, '글머리 항목')], 9003),
                paragraph(number, [text_run(base_char, '번호 항목')], 9004)]

    def test_synthetic_package_verifies_and_converts(self):
        app = TemplateHeaderAppender(template_header())
        paragraphs = self._content(app, '0', '7')
        self.assertTrue(app.template_entries_unchanged())
        package = HWPXPackage()
        package.register_section(section_with(paragraphs), index=0)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'stage_e.hwpx'
            path.write_bytes(package.to_bytes(header=app.to_bytes()))
            result = verify_hwpx(path)
            self.assertTrue(result['ok'], result['issues'])
            self._assert_forward(*_forward(path, tmp), '굵은 가운데', '링크 본문')


# ====================================================================== Stage F1
from hwp_docx_ai.hwpx_rt_formatting import (  # noqa: E402
    REPORTABLE_TAGS, heading_from_word, word_tab_stops, _tab_stops_of)
from hwp_docx_ai.hwpx_rt_fmtgate import format_gate, reconvert_parts  # noqa: E402

# hwpx_align.FORMAT_KINDS as of Stage E: REPORTABLE_TAGS must keep it verbatim.
STAGE_E_FORMAT_KINDS = {
    'b': 'bold', 'bCs': 'bold', 'i': 'italic', 'iCs': 'italic', 'u': 'underline', 'strike': 'strike',
    'dstrike': 'strike', 'color': 'colour', 'sz': 'size', 'szCs': 'size', 'rFonts': 'font',
    'jc': 'alignment', 'spacing': 'spacing', 'ind': 'spacing', 'highlight': 'highlight',
    'shd': 'highlight', 'pStyle': 'style', 'rStyle': 'style', 'numPr': 'list'}


def wel(xml):
    return etree.fromstring('<w:x xmlns:w="%s">%s</w:x>' % (W, xml))[0]


def word_numbering():
    return etree.fromstring(
        '<w:numbering xmlns:w="%s">'
        '<w:abstractNum w:abstractNumId="3">'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%%1."/></w:lvl>'
        '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%%1.%%2)"/></w:lvl>'
        '<w:lvl w:ilvl="2"><w:numFmt w:val="bullet"/><w:lvlText w:val="\uf0a7"/></w:lvl>'
        '<w:lvl w:ilvl="3"><w:numFmt w:val="cardinalText"/><w:lvlText w:val="%%4"/></w:lvl>'
        '</w:abstractNum>'
        '<w:num w:numId="5"><w:abstractNumId w:val="3"/></w:num>'
        '<w:num w:numId="6"><w:abstractNumId w:val="3"/>'
        '<w:lvlOverride w:ilvl="1"><w:startOverride w:val="4"/></w:lvlOverride></w:num>'
        '</w:numbering>' % W)


class F1CharPrTests(unittest.TestCase):
    def setUp(self):
        self.app = TemplateHeaderAppender(template_header())

    def test_vert_align_keeps_one_flag(self):
        sup = self.app.ensure_char_pr('0', {'vert_align': 'superscript'})
        node = entry(self.app, 'charProperties', sup)
        self.assertIsNotNone(node.find(hh('supscript')))
        self.assertEqual(etree.QName(node[-1]).localname, 'supscript')
        sub = self.app.ensure_char_pr(sup, {'vert_align': 'subscript'})
        node = entry(self.app, 'charProperties', sub)
        self.assertIsNone(node.find(hh('supscript')))
        self.assertIsNotNone(node.find(hh('subscript')))
        plain = entry(self.app, 'charProperties', self.app.ensure_char_pr(sub, {'vert_align': 'baseline'}))
        self.assertEqual([c for c in plain if etree.QName(c).localname in ('supscript', 'subscript')], [])
        with self.assertRaises(ValueError):
            self.app.ensure_char_pr('0', {'vert_align': 'middle'})

    def test_percent_values_in_all_slots(self):
        ident = self.app.ensure_char_pr('0', {'ratio': 80, 'spacing': -10, 'offset': 25})
        node = entry(self.app, 'charProperties', ident)
        for name, value in (('ratio', '80'), ('spacing', '-10'), ('offset', '25')):
            self.assertEqual({node.find(hh(name)).get(s) for s in
                              ('hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user')}, {value})
        for bad in ({'ratio': 300}, {'spacing': 60}, {'offset': -101}):
            with self.assertRaises(ValueError):
                self.app.ensure_char_pr('0', bad)

    def test_char_border_appends_border_fill(self):
        ident = self.app.ensure_char_pr('0', {'char_border': ('single', 8, 'FF0000')})
        node = entry(self.app, 'charProperties', ident)
        fill = entry(self.app, 'borderFills', node.get('borderFillIDRef'))
        for side in ('leftBorder', 'rightBorder', 'topBorder', 'bottomBorder'):
            self.assertEqual((fill.find(hh(side)).get('type'), fill.find(hh(side)).get('width'),
                              fill.find(hh(side)).get('color')), ('SOLID', '0.4 mm', '#FF0000'))
        self.assertEqual(node.get('borderFillIDRef'), '2')
        # No border: the template's own empty borderFill is reused.
        plain = self.app.ensure_char_pr(ident, {'char_border': None})
        self.assertEqual(entry(self.app, 'charProperties', plain).get('borderFillIDRef'), '1')
        self.assertEqual(self.app.appended['borderFill'], ['2'])
        self.assertTrue(self.app.template_entries_unchanged())


class F1BorderTabTests(unittest.TestCase):
    def setUp(self):
        self.app = TemplateHeaderAppender(template_header())

    def test_border_fill_reuse_and_shading(self):
        self.assertEqual(self.app.ensure_border_fill(None, None), '1')
        self.assertEqual(self.app.appended['borderFill'], [])
        pbdr = wel('<w:pBdr><w:top w:val="double" w:sz="12" w:color="0000FF"/><w:left w:val="nil"/></w:pBdr>')
        ident = self.app.ensure_border_fill(pbdr, wel('<w:shd w:val="pct50" w:color="000000" w:fill="FFFFFF"/>'))
        self.assertEqual(self.app.ensure_border_fill({'top': ('double', 12, '0000FF')}, ('pct50', 'FFFFFF', '000000')),
                         ident)
        self.assertEqual(self.app.appended['borderFill'], [ident])
        node = entry(self.app, 'borderFills', ident)
        self.assertEqual(node.find(hh('topBorder')).get('type'), 'DOUBLE_SLIM')
        self.assertEqual(node.find(hh('leftBorder')).get('type'), 'NONE')
        self.assertEqual(node.find('.//' + hc('winBrush')).get('faceColor'), '#808080')
        with self.assertRaises(ValueError):
            self.app.ensure_border_fill({'between': ('single', 4, 'auto')})

    def test_tab_pr_branches_and_reuse(self):
        tabs = wel('<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="1440"/><w:tab w:val="center" w:pos="2880"/>'
                   '<w:tab w:val="clear" w:pos="500"/></w:tabs>')
        ident = self.app.ensure_tab_pr(tabs)
        node = entry(self.app, 'tabProperties', ident)
        case = node.find('%s/%s' % (hp('switch'), hp('case')))
        default = node.find('%s/%s' % (hp('switch'), hp('default')))
        self.assertTrue(case.get(hp('required-namespace')).endswith('/HwpUnitChar'))
        self.assertEqual([(t.get('pos'), t.get('type'), t.get('leader'), t.get('unit')) for t in case],
                         [('7200', 'RIGHT', 'DOT', 'HWPUNIT'), ('14400', 'CENTER', 'NONE', 'HWPUNIT')])
        self.assertEqual([(t.get('pos'), t.get('unit')) for t in default], [('14400', None), ('28800', None)])
        # Read back the way the forward converter reads it (case branch, HWPUNIT / 5).
        self.assertEqual(_tab_stops_of(node), ((1440, 'RIGHT', 'DOT'), (2880, 'CENTER', 'NONE')))
        self.assertEqual(self.app.ensure_tab_pr([(1440, 'right', 'dot'), (2880, 'center', 'none')]), ident)
        self.assertEqual(self.app.ensure_tab_pr([]), '0')
        with self.assertRaises(ValueError):
            self.app.ensure_tab_pr([(720, 'bar', 'none')])

    def test_para_pr_new_keys(self):
        ident = self.app.ensure_para_pr('7', {
            'keep_next': True, 'keep_lines': True, 'page_break_before': True, 'widow_orphan': True,
            'tab_pr': [(720, 'left', 'hyphen')],
            'border_fill': {'borders': {'bottom': ('single', 4, 'auto')}, 'shading': None}})
        node = entry(self.app, 'paraProperties', ident)
        setting = node.find(hh('breakSetting'))
        self.assertEqual([setting.get(k) for k in ('keepWithNext', 'keepLines', 'pageBreakBefore', 'widowOrphan')],
                         ['1'] * 4)
        tab = entry(self.app, 'tabProperties', node.get('tabPrIDRef'))
        self.assertEqual(_tab_stops_of(tab), ((720, 'LEFT', 'DASH'),))
        fill = entry(self.app, 'borderFills', node.find(hh('border')).get('borderFillIDRef'))
        self.assertEqual(fill.find(hh('bottomBorder')).get('type'), 'SOLID')
        # The switch branches still get their doubled HWPUNIT values untouched.
        self.assertEqual(node.find('.//%s/%s/%s' % (hp('default'), hh('margin'), hc('right'))).get('value'), '1000')
        with self.assertRaises(KeyError):
            self.app.ensure_para_pr('7', {'tab_pr': '99'})
        self.assertTrue(self.app.template_entries_unchanged())


class F1ListTests(unittest.TestCase):
    def setUp(self):
        self.app = TemplateHeaderAppender(template_header())

    def test_numbering_levels_fill_gaps_and_match_single_level(self):
        single = self.app.ensure_numbering('decimal', '%1.')
        self.assertEqual(self.app.ensure_numbering_levels({0: ('decimal', '%1.', 1)}), single)
        ident = self.app.ensure_numbering_levels({2: ('upperRoman', '%3.', 2)})
        heads = entry(self.app, 'numberings', ident).findall(hh('paraHead'))
        self.assertEqual([(h.get('level'), h.get('numFormat'), h.text, h.get('start')) for h in heads],
                         [('1', 'DIGIT', '^1.', '1'), ('2', 'DIGIT', '^2.', '1'), ('3', 'ROMAN_CAPITAL', '^3.', '2')])

    def test_heading_from_word_keeps_level(self):
        numbering = word_numbering()
        heading = heading_from_word(self.app, numbering, '5', 1)
        self.assertEqual((heading['type'], heading['level']), ('NUMBER', 1))
        heads = entry(self.app, 'numberings', heading['id_ref']).findall(hh('paraHead'))
        self.assertEqual([(h.get('numFormat'), h.text) for h in heads], [('DIGIT', '^1.'), ('LATIN_SMALL', '^1.^2)')])
        ident = self.app.ensure_para_pr('0', {'heading': heading})
        self.assertEqual(entry(self.app, 'paraProperties', ident).find(hh('heading')).get('level'), '1')
        bullet = heading_from_word(self.app, numbering, '5', 2)
        self.assertEqual((bullet['type'], bullet['level']), ('BULLET', 2))
        self.assertEqual(entry(self.app, 'bullets', bullet['id_ref']).get('char'), '\u25aa')
        self.assertEqual(heading_from_word(self.app, numbering, '0', 0), {'type': 'NONE'})
        self.assertIsNone(heading_from_word(self.app, numbering, '5', 3))      # cardinalText: no HWPX format
        self.assertIsNone(heading_from_word(self.app, numbering, '77', 0))     # unknown list
        override = heading_from_word(self.app, numbering, '6', 1)
        self.assertEqual(entry(self.app, 'numberings', override['id_ref']).findall(hh('paraHead'))[1].get('start'),
                         '4')
        # Level 0 gives the entry the Stage E single-level path appends.
        self.assertEqual(heading_from_word(self.app, numbering, '5', 0)['id_ref'],
                         self.app.ensure_numbering('decimal', '%1.', start=1))


class F1DeltaTests(unittest.TestCase):
    def test_reportable_tags_keep_stage_e_kinds(self):
        for tag, kind in STAGE_E_FORMAT_KINDS.items():
            self.assertEqual(REPORTABLE_TAGS[tag], kind)
        for tag in ('vertAlign', 'w', 'position', 'bdr', 'pBdr', 'tabs', 'keepNext', 'keepLines',
                    'pageBreakBefore', 'widowControl'):
            self.assertIn(tag, REPORTABLE_TAGS)

    def test_new_run_kinds_detected_and_mapped(self):
        before = docx_p('<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>가나다</w:t></w:r>')
        after = docx_p('<w:r><w:rPr><w:sz w:val="20"/><w:vertAlign w:val="superscript"/><w:w w:val="80"/>'
                       '<w:spacing w:val="20"/><w:position w:val="4"/>'
                       '<w:bdr w:val="single" w:sz="8" w:space="0" w:color="FF0000"/></w:rPr><w:t>가나다</w:t></w:r>')
        result = detect_formatting_deltas(before, after)
        self.assertEqual(set(result['kinds']), {'vert_align', 'char_scale', 'char_spacing', 'char_offset',
                                                'char_border'})
        overrides, unmapped = char_overrides(result['runs'][0]['changes'])
        self.assertEqual(unmapped, [])
        self.assertEqual(overrides, {'vert_align': 'superscript', 'ratio': 80, 'spacing': 10, 'offset': 20,
                                     'char_border': ('single', 8, 'FF0000')})
        app = TemplateHeaderAppender(template_header())
        app.ensure_char_pr('0', overrides)   # never raises for mapped values

    def test_new_para_kinds_detected_and_mapped(self):
        before = docx_p('<w:pPr><w:keepNext w:val="0"/></w:pPr><w:r><w:t>본문</w:t></w:r>')
        after = docx_p('<w:pPr><w:keepNext/><w:pageBreakBefore/><w:widowControl w:val="0"/>'
                       '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>'
                       '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'
                       '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs></w:pPr>'
                       '<w:r><w:t>본문</w:t></w:r>')
        result = detect_formatting_deltas(before, after)
        self.assertEqual(set(result['paragraph']), {'keep_next', 'page_break_before', 'widow_control',
                                                    'para_border', 'tabs'})
        overrides, unmapped = para_overrides(result['paragraph'])
        self.assertEqual(unmapped, [])
        self.assertEqual(overrides['tab_pr'], ((9000, 'right', 'dot'),))
        self.assertEqual(overrides['border_fill'], {'borders': {'bottom': ('single', 4, 'auto')},
                                                    'shading': ('clear', 'FFFF00', 'auto')})
        self.assertEqual((overrides['keep_next'], overrides['page_break_before'], overrides['widow_orphan']),
                         (True, True, False))
        removed, missing = para_overrides({'page_break_before': {'before': True, 'after': False}})
        self.assertEqual((removed, missing), ({}, ['page_break_before']))   # hp:p pageBreak may still set it
        app = TemplateHeaderAppender(template_header())
        ident = app.ensure_para_pr('7', overrides)
        fill = entry(app, 'borderFills', entry(app, 'paraProperties', ident).find(hh('border')).get('borderFillIDRef'))
        self.assertEqual(fill.find('.//' + hc('winBrush')).get('faceColor'), '#FFFF00')

    def test_word_defaults_are_not_changes(self):
        explicit = docx_p('<w:pPr><w:keepNext w:val="0"/><w:keepLines w:val="0"/><w:pageBreakBefore w:val="0"/>'
                          '<w:widowControl w:val="1"/><w:tabs/></w:pPr><w:r><w:rPr><w:vertAlign w:val="baseline"/>'
                          '<w:w w:val="100"/><w:spacing w:val="0"/><w:position w:val="0"/><w:bdr w:val="nil"/>'
                          '</w:rPr><w:t>같음</w:t></w:r>')
        bare = docx_p('<w:r><w:t>같음</w:t></w:r>')
        self.assertFalse(detect_formatting_deltas(explicit, bare)['changed'])

    def test_tabs_merge_through_style_chain(self):
        sheet = styles('<w:style w:type="paragraph" w:styleId="T"><w:name w:val="Tabbed"/><w:pPr><w:tabs>'
                       '<w:tab w:val="left" w:pos="720"/><w:tab w:val="left" w:pos="1440"/></w:tabs></w:pPr></w:style>')
        styled = docx_p('<w:pPr><w:pStyle w:val="T"/><w:tabs><w:tab w:val="clear" w:pos="720"/>'
                        '<w:tab w:val="right" w:pos="2160"/></w:tabs></w:pPr><w:r><w:t>탭</w:t></w:r>')
        plain_sheet = styles('<w:style w:type="paragraph" w:styleId="T"><w:name w:val="Tabbed"/></w:style>')
        direct = docx_p('<w:pPr><w:pStyle w:val="T"/><w:tabs><w:tab w:val="right" w:pos="2160"/>'
                        '<w:tab w:val="left" w:pos="1440"/></w:tabs></w:pPr><w:r><w:t>탭</w:t></w:r>')
        result = detect_formatting_deltas(styled, direct, baseline_styles=sheet, current_styles=plain_sheet)
        self.assertNotIn('tabs', result['kinds'])
        self.assertEqual(word_tab_stops([(2160, 'right', 'none'), (1440, 'left', None)]),
                         ((1440, 'left', 'none'), (2160, 'right', 'none')))

    def test_fit_text_spacing_and_scale_are_word_computed(self):
        before = docx_p('<w:r><w:rPr><w:fitText w:val="300"/></w:rPr><w:t xml:space="preserve">  </w:t></w:r>'
                        '<w:r><w:t>본문</w:t></w:r>')
        after = docx_p('<w:r><w:rPr><w:spacing w:val="60"/><w:w w:val="76"/><w:fitText w:val="300"/></w:rPr>'
                       '<w:t xml:space="preserve">  </w:t></w:r><w:r><w:t>본문</w:t></w:r>')
        self.assertFalse(detect_formatting_deltas(before, after)['changed'])
        # Text typed inside a fit region keeps Word's spacing without fitText: still not a change.
        typed = docx_p('<w:r><w:rPr><w:spacing w:val="60"/></w:rPr><w:t xml:space="preserve">  </w:t></w:r>'
                       '<w:r><w:t>본문</w:t></w:r>')
        self.assertFalse(detect_formatting_deltas(before, typed)['changed'])

    def test_list_suffix_stop_moved_by_word_is_not_a_change(self):
        listed = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
        before = docx_p('<w:pPr>%s<w:tabs><w:tab w:val="left" w:pos="294"/><w:tab w:val="left" w:pos="4000"/>'
                        '</w:tabs></w:pPr><w:r><w:t>목록</w:t></w:r>' % listed)
        word = docx_p('<w:pPr>%s<w:tabs><w:tab w:val="left" w:pos="4000"/></w:tabs></w:pPr><w:r><w:t>목록</w:t></w:r>'
                      % listed)
        self.assertFalse(detect_formatting_deltas(before, word)['changed'])
        edited = docx_p('<w:pPr>%s<w:tabs><w:tab w:val="left" w:pos="4000"/><w:tab w:val="right" w:leader="dot" '
                        'w:pos="9000"/></w:tabs></w:pPr><w:r><w:t>목록</w:t></w:r>' % listed)
        result = detect_formatting_deltas(before, edited)
        # The full stops are reported, so the paragraph's own left stop is kept when applied.
        self.assertEqual(result['paragraph']['tabs']['after'], ((4000, 'left', 'none'), (9000, 'right', 'dot')))

    def test_unrepresentable_values_are_unmapped_not_raised(self):
        span = {'char_scale': {'before': 100, 'after': 300},
                'char_offset': {'before': 0, 'after': 90, 'size': 20},
                'vert_align': {'before': 'baseline', 'after': 'subscript'}}
        overrides, unmapped = char_overrides(span)
        self.assertEqual(overrides, {'vert_align': 'subscript'})
        self.assertEqual(sorted(unmapped), ['char_offset', 'char_scale'])
        paragraph = {'tabs': {'before': (), 'after': ((720, 'bar', 'none'),)},
                     'para_border': {'before': None, 'after': ((('between', ('single', 4, 'auto')),), None)}}
        overrides, unmapped = para_overrides(paragraph)
        self.assertEqual((overrides, sorted(unmapped)), ({}, ['para_border', 'tabs']))


def _gate_document(paragraphs):
    body = ''.join('<w:p><w:pPr>%s</w:pPr><w:bookmarkStart w:id="%d" w:name="%s"/><w:r><w:rPr>%s</w:rPr>'
                   '<w:t>%s</w:t></w:r><w:bookmarkEnd w:id="%d"/></w:p>' % (ppr, i, name, rpr, text, i)
                   for i, (name, text, ppr, rpr) in enumerate(paragraphs))
    return ('<w:document xmlns:w="%s"><w:body>%s</w:body></w:document>' % (W, body)).encode('utf-8')


GATE_STYLES = ('<w:styles xmlns:w="%s"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr>'
               '</w:rPrDefault></w:docDefaults></w:styles>' % W).encode('utf-8')


class F1RoundTripGateTests(unittest.TestCase):
    """Appender -> package -> forward converter -> format_gate, on the real forward output."""

    def _package(self):
        app = TemplateHeaderAppender(template_header())
        numbering = word_numbering()
        sup = app.ensure_char_pr('0', {'vert_align': 'superscript', 'ratio': 80, 'spacing': 10, 'offset': 20,
                                       'char_border': ('single', 8, 'FF0000'), 'underline': 'double'})
        para = app.ensure_para_pr('7', {'keep_next': True, 'widow_orphan': True,
                                        'tab_pr': [(1440, 'right', 'dot')],
                                        'border_fill': {'borders': {'bottom': ('single', 4, 'auto')}},
                                        'heading': heading_from_word(app, numbering, '5', 1)})
        package = HWPXPackage()
        package.register_section(section_with([paragraph('0', [text_run(sup, '위첨자 본문')], 9001),
                                               paragraph(para, [text_run('0', '탭 문단')], 9002)]), index=0)
        return package.to_bytes(header=app.to_bytes())

    def test_forward_reads_back_and_gate_passes(self):
        data = self._package()
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'f1.hwpx'
            path.write_bytes(data)
            result = verify_hwpx(path)
            self.assertTrue(result['ok'], result['issues'])
            report, document, _, _, style_root = _forward(path, tmp)
        run = next(r for r in _paragraph_with(document, '위첨자').iter(w('r')) if r.find(w('t')) is not None)
        props = _run_props(run, style_root)
        self.assertEqual(props['vertAlign'].get(w('val')), 'superscript')
        self.assertEqual(props['w'].get(w('val')), '80')
        self.assertEqual(props['spacing'].get(w('val')), '20')     # 10% of 10 pt
        self.assertEqual(props['position'].get(w('val')), '4')     # 20% of 20 half-points
        self.assertEqual((props['bdr'].get(w('val')), props['bdr'].get(w('color'))), ('single', 'FF0000'))
        self.assertEqual(props['u'].get(w('val')), 'double')
        ppr = _paragraph_with(document, '탭 문단').find(w('pPr'))
        # The forward converter adds the list suffix stop (left, no leader) to list paragraphs.
        stops = [(t.get(w('val')), t.get(w('pos')), t.get(w('leader'))) for t in ppr.find(w('tabs'))]
        self.assertIn(('right', '1440', 'dot'), stops)
        self.assertTrue(all(s == ('right', '1440', 'dot') or (s[0], s[2]) == ('left', None) for s in stops), stops)
        self.assertEqual(ppr.find(w('keepNext')).get(w('val')), '1')
        self.assertEqual(ppr.find('%s/%s' % (w('pBdr'), w('bottom'))).get(w('val')), 'single')
        self.assertEqual(ppr.find('%s/%s' % (w('numPr'), w('ilvl'))).get(w('val')), '1')

        current = {'word/document.xml': _gate_document([
            ('Db1', '위첨자 본문', '', '<w:vertAlign w:val="superscript"/><w:w w:val="80"/><w:spacing w:val="21"/>'
                                    '<w:position w:val="4"/><w:bdr w:val="single" w:sz="8" w:color="FF0000"/>'
                                    '<w:u w:val="double"/>'),
            ('Db2', '탭 문단', '<w:keepNext/><w:pBdr><w:bottom w:val="single" w:sz="4" w:color="auto"/></w:pBdr>'
                              '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="1440"/></w:tabs>', '')]),
            'word/styles.xml': GATE_STYLES}
        applied = {'Db1': ['vert_align', 'char_scale', 'char_spacing', 'char_offset', 'char_border', 'underline'],
                   'Db2': ['keep_next', 'para_border', 'tabs']}
        output = reconvert_parts(data)
        self.assertEqual(format_gate(current, output, applied), [])
        # A value the output does not carry is refused.
        wrong = dict(current)
        wrong['word/document.xml'] = current['word/document.xml'].replace(b'superscript', b'subscript')
        items = format_gate(wrong, output, {'Db1': ['vert_align']})
        self.assertEqual([(i['reason'], i['format_kind']) for i in items], [('FORMAT_NOT_CONSERVED', 'vert_align')])
        missing = format_gate(current, output, {'Nope': ['bold']})
        self.assertEqual(missing[0]['reason'], 'FORMAT_NOT_CONSERVED')


class F1VerifyTabReferencesTests(unittest.TestCase):
    def test_appended_and_real_headers_are_sound(self):
        from hwp_docx_ai.hwpx_rt_fmtgate import verify_tab_references
        app = TemplateHeaderAppender(template_header())
        ident = app.ensure_para_pr('7', {'tab_pr': [(1440, 'right', 'dot')]})
        app.ensure_char_pr('0', {'vert_align': 'subscript'})
        self.assertEqual(verify_tab_references(None, {'Contents/header.xml': app.root}), [])
        entry(app, 'paraProperties', ident).set('tabPrIDRef', '42')
        both = entry(app, 'charProperties', '0')
        both.append(etree.Element(hh('supscript'))); both.append(etree.Element(hh('subscript')))
        issues = verify_tab_references(None, {'Contents/header.xml': app.root})
        self.assertTrue(any('tabPrIDRef=42' in i for i in issues), issues)
        self.assertTrue(any('both supscript and subscript' in i for i in issues), issues)


if __name__ == '__main__':
    unittest.main()
