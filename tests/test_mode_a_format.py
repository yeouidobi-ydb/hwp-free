"""Stage F1: Mode A (DOCX -> new HWPX) character and paragraph formatting symmetry.

StylePool is built directly from effective w:rPr / w:pPr elements (the form
docx_source hands it), so these tests do not depend on docx_source or
hwpx_writer. The round-trip test packages the pool's header with a minimal
section and reads it back with the forward converter.
"""
from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section
from hwp_docx_ai.hwpx_write_styles import StylePool
from hwp_docx_ai.verify_hwpx import verify_hwpx
from hwp_docx_ai.converter_hwpx import convert_to_docx

HH = 'http://www.hancom.co.kr/hwpml/2011/head'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HC = 'http://www.hancom.co.kr/hwpml/2011/core'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
SLOTS = ('hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user')


def hh(n): return '{%s}%s' % (HH, n)
def hp(n): return '{%s}%s' % (HP, n)
def hc(n): return '{%s}%s' % (HC, n)
def w(n): return '{%s}%s' % (W, n)


def props(xml, tag='rPr'):
    """An ElementTree w:rPr / w:pPr built from inner XML."""
    return ET.fromstring('<w:%s xmlns:w="%s">%s</w:%s>' % (tag, W, xml, tag))


def char(pool, ident):
    return next(x for x in pool._pool('charProperties') if x.get('id') == ident)


def para(pool, ident):
    return next(x for x in pool._pool('paraProperties') if x.get('id') == ident)


def pool_entry(pool, name, ident):
    return next(x for x in pool._pool(name) if x.get('id') == ident)


class CharFormattingTests(unittest.TestCase):
    def setUp(self):
        self.doc = {'sections': []}
        self.pool = StylePool(self.doc)

    def test_inputs_without_new_properties_are_unchanged(self):
        base = '<w:rFonts w:ascii="Arial" w:eastAsia="Arial"/><w:sz w:val="20"/><w:u w:val="single"/>'
        plain = self.pool.char_id(props(base))
        # Forward-made DOCX writes off toggles and baseline values explicitly.
        noisy = self.pool.char_id(props(base + '<w:strike w:val="0"/><w:dstrike w:val="0"/>'
                                         '<w:vertAlign w:val="baseline"/><w:highlight w:val="none"/>'
                                         '<w:shd w:val="clear" w:fill="auto"/><w:bdr w:val="nil"/>'))
        self.assertEqual(noisy, plain)
        node = char(self.pool, plain)
        self.assertEqual(node.find(hh('underline')).get('shape'), 'SOLID')
        self.assertEqual(node.find(hh('strikeout')).get('shape'), 'NONE')
        self.assertEqual(node.get('shadeColor'), 'none')
        self.assertEqual(node.get('borderFillIDRef'), '1')
        self.assertIsNone(node.find(hh('supscript')))
        self.assertEqual(len(self.pool._pool('borderFills')), 1)
        self.assertEqual(len(self.pool._pool('tabProperties')), 1)

    def test_strike_and_dstrike(self):
        for xml in ('<w:strike/>', '<w:dstrike w:val="1"/>'):
            with self.subTest(xml=xml):
                node = char(self.pool, self.pool.char_id(props('<w:color w:val="C00000"/>' + xml)))
                strike = node.find(hh('strikeout'))
                self.assertEqual((strike.get('shape'), strike.get('color')), ('CONTINUOUS', '#C00000'))

    def test_vert_align_flags_follow_schema_order(self):
        for value, flag in (('superscript', 'supscript'), ('subscript', 'subscript')):
            with self.subTest(value=value):
                node = char(self.pool, self.pool.char_id(props('<w:b/><w:vertAlign w:val="%s"/>' % value)))
                names = [c.tag.rsplit('}', 1)[1] for c in node]
                self.assertEqual(names[-1], flag)
                self.assertLess(names.index('bold'), names.index('underline'))

    def test_underline_shapes(self):
        for value, shape in (('double', 'DOUBLE'), ('dotted', 'DOT'), ('wave', 'WAVE'), ('thick', 'SOLID'),
                             ('dotDotDash', 'DASH_DOT_DOT')):
            with self.subTest(value=value):
                node = char(self.pool, self.pool.char_id(props('<w:u w:val="%s"/>' % value)))
                line = node.find(hh('underline'))
                self.assertEqual((line.get('type'), line.get('shape')), ('BOTTOM', shape))

    def test_highlight_and_shading(self):
        node = char(self.pool, self.pool.char_id(props('<w:highlight w:val="yellow"/>'
                                                       '<w:shd w:val="clear" w:fill="00FF00"/>')))
        self.assertEqual(node.get('shadeColor'), '#FFFF00')     # highlight is drawn over shading
        node = char(self.pool, self.pool.char_id(props('<w:shd w:val="clear" w:fill="d9d9d9"/>')))
        self.assertEqual(node.get('shadeColor'), '#D9D9D9')
        node = char(self.pool, self.pool.char_id(props('<w:shd w:val="pct25" w:color="000000" w:fill="FFFFFF"/>')))
        self.assertEqual(node.get('shadeColor'), '#BFBFBF')
        self.assertTrue(any(d.get('pattern') == 'pct25' for d in self.doc['diagnostics']))

    def test_position_to_offset(self):
        node = char(self.pool, self.pool.char_id(props('<w:sz w:val="20"/><w:position w:val="4"/>')))
        self.assertEqual({node.find(hh('offset')).get(s) for s in SLOTS}, {'20'})
        node = char(self.pool, self.pool.char_id(props('<w:sz w:val="20"/><w:position w:val="-60"/>')))
        self.assertEqual({node.find(hh('offset')).get(s) for s in SLOTS}, {'-100'})
        self.assertTrue(any(d.get('feature') == 'position' for d in self.doc['diagnostics']))

    def test_character_border(self):
        node = char(self.pool, self.pool.char_id(props('<w:bdr w:val="single" w:sz="8" w:space="0" w:color="FF0000"/>')))
        fill = pool_entry(self.pool, 'borderFills', node.get('borderFillIDRef'))
        for side in ('leftBorder', 'rightBorder', 'topBorder', 'bottomBorder'):
            self.assertEqual((fill.find(hh(side)).get('type'), fill.find(hh(side)).get('width'),
                              fill.find(hh(side)).get('color')), ('SOLID', '0.4 mm', '#FF0000'))
        self.assertIsNone(fill.find(hc('fillBrush')))


class TabTests(unittest.TestCase):
    def setUp(self):
        self.doc = {'sections': []}
        self.pool = StylePool(self.doc)

    def test_tab_pr_switch_branches(self):
        ident = self.pool.para_id(props('<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/>'
                                        '<w:tab w:val="decimal" w:pos="4320"/><w:tab w:val="clear" w:pos="720"/>'
                                        '</w:tabs>', 'pPr'))
        tab = pool_entry(self.pool, 'tabProperties', para(self.pool, ident).get('tabPrIDRef'))
        self.assertEqual(tab.get('id'), '1')
        case = tab.find('%s/%s' % (hp('switch'), hp('case')))
        default = tab.find('%s/%s' % (hp('switch'), hp('default')))
        self.assertTrue(case.get(hp('required-namespace')).endswith('/HwpUnitChar'))
        self.assertEqual([(t.get('pos'), t.get('type'), t.get('leader'), t.get('unit')) for t in case],
                         [('21600', 'DECIMAL', 'NONE', 'HWPUNIT'), ('45000', 'RIGHT', 'DOT', 'HWPUNIT')])
        self.assertEqual([(t.get('pos'), t.get('unit')) for t in default], [('43200', None), ('90000', None)])
        self.assertEqual(self.pool._pool('tabProperties').get('itemCnt'), '2')
        again = self.pool.para_id(props('<w:jc w:val="center"/><w:tabs><w:tab w:val="decimal" w:pos="4320"/>'
                                        '<w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>', 'pPr'))
        self.assertEqual(para(self.pool, again).get('tabPrIDRef'), '1')

    def test_clear_only_and_unrepresentable(self):
        ident = self.pool.para_id(props('<w:tabs><w:tab w:val="clear" w:pos="720"/></w:tabs>', 'pPr'))
        self.assertEqual(para(self.pool, ident).get('tabPrIDRef'), '0')
        self.assertEqual(ident, self.pool.para_id(props('', 'pPr')))
        ident = self.pool.para_id(props('<w:tabs><w:tab w:val="bar" w:pos="1440"/>'
                                        '<w:tab w:val="left" w:pos="2880"/></w:tabs>', 'pPr'))
        tab = pool_entry(self.pool, 'tabProperties', para(self.pool, ident).get('tabPrIDRef'))
        self.assertEqual([t.get('pos') for t in tab.find('%s/%s' % (hp('switch'), hp('case')))], ['14400'])
        self.assertTrue(any(d.get('feature') == 'tab_stop' for d in self.doc['diagnostics']))


def _section(paragraphs):
    root = ET.fromstring(minimal_section())
    for index, (para_id, char_id, text) in enumerate(paragraphs, 1):
        p = ET.SubElement(root, hp('p'), id=str(index), paraPrIDRef=para_id, styleIDRef='0', pageBreak='0',
                          columnBreak='0', merged='0')
        run = ET.SubElement(p, hp('run'), charPrIDRef=char_id)
        ET.SubElement(run, hp('t')).text = text
    return ET.tostring(root, encoding='utf-8', xml_declaration=True)


def _run_props(run, style_root):
    found = {}
    rpr = run.find(w('rPr'))
    ref = rpr.find(w('rStyle')) if rpr is not None else None
    if ref is not None:
        style = next((s for s in style_root.findall(w('style')) if s.get(w('styleId')) == ref.get(w('val'))), None)
        if style is not None and style.find(w('rPr')) is not None:
            found.update({c.tag.rsplit('}', 1)[1]: c for c in style.find(w('rPr'))})
    if rpr is not None:
        found.update({c.tag.rsplit('}', 1)[1]: c for c in rpr if c.tag != w('rStyle')})
    return found


def _paragraph_with(document, text):
    return next(p for p in document.iter(w('p')) if text in ''.join(t.text or '' for t in p.iter(w('t'))))


class ForwardRoundTripTests(unittest.TestCase):
    """Mode A header -> HWPX package -> forward converter: the Word properties come back."""

    def test_round_trip(self):
        pool = StylePool({'sections': []})
        fancy = pool.char_id(props('<w:sz w:val="20"/><w:strike/><w:vertAlign w:val="superscript"/>'
                                   '<w:u w:val="double"/><w:shd w:val="clear" w:fill="FFFF00"/>'
                                   '<w:position w:val="4"/><w:bdr w:val="single" w:sz="8" w:color="FF0000"/>'))
        tabbed = pool.para_id(props('<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>', 'pPr'))
        package = HWPXPackage()
        package.register_section(_section([('0', fancy, '서식 본문'), (tabbed, '0', '탭 문단')]), index=0)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'mode_a_f1.hwpx'
            path.write_bytes(package.to_bytes(header=pool.header(1)))
            result = verify_hwpx(path)
            self.assertTrue(result['ok'], result['issues'])
            docx = Path(tmp) / 'mode_a_f1.docx'
            convert_to_docx(path, docx)
            with ZipFile(docx) as z:
                document = ET.fromstring(z.read('word/document.xml'))
                style_root = ET.fromstring(z.read('word/styles.xml'))
        run = next(r for r in _paragraph_with(document, '서식').iter(w('r')) if r.find(w('t')) is not None)
        found = _run_props(run, style_root)
        self.assertEqual(found['strike'].get(w('val')), '1')
        self.assertEqual(found['vertAlign'].get(w('val')), 'superscript')
        self.assertEqual(found['u'].get(w('val')), 'double')
        self.assertEqual(found['shd'].get(w('fill')), 'FFFF00')
        self.assertEqual(found['position'].get(w('val')), '4')
        self.assertEqual((found['bdr'].get(w('val')), found['bdr'].get(w('color'))), ('single', 'FF0000'))
        tabs = _paragraph_with(document, '탭 문단').find('%s/%s' % (w('pPr'), w('tabs')))
        self.assertEqual([(t.get(w('val')), t.get(w('pos')), t.get(w('leader'))) for t in tabs],
                         [('right', '9000', 'dot')])


if __name__ == '__main__':
    unittest.main()
