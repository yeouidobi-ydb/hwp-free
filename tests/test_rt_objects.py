"""Stage D helpers: inserted pictures and tables, and Word relationship types."""
from __future__ import annotations

import struct
import sys
import tempfile
import unittest
import zlib
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_STORED, ZipFile

from lxml import etree as LX

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai import hwpx_writer as HW
from hwp_docx_ai.hwpx_align import convert_output
from hwp_docx_ai.hwpx_package import HWPXPackage, _header, minimal_section
from hwp_docx_ai.hwpx_roundtrip import _parse
from hwp_docx_ai.hwpx_rt_objects import (
    InsertionRefused, STANDARD_WORD_RELATIONSHIP_TYPES, TemplateResources, audit_word_relationships,
    build_inserted_picture_run, build_inserted_table_para, classify_word_relationship,
    picture_from_word_drawing)
from hwp_docx_ai.verify_hwpx import verify_hwpx

try:
    import PIL.Image as PILImage
except ImportError:   # pragma: no cover - Pillow is optional
    PILImage = None

HH = 'http://www.hancom.co.kr/hwpml/2011/head'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HC = 'http://www.hancom.co.kr/hwpml/2011/core'
HS = 'http://www.hancom.co.kr/hwpml/2011/section'
OPF = 'http://www.idpf.org/2007/opf/'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
SECTION = 'Contents/section0.xml'


def hh(name): return '{%s}%s' % (HH, name)
def hp(name): return '{%s}%s' % (HP, name)
def w(name): return '{%s}%s' % (W, name)


def png(width=2, height=1, rgb=(200, 30, 30)):
    """A valid RGB PNG built without Pillow."""
    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data) & 0xffffffff)
    raw = b''.join(b'\x00' + bytes(rgb) * width for _ in range(height))
    return (b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0)) +
            chunk(b'IDAT', zlib.compress(raw)) + chunk(b'IEND', b''))


def rich_header():
    """A template header whose pools already hold several non-zero entries."""
    root = LX.fromstring(_header(1))
    refs = root.find(hh('refList'))
    for group in refs.find(hh('fontfaces')):
        font = LX.SubElement(group, hh('font'), id='1', face='함초롬돋움', type='TTF', isEmbedded='0')
        LX.SubElement(font, hh('typeInfo'), familyType='FCAT_GOTHIC', weight='6', proportion='0', contrast='0',
                      strokeVariation='1', armStyle='1', letterform='1', midline='1', xHeight='1')
        group.set('fontCnt', str(len(group)))
    borders = refs.find(hh('borderFills'))
    for ident, kind in (('2', 'SOLID'), ('3', 'DASH')):
        entry = LX.fromstring(LX.tostring(borders[0])); entry.set('id', ident)
        for side in ('leftBorder', 'rightBorder', 'topBorder', 'bottomBorder'):
            entry.find(hh(side)).set('type', kind); entry.find(hh(side)).set('width', '0.12 mm')
        borders.append(entry)
    borders.set('itemCnt', str(len(borders)))
    chars = refs.find(hh('charProperties'))
    for ident, height in (('1', '1200'), ('2', '900')):
        entry = LX.fromstring(LX.tostring(chars[0])); entry.set('id', ident); entry.set('height', height)
        entry.set('borderFillIDRef', '2')
        for slot in ('hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user'):
            entry.find(hh('fontRef')).set(slot, '1')
        chars.append(entry)
    chars.set('itemCnt', str(len(chars)))
    tabs = refs.find(hh('tabProperties'))
    LX.SubElement(tabs, hh('tabPr'), id='1', autoTabLeft='1', autoTabRight='0'); tabs.set('itemCnt', '2')
    paras = refs.find(hh('paraProperties'))
    for ident, align in (('1', 'CENTER'), ('2', 'RIGHT')):
        entry = LX.fromstring(LX.tostring(paras[0])); entry.set('id', ident); entry.set('tabPrIDRef', '1')
        entry.find(hh('align')).set('horizontal', align)
        paras.append(entry)
    paras.set('itemCnt', str(len(paras)))
    styles = refs.find(hh('styles'))
    style = LX.fromstring(LX.tostring(styles[0])); style.set('id', '1'); style.set('name', '개요 1')
    style.set('paraPrIDRef', '1'); style.set('charPrIDRef', '1'); styles.append(style)
    styles.set('itemCnt', str(len(styles)))
    return LX.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def existing_picture(data):
    """An hp:pic written by docx-to-hwpx, as a template already holds it."""
    writer = HW._Writer({'sections': [], 'media': {'m': data}, 'diagnostics': []})
    import xml.etree.ElementTree as ET
    run = ET.Element('{%s}run' % HP, charPrIDRef='1')
    writer._image(run, {'kind': 'image', 'part': 'm', 'width': 635000, 'height': 635000, 'anchored': False})
    pic = run.find('{%s}pic' % HP); pic.set('id', '500'); pic.set('instid', '500')
    return LX.fromstring(ET.tostring(run))


def make_template(extra_bindata=()):
    package = HWPXPackage()
    package.register_bindata('image1', 'image1.png', 'image/png', png(1, 1))
    for item_id, filename in extra_bindata:
        package.register_bindata(item_id, filename, 'image/png', png(1, 2))
    section = LX.fromstring(minimal_section())
    for ident, text in ((7, '첫 문단'), (8, '둘째 문단')):
        p = LX.SubElement(section, hp('p'), id=str(ident), paraPrIDRef='1', styleIDRef='1', pageBreak='0',
                          columnBreak='0', merged='0')
        LX.SubElement(LX.SubElement(p, hp('run'), charPrIDRef='1'), hp('t')).text = text
    p = LX.SubElement(section, hp('p'), id='9', paraPrIDRef='0', styleIDRef='0', pageBreak='0', columnBreak='0', merged='0')
    p.append(existing_picture(png(1, 1)))
    # One existing 1x1 table whose cell can receive a nested table.
    p = LX.SubElement(section, hp('p'), id='10', paraPrIDRef='0', styleIDRef='0', pageBreak='0', columnBreak='0', merged='0')
    run = LX.SubElement(p, hp('run'), charPrIDRef='0')
    tbl = LX.SubElement(run, hp('tbl'), id='900', zOrder='0', numberingType='TABLE', textWrap='TOP_AND_BOTTOM',
                        textFlow='BOTH_SIDES', lock='0', dropcapstyle='None', pageBreak='CELL', repeatHeader='0',
                        rowCnt='1', colCnt='1', cellSpacing='0', borderFillIDRef='2', noAdjust='0')
    LX.SubElement(tbl, hp('sz'), width='20000', widthRelTo='ABSOLUTE', height='1000', heightRelTo='ABSOLUTE', protect='0')
    LX.SubElement(tbl, hp('pos'), treatAsChar='1', affectLSpacing='0', flowWithText='1', allowOverlap='0',
                  holdAnchorAndSO='0', vertRelTo='PARA', horzRelTo='COLUMN', vertAlign='TOP', horzAlign='LEFT',
                  vertOffset='0', horzOffset='0')
    LX.SubElement(tbl, hp('outMargin'), left='0', right='0', top='0', bottom='0')
    LX.SubElement(tbl, hp('inMargin'), left='0', right='0', top='0', bottom='0')
    tc = LX.SubElement(LX.SubElement(tbl, hp('tr')), hp('tc'), name='', header='0', hasMargin='0', protect='0',
                       editable='0', dirty='0', borderFillIDRef='2')
    sub = LX.SubElement(tc, hp('subList'), id='', textDirection='HORIZONTAL', lineWrap='BREAK', vertAlign='TOP',
                        linkListIDRef='0', linkListNextIDRef='0', textWidth='0', textHeight='0', hasTextRef='0', hasNumRef='0')
    cp = LX.SubElement(sub, hp('p'), id='11', paraPrIDRef='0', styleIDRef='0', pageBreak='0', columnBreak='0', merged='0')
    LX.SubElement(LX.SubElement(cp, hp('run'), charPrIDRef='2'), hp('t')).text = '셀'
    LX.SubElement(tc, hp('cellAddr'), colAddr='0', rowAddr='0')
    LX.SubElement(tc, hp('cellSpan'), colSpan='1', rowSpan='1')
    LX.SubElement(tc, hp('cellSz'), width='20000', height='1000')
    LX.SubElement(tc, hp('cellMargin'), left='0', right='0', top='0', bottom='0')
    package.register_section(LX.tostring(section, encoding='UTF-8', xml_declaration=True), index=0)
    return package.to_bytes(header=rich_header())


def header_entries(header_bytes):
    root = LX.fromstring(header_bytes)
    out = {}
    for pool in root.find(hh('refList')):
        if pool.tag == hh('fontfaces'):
            for group in pool:
                for font in group:
                    out[('font', group.get('lang'), font.get('id'))] = LX.tostring(font, method='c14n')
        else:
            for entry in pool:
                out[(LX.QName(entry).localname, entry.get('id'))] = LX.tostring(entry, method='c14n')
    return out


def w_table(xml):
    return LX.fromstring('<w:tbl xmlns:w="%s">%s</w:tbl>' % (W, xml))


GRID2 = '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/></w:tblGrid>'
TABLE = ('<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:color="FF0000"/><w:bottom w:val="double" w:sz="4"/>'
         '<w:left w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>' + GRID2 +
         '<w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="D9E2F3"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
         '<w:r><w:rPr><w:b/><w:rFonts w:eastAsia="맑은 고딕" w:ascii="Calibri"/><w:sz w:val="28"/></w:rPr><w:t>항목</w:t></w:r></w:p></w:tc>'
         '<w:tc><w:p><w:r><w:t>내용 [새표]</w:t></w:r></w:p></w:tc></w:tr>'
         '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:rPr><w:i/><w:color w:val="1F4E79"/></w:rPr>'
         '<w:t>합친 셀</w:t></w:r></w:p></w:tc></w:tr>')


def drawing(holder_xml):
    return LX.fromstring(
        '<w:drawing xmlns:w="%s" xmlns:wp="%s" xmlns:a="%s" xmlns:pic="%s" xmlns:r="%s">%s</w:drawing>'
        % (W, WP, A, PIC, R, holder_xml))


def holder(kind='inline', attrs='', inner='', crop=''):
    graphic = ('<a:graphic><a:graphicData uri="%s"><pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/>%s'
               '<a:stretch><a:fillRect/></a:stretch></pic:blipFill></pic:pic></a:graphicData></a:graphic>' % (PIC, crop))
    return ('<wp:%s %s>%s<wp:extent cx="1828800" cy="914400"/><wp:docPr id="77" name="Picture 77"/>%s</wp:%s>'
            % (kind, attrs, inner, graphic, kind))


class TemplateCase(unittest.TestCase):
    def setUp(self):
        self.raw = make_template()
        self.res = TemplateResources(self.raw)
        with ZipFile(BytesIO(self.raw)) as z:
            self.section = _parse(z.read(SECTION))
            self.before = header_entries(z.read('Contents/header.xml'))

    def insert_after(self, ident, node):
        target = next(p for p in self.section.iter(hp('p')) if p.get('id') == str(ident))
        target.addnext(node)

    def paragraph(self, *runs):
        p = LX.Element(hp('p'), id=str(self.res.next_paragraph_id()), paraPrIDRef='0', styleIDRef='0',
                       pageBreak='0', columnBreak='0', merged='0')
        for run in runs: p.append(run)
        return p

    def publish(self):
        data = self.res.to_bytes({SECTION: self.section})
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'out.hwpx'
            path.write_bytes(data)
            report = verify_hwpx(path)
        self.assertTrue(report['ok'], report.get('issues'))
        with ZipFile(BytesIO(data)) as z:
            first = z.infolist()[0]
            self.assertEqual((first.filename, first.compress_type), ('mimetype', ZIP_STORED))
            after = header_entries(z.read('Contents/header.xml'))
            names = set(z.namelist())
        for key, value in self.before.items():
            self.assertEqual(after.get(key), value, 'existing header entry changed: %r' % (key,))
        return data, after, names

    def forward(self, data):
        return convert_output(data, _parse)


class PictureTests(TemplateCase):
    def test_inline_png_is_registered_without_collision_and_converts(self):
        run = build_inserted_picture_run(self.res, png(3, 2), 'image/png', 1828800, 914400, char_pr_id='1')
        pic = run.find(hp('pic'))
        self.assertGreater(int(pic.get('id')), 900)   # above the template's table and picture ids
        self.assertEqual(pic.get('id'), pic.get('instid'))
        self.assertEqual(pic.find(hp('curSz')).attrib, {'width': '14400', 'height': '7200'})
        ref = pic.find('{%s}img' % HC).get('binaryItemIDRef')
        self.assertNotEqual(ref, 'image1')
        self.insert_after(8, self.paragraph(run))
        data, _, names = self.publish()
        self.assertIn('BinData/%s.png' % ref, names)
        with ZipFile(BytesIO(data)) as z:
            items = {i.get('id'): i for i in LX.fromstring(z.read('Contents/content.hpf')).iter('{%s}item' % OPF)}
            self.assertEqual(items[ref].get('href'), 'BinData/%s.png' % ref)
            self.assertEqual(items[ref].get('isEmbeded'), '1')
            self.assertEqual(z.read('BinData/%s.png' % ref), png(3, 2))
        doc = self.forward(data)
        self.assertEqual(len(doc.findall('.//{%s}blip' % A)), 2)

    def test_allocation_skips_case_variants_and_reuses_identical_bytes(self):
        res = TemplateResources(make_template(extra_bindata=(('IMAGE2', 'other.png'), ('pic3', 'image3.PNG'))))
        first = build_inserted_picture_run(res, png(5, 5), 'image/png', 9525 * 10, 9525 * 10, char_pr_id='0')
        second = build_inserted_picture_run(res, png(5, 5), None, 9525 * 20, 9525 * 20, char_pr_id='0')
        refs = [r.find(hp('pic')).find('{%s}img' % HC).get('binaryItemIDRef') for r in (first, second)]
        self.assertEqual(refs, ['image4', 'image4'])
        self.assertEqual(list(res.new_parts), ['BinData/image4.png'])
        self.assertNotEqual(first.find(hp('pic')).get('id'), second.find(hp('pic')).get('id'))

    def test_anchored_picture_keeps_floating_layout(self):
        anchor = drawing(holder('anchor', 'distT="0" distB="0" distL="114300" distR="114300" simplePos="0" '
                                'relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"',
                                '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>127000</wp:posOffset>'
                                '</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>254000</wp:posOffset>'
                                '</wp:positionV>', '').replace('<wp:docPr', '<wp:wrapSquare wrapText="bothSides"/><wp:docPr'))
        run = build_inserted_picture_run(self.res, png(), 'image/png', char_pr_id='1', holder=anchor[0])
        pic = run.find(hp('pic'))
        self.assertEqual(pic.get('textWrap'), 'SQUARE')
        pos = pic.find(hp('pos'))
        self.assertEqual((pos.get('treatAsChar'), pos.get('horzOffset'), pos.get('vertOffset')), ('0', '1000', '2000'))
        self.insert_after(7, self.paragraph(run))
        self.publish()

        # A full turn must not trigger the floating-to-inline fallback.
        shape = LX.SubElement(anchor.find('.//{%s}pic' % PIC), '{%s}spPr' % PIC)
        LX.SubElement(shape, '{%s}xfrm' % A, rot='21600000', flipH='false')
        res = TemplateResources(self.raw)
        run = build_inserted_picture_run(res, png(), 'image/png', char_pr_id='1', holder=anchor[0])
        self.assertEqual(run.find(hp('pic')).find(hp('pos')).get('treatAsChar'), '0')
        self.assertFalse(any(w.get('feature') in ('image_transform', 'floating_image_layout') for w in res.diagnostics))

    def test_unsupported_anchor_falls_back_inline_with_diagnostic(self):
        anchor = drawing(holder('anchor', 'simplePos="1" behindDoc="0"', '<wp:simplePos x="0" y="0"/>'))
        run = build_inserted_picture_run(self.res, png(), 'image/png', char_pr_id='1', holder=anchor[0])
        self.assertEqual(run.find(hp('pic')).find(hp('pos')).get('treatAsChar'), '1')
        self.assertEqual(self.res.diagnostics[-1]['fallback'], 'inline')

    def test_inserted_picture_crop_percentages(self):
        def geometry(attrs):
            inline = drawing(holder(crop=f'<a:srcRect {attrs}/>'))
            run = build_inserted_picture_run(self.res, png(), 'image/png', char_pr_id='1', holder=inline[0])
            pic = run.find(hp('pic'))
            return tuple(dict(pic.find(hp(k)).attrib) for k in ('imgDim', 'imgClip'))

        half = geometry('l="50000"')
        self.assertEqual((half[0]['dimwidth'], half[1]['left']), ('28800', '14400'))
        for percent, integer in [('l="50%"', 'l="50000"'), ('t="12.5%"', 't="12500"'),
                                 ('r="33.33300%" b="2.5%"', 'r="33333" b="2500"'), ('l="0%"', '')]:
            with self.subTest(percent=percent):
                self.assertEqual(geometry(percent), geometry(integer))
        for attrs in ('l="-1%"', 'l="-1000"', 'l="25%" r="75%"', 'l="25000" r="75000"',
                      't="100%"', 'b="0.0001%"', 't="50%%"'):
            with self.subTest(attrs=attrs), self.assertRaises(InsertionRefused) as caught:
                geometry(attrs)
            self.assertEqual(caught.exception.reason, 'PICTURE_GEOMETRY_INVALID')

    def test_crop_and_alt_text(self):
        inline = drawing(holder(crop='<a:srcRect l="10000" r="10000" t="0" b="50000"/>'))
        run = build_inserted_picture_run(self.res, png(), 'image/png', char_pr_id='1', holder=inline[0], alt='회사 로고')
        pic = run.find(hp('pic'))
        clip, dim = pic.find(hp('imgClip')).attrib, pic.find(hp('imgDim')).attrib
        self.assertEqual((dim['dimwidth'], dim['dimheight']), ('18000', '14400'))
        self.assertEqual((clip['left'], clip['right'], clip['top'], clip['bottom']), ('1800', '16200', '0', '7200'))
        self.assertEqual(pic.find(hp('shapeComment')).text, '회사 로고')
        self.insert_after(7, self.paragraph(run))
        data, _, _ = self.publish()
        self.forward(data)

    def test_picture_from_word_drawing_reads_the_media_part(self):
        parts = {'word/_rels/document.xml.rels': (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rIdImg" Type="%s/image" Target="media/image9.png"/></Relationships>' % R).encode(),
            'word/document.xml': b'<w:document xmlns:w="%s"/>' % W.encode(), 'word/media/image9.png': png(4, 4)}
        data, mime, found = picture_from_word_drawing(drawing(holder()), parts)
        self.assertEqual((data, mime, LX.QName(found).localname), (png(4, 4), 'image/png', 'inline'))
        run = build_inserted_picture_run(self.res, data, mime, char_pr_id='0', holder=found)
        self.assertEqual(run.find(hp('pic')).find(hp('curSz')).get('width'), '14400')

    @unittest.skipIf(PILImage is None, 'Pillow is not installed')
    def test_gif_becomes_png_and_jpeg_is_kept(self):
        out = BytesIO(); PILImage.new('P', (3, 3)).save(out, format='GIF')
        run = build_inserted_picture_run(self.res, out.getvalue(), 'image/gif', 95250, 95250, char_pr_id='0')
        ref = run.find(hp('pic')).find('{%s}img' % HC).get('binaryItemIDRef')
        self.assertTrue(self.res.new_parts['BinData/%s.png' % ref].startswith(b'\x89PNG'))
        out = BytesIO(); PILImage.new('RGB', (3, 3), 'blue').save(out, format='JPEG')
        run2 = build_inserted_picture_run(self.res, out.getvalue(), 'image/jpeg', 95250, 95250, char_pr_id='0')
        ref2 = run2.find(hp('pic')).find('{%s}img' % HC).get('binaryItemIDRef')
        self.assertEqual(self.res.new_parts['BinData/%s.jpg' % ref2], out.getvalue())
        self.insert_after(7, self.paragraph(run, run2))
        self.publish()

    def test_refusals(self):
        with self.assertRaises(InsertionRefused) as caught:
            build_inserted_picture_run(self.res, b'not a picture', 'image/png', 100, 100, char_pr_id='0')
        self.assertEqual(caught.exception.reason, 'PICTURE_FORMAT_UNSUPPORTED')
        with self.assertRaises(InsertionRefused):
            build_inserted_picture_run(self.res, png(), 'image/jpeg', 100, 100, char_pr_id='0')
        with self.assertRaises(InsertionRefused) as caught:
            build_inserted_picture_run(self.res, png(), 'image/png', 0, 100, char_pr_id='0')
        self.assertEqual(caught.exception.reason, 'PICTURE_GEOMETRY_INVALID')
        with self.assertRaises(ValueError):
            build_inserted_picture_run(self.res, png(), 'image/png', 9525, 9525, char_pr_id='99')
        self.assertEqual(self.res.new_parts, {})


class TableTests(TemplateCase):
    def test_body_table_appends_header_entries_and_converts(self):
        para = build_inserted_table_para(self.res, w_table(TABLE))
        tbl = para.find(hp('run')).find(hp('tbl'))
        self.assertEqual((tbl.get('rowCnt'), tbl.get('colCnt')), ('2', '2'))
        self.assertGreater(int(tbl.get('id')), 900)
        self.assertTrue(all(int(p.get('id')) > 11 for p in para.iter(hp('p'))))
        self.assertEqual(len({p.get('id') for p in para.iter(hp('p'))}), 4)
        self.insert_after(8, para)
        data, after, _ = self.publish()
        added = set(after) - set(self.before)
        self.assertTrue(any(k[0] == 'charPr' for k in added) and any(k[0] == 'borderFill' for k in added))
        self.assertIn(('font', 'HANGUL', '2'), added)          # 맑은 고딕 appended after the template's fonts
        header = LX.fromstring(dict(after)[('font', 'HANGUL', '2')])
        self.assertEqual(header.get('face'), '맑은 고딕')
        with ZipFile(BytesIO(data)) as z:
            head = LX.fromstring(z.read('Contents/header.xml'))
        for pool in head.find(hh('refList')):
            if pool.get('itemCnt') is not None:
                self.assertEqual(pool.get('itemCnt'), str(len(pool)))
        bold = [c for c in head.iter(hh('charPr')) if c.find(hh('bold')) is not None]
        self.assertTrue(bold and bold[0].find(hh('fontRef')).get('hangul') == '2')
        doc = self.forward(data)
        tables = doc.findall('.//' + w('tbl'))
        self.assertEqual(len(tables), 2)
        texts = [''.join(t.text or '' for t in tc.iter(w('t'))) for tc in tables[0].iter(w('tc'))]
        self.assertEqual(texts, ['항목', '내용 [새표]', '합친 셀'])
        self.assertEqual(tables[0].findall(w('tr'))[1].find(w('tc')).find(w('tcPr')).find(w('gridSpan')).get(w('val')), '2')

    def test_given_neighbour_formatting_and_dedupe(self):
        para = build_inserted_table_para(self.res, w_table(TABLE), para_pr_id='1', char_pr_id='1', style_id='1')
        self.assertEqual((para.get('paraPrIDRef'), para.get('styleIDRef')), ('1', '1'))
        self.assertEqual(para.find(hp('run')).get('charPrIDRef'), '1')
        counts = {pool.tag: len(pool) for pool in self.res.refs}
        again = build_inserted_table_para(self.res, w_table(TABLE), para_pr_id='1', char_pr_id='1', style_id='1')
        self.assertEqual(counts, {pool.tag: len(pool) for pool in self.res.refs})
        self.assertNotEqual(para.find('.//' + hp('tbl')).get('id'), again.find('.//' + hp('tbl')).get('id'))
        self.insert_after(7, para); self.insert_after(8, again)
        self.publish()
        with self.assertRaises(ValueError):
            build_inserted_table_para(self.res, w_table(TABLE), style_id='42')

    def test_table_inside_existing_cell_with_nested_table_and_picture(self):
        nested = ('<w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>안쪽</w:t></w:r></w:p>'
                  '<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>더 안쪽</w:t></w:r>'
                  '<w:r>%s</w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr>')
        parts = {'word/_rels/document.xml.rels': (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rIdImg" Type="%s/image" Target="media/image1.png"/></Relationships>' % R).encode(),
            'word/document.xml': b'<w:document xmlns:w="%s"/>' % W.encode(), 'word/media/image1.png': png(6, 6)}
        pic = LX.tostring(drawing(holder())).decode()
        table = LX.fromstring(('<w:tbl xmlns:w="%s" xmlns:wp="%s" xmlns:a="%s" xmlns:pic="%s" xmlns:r="%s">' % (W, WP, A, PIC, R))
                              + nested % pic + '</w:tbl>')
        para = build_inserted_table_para(self.res, table, docx_parts=parts, in_cell=True)
        refs = [img.get('binaryItemIDRef') for img in para.iter('{%s}img' % HC)]
        self.assertEqual(len(refs), 1)
        self.assertIn('BinData/%s.png' % refs[0], self.res.new_parts)
        cell = next(p for p in self.section.iter(hp('p')) if p.get('id') == '11')
        cell.addnext(para)
        data, _, _ = self.publish()
        doc = self.forward(data)
        self.assertIn('더 안쪽', ''.join(t.text or '' for t in doc.iter(w('t'))))
        self.assertEqual(len(doc.findall('.//{%s}blip' % A)), 2)

    def test_word_styles_and_numbering_resolve(self):
        styles = ('<w:styles xmlns:w="%s"><w:style w:type="table" w:styleId="Grid"><w:tblPr><w:tblBorders>'
                  '<w:top w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders></w:tblPr></w:style>'
                  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:sz w:val="22"/></w:rPr></w:style>'
                  '</w:styles>' % W).encode()
        numbering = ('<w:numbering xmlns:w="%s"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>'
                     '<w:numFmt w:val="decimal"/><w:lvlText w:val="%%1."/></w:lvl></w:abstractNum>'
                     '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>' % W).encode()
        parts = {'word/document.xml': b'<w:document xmlns:w="%s"/>' % W.encode(), 'word/styles.xml': styles,
                 'word/numbering.xml': numbering, 'word/_rels/document.xml.rels': (
                     '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                     '<Relationship Id="r1" Type="%s/styles" Target="styles.xml"/>'
                     '<Relationship Id="r2" Type="%s/numbering" Target="numbering.xml"/></Relationships>' % (R, R)).encode()}
        table = w_table('<w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>'
                        '<w:tr><w:tc><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
                        '<w:r><w:t>번호 항목</w:t></w:r></w:p></w:tc></w:tr>')
        para = build_inserted_table_para(self.res, table, docx_parts=parts)
        numbering_pool = self.res.pool('numberings')
        self.assertIsNotNone(numbering_pool)
        self.assertEqual(numbering_pool.getnext().tag, hh('paraProperties'))   # created before paraProperties
        self.insert_after(8, para)
        self.publish()

    def test_unrepresentable_table_is_refused_without_header_change(self):
        counts = {pool.tag: len(pool) for pool in self.res.refs}
        bad = w_table('<w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>'
                      '<w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>')
        with self.assertRaises(InsertionRefused) as caught:
            build_inserted_table_para(self.res, bad)
        self.assertEqual(caught.exception.reason, 'TABLE_STRUCTURE_UNSUPPORTED')
        self.assertEqual(counts, {pool.tag: len(pool) for pool in self.res.refs})
        with self.assertRaises(InsertionRefused):
            build_inserted_table_para(self.res, LX.fromstring('<w:p xmlns:w="%s"/>' % W))

    def test_rollback_keeps_shared_roots_and_foreign_changes_are_written(self):
        header, hpf = self.res.header, self.res.hpf
        build_inserted_table_para(self.res, w_table(TABLE))          # appended, then kept
        kept = len(self.res.pool('charProperties'))
        with self.assertRaises(InsertionRefused):
            build_inserted_picture_run(self.res, b'GIF89a broken', 'image/gif', 100, 100, char_pr_id='0')
        with self.assertRaises(InsertionRefused):
            build_inserted_table_para(self.res, w_table('<w:tblGrid><w:gridCol w:w="1"/></w:tblGrid><w:tr><w:tc>'
                                                         '<w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr>'))
        self.assertIs(self.res.header, header)
        self.assertIs(self.res.hpf, hpf)
        self.assertIs(self.res.refs.getparent(), header)
        self.assertEqual(len(self.res.pool('charProperties')), kept)
        # A change made by another module on the shared header is serialized.
        fresh = TemplateResources(self.raw)
        styles = fresh.pool('styles')
        styles[0].set('engName', 'Changed elsewhere')
        with ZipFile(BytesIO(fresh.to_bytes())) as z:
            self.assertIn(b'Changed elsewhere', z.read('Contents/header.xml'))


class RelationshipTests(unittest.TestCase):
    SAVED = (
        'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
        'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
        'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
        'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
        'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
        'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible',
        'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
    ) + tuple('http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + leaf for leaf in (
        'chart', 'comments', 'customXml', 'customXmlProps', 'diagramColors', 'diagramData', 'diagramLayout',
        'diagramQuickStyle', 'endnotes', 'extended-properties', 'fontTable', 'footer', 'footnotes', 'header',
        'hyperlink', 'image', 'numbering', 'officeDocument', 'package', 'settings', 'styles', 'theme', 'webSettings'))

    def test_every_type_seen_in_word_saved_cases_is_standard(self):
        # The 30 relationship types Word writes for these objects.
        self.assertEqual(len(self.SAVED), 30)
        for typ in self.SAVED:
            info = classify_word_relationship(typ)
            self.assertTrue(info.standard, typ)
            self.assertNotEqual(info.action, 'refuse', typ)
            self.assertIn(typ, STANDARD_WORD_RELATIONSHIP_TYPES)

    def test_actions_by_category(self):
        tr = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        expect = {'hyperlink': 'compare', 'header': 'compare', 'image': 'compare', 'styles': 'compare',
                  'theme': 'ignore', 'settings': 'ignore', 'customXml': 'ignore', 'comments': 'warn',
                  'chart': 'itemize', 'diagramData': 'itemize', 'package': 'itemize', 'oleObject': 'itemize'}
        for leaf, action in expect.items():
            self.assertEqual(classify_word_relationship(tr + leaf).action, action, leaf)
        strict = classify_word_relationship('http://purl.oclc.org/ooxml/officeDocument/relationships/chart')
        self.assertEqual((strict.family, strict.action), ('strict', 'itemize'))
        macro = classify_word_relationship('http://schemas.microsoft.com/office/2006/relationships/vbaProject')
        self.assertEqual((macro.standard, macro.action), (True, 'refuse'))

    def test_suffix_spoofing_and_unsafe_modes_are_refused(self):
        for typ in ('http://example.com/relationships/image', 'urn:x:hyperlink', '',
                    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/imageX'):
            info = classify_word_relationship(typ)
            self.assertEqual((info.standard, info.action), (False, 'refuse'), typ)
        tr = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        self.assertEqual(classify_word_relationship(tr + 'customXml', 'External').action, 'refuse')
        self.assertEqual(classify_word_relationship(tr + 'header', 'External').action, 'refuse')
        self.assertEqual(classify_word_relationship(tr + 'hyperlink', 'External').action, 'compare')
        self.assertEqual(classify_word_relationship(tr + 'image', 'External').action, 'itemize')

    def test_audit_groups_a_saved_package(self):
        tr = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        ms = 'http://schemas.microsoft.com/office/2011/relationships/'
        rels = {'word/document.xml': {'rId1': (tr + 'styles', 'word/styles.xml', 'Internal'),
                                      'rId2': (tr + 'comments', 'word/comments.xml', 'Internal'),
                                      'rId3': (ms + 'commentsExtended', 'word/commentsExtended.xml', 'Internal'),
                                      'rId4': (tr + 'chart', 'word/charts/chart1.xml', 'Internal'),
                                      'rId5': ('http://evil.example/rel', 'word/x.xml', 'Internal')},
                'word/charts/chart1.xml': {'rId1': (ms + 'chartStyle', 'word/charts/style1.xml', 'Internal')}}
        audit = audit_word_relationships(rels, trusted_types={tr + 'styles'})
        self.assertIn(tr + 'styles', audit['accept'])
        self.assertEqual({x['leaf'] for x in audit['warn']}, {'comments', 'commentsExtended'})
        self.assertEqual({x['leaf'] for x in audit['itemize']}, {'chart', 'chartStyle'})
        self.assertEqual([x['type'] for x in audit['refuse']], ['http://evil.example/rel'])
        self.assertIn(tr + 'comments', audit['ignore'])
        self.assertNotIn(tr + 'chart', audit['ignore'])

    def test_types_the_prepared_docx_had_stay_trusted(self):
        odd = 'http://example.com/engine-emitted'
        rels = {'word/document.xml': {'rId1': (odd, 'word/x.xml', 'Internal')}}
        self.assertEqual(audit_word_relationships(rels)['refuse'][0]['type'], odd)
        trusted = audit_word_relationships(rels, trusted_types={odd})
        self.assertEqual((trusted['refuse'], trusted['accept']), ([], {odd}))


# =========================================================================== Stage F4
from hwp_docx_ai.hwpx_rt_charts import (  # noqa: E402
    apply_modifiers, build_chart, chart_gate, prepare_chart_xml, resolve_scheme_colors, verify_chart_references)
from hwp_docx_ai.hwpx_rt_notes import (  # noqa: E402
    build_memo_runs, build_note_ctrl, explain_note_parts, insert_ctrl_at, memo_ranges, note_items,
    paragraph_length)
from hwp_docx_ai.hwpx_rt_shapes import build_textbox_run, textbox_layout  # noqa: E402

C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
WP14 = 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing'
THEME = ('<a:theme xmlns:a="%s" name="t"><a:themeElements><a:clrScheme name="c">'
         '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
         '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
         '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>'
         '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>'
         '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>'
         '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>'
         '</a:clrScheme></a:themeElements></a:theme>' % A).encode()
CHART = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         '<c:chartSpace xmlns:c="%s" xmlns:a="%s" xmlns:r="%s"><c:roundedCorners val="0"/>'
         '<c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>'
         '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>매출</c:v></c:tx>'
         '<c:spPr><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>'
         '<a:ln><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="50000"/><a:lumOff val="50000"/></a:schemeClr>'
         '</a:solidFill></a:ln></c:spPr>'
         '<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt>'
         '<c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>'
         '<c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>4.3</c:v></c:pt>'
         '<c:pt idx="1"><c:v>2.5</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>'
         '<c:axId val="1"/><c:axId val="2"/></c:barChart>'
         '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
         '<c:axPos val="b"/><c:crossAx val="2"/></c:catAx>'
         '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
         '<c:axPos val="l"/><c:crossAx val="1"/></c:valAx>'
         '</c:plotArea></c:chart><c:externalData r:id="rId3"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>'
         % (C, A, R)).encode()


def textbox_holder(kind='anchor', effect='r="19050" b="12700"', text='글상자 본문'):
    position = ('<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>127000</wp:posOffset>'
                '</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>254000</wp:posOffset></wp:positionV>'
                if kind == 'anchor' else '')
    attrs = ('distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2" behindDoc="0" '
             'locked="0" layoutInCell="1" allowOverlap="1"' if kind == 'anchor' else '')
    wrap = '<wp:wrapNone/>' if kind == 'anchor' else ''
    return LX.fromstring(
        '<wp:%s xmlns:wp="%s" xmlns:a="%s" xmlns:w="%s" xmlns:wps="%s" xmlns:wp14="%s" %s>%s'
        '<wp:extent cx="1905000" cy="635000"/><wp:effectExtent l="0" t="0" %s/>%s<wp:docPr id="5" name="Text Box 1"/>'
        '<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="%s"><wps:wsp><wps:cNvSpPr txBox="1"/>'
        '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
        '</a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill><a:ln w="6350"><a:solidFill><a:prstClr val="black"/>'
        '</a:solidFill></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>%s</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>둘째 줄</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr anchor="ctr" lIns="91440" '
        'tIns="45720" rIns="91440" bIns="45720"/></wps:wsp></a:graphicData></a:graphic>'
        '<wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>0</wp14:pctWidth></wp14:sizeRelH></wp:%s>'
        % (kind, WP, A, W, WPS, WP14, attrs, position, effect, wrap, WPS, text, kind))


def forward_parts(data):
    """Forward-convert HWPX bytes; return {part: lxml root} of the produced DOCX XML parts."""
    from hwp_docx_ai.converter_hwpx import Engine
    from hwp_docx_ai.hwpx_roundtrip import _part_bytes
    from hwp_docx_ai.hwpx_xml import Source
    from hwp_docx_ai.resource_guard import guarded_conversion

    @guarded_conversion
    def run():
        with ZipFile(BytesIO(data)) as archive:
            engine = Engine(Source(archive), True, True)
            engine.convert()
            names = set(engine.pkg.parts) | set(engine.pkg.trees)
            return {n: LX.fromstring(_part_bytes(engine.pkg, n)) for n in names if n.endswith('.xml')}
    return run()


def texts(root):
    return ''.join(t.text or '' for t in root.iter(w('t')))


def verified(data):
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / 'out.hwpx'
        path.write_bytes(data)
        return verify_hwpx(path)


class PackagerTests(TemplateCase):
    def test_add_part_is_unregistered_unless_asked_and_refuses_collisions(self):
        self.assertEqual(self.res.free_part_name('Chart/chart%d.xml'), 'Chart/chart1.xml')
        self.res.add_part('Chart/chart1.xml', b'<x/>')
        self.assertEqual(self.res.free_part_name('Chart/chart%d.xml'), 'Chart/chart2.xml')
        self.res.add_part('Custom/extra.xml', b'<y/>', item_id='extra1', media_type='application/xml')
        for name in ('chart/CHART1.xml', 'mimetype', 'META-INF/x.xml', 'Contents/section1.xml', '../x',
                     '/abs.xml', 'a\\b.xml', 'BinData/image1.png'):
            with self.assertRaises(ValueError, msg=name):
                self.res.add_part(name, b'')
        with self.assertRaises(ValueError):
            self.res.add_part('Custom/other.xml', b'', item_id='extra1', media_type='application/xml')
        data, _, names = self.publish()
        self.assertTrue({'Chart/chart1.xml', 'Custom/extra.xml'} <= names)
        with ZipFile(BytesIO(data)) as z:
            hpf = z.read('Contents/content.hpf')
        self.assertNotIn(b'Chart/chart1.xml', hpf)
        self.assertIn(b'Custom/extra.xml', hpf)

    def test_restructure_splits_a_section_and_rewrites_manifest_spine_and_count(self):
        second = LX.fromstring(minimal_section())
        p = second.find(hp('p'))
        p.set('id', str(self.res.next_paragraph_id()))
        p.find(hp('run')).find(hp('t')).text = '새 구역'
        names = self.res.restructure_sections([SECTION, 'split'], {SECTION: self.section, 'split': second})
        self.assertEqual(names, ['Contents/section0.xml', 'Contents/section1.xml'])
        self.assertEqual(self.res.section_paths, names)
        with self.assertRaises(ValueError):
            self.res.restructure_sections([SECTION], {})
        data = self.res.to_bytes()
        report = verified(data)
        self.assertTrue(report['ok'], report.get('issues'))
        with ZipFile(BytesIO(data)) as z:
            self.assertEqual(z.infolist()[0].filename, 'mimetype')
            hpf = LX.fromstring(z.read('Contents/content.hpf'))
            header = LX.fromstring(z.read('Contents/header.xml'))
            order = [n for n in z.namelist() if n.startswith('Contents/section')]
        self.assertEqual(order, names)
        self.assertEqual(header.get('secCnt'), '2')
        spine = [r.get('idref') for r in hpf.iter('{%s}itemref' % OPF)]
        self.assertEqual(spine, ['header', 'section0', 'section1'])
        main = forward_parts(data)['word/document.xml']
        self.assertIn('새 구역', texts(main))
        self.assertIn('첫 문단', texts(main))
        self.assertEqual(len(list(main.iter(w('sectPr')))), 2)

    def test_restructure_reorders_takes_edits_under_new_names_and_rolls_back(self):
        extra = LX.fromstring(minimal_section())
        extra.find(hp('p')).find(hp('run')).find(hp('t')).text = '앞 구역'
        with self.assertRaises(ValueError):
            self.res.restructure_sections(['missing'], {})
        with self.assertRaises(ValueError):
            with self.res.transaction():
                self.res.restructure_sections(['front', SECTION], {'front': extra})
                raise ValueError('rolled back')
        self.assertEqual(self.res.section_paths, [SECTION])
        self.assertEqual(self.res.header.get('secCnt'), '1')
        self.res.restructure_sections(['front', SECTION], {'front': extra})
        moved = self.section
        moved.find('.//' + hp('t')).text = '편집됨'
        data = self.res.to_bytes({'Contents/section1.xml': moved})
        self.assertTrue(verified(data)['ok'])
        with ZipFile(BytesIO(data)) as z:
            self.assertIn('앞 구역'.encode(), z.read('Contents/section0.xml'))
            self.assertIn('편집됨'.encode(), z.read('Contents/section1.xml'))
        with self.assertRaises(ValueError):
            self.res.to_bytes({SECTION + '.old': moved})

    def test_inserted_fields_get_ids_above_the_template(self):
        p = self.section.find(hp('p'))
        LX.SubElement(LX.SubElement(p.find(hp('run')), hp('ctrl')), hp('fieldBegin'), id='900000', type='MEMO')
        res = TemplateResources(self.res.to_bytes({SECTION: self.section}))
        para = LX.fromstring(LX.tostring(next(x for x in self.section.iter(hp('p')) if x.get('id') == '7')))
        begin, end = build_memo_runs(res, 'a', MemoTests.BLOCKS, 0, 1, para=para)
        self.assertEqual(begin.find(hp('fieldBegin')).get('id'), '900001')
        self.assertEqual(end.find(hp('fieldEnd')).get('beginIDRef'), '900001')


class NoteTests(TemplateCase):
    def note(self, kind):
        root = LX.fromstring('<w:%ss xmlns:w="%s"><w:%s w:id="1"><w:p><w:r><w:%sRef/></w:r>'
                             '<w:r><w:t xml:space="preserve"> 각주 본문</w:t></w:r></w:p></w:%s></w:%ss>'
                             % (kind, W, kind, kind, kind, kind))
        return root.find(w(kind))

    def test_footnote_and_endnote_reach_the_forward_reader(self):
        for kind in ('footnote', 'endnote'):
            res = TemplateResources(self.raw)
            section = LX.fromstring(LX.tostring(self.section))
            ctrl = build_note_ctrl(res, kind, self.note(kind), 1)
            para = next(p for p in section.iter(hp('p')) if p.get('id') == '7')
            insert_ctrl_at(para, 1, ctrl)
            data = res.to_bytes({SECTION: section})
            self.assertTrue(verified(data)['ok'])
            parts = forward_parts(data)
            refs = list(parts['word/document.xml'].iter(w(kind + 'Reference')))
            self.assertEqual(len(refs), 1, kind)
            self.assertIn('각주 본문', texts(parts['word/%ss.xml' % kind]))

    def test_template_without_note_properties_is_refused_and_unchanged(self):
        section = LX.fromstring(LX.tostring(self.section))
        sec = section.find('.//' + hp('secPr'))
        sec.remove(sec.find(hp('footNotePr')))
        res = TemplateResources(self.res.to_bytes({SECTION: section}))
        before = LX.tostring(res.header, method='c14n')
        with self.assertRaises(InsertionRefused) as caught:
            build_note_ctrl(res, 'footnote', self.note('footnote'), 1)
        self.assertEqual(caught.exception.reason, 'NOTE_PROPERTIES_MISSING')
        self.assertEqual(LX.tostring(res.header, method='c14n'), before)
        self.assertIsNotNone(build_note_ctrl(res, 'endnote', self.note('endnote'), 1))

    def test_note_items_and_package_issue_explanation(self):
        para = LX.fromstring('<w:p xmlns:w="%s"><w:r><w:t>ab</w:t><w:tab/></w:r><w:del><w:r><w:delText>zz</w:delText>'
                             '</w:r></w:del><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>c</w:t>'
                             '<w:endnoteReference w:id="2"/></w:r></w:p>' % W)
        notes = {'footnote': LX.tostring(self.note('footnote').getparent())}
        items = note_items(para, notes)
        self.assertEqual([(o, k) for o, k, _ in items], [(3, 'footnote'), (4, 'endnote')])
        self.assertEqual(items[0][2].tag, w('footnote'))
        self.assertEqual(items[1][2], '2')
        issues = [{'reason': 'UNREPRESENTED_PART_ADDED', 'part': 'word/footnotes.xml'},
                  {'reason': 'UNREPRESENTED_PART_ADDED', 'part': 'word/comments.xml'},
                  {'reason': 'UNREPRESENTED_RELATIONSHIP_CHANGE', 'part': 'word/document.xml'}]
        ops = [{'op': 'note', 'kind': 'footnote'}]
        self.assertEqual(explain_note_parts(issues, ops), issues[1:])
        self.assertEqual(explain_note_parts(issues, ops, gained_relationships={'footnotes'}), issues[1:2])
        self.assertEqual(explain_note_parts(issues, ops + [{'op': 'memo'}],
                                            gained_relationships={'footnotes', 'comments'}), [])
        self.assertEqual(explain_note_parts(issues, ops, gained_relationships={'footnotes', 'chart'}), issues[1:])


class MemoTests(TemplateCase):
    BLOCKS = [{'kind': 'p', 'pPr': None, 'runs': [{'rPr': None, 'items': [{'kind': 'text', 'text': '검토 의견'}]}]}]

    def target(self, ident='7'):
        return next(p for p in self.section.iter(hp('p')) if p.get('id') == ident)

    def test_memo_range_converts_to_a_word_comment(self):
        para = self.target()
        begin, end = build_memo_runs(self.res, 'A/B;C\\D', self.BLOCKS, 0, 2, para=para,
                                     created='2026-01-02T03:04:05Z')
        field = begin.find(hp('fieldBegin'))
        self.assertEqual((field.get('type'), field.get('fieldid')), ('MEMO', '623209829'))
        self.assertEqual(end.find(hp('fieldEnd')).get('beginIDRef'), field.get('id'))
        params = {x.get('name'): x.text for x in field.find(hp('parameters'))}
        self.assertEqual(params['Author'], 'ABCD')
        self.assertTrue(params['Command'].startswith('MEMO/65535/1/'))
        self.assertTrue(params['Command'].endswith('/ABCD/\\;;'))
        self.assertEqual((params['ID'], params['Number'], params['MemoShapeIDRef'], params['CreateDateTime']),
                         ('memo1', '1', '65535', '2026-01-02T03:04:05Z'))
        self.assertEqual(paragraph_length(para), len('첫 문단'))
        data, _, _ = self.publish()
        parts = forward_parts(data)
        main = parts['word/document.xml']
        self.assertEqual(len(list(main.iter(w('commentRangeStart')))), 1)
        self.assertEqual(len(list(main.iter(w('commentRangeEnd')))), 1)
        self.assertIn('검토 의견', texts(parts['word/comments.xml']))
        self.assertEqual(parts['word/comments.xml'].find(w('comment')).get(w('author')), 'ABCD')
        self.assertIn('첫 문단', texts(main))

    def test_memo_is_deterministic_done_is_reported_and_refusal_restores(self):
        first = TemplateResources(self.raw)
        a = build_memo_runs(first, 'x', self.BLOCKS, 1, None, para=LX.fromstring(LX.tostring(self.target())))[0]
        second = TemplateResources(self.raw)
        b = build_memo_runs(second, 'x', self.BLOCKS, 1, None, para=LX.fromstring(LX.tostring(self.target())),
                            done=True)[0]
        self.assertEqual(LX.tostring(a), LX.tostring(b))
        self.assertEqual([d['reason'] for d in second.diagnostics if d.get('reason')], ['MEMO_DONE_STATE_NOT_APPLIED'])
        para = self.target()
        before = LX.tostring(para)
        with self.assertRaises(InsertionRefused) as caught:
            build_memo_runs(self.res, 'x', self.BLOCKS, 1, 99, para=para)
        self.assertEqual(caught.exception.reason, 'NOTE_NOT_APPLIED')
        self.assertEqual(LX.tostring(para), before)

    def test_two_memos_on_one_template_get_distinct_numbers(self):
        first = build_memo_runs(self.res, 'a', self.BLOCKS, 0, 1, para=self.target('7'))[0]
        second = build_memo_runs(self.res, 'b', self.BLOCKS, 0, 1, para=self.target('8'))[0]
        numbers = [{x.get('name'): x.text for x in c.find(hp('fieldBegin')).find(hp('parameters'))}['ID']
                   for c in (first, second)]
        self.assertEqual(numbers, ['memo1', 'memo2'])
        data, _, _ = self.publish()
        comments = forward_parts(data)['word/comments.xml'].findall(w('comment'))
        self.assertEqual([c.get(w('author')) for c in comments], ['a', 'b'])

    def test_insert_ctrl_at_splits_text_around_tabs(self):
        para = LX.fromstring('<hp:p xmlns:hp="%s"><hp:run charPrIDRef="0"><hp:t>ab<hp:tab/>cd</hp:t></hp:run>'
                             '<hp:run charPrIDRef="1"><hp:t>ef</hp:t></hp:run></hp:p>' % HP)
        self.assertEqual(paragraph_length(para), 7)
        for offset in (7, 2, 0, 4):
            insert_ctrl_at(para, offset, LX.Element(hp('ctrl'), mark=str(offset)))
        flat = LX.tostring(para, encoding='unicode')
        sequence = ['mark="0"', 'ab', 'mark="2"', '<hp:tab', 'c', 'mark="4"', 'd', 'ef', 'mark="7"']
        positions = [flat.index(x) for x in ('mark="0"', '>ab<', 'mark="2"', '<hp:tab', 'mark="4"', '>ef<', 'mark="7"')]
        self.assertEqual(positions, sorted(positions), (sequence, flat))
        self.assertIn('/>c</hp:t>', flat)
        self.assertEqual(paragraph_length(para), 7)
        with self.assertRaises(ValueError):
            insert_ctrl_at(para, 8, LX.Element(hp('ctrl')))

    def test_memo_ranges_of_a_word_paragraph(self):
        para = LX.fromstring('<w:p xmlns:w="%s"><w:r><w:t>가</w:t></w:r><w:commentRangeStart w:id="1"/><w:r><w:t>나다</w:t></w:r>'
                             '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>'
                             '<w:r><w:t>라</w:t><w:commentReference w:id="2"/></w:r></w:p>' % W)
        self.assertEqual(memo_ranges(para), {'1': [1, 3], '2': [4, 4]})


class TextboxTests(TemplateCase):
    def test_anchored_textbox_with_outline_extent_converts_back(self):
        holder = textbox_holder()
        layout, pos, margins = textbox_layout(holder)
        self.assertEqual((pos['treatAsChar'], pos['horzRelTo'], pos['vertRelTo']), (0, 'COLUMN', 'PARA'))
        self.assertEqual((pos['horzOffset'], pos['vertOffset']), (1000, 2000))
        run = build_textbox_run(self.res, holder, char_pr_id='1')
        rect = run.find(hp('rect'))
        self.assertGreater(int(rect.get('id')), 900)
        self.assertEqual(rect.find(hp('sz')).get('width'), '15000')
        self.assertEqual(rect.find('.//{%s}winBrush' % HC).get('faceColor'), '#FFF2CC')
        self.assertEqual(rect.find(hp('lineShape')).get('width'), '50')
        self.assertEqual(rect.find(hp('drawText')).find(hp('subList')).get('vertAlign'), 'CENTER')
        self.assertEqual(rect.find(hp('drawText')).find(hp('textMargin')).get('left'), '720')
        self.insert_after(8, self.paragraph(run))
        data, _, _ = self.publish()
        main = forward_parts(data)['word/document.xml']
        boxes = list(main.iter(w('txbxContent')))
        self.assertEqual(len(boxes), 1)
        self.assertEqual(texts(boxes[0]), '글상자 본문둘째 줄')

    def test_inline_box_inside_a_cell_and_refusals(self):
        run = build_textbox_run(self.res, textbox_holder('inline', effect=''), char_pr_id='0', in_table=True)
        self.assertEqual(run.find(hp('rect')).find(hp('pos')).get('treatAsChar'), '1')
        cell_p = next(p for p in self.section.iter(hp('p')) if p.get('id') == '11')
        cell_p.append(run)
        data, _, _ = self.publish()
        self.assertIn('글상자 본문', texts(forward_parts(data)['word/document.xml']))
        before = LX.tostring(self.res.header, method='c14n')
        picture = drawing(holder()).find('{%s}inline' % WP)
        for bad in (picture, None):
            with self.assertRaises(InsertionRefused) as caught:
                build_textbox_run(self.res, bad, char_pr_id='0')
            self.assertEqual(caught.exception.reason, 'TEXTBOX_NOT_APPLIED')
        self.assertEqual(LX.tostring(self.res.header, method='c14n'), before)


class ChartTests(TemplateCase):
    def test_scheme_colours_resolve_with_luminance_modifiers(self):
        self.assertEqual(apply_modifiers('4472C4', [('lumMod', 75000)]), '2F5597')
        self.assertEqual(apply_modifiers('000000', [('lumMod', 50000), ('lumOff', 50000)]), '808080')
        self.assertEqual(apply_modifiers('FFFFFF', [('shade', 50000)]), 'BCBCBC')
        self.assertEqual(apply_modifiers('000000', [('tint', 50000)]), 'BCBCBC')
        root = LX.fromstring(CHART)
        resolve_scheme_colors(root, LX.fromstring(THEME), {'t1': 'dark1', 'bg1': 'light1'})
        self.assertEqual(list(root.iter('{%s}schemeClr' % A)), [])
        self.assertEqual([x.get('val') for x in root.iter('{%s}srgbClr' % A)], ['2F5597', '808080'])
        swapped = LX.fromstring(CHART)
        resolve_scheme_colors(swapped, LX.fromstring(THEME), {'t1': 'light1'})
        self.assertEqual([x.get('val') for x in swapped.iter('{%s}srgbClr' % A)][1], 'FFFFFF')

    def test_chart_is_an_unregistered_part_and_converts_back(self):
        holder_xml = LX.fromstring('<wp:inline xmlns:wp="%s"><wp:extent cx="5486400" cy="3200400"/></wp:inline>' % WP)
        run, parts = build_chart(self.res, CHART, THEME, char_pr_id='1', holder=holder_xml)
        name = 'Chart/chart1.xml'
        self.assertEqual(list(parts), [name])
        self.assertNotIn(b'externalData', parts[name])
        self.assertNotIn(b'schemeClr', parts[name])
        switch = run.find(hp('switch'))
        case = switch.find(hp('case'))
        self.assertEqual(case.get('{%s}required-namespace' % HP), 'http://www.hancom.co.kr/hwpml/2016/ooxmlchart')
        chart = case.find(hp('chart'))
        self.assertEqual((chart.get('chartIDRef'), chart.find(hp('sz')).get('width')), (name, '43200'))
        self.assertIsNone(switch.find(hp('default')))
        self.assertEqual(chart_gate(CHART, parts[name]), [])
        self.insert_after(8, self.paragraph(run))
        data, _, names = self.publish()
        self.assertIn(name, names)
        with ZipFile(BytesIO(data)) as z:
            self.assertNotIn(b'Chart/', z.read('Contents/content.hpf'))
            self.assertEqual(verify_chart_references(z), [])
        out = forward_parts(data)
        self.assertEqual(len([n for n in out if n.startswith('word/charts/chart')]), 1)
        self.assertEqual(len(list(out['word/document.xml'].iter('{%s}chart' % C))), 1)

    def test_bad_charts_are_refused_and_references_are_checked(self):
        before = (LX.tostring(self.res.header, method='c14n'), dict(self.res.new_parts))
        legend = CHART.replace(b'<c:roundedCorners val="0"/>', b'<c:roundedCorners val="0"/><c:legend r:id="rId8"/>')
        for data, theme in ((b'<c:other xmlns:c="%s"/>' % C.encode(), THEME), (CHART, None), (legend, THEME)):
            with self.assertRaises(InsertionRefused) as caught:
                build_chart(self.res, data, theme, char_pr_id='1', cx=100, cy=100)
            self.assertEqual(caught.exception.reason, 'CHART_NOT_APPLIED')
        with self.assertRaises(InsertionRefused):
            build_chart(self.res, CHART, THEME, char_pr_id='1', cx=0, cy=100)
        self.assertEqual((LX.tostring(self.res.header, method='c14n'), dict(self.res.new_parts)), before)
        self.assertIn(b'externalData', prepare_chart_xml(CHART, THEME, keep_workbook=True))
        # Package check: a missing part, an external and an undefined relationship.
        sec = ('<hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" xmlns:hp="%s"><hp:p><hp:run>'
               '<hp:chart chartIDRef="Chart/chart1.xml"/><hp:chart chartIDRef="Chart/missing.xml"/></hp:run></hp:p>'
               '</hs:sec>' % HP)
        rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="x" Target="http://x" TargetMode="External"/></Relationships>')
        buffer = BytesIO()
        with ZipFile(buffer, 'w') as z:
            z.writestr('Contents/section0.xml', sec)
            z.writestr('Chart/chart1.xml', prepare_chart_xml(CHART, THEME, keep_workbook=True))
            z.writestr('Chart/_rels/chart1.xml.rels', rels)
        with ZipFile(buffer) as z:
            issues = verify_chart_references(z)
        self.assertEqual(len(issues), 3, issues)
        self.assertTrue(any('missing.xml' in i for i in issues))
        self.assertTrue(any('external' in i for i in issues))
        self.assertTrue(any('rId3' in i for i in issues))


if __name__ == '__main__':
    unittest.main()
