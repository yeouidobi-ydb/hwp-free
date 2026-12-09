"""Exercise both reverse CLI paths on independent OPC and HWPX fixtures without Word."""
from __future__ import annotations

import base64
from contextlib import redirect_stdout
from copy import deepcopy
from io import StringIO
import json
from pathlib import Path
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.cli import main
from hwp_docx_ai.hwpx_package import HWPXPackage, minimal_section, publish_hwpx, qn
from hwp_docx_ai.verify_hwpx import verify_hwpx
from lxml import etree as LX

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
MAIN = 'word/document.xml'
SECTION = 'Contents/section0.xml'
HEAD = 'Contents/header.xml'
PNG = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYmYBAAAUAAqXSqNPAAAAAElFTkSuQmCC')
NS = {'w': W, **{n: qn(n, '')[1:-1] for n in ('hp', 'hh', 'hc')}}


def assert_sdk_clean(case, sdk):
    # The Open XML SDK check is skipped when sdk/DocumentFormat.OpenXml.dll is not installed.
    if not sdk.get('skipped'):
        case.assertEqual(sdk['errors'], 0)


def w(name):
    return f'{{{W}}}{name}'


def xmlpart(path, name):
    with ZipFile(path) as z:
        return ET.fromstring(z.read(name))


def rewrite(path, dest, edit, part=MAIN):
    with ZipFile(path) as before, ZipFile(dest, 'w') as after:
        for entry in before.infolist():
            data = before.read(entry)
            if entry.filename == part:
                root = LX.fromstring(data)
                edit(root)
                data = LX.tostring(root, encoding='utf-8', xml_declaration=True)
            after.writestr(entry, data)


def relationships(entries):
    root = ET.Element('Relationships', xmlns=P)
    for ident, kind, target in entries:
        ET.SubElement(root, 'Relationship', Id=ident, Type=R + '/' + kind, Target=target)
    return ET.tostring(root)


def source_docx(path):
    """Fixture with explicit geometry, named style inheritance and instance numbering."""
    def para(text):
        return f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'

    def cell(contents, props=''):
        return f'<w:tc><w:tcPr>{props}</w:tcPr>{contents}</w:tc>'

    nested = ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr>'
              + cell(para('안쪽 표')) + '</w:tr></w:tbl>')
    merge = '<w:gridSpan w:val="2"/>'
    first_row = (cell(para('병합 셀'), merge + '<w:vMerge w:val="restart"/><w:shd w:val="clear" w:fill="EEEEEE"/>')
                 + cell(para('오른쪽')))
    second_row = cell('<w:p/>', merge + '<w:vMerge/>') + cell(para('바깥 표') + nested + '<w:p/>')
    table = ('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1400"/><w:gridCol w:w="1600"/>'
             '<w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="400"/>'
             '<w:tblHeader/></w:trPr>' + first_row + '</w:tr><w:tr>' + second_row + '</w:tr></w:tbl>')
    rels = [('s', 'styles', 'styles.xml'), ('n', 'numbering', 'numbering.xml'), ('h', 'header', 'header1.xml'),
            ('f', 'footer', 'footer1.xml'), ('fn', 'footnotes', 'footnotes.xml'),
            ('en', 'endnotes', 'endnotes.xml'), ('picture', 'image', 'media/one.png')]
    drawing = """<w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>
      <wp:docPr id="1" name="Image"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="one.png"/><pic:cNvPicPr/></pic:nvPicPr>
      <pic:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
      <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"""
    body = f"""<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:rPr><w:i/></w:rPr>
      <w:t>투자 검토</w:t><w:tab/><w:t>탭</w:t><w:br/><w:t>새 줄</w:t></w:r></w:p>
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr>
      <w:r><w:t>목록</w:t></w:r></w:p>{table}<w:p><w:r>{drawing}</w:r>
      <w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p>
      <w:sectPr><w:headerReference w:type="default" r:id="h"/><w:footerReference w:type="default" r:id="f"/>
      <w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1200" w:left="900"
      w:right="1000" w:header="600" w:footer="400" w:gutter="0"/><w:cols w:num="1"/></w:sectPr>"""
    parts = {
        'document': ('document', '<w:body>' + body + '</w:body>', 'document.main'),
        'header1': ('hdr', para('머리말'), 'header'),
        'footer1': ('ftr', para('꼬리말') + '<w:p><w:fldSimple w:instr=" PAGE "/></w:p>', 'footer'),
        'footnotes': ('footnotes', '<w:footnote w:id="1">' + para('각주 본문') + '</w:footnote>', 'footnotes'),
        'endnotes': ('endnotes', '<w:endnote w:id="2">' + para('미주 본문') + '</w:endnote>', 'endnotes'),
        'styles': ('styles', """<w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/>
          <w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="바탕"/><w:b/><w:color w:val="123456"/>
          <w:sz w:val="26"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Body">
          <w:name w:val="본문"/><w:basedOn w:val="Base"/><w:pPr><w:spacing w:line="276"
          w:lineRule="auto"/><w:jc w:val="center"/></w:pPr></w:style>""", 'styles'),
        'numbering': ('numbering', """<w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:start w:val="1"/>
          <w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="7">
          <w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/>
          </w:lvlOverride></w:num>""", 'numbering')
    }
    types = ET.Element('Types', xmlns=CT)
    for ext, mime in [('rels', 'application/vnd.openxmlformats-package.relationships+xml'), ('png', 'image/png'),
                      ('xml', 'application/xml')]:
        ET.SubElement(types, 'Default', Extension=ext, ContentType=mime)
    with ZipFile(path, 'w', ZIP_DEFLATED) as z:
        z.writestr('_rels/.rels', relationships([('main', 'officeDocument', MAIN)]))
        z.writestr('word/_rels/document.xml.rels', relationships(rels))
        z.writestr('word/media/one.png', PNG)
        for name, (tag, payload, subtype) in parts.items():
            part = f'word/{name}.xml'
            ET.SubElement(types, 'Override', PartName='/' + part, ContentType=(
                'application/vnd.openxmlformats-officedocument.wordprocessingml.' + subtype + '+xml'))
            z.writestr(part, f'<w:{tag} xmlns:w="{W}" xmlns:r="{R}" '
                       'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
                       'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                       'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                       + payload + f'</w:{tag}>')
        z.writestr('[Content_Types].xml', ET.tostring(types))


def template_hwpx(path):
    section = ET.fromstring(minimal_section())
    section.find('.//hp:t', NS).text = '검토 대상'
    def paragraph(parent, value, ident):
        p = ET.SubElement(parent, qn('hp', 'p'), id=str(ident), paraPrIDRef='0', styleIDRef='0')
        r = ET.SubElement(p, qn('hp', 'run'), charPrIDRef='0')
        ET.SubElement(r, qn('hp', 't')).text = value
        return r

    paragraph(section, '☐ 승인', 1)
    host = paragraph(section, None, 2)
    tbl = ET.SubElement(host, qn('hp', 'tbl'), rowCnt='2', colCnt='1', borderFillIDRef='1')
    ET.SubElement(tbl, qn('hp', 'sz'), width='10000', height='4000')
    for idx, value in enumerate(('항목', '원래 행')):
        row = ET.SubElement(tbl, qn('hp', 'tr'))
        cell = ET.SubElement(row, qn('hp', 'tc'), borderFillIDRef='1')
        sub = ET.SubElement(cell, qn('hp', 'subList'))
        paragraph(sub, value, idx + 3)
        ET.SubElement(cell, qn('hp', 'cellAddr'), colAddr='0', rowAddr=str(idx))
        ET.SubElement(cell, qn('hp', 'cellSpan'), colSpan='1', rowSpan='1')
        ET.SubElement(cell, qn('hp', 'cellSz'), width='10000', height='2000')
    paragraph(section, '마지막 문단', 5)
    pkg = HWPXPackage()
    pkg.register_section(section, index=0)
    pkg.publish(path, verify=verify_hwpx)


class ConversionTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(prefix='docx2hwpx_')
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def invoke(self, *args, exit_code=0):
        stdout = StringIO()
        with redirect_stdout(stdout):
            code = main([str(x) for x in args] + ['--json'])
        self.assertEqual(code, exit_code, stdout.getvalue())
        return json.loads(stdout.getvalue())

    def prepare(self):
        template, edited = self.dir / 'template.hwpx', self.dir / 'editable.docx'
        template_hwpx(template)
        self.invoke('convert', template, '--roundtrip-anchors', '-o', edited)
        return template, edited

    def test_mode_a_line_spacing_with_different_fonts_and_fixed_rule(self):
        original, source, result, forward = (self.dir / n for n in
            ('original.docx', 'spacing.docx', 'spacing.hwpx', 'spacing-forward.docx'))
        source_docx(original)
        def edit(root):
            paragraphs = list(root.iter(w('p')))
            for p, line, rule, face in zip(paragraphs[:3], (185, 160, 260),
                                            ('auto', 'auto', 'exact'), ('Arial', '바탕', 'Arial')):
                props = p.find(w('pPr'))
                if props is None:
                    props = LX.Element(w('pPr')); p.insert(0, props)
                spacing = props.find(w('spacing'))
                if spacing is None: spacing = LX.SubElement(props, w('spacing'))
                spacing.set(w('line'), str(line)); spacing.set(w('lineRule'), rule)
                run = p.find(w('r'))
                rpr = run.find(w('rPr'))
                if rpr is None:
                    rpr = LX.Element(w('rPr')); run.insert(0, rpr)
                fonts = rpr.find(w('rFonts'))
                if fonts is None: fonts = LX.Element(w('rFonts')); rpr.insert(0, fonts)
                for slot in ('ascii', 'hAnsi', 'eastAsia'): fonts.set(w(slot), face)
        rewrite(original, source, edit)
        self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        self.invoke('convert', result, '-o', forward)
        paras = list(xmlpart(forward, MAIN).iter(w('p')))
        for label, expected, rule in zip(('투자 검토', '목록', '병합 셀'), (185, 160, 260), ('auto', 'auto', 'atLeast')):
            paragraph = next(p for p in paras if label in ''.join(t.text or '' for t in p.findall('w:r/w:t', NS)))
            spacing = paragraph.find('w:pPr/w:spacing', NS)
            self.assertEqual(spacing.get(w('lineRule')), rule)
            self.assertLessEqual(abs(int(spacing.get(w('line'))) - expected), 2)
        # The forward reader currently relaxes exact spacing inside table cells;
        # the writer must still encode the DOCX fixed value without calibration.
        self.assertIsNotNone(xmlpart(result, HEAD).find(".//hh:lineSpacing[@type='FIXED'][@value='1300']", NS))

    def test_mode_a_forward_and_semantic_parity(self):
        source, result, forward = (self.dir / n for n in ('source.docx', 'out.hwpx', 'forward.docx'))
        source_docx(source)
        self.invoke('docx-to-hwpx', source, '-o', result)
        check = self.invoke('verify-hwpx', result, '--source-docx', source)
        self.assertTrue(check['ok'], check)
        body, header = xmlpart(result, SECTION), xmlpart(result, HEAD)
        margin = body.find('hp:p/hp:run/hp:secPr/hp:pagePr/hp:margin', NS)
        self.assertEqual([margin.get(k) for k in ('top', 'header', 'bottom', 'footer')],
                         ['3000', '4200', '2000', '4000'])
        self.assertEqual(len(body.findall('.//hp:tbl', NS)), 2)
        self.assertEqual(len(body.findall('.//hp:tbl/hp:tr/hp:tc', NS)), 4)
        owner = body.find('.//hp:tbl/hp:tr/hp:tc', NS)
        self.assertEqual(owner.find('hp:cellSpan', NS).attrib, {'colSpan': '2', 'rowSpan': '2'})
        self.assertEqual(owner.find('hp:cellSz', NS).get('width'), '15000')
        self.assertIsNotNone(body.find('.//hp:pic/hc:img', NS))
        self.assertIsNotNone(header.find(".//hh:font[@face='바탕']", NS))
        run = next(n for n in body.iter(qn('hp', 'run')) if any(t.text == '투자 검토' or
                   (t.text or '').startswith('투자 검토') for t in n.findall('hp:t', NS)))
        style = header.find(f".//hh:charPr[@id='{run.get('charPrIDRef')}']", NS)
        self.assertEqual(style.get('height'), '1300')
        self.assertEqual(style.get('textColor').upper(), '#123456')
        for tag in ('bold', 'italic'):
            self.assertIsNotNone(style.find('hh:' + tag, NS))
        self.assertIsNotNone(header.find(".//hh:lineSpacing[@type='PERCENT'][@value='115']", NS))
        number = header.find(".//hh:numbering/hh:paraHead[@level='1']", NS)
        self.assertEqual((number.get('start'), number.text), ('4', '^1.'))
        with ZipFile(result) as z:
            self.assertEqual([z.read(p) for p in z.namelist() if p.startswith('BinData/')], [PNG])
        verified = self.invoke('convert', result, '-o', forward, '--verify')['verification']
        assert_sdk_clean(self, verified['open_xml_sdk'])
        with ZipFile(forward) as z:
            for pattern, label in [('header', '머리말'), ('footer', '꼬리말'),
                                   ('footnotes', '각주 본문'), ('endnotes', '미주 본문')]:
                parts = [p for p in z.namelist() if p.startswith('word/' + pattern) and p.endswith('.xml')]
                self.assertTrue(any(label in ''.join(ET.fromstring(z.read(p)).itertext()) for p in parts), pattern)
        doc = xmlpart(forward, MAIN)
        self.assertEqual(''.join(x.text or '' for x in doc.iter(w('t'))),
                         '투자 검토탭새 줄목록병합 셀오른쪽바깥 표안쪽 표')
        self.assertEqual(len(doc.findall('.//w:r/w:tab', NS)), 1)
        self.assertEqual(len(list(doc.iter(w('br')))), 1)
        self.assertEqual(len(list(doc.iter(w('tbl')))), 2)
        # A different DOCX with identical table counts still fails text parity.
        different = self.dir / 'different.docx'
        rewrite(source, different, lambda root: setattr(next(root.iter(w('t'))), 'text', '바뀐 내용'))
        self.assertFalse(self.invoke('verify-hwpx', result, '--source-docx', different, exit_code=1)['ok'])

    def test_mode_b_unchanged_is_byte_identical(self):
        template, edited = self.prepare()
        out = self.dir / 'clone.hwpx'
        self.invoke('roundtrip', edited, '--template', template, '-o', out, '--verify')
        self.assertEqual(template.read_bytes(), out.read_bytes())
        self.assertTrue(verify_hwpx(out)['ok'])
        with ZipFile(edited) as z:
            self.assertTrue(any(k.startswith('customXml/') and k.endswith('.xml') for k in z.namelist()))
        anchors = [b.get(w('name'), '') for b in xmlpart(edited, MAIN).iter(w('bookmarkStart'))]
        self.assertTrue(any(name.startswith('Db') for name in anchors))

    def test_editable_docx_save_and_edit_through_library(self):
        from docx import Document
        template, edited = self.prepare()
        document = Document(edited)
        saved, result = self.dir / 'saved.docx', self.dir / 'saved.hwpx'
        document.save(saved)
        self.invoke('roundtrip', saved, '--template', template, '-o', result)
        self.assertEqual(result.read_bytes(), template.read_bytes())
        run = next(r for p in document.paragraphs for r in p.runs if '대상' in r.text)
        run.text = run.text.replace('대상', '완료')
        document.save(saved)
        self.invoke('roundtrip', saved, '--template', template, '-o', result, '--overwrite')
        self.assertIn('검토 완료', ''.join(xmlpart(result, SECTION).itertext()))

    def test_wrong_template_and_missing_manifest(self):
        template, edited = self.prepare()
        other, result = self.dir / 'other.hwpx', self.dir / 'result.hwpx'
        rewrite(template, other, lambda root: setattr(root.find('.//hp:t', NS), 'text', '별도 양식'), part=SECTION)
        mismatch = self.invoke('roundtrip', edited, '--template', other, '-o', result, exit_code=1)
        self.assertIn('TEMPLATE_MISMATCH', json.dumps(mismatch))
        plain = self.dir / 'unanchored.docx'
        self.invoke('convert', template, '-o', plain)
        denied = self.invoke('roundtrip', plain, '--template', template, '-o', result, '--allow-partial', exit_code=1)
        self.assertIs(denied['published'], False)
        self.assertFalse(result.exists())

    def test_first_page_visibility_inheritance_and_semantic_guard(self):
        original, source, result, forward = (self.dir / n for n in ('base.docx', 'sections.docx', 'sections.hwpx', 'forward.docx'))
        source_docx(original)
        def sections(root):
            body = root.find(w('body'))
            final = body.find(w('sectPr'))
            first = deepcopy(final)
            para = body.find(w('p'))
            para.find(w('pPr')).append(first)
            for ref in list(final):
                if ref.tag in (w('headerReference'), w('footerReference')):
                    final.remove(ref)
            LX.SubElement(final, w('titlePg'))
        rewrite(original, source, sections)
        self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        first, second = (xmlpart(result, 'Contents/section%d.xml' % i) for i in range(2))
        visibility = second.find('.//hp:visibility', NS)
        self.assertEqual((visibility.get('hideFirstHeader'), visibility.get('hideFirstFooter')), ('1', '1'))
        for tag, text in [('header', '머리말'), ('footer', '꼬리말')]:
            self.assertIn(text, ''.join(second.find('.//hp:' + tag, NS).itertext()))
        corrupt = self.dir / 'bad-visibility.hwpx'
        rewrite(result, corrupt, lambda root: root.find('.//' + qn('hp', 'visibility')).set('hideFirstHeader', '0'),
                part='Contents/section1.xml')
        failed = self.invoke('verify-hwpx', corrupt, '--source-docx', source, exit_code=1)
        self.assertFalse(failed['checks']['source_docx_semantics'])
        verified = self.invoke('convert', result, '-o', forward, '--verify')['verification']
        assert_sdk_clean(self, verified['open_xml_sdk'])
        document = xmlpart(forward, MAIN)
        sections_out = list(document.iter(w('sectPr')))
        self.assertEqual(len(sections_out), 2)
        self.assertIsNotNone(sections_out[1].find(w('titlePg')))
        for kind in ('header', 'footer'):
            types = [ref.get(w('type')) for ref in sections_out[1].findall(w(kind + 'Reference'))]
            self.assertEqual(sorted(types), ['default', 'first'])

    def test_same_nonempty_first_and_default_story_is_preserved(self):
        original, source, result, forward = (self.dir / n for n in ('base.docx', 'first.docx', 'first.hwpx', 'first-forward.docx'))
        source_docx(original)
        def edit(root):
            sect = root.find('.//' + w('sectPr'))
            ref = deepcopy(sect.find(w('headerReference')))
            ref.set(w('type'), 'first')
            sect.insert(0, ref)
            LX.SubElement(sect, w('titlePg'))
        rewrite(original, source, edit)
        verified = self.invoke('docx-to-hwpx', source, '-o', result, '--verify')['verification']
        self.assertTrue(verified['semantic_comparison']['equal'])
        section = xmlpart(result, SECTION)
        visibility = section.find('.//hp:visibility', NS)
        self.assertEqual((visibility.get('hideFirstHeader'), visibility.get('hideFirstFooter')), ('0', '1'))
        self.assertIn('머리말', ''.join(section.find('.//hp:header', NS).itertext()))
        corrupt = self.dir / 'first-hidden.hwpx'
        rewrite(result, corrupt, lambda root: root.find('.//' + qn('hp', 'visibility')).set('hideFirstHeader', '1'), part=SECTION)
        self.assertFalse(self.invoke('verify-hwpx', corrupt, '--source-docx', source, exit_code=1)['checks']['source_docx_semantics'])
        corrupt_story = self.dir / 'first-story-changed.hwpx'
        def change_story(root):
            root.find('.//' + qn('hp', 'header') + '//' + qn('hp', 't')).text = '다른 머리말'
        rewrite(result, corrupt_story, change_story, part=SECTION)
        self.assertFalse(self.invoke('verify-hwpx', corrupt_story, '--source-docx', source, exit_code=1)['checks']['source_docx_semantics'])
        check = self.invoke('convert', result, '-o', forward, '--verify')['verification']
        assert_sdk_clean(self, check['open_xml_sdk'])
        sect = xmlpart(forward, MAIN).find('.//' + w('sectPr'))
        header_refs = {ref.get(w('type')): ref.get('{%s}id' % R) for ref in sect.findall(w('headerReference'))}
        self.assertEqual(header_refs['first'], header_refs['default'])
        footer_refs = {ref.get(w('type')): ref.get('{%s}id' % R) for ref in sect.findall(w('footerReference'))}
        self.assertNotEqual(footer_refs['first'], footer_refs['default'])

    def test_distinct_nonempty_first_page_story_is_rejected(self):
        original, source, result = (self.dir / n for n in ('base.docx', 'first-only.docx', 'first-only.hwpx'))
        source_docx(original)
        def edit(root):
            sect = root.find('.//' + w('sectPr'))
            # The only header is first-only, so there is no regular story to reuse.
            sect.find(w('headerReference')).set(w('type'), 'first')
            LX.SubElement(sect, w('titlePg'))
        rewrite(original, source, edit)
        self.invoke('docx-to-hwpx', source, '-o', result, exit_code=1)
        self.assertFalse(result.exists())

    def test_even_header_activation_and_empty_odd_story(self):
        original, source, result, forward = (self.dir / n for n in ('base.docx', 'even.docx', 'even.hwpx', 'even-forward.docx'))
        source_docx(original)
        with ZipFile(original) as before, ZipFile(source, 'w') as after:
            for entry in before.infolist():
                data = before.read(entry)
                if entry.filename == MAIN:
                    root = LX.fromstring(data)
                    root.find('.//' + w('headerReference')).set(w('type'), 'even')
                    data = LX.tostring(root)
                elif entry.filename == 'word/_rels/document.xml.rels':
                    root = LX.fromstring(data)
                    LX.SubElement(root, '{%s}Relationship' % P, Id='settings', Type=R + '/settings', Target='settings.xml')
                    data = LX.tostring(root)
                elif entry.filename == '[Content_Types].xml':
                    root = LX.fromstring(data)
                    LX.SubElement(root, '{%s}Override' % CT, PartName='/word/settings.xml',
                                  ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml')
                    data = LX.tostring(root)
                after.writestr(entry, data)
            after.writestr('word/settings.xml', '<w:settings xmlns:w="%s"><w:evenAndOddHeaders/></w:settings>' % W)
        self.invoke('docx-to-hwpx', source, '-o', result, '--verify')
        section = xmlpart(result, SECTION)
        headers = {n.get('applyPageType'): ''.join(n.itertext()) for n in section.findall('.//hp:header', NS)}
        footers = {n.get('applyPageType'): ''.join(n.itertext()) for n in section.findall('.//hp:footer', NS)}
        self.assertEqual(headers, {'ODD_PAGE': '', 'EVEN_PAGE': '머리말'})
        self.assertEqual(footers['EVEN_PAGE'], '')
        self.assertIn('꼬리말', footers['ODD_PAGE'])
        assert_sdk_clean(self, self.invoke('convert', result, '-o', forward, '--verify')['verification']['open_xml_sdk'])
        self.assertIsNotNone(xmlpart(forward, 'word/settings.xml').find(w('evenAndOddHeaders')))
        same, same_out, same_forward = (self.dir / n for n in ('same-even.docx', 'same-even.hwpx', 'same-even-forward.docx'))
        def same_all_pages(root):
            sect = root.find('.//' + w('sectPr'))
            even = sect.find(w('headerReference'))
            for typ in ('default', 'first'):
                ref = deepcopy(even)
                ref.set(w('type'), typ)
                sect.insert(0, ref)
            LX.SubElement(sect, w('titlePg'))
        rewrite(source, same, same_all_pages)
        self.assertTrue(self.invoke('docx-to-hwpx', same, '-o', same_out, '--verify')['verification']['semantic_comparison']['equal'])
        assert_sdk_clean(self, self.invoke('convert', same_out, '-o', same_forward, '--verify')['verification']['open_xml_sdk'])
        differs = self.dir / 'first-parity-diff.docx'
        def different_even(root):
            sect = root.find('.//' + w('sectPr'))
            for ref in list(sect.findall(w('headerReference'))):
                if ref.get(w('type')) == 'even':
                    sect.remove(ref)
        rewrite(same, differs, different_even)
        self.invoke('docx-to-hwpx', differs, '-o', self.dir / 'parity-diff.hwpx', exit_code=1)

    def test_mode_a_existing_output_and_same_path(self):
        source, result = self.dir / 'source.docx', self.dir / 'out.hwpx'
        source_docx(source)
        original = source.read_bytes()
        result.write_bytes(b'previous')
        args = ('docx-to-hwpx', source, '-o')
        self.invoke(*args, result, exit_code=1)
        self.assertEqual(result.read_bytes(), b'previous')
        self.invoke(*args, source, '--overwrite', exit_code=1)
        self.assertEqual(source.read_bytes(), original)
        self.invoke(*args, result, '--overwrite')
        self.assertTrue(verify_hwpx(result, allow_legacy_fixtures=False)['ok'])

    def test_checkbox_rejects_caption_and_unrelated_changes(self):
        from hwp_docx_ai.hwpx_roundtrip import _replace_source_text
        hp = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
        para = LX.fromstring(('<hp:p xmlns:hp="%s"><hp:run><hp:checkBtn value="UNCHECKED" caption="Label"/>'
                              '<hp:t> text</hp:t></hp:run></hp:p>') % hp[1:-1])
        rec = {'kind': 'checkbox', 'text': '\u2610 Label text', 'check_positions': [0]}
        self.assertFalse(_replace_source_text(para, rec, '\u2611 Other text'))
        self.assertEqual(para.find('.//' + hp + 'checkBtn').get('value'), 'UNCHECKED')
        self.assertTrue(_replace_source_text(para, rec, '\u2611 Label text'))
        self.assertEqual(para.find('.//' + hp + 'checkBtn').get('value'), 'CHECKED')

    def test_protected_space_child_and_tail(self):
        from hwp_docx_ai.hwpx_roundtrip import _replace_source_text
        hp = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
        para = LX.fromstring(('<hp:p xmlns:hp="%s"><hp:run><hp:t>A<hp:fwSpace/>B</hp:t></hp:run></hp:p>') % hp[1:-1])
        rec = {'kind': 'inline_spaces', 'text': 'A B', 'protected_positions': [1], 'slots': [
            {'text_index': 0, 'child_index': None, 'text': 'A', 'start': 0, 'end': 1},
            {'text_index': 0, 'child_index': 0, 'text': 'B', 'start': 2, 'end': 3}]}
        before = LX.tostring(para)
        self.assertFalse(_replace_source_text(para, rec, 'AB'))
        self.assertEqual(before, LX.tostring(para))
        self.assertTrue(_replace_source_text(para, rec, 'A C'))
        node = para.find('.//' + hp + 'fwSpace')
        self.assertIsNotNone(node)
        self.assertEqual(node.tail, 'C')

    def test_empty_cell_without_run_and_with_multiple_empty_runs(self):
        original, source, baseline, edited, output = (self.dir / name for name in
            ('empty_base.hwpx', 'empty.hwpx', 'empty.docx', 'filled.docx', 'filled.hwpx'))
        template_hwpx(original)
        hp = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
        def make_empty(root):
            paras = [tc.find('.//' + hp + 'p') for tc in root.iter(hp + 'tc')]
            for child in list(paras[0]):
                if child.tag == hp + 'run': paras[0].remove(child)
            run = paras[1].find(hp + 'run')
            run.remove(run.find(hp + 't'))
            LX.SubElement(paras[1], hp + 'run', charPrIDRef='0')
        rewrite(original, source, make_empty, part=SECTION)
        self.invoke('convert', source, '--roundtrip-anchors', '-o', baseline)
        def fill(root):
            paras = [tc.find('.//' + w('p')) for tc in root.iter(w('tc'))]
            for para, value in zip(paras, ('First', 'Second')):
                self.assertIsNotNone(para.find(w('bookmarkStart')))
                para.find('.//' + w('t')).text = value
        rewrite(baseline, edited, fill)
        self.invoke('roundtrip', edited, '--template', source, '-o', output, '--verify')
        root = xmlpart(output, SECTION)
        paras = [tc.find('.//' + hp + 'p') for tc in root.iter(hp + 'tc')]
        self.assertEqual([p.find('.//' + hp + 't').text for p in paras], ['First', 'Second'])
        self.assertEqual([len(p.findall(hp + 'run')) for p in paras], [1, 2])
        self.assertEqual([p.find(hp + 'run').get('charPrIDRef') for p in paras], ['0', '0'])

    def test_mode_b_text_and_checkbox(self):
        template, edited = self.prepare()
        modified, result = self.dir / 'modified.docx', self.dir / 'output.hwpx'
        def edit(root):
            for text in root.iter(w('t')):
                text.text = (text.text or '').replace('대상', '완료').replace('☐', '☑')
        rewrite(edited, modified, edit)
        self.invoke('roundtrip', modified, '--template', template, '-o', result)
        self.assertTrue(verify_hwpx(result)['ok'])
        with ZipFile(template) as before, ZipFile(result) as after:
            self.assertEqual(set(before.namelist()), set(after.namelist()))
            self.assertEqual([p for p in before.namelist() if before.read(p) != after.read(p)], [SECTION])
        self.assertEqual([t.text for t in xmlpart(result, SECTION).iter(qn('hp', 't')) if t.text],
                         ['검토 완료', '☑ 승인', '항목', '원래 행', '마지막 문단'])

    def test_mode_b_preserves_distinct_source_runs(self):
        template = self.dir / 'template.hwpx'
        template_hwpx(template)
        styled = self.dir / 'styled.hwpx'
        defs = self.dir / 'defs.hwpx'
        def add_style(head):
            props = head.find('.//hh:charProperties', NS)
            copy = deepcopy(props[0])
            copy.set('id', '1')
            copy.set('textColor', '#005599')
            props.append(copy)
            props.set('itemCnt', '2')
        rewrite(template, defs, add_style, part=HEAD)
        def split_run(root):
            first = root.find('hp:p', NS)
            first.find('.//hp:t', NS).text = '검토'
            run = LX.SubElement(first, qn('hp', 'run'), charPrIDRef='1')
            LX.SubElement(run, qn('hp', 't')).text = ' 대상'
        rewrite(defs, styled, split_run, part=SECTION)
        edited, modified, result = (self.dir / x for x in ('edited.docx', 'change.docx', 'out.hwpx'))
        self.invoke('convert', styled, '--roundtrip-anchors', '-o', edited)
        def replace(root):
            for text in root.iter(w('t')):
                text.text = (text.text or '').replace('대상', '완료')
        rewrite(edited, modified, replace)
        self.invoke('roundtrip', modified, '--template', styled, '-o', result)
        p = xmlpart(result, SECTION).find('hp:p', NS)
        self.assertEqual([node.text for node in p.findall('hp:run/hp:t', NS)], ['검토', ' 완료'])
        self.assertEqual([node.get('charPrIDRef') for node in p.findall('hp:run', NS)], ['0', '1'])

    def test_mode_b_insert_row_and_paragraph(self):
        template, edited = self.prepare()
        modified, result = self.dir / 'modified.docx', self.dir / 'output.hwpx'
        def edit(root):
            tbl = next(root.iter(w('tbl')))
            row = deepcopy(tbl.findall(w('tr'))[-1])
            for parent in row.iter():
                for child in list(parent):
                    if child.tag in (w('bookmarkStart'), w('bookmarkEnd')):
                        parent.remove(child)
            row_text = list(row.iter(w('t')))
            row_text[0].text = '신규 행'
            for token in row_text[1:]:
                token.text = ''
            tbl.append(row)
            body = root.find(w('body'))
            p = LX.Element(w('p'))
            LX.SubElement(LX.SubElement(p, w('r')), w('t')).text = '신규 문단'
            body.insert(list(body).index(tbl) + 1, p)
        rewrite(edited, modified, edit)
        self.invoke('roundtrip', modified, '--template', template, '-o', result)
        self.assertTrue(verify_hwpx(result)['ok'])
        section = xmlpart(result, SECTION)
        tbl = section.find('.//hp:tbl', NS)
        self.assertEqual(tbl.get('rowCnt'), '3')
        self.assertEqual([x.get('rowAddr') for x in tbl.iter(qn('hp', 'cellAddr'))], ['0', '1', '2'])
        self.assertIn('신규 행', ''.join(tbl.itertext()))
        texts = ''.join(section.itertext())
        self.assertLess(texts.index('신규 행'), texts.index('신규 문단'))
        self.assertLess(texts.index('신규 문단'), texts.index('마지막 문단'))

    def test_mode_b_delete_safe_row(self):
        template, edited = self.prepare()
        modified, result = self.dir / 'modified.docx', self.dir / 'output.hwpx'
        def edit(root):
            table = next(root.iter(w('tbl')))
            table.remove(table.findall(w('tr'))[0])
        rewrite(edited, modified, edit)
        self.invoke('roundtrip', modified, '--template', template, '-o', result)
        self.assertTrue(verify_hwpx(result)['ok'])
        table = xmlpart(result, SECTION).find('.//hp:tbl', NS)
        self.assertEqual(table.get('rowCnt'), '1')
        self.assertEqual(table.find('.//hp:cellAddr', NS).get('rowAddr'), '0')
        self.assertIn('원래 행', ''.join(table.itertext()))

    def test_mode_b_unapplied_edits_require_partial(self):
        template, edited = self.prepare()
        modified, result = self.dir / 'modified.docx', self.dir / 'output.hwpx'
        def edit(root):
            next(root.iter(w('t'))).text = '반영할 변경'
            root.find('.//w:pgMar', NS).set(w('left'), '2000')
        rewrite(edited, modified, edit)
        args = ('roundtrip', modified, '--template', template, '-o', result)
        denied = self.invoke(*args, exit_code=1)
        self.assertIs(denied['published'], False)
        self.assertFalse(result.exists())
        partial = self.invoke(*args, '--allow-partial')
        self.assertTrue(partial['published'])
        self.assertTrue(verify_hwpx(result)['ok'])
        self.assertIn('반영할 변경', ''.join(xmlpart(result, SECTION).itertext()))

    def test_hwp5_template_and_atomic_overwrite(self):
        template, edited = self.prepare()
        hwp = self.dir / 'old.hwp'
        hwp.write_bytes(bytes.fromhex('D0CF11E0A1B11AE1'))
        target = self.dir / 'output.hwpx'
        rejected = self.invoke('roundtrip', edited, '--template', hwp, '-o', target, exit_code=1)
        self.assertIn('TEMPLATE_IS_HWP5', json.dumps(rejected))
        self.assertFalse(target.exists())
        target.write_bytes(b'previous')
        self.invoke('roundtrip', edited, '--template', template, '-o', target, exit_code=1)
        self.assertEqual(target.read_bytes(), b'previous')
        with self.assertRaises(ValueError):
            publish_hwpx(b'invalid', target, verify=verify_hwpx, overwrite=True)
        self.assertEqual(target.read_bytes(), b'previous')
        self.invoke('roundtrip', edited, '--template', template, '-o', target, '--overwrite')
        self.assertEqual(target.read_bytes(), template.read_bytes())


if __name__ == '__main__':
    unittest.main()
