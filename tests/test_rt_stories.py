"""Stage F3: header and footer stories paired by position (hwpx_rt_stories)."""
from __future__ import annotations

import io
import sys
import unittest
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as LX

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from hwp_docx_ai import hwpx_rt_stories as S  # noqa: E402

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HS = 'http://www.hancom.co.kr/hwpml/2011/section'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
PAGE = ('page',)


def w(name): return '{%s}%s' % (W, name)
def hp(name): return '{%s}%s' % (HP, name)


def word_paragraph(xml):
    return LX.fromstring('<w:p xmlns:w="%s">%s</w:p>' % (W, xml))


def story(kind, *paragraphs):
    tag = 'hdr' if kind == 'header' else 'ftr'
    body = ''.join('<w:p><w:pPr><w:pStyle w:val="a5"/></w:pPr>%s</w:p>' % p for p in paragraphs)
    return ('<w:%s xmlns:w="%s">%s</w:%s>' % (tag, W, body, tag)).encode()


def run(value):
    return '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' % value


def package(sections, stories, *, even=False):
    """A minimal DOCX part map: sections = [{(kind, type): part}], stories = {part: bytes}."""
    rels, refs_xml = [], []
    for refs in sections:
        xml = []
        for key, part in refs.items():
            if key == 'titlePg':
                continue
            rid = 'rId%d' % (len(rels) + 1)
            rels.append('<Relationship Id="%s" Type="%s%s" Target="%s"/>' % (rid, REL, key[0], part[len('word/'):]))
            xml.append('<w:%sReference w:type="%s" r:id="%s"/>' % (key[0], key[1], rid))
        if refs.get('titlePg'):
            xml.append('<w:titlePg/>')
        refs_xml.append('<w:sectPr>%s<w:pgSz w:w="11906" w:h="16838"/></w:sectPr>' % ''.join(xml))
    paragraphs = ''.join('<w:p><w:pPr>%s</w:pPr><w:r><w:t>s%d</w:t></w:r></w:p>' % (x, i)
                         for i, x in enumerate(refs_xml[:-1]))
    document = ('<w:document xmlns:w="%s" xmlns:r="%s"><w:body>%s<w:p><w:r><w:t>last</w:t></w:r></w:p>%s'
                '</w:body></w:document>' % (W, R, paragraphs, refs_xml[-1]))
    parts = {'word/document.xml': document.encode(),
             'word/_rels/document.xml.rels': ('<Relationships xmlns="%s">%s</Relationships>'
                                              % (PR, ''.join(rels))).encode(),
             'word/settings.xml': ('<w:settings xmlns:w="%s">%s</w:settings>'
                                   % (W, '<w:evenAndOddHeaders/>' if even else '')).encode()}
    parts.update(stories)
    return parts


def template_section(*stories, page_num=None):
    """A template section with story controls: (kind, applyPageType, [paragraph run XML])."""
    controls = []
    for kind, apply, paragraphs in stories:
        body = ''.join('<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                       '%s<hp:linesegarray><hp:lineseg/></hp:linesegarray></hp:p>' % p for p in paragraphs)
        controls.append('<hp:ctrl><hp:%s id="" applyPageType="%s"><hp:subList>%s</hp:subList></hp:%s></hp:ctrl>'
                        % (kind, apply, body, kind))
    if page_num:
        controls.append('<hp:ctrl><hp:pageNum pos="%s" formatType="DIGIT" sideChar="-"/></hp:ctrl>' % page_num)
    return LX.fromstring('<hs:sec xmlns:hs="%s" xmlns:hp="%s"><hp:p id="0"><hp:run charPrIDRef="0"><hp:secPr/>%s'
                         '<hp:t>body</hp:t></hp:run></hp:p></hs:sec>' % (HS, HP, ''.join(controls)))


def hrun(value, style='4'):
    return '<hp:run charPrIDRef="%s"><hp:t>%s</hp:t></hp:run>' % (style, value)


class TokenTest(unittest.TestCase):
    def test_word_tokens(self):
        p = word_paragraph('<w:bookmarkStart w:id="1" w:name="x"/>' + run('a') + '<w:r><w:tab/><w:br/></w:r>'
                           '<w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple>'
                           '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE \\* MERGEFORMAT'
                           '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                           '<w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' + run('b'))
        self.assertEqual(S.word_paragraph_tokens(p), ('a', '\t', '\n', PAGE, PAGE, 'b'))
        other = word_paragraph('<w:fldSimple w:instr=" DATE "><w:r><w:t>x</w:t></w:r></w:fldSimple>'
                               '<w:r><w:drawing/></w:r>')
        self.assertEqual(S.word_paragraph_tokens(other), (('other', 'field:DATE'), ('other', 'drawing')))

    def test_template_tokens(self):
        p = LX.fromstring('<hp:p xmlns:hp="%s"><hp:run charPrIDRef="1"><hp:t>a<hp:tab/>b<hp:lineBreak/></hp:t>'
                          '<hp:ctrl><hp:autoNum numType="PAGE"/></hp:ctrl><hp:t>c</hp:t></hp:run>'
                          '<hp:linesegarray/></hp:p>' % HP)
        self.assertEqual(S.template_paragraph_tokens(p), ('a', '\t', 'b', '\n', PAGE, 'c'))
        self.assertTrue(S.rewritable(p))
        boxed = LX.fromstring('<hp:p xmlns:hp="%s"><hp:run><hp:pic/></hp:run></hp:p>' % HP)
        self.assertFalse(S.rewritable(boxed))


class PairingTest(unittest.TestCase):
    def renamed_header_case(self, edited='CASE'):
        """Word renamed the prepared default header and added blank even/first parts."""
        roots = {'Contents/section0.xml': template_section(('header', 'BOTH', ['<hp:run charPrIDRef="4"/>']))}
        baseline = package([{('header', 'default'): 'word/header1.xml'}],
                           {'word/header1.xml': story('header', '')})
        current = package([{('header', 'even'): 'word/header1.xml', ('header', 'default'): 'word/header2.xml',
                            ('footer', 'even'): 'word/footer1.xml', ('footer', 'default'): 'word/footer2.xml',
                            ('header', 'first'): 'word/header3.xml', ('footer', 'first'): 'word/footer3.xml'}],
                          {'word/header1.xml': story('header', ''), 'word/header2.xml': story('header', run(edited)),
                           'word/header3.xml': story('header', ''), 'word/footer1.xml': story('footer', ''),
                           'word/footer2.xml': story('footer', ''), 'word/footer3.xml': story('footer', '')})
        return roots, baseline, current

    def test_renamed_parts_are_paired_by_reference_type(self):
        roots, baseline, current = self.renamed_header_case()
        pairs = S.map_stories(roots, baseline, current)
        keyed = {(p.kind, p.word_type): p for p in pairs}
        self.assertEqual(sorted(keyed), [('footer', 'default'), ('footer', 'even'), ('footer', 'first'),
                                         ('header', 'default'), ('header', 'even'), ('header', 'first')])
        default = keyed[('header', 'default')]
        self.assertEqual((default.baseline_part, default.current_part), ('word/header1.xml', 'word/header2.xml'))
        self.assertFalse(keyed[('header', 'even')].displayed)    # no evenAndOddHeaders
        self.assertFalse(keyed[('header', 'first')].displayed)   # no titlePg
        plans = {id(p): S.plan_story_edits(p) for p in pairs}
        self.assertEqual(plans[id(default)], [{'op': 'story_set', 'section': 'Contents/section0.xml',
                                               'kind': 'header', 'type': 'default', 'paragraph': 0,
                                               'tokens': list('CASE')}])
        for pair in pairs:
            if pair is not default:
                self.assertEqual(plans[id(pair)], [], (pair.kind, pair.word_type))
        issues = [{'reason': 'UNREPRESENTED_PART_ADDED', 'part': 'word/header3.xml'},
                  {'reason': 'UNREPRESENTED_PART_CHANGE', 'part': 'word/header2.xml'},
                  {'reason': 'UNREPRESENTED_PART_ADDED', 'part': 'word/comments.xml'}]
        kept, cleared = S.explain_story_issues(issues, pairs, plans)
        self.assertEqual([i['part'] for i in kept], ['word/comments.xml'])
        self.assertEqual(len(cleared), 2)

    def test_apply_writes_text_and_page_number(self):
        roots, baseline, current = self.renamed_header_case()
        ops = [{'op': 'story_set', 'section': 'Contents/section0.xml', 'kind': 'header', 'type': 'default',
                'paragraph': 0, 'tokens': ['A', '\t', 'B', PAGE, '-']}]
        self.assertEqual(S.apply_story_edits(roots, ops), ['Contents/section0.xml'])
        p = roots['Contents/section0.xml'].find('.//' + hp('header')).find(hp('subList')).find(hp('p'))
        self.assertEqual(S.template_paragraph_tokens(p), ('A', '\t', 'B', PAGE, '-'))
        self.assertIsNone(p.find(hp('linesegarray')))
        self.assertEqual([r.get('charPrIDRef') for r in p.findall(hp('run'))], ['4'])
        self.assertEqual(p.find('.//' + hp('autoNum')).attrib, {'numType': 'PAGE'})

    def test_refusals(self):
        def plan(roots, baseline, current, key):
            pair = next(p for p in S.map_stories(roots, baseline, current) if (p.kind, p.word_type) == key)
            result = S.plan_story_edits(pair)
            return result.reason if isinstance(result, S.StoryRefusal) else result

        roots, baseline, current = self.renamed_header_case()
        two = dict(current, **{'word/header2.xml': story('header', run('a'), run('b'))})
        self.assertEqual(plan(roots, baseline, two, ('header', 'default')), 'STORY_STRUCTURE_CHANGED')
        drawn = dict(current, **{'word/header2.xml': story('header', '<w:r><w:drawing/></w:r>')})
        self.assertEqual(plan(roots, baseline, drawn, ('header', 'default')), 'STORY_CHANGE_UNSUPPORTED')
        other = {'Contents/section0.xml': template_section(('header', 'BOTH', [hrun('not prepared')]))}
        self.assertEqual(plan(other, baseline, current, ('header', 'default')), 'STORY_MAPPING_UNVERIFIED')
        shown = package([{('header', 'default'): 'word/header2.xml', ('header', 'first'): 'word/header3.xml',
                          'titlePg': True}],
                        {'word/header2.xml': story('header', ''), 'word/header3.xml': story('header', run('cover'))})
        self.assertEqual(plan(roots, baseline, shown, ('header', 'first')), 'STORY_ADDED_NOT_APPLIED')
        same = dict(shown, **{'word/header3.xml': story('header', '')})
        self.assertEqual(plan(roots, baseline, same, ('header', 'first')), [])
        # A footer the forward converter made from hp:pageNum has no story control.
        numbered = {'Contents/section0.xml': template_section(page_num='BOTTOM_CENTER')}
        base = package([{('footer', 'default'): 'word/footer1.xml'}],
                       {'word/footer1.xml': story('footer', '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r>'
                                                            '</w:fldSimple>')})
        edit = package([{('footer', 'default'): 'word/footer1.xml'}],
                       {'word/footer1.xml': story('footer', run('x') + '<w:fldSimple w:instr=" PAGE "><w:r>'
                                                            '<w:t>1</w:t></w:r></w:fldSimple>')})
        self.assertEqual(plan(numbered, base, edit, ('footer', 'default')), 'STORY_NOT_WRITABLE')
        gone = package([{}], {})
        filled = package([{('header', 'default'): 'word/header1.xml'}],
                         {'word/header1.xml': story('header', run('kept'))})
        tpl = {'Contents/section0.xml': template_section(('header', 'BOTH', [hrun('kept')]))}
        self.assertEqual(plan(tpl, filled, gone, ('header', 'default')), 'STORY_REMOVED_NOT_APPLIED')

    def test_even_story_and_multiple_sections(self):
        roots = {'Contents/section0.xml': template_section(('footer', 'ODD_PAGE', [hrun('odd')]),
                                                           ('footer', 'EVEN_PAGE', [hrun('even')])),
                 'Contents/section1.xml': template_section(('footer', 'BOTH', [hrun('two')]))}
        baseline = package([{('footer', 'default'): 'word/footer1.xml', ('footer', 'even'): 'word/footer2.xml'},
                            {('footer', 'default'): 'word/footer3.xml'}],
                           {'word/footer1.xml': story('footer', run('odd')),
                            'word/footer2.xml': story('footer', run('even')),
                            'word/footer3.xml': story('footer', run('two'))}, even=True)
        current = package([{('footer', 'default'): 'word/footer9.xml', ('footer', 'even'): 'word/footer2.xml'},
                           {('footer', 'default'): 'word/footer3.xml'}],
                          {'word/footer9.xml': story('footer', run('odd')),
                           'word/footer2.xml': story('footer', run('EVEN')),
                           'word/footer3.xml': story('footer', run('TWO'))}, even=True)
        pairs = S.map_stories(roots, baseline, current)
        ops = [op for p in pairs for op in S.plan_story_edits(p)]
        self.assertEqual([(o['section'], o['type'], ''.join(o['tokens'])) for o in ops],
                         [('Contents/section0.xml', 'even', 'EVEN'), ('Contents/section1.xml', 'default', 'TWO')])
        S.apply_story_edits(roots, ops)
        evens = S.story_paragraphs(S.template_story_controls(roots['Contents/section0.xml'])[('footer', 'even')])
        self.assertEqual(S.template_paragraph_tokens(evens[0]), tuple('EVEN'))
        self.assertEqual(S.story_gate(current, current, pairs), [])
        self.assertEqual(S.story_gate(baseline, current, pairs)[0]['reason'], 'STORY_NOT_CONSERVED')

    def test_unmodelled_content_keeps_its_issue(self):
        # A header table: the token model sees only ('other', 'tbl'), so an
        # edited cell looks unchanged. Its part issue must stay for the existing check.
        def table(value):
            return story('header', '').replace(b'</w:hdr>', ('<w:tbl><w:tr><w:tc><w:p>%s</w:p></w:tc></w:tr></w:tbl>'
                                                              '</w:hdr>' % run(value)).encode())
        roots = {'Contents/section0.xml': template_section(('header', 'BOTH', ['<hp:run charPrIDRef="4"/>']))}
        baseline = package([{('header', 'default'): 'word/header1.xml'}], {'word/header1.xml': table('old')})
        current = package([{('header', 'default'): 'word/header2.xml'}], {'word/header2.xml': table('new')})
        pairs = S.map_stories(roots, baseline, current)
        plans = {id(p): S.plan_story_edits(p) for p in pairs}
        self.assertEqual(list(plans.values()), [[]])
        self.assertFalse(S.modelled(pairs[0]))
        issue = {'reason': 'UNREPRESENTED_PART_CHANGE', 'part': 'word/header2.xml'}
        self.assertEqual(S.explain_story_issues([issue], pairs, plans), ([issue], []))

    def test_section_count_mismatch_refuses_and_clears_nothing(self):
        roots = {'Contents/section0.xml': template_section(('header', 'BOTH', [hrun('same')]))}
        baseline = package([{('header', 'default'): 'word/header1.xml'}],
                           {'word/header1.xml': story('header', run('same'))})
        # The user added a section break: Word now has two sections.
        current = package([{('header', 'default'): 'word/header1.xml'}, {('header', 'default'): 'word/header2.xml'}],
                          {'word/header1.xml': story('header', run('edited')),
                           'word/header2.xml': story('header', run('same'))})
        pairs = S.map_stories(roots, baseline, current)
        self.assertTrue(all(not p.sections_match for p in pairs))
        plans = {id(p): S.plan_story_edits(p) for p in pairs}
        self.assertEqual([r.reason for r in plans.values()], ['STORY_SECTIONS_MISMATCHED'])
        issue = {'reason': 'UNREPRESENTED_PART_CHANGE', 'part': 'word/header1.xml'}
        self.assertEqual(S.explain_story_issues([issue], pairs, plans), ([issue], []))

    def test_mixed_run_styles_are_not_rewritten(self):
        roots = {'Contents/section0.xml': template_section(('footer', 'BOTH', [hrun('a', '4') + hrun('b', '5')]))}
        baseline = package([{('footer', 'default'): 'word/footer1.xml'}],
                           {'word/footer1.xml': story('footer', run('a') + run('b'))})
        current = package([{('footer', 'default'): 'word/footer1.xml'}],
                          {'word/footer1.xml': story('footer', run('a') + run('c'))})
        pair = S.map_stories(roots, baseline, current)[0]
        self.assertEqual(S.plan_story_edits(pair).reason, 'STORY_CHANGE_UNSUPPORTED')

    def test_section_reference_changes_only(self):
        def sect(xml):
            return LX.fromstring('<w:sectPr xmlns:w="%s" xmlns:r="%s">%s</w:sectPr>' % (W, R, xml))
        base = sect('<w:headerReference w:type="default" r:id="rId1"/><w:pgSz w:w="11906"/>')
        word = sect('<w:headerReference w:type="even" r:id="rId9"/><w:headerReference w:type="default" '
                    'r:id="rId10"/><w:footerReference w:type="first" r:id="rId3"/><w:pgSz w:w="11906"/>'
                    '<w:titlePg/>')
        self.assertTrue(S.section_reference_changes_only(base, word))
        self.assertFalse(S.section_reference_changes_only(base, word, allow_title_page=False))
        wide = sect('<w:pgSz w:w="16838"/>')
        self.assertFalse(S.section_reference_changes_only(base, wide))


# --------------------------------------------------------------------------- forward reconversion

def forward_parts(data):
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


def rebuild(raw, sections):
    out = io.BytesIO()
    with ZipFile(io.BytesIO(raw)) as source, ZipFile(out, 'w') as dest:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename in sections:
                data = LX.tostring(sections[info.filename], xml_declaration=True, encoding='UTF-8')
            dest.writestr(info, data)
    return out.getvalue()


def rename_story(parts, old, new):
    """Simulate Word renaming a story part on save."""
    out = dict(parts)
    out[new] = out.pop(old)
    rels = out['word/_rels/document.xml.rels'].decode()
    out['word/_rels/document.xml.rels'] = rels.replace('Target="%s"' % old[len('word/'):],
                                                       'Target="%s"' % new[len('word/'):]).encode()
    return out


if __name__ == '__main__':
    unittest.main()
