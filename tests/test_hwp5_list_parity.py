"""List-reference parity for HWP 5 sources built in memory; no document renderer is started."""
from copy import deepcopy
from pathlib import Path
import sys
import struct
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from hwp_docx_ai import converter_hwp5, hwp5_parity, hwp5_records, verifier
from hwp_docx_ai.hwpx_xml import NS, q, xml
import hwp5_builder

PARAGRAPHS = [("plain heading", 0), ("bullet one", 1), ("filler a", 0), ("bullet two", 1), ("filler b", 0),
              ("unresolved one", 2), ("unresolved two", 2)]
SHAPES = ((0, 0), (3, 1), (3, 0))


class ListParity(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.source = Path(cls.temp.name) / "source.hwp"
        hwp5_builder.hwp5_file(cls.source, PARAGRAPHS, para_shapes=SHAPES)
        cls.docx = Path(cls.temp.name) / "result.docx"
        cls.report = converter_hwp5.convert_to_docx(cls.source, cls.docx)

    @classmethod
    def tearDownClass(cls):
        cls.temp.cleanup()

    def parity(self, docx):
        counts, grid, _, _ = verifier.read_doc(docx)
        return hwp5_parity.verify_source(self.source, docx, counts, grid)

    def altered(self, mode):
        target = Path(self.temp.name) / (mode + ".docx")
        with ZipFile(self.docx) as source, ZipFile(target, "w") as output:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == "word/document.xml":
                    root = xml(data)
                    refs = root.findall(".//w:p/w:pPr/w:numPr", NS)
                    self.assertEqual(len(refs), 2)
                    if mode == "missing":
                        refs[0].getparent().remove(refs[0])
                    elif mode == "invalid":
                        refs[0].find("w:numId", NS).set(q("w:val"), "999999")
                    elif mode.startswith("move"):
                        index = int(mode[-1])
                        paragraphs = list(root.iter(q("w:p")))
                        donor = refs[index].getparent()
                        if mode.startswith("move_same_offset"):
                            recipient = paragraphs[paragraphs.index(donor.getparent()) + 1]
                        else:
                            recipient = next(p for p in paragraphs if "plain heading" in
                                             "".join(p.itertext(q("w:t"))))
                        ppr = recipient.find(q("w:pPr"))
                        self.assertIsNotNone(ppr)
                        self.assertIsNone(ppr.find(q("w:numPr")))
                        donor.remove(refs[index])
                        ppr.append(refs[index])
                    elif mode == "level":
                        refs[0].find("w:ilvl", NS).set(q("w:val"), "1")
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif item.filename == "word/numbering.xml" and mode in ("marker", "format", "override"):
                    root = xml(data)
                    document = xml(source.read("word/document.xml"))
                    num_id = document.find(".//w:numPr/w:numId", NS).get(q("w:val"))
                    num = next(n for n in root.findall(q("w:num")) if n.get(q("w:numId")) == num_id)
                    aid = num.find(q("w:abstractNumId")).get(q("w:val"))
                    abstract = next(a for a in root.findall(q("w:abstractNum")) if a.get(q("w:abstractNumId")) == aid)
                    level = next(l for l in abstract.findall(q("w:lvl")) if l.get(q("w:ilvl")) == "0")
                    if mode == "override":
                        override = etree.SubElement(num, q("w:lvlOverride"), {q("w:ilvl"): "0"})
                        level = deepcopy(level)
                        override.append(level)
                    if mode == "format":
                        level.find(q("w:numFmt")).set(q("w:val"), "decimal")
                    else:
                        level.find(q("w:lvlText")).set(q("w:val"), "*")
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                output.writestr(item, data)
        return target

    def test_unmodified_conversion_passes_with_advisory_warnings(self):
        checks, evidence = self.parity(self.docx)
        self.assertTrue(checks["list_paragraphs"])
        self.assertEqual(evidence["list_paragraphs"], 2)
        self.assertEqual(evidence["unresolved_bullet_ref_zero_count"], 2)
        warnings = [x for x in self.report["issues"] if x["code"] == "unresolved_bullet_ref_zero"]
        self.assertEqual(len(warnings), 2)
        self.assertEqual({x["location"] for x in warnings},
                         {x["location"] for x in evidence["unresolved_bullet_ref_zero"]})
        self.assertTrue(all(x["head_type"] == 3 and x["raw_ref"] == 0 and x["para_shape_id"] == 2
                            for x in warnings))
        self.assertFalse(any(x["code"] == "undefined_numbering" for x in self.report["issues"]))

    def test_missing_and_invalid_output_lists_fail(self):
        for mode in ("missing", "invalid"):
            with self.subTest(mode=mode):
                self.assertFalse(self.parity(self.altered(mode))[0]["list_paragraphs"])

    def test_moved_markers_fail_even_when_count_is_unchanged(self):
        for mode in ("move0", "move1", "move_same_offset0"):
            with self.subTest(mode=mode):
                checks, evidence = self.parity(self.altered(mode))
                self.assertFalse(checks["list_paragraphs"])
                self.assertTrue(evidence["list_paragraph_mapping_issues"])

    def test_valid_but_wrong_level_marker_format_and_override_fail(self):
        for mode in ("level", "marker", "format", "override"):
            with self.subTest(mode=mode):
                checks, evidence = self.parity(self.altered(mode))
                self.assertFalse(checks["list_paragraphs"])
                self.assertTrue(evidence["list_paragraph_mapping_issues"])

    def test_other_broken_references_remain_strict(self):
        original = hwp5_records.HwpFile
        for heading, ref in ((2, 0), (3, 999)):
            def changed(path):
                file = original(path)
                for index in (1, 2):
                    file.info.paras[index] = dict(file.info.paras[index], heading=heading, num=ref)
                return file
            with self.subTest(heading=heading, ref=ref), patch.object(hwp5_parity.hw, "HwpFile", changed):
                checks, evidence = self.parity(self.docx)
                self.assertFalse(checks["list_paragraphs"])
                self.assertEqual(evidence["unresolved_bullet_ref_zero_count"], 0)


class BookmarkParity(unittest.TestCase):
    def test_internal_links_share_unique_bookmarks_before_and_after_definitions(self):
        h = hwp5_builder
        def marker(kind, code):
            return struct.pack('<H4s8xH', kind, code, kind).decode('utf-16le')

        def book(name, i):
            return (h.paragraph(marker(22, b'mkob') + f'Def{i}', 0)
                    + h.record(0x47, b'mkob' + bytes(8), 1)
                    + h.record(0x57, bytes.fromhex('1b020100000000400100') + h.bstr(name), 2))

        def link(target):
            return (h.paragraph(marker(3, b'klh%') + 'Link' + marker(4, b'klh%'), 0)
                    + h.record(0x47, b'klh%' + bytes(5) + h.bstr(target + ';1;0;0;') + bytes(4), 1))

        external = 'https://example.invalid/A-B'
        names = ['First', 'A-B', 'A_B', 'A_B_2', 'A B', '3title', '_3title', '한-글', '한_글',
                 'A' * 40 + '1', 'A' * 40 + '2', 'A' * 38 + '_10']
        refs = b''.join(link('#' + name) for name in names)
        body = refs + b''.join(book(name, i) for i, name in enumerate(names)) + refs + link(external)
        with tempfile.TemporaryDirectory() as tmp:
            src, out = Path(tmp) / 'bookmarks.hwp', Path(tmp) / 'out.docx'
            src.write_bytes(h.compound_file({'FileHeader': h.file_header(), 'DocInfo': h.doc_info([], [(0, 0)]),
                                             'BodyText/Section0': h.pad_stream(body)}))
            converter_hwp5.convert_to_docx(src, out)
            self.assertTrue(verifier.verify(out, src)['ok'])
            with ZipFile(out) as archive:
                root = xml(archive.read('word/document.xml'))
                rels = xml(archive.read('word/_rels/document.xml.rels'))
            starts = list(root.iter(q('w:bookmarkStart')))
            values = [node.get(q('w:name')) for node in starts]
            self.assertEqual(len({v.casefold() for v in values}), len(names))
            self.assertTrue(all(len(v) <= 40 for v in values))
            self.assertEqual([''.join(n.getparent().itertext(q('w:t'))) for n in starts],
                             [f'Def{i}' for i in range(len(names))])
            for name, value in zip(names, values):
                if converter_hwp5.Engine.bookmark_name(name) == name:
                    self.assertEqual(name, value)
            links = list(root.iter(q('w:hyperlink')))
            self.assertEqual([x.get(q('w:anchor')) for x in links[:-1]], values * 2)
            self.assertEqual(next(rel.get('Target') for rel in rels if rel.get('Id') == links[-1].get(q('r:id'))),
                             external)


class PlainStoryParity(unittest.TestCase):
    @staticmethod
    def build(path, control, scope, page):
        h = hwp5_builder
        def marker(kind, code):
            return struct.pack('<H4s8xH', kind, code, kind).decode('utf-16le')
        text = marker(16, control) + (marker(21, b'pngp') if page else '')
        body = h.paragraph(text + 'body', 0)
        body += h.record(0x47, struct.pack('<4sIII', control, scope, 0, 0), 1)
        body += h.record(0x48, struct.pack('<H2xIII2B', 1, 0, 36000, 1000, 0, 0), 2)
        for tag, level, data in hwp5_records.records(h.paragraph('12', 0)):
            body += h.record(tag, data, level + 2)
        if page:
            body += h.record(0x47, struct.pack('<4sI4H', b'pngp', page << 8, 0, 40, 41, 45), 1)
        path.write_bytes(h.compound_file({'FileHeader': h.file_header(), 'DocInfo': h.doc_info([], [(0, 0)]),
                                          'BodyText/Section0': h.pad_stream(body)}))

    def test_plain_story_order_including_parity_copies_and_page_fields(self):
        with tempfile.TemporaryDirectory() as tmp:
            for story, control, outside in (('header', b'daeh', 7), ('footer', b'toof', 8)):
                for scope, page in ((0, 0), (2, 0), (0, outside)):
                    src = Path(tmp) / f'{story}{scope}{page}.hwp'
                    out = src.with_suffix('.docx')
                    edit = Path(tmp) / 'changed.docx'
                    self.build(src, control, scope, page)
                    converter_hwp5.convert_to_docx(src, out)
                    self.assertTrue(verifier.verify(out, src)['ok'])
                    with ZipFile(out) as z:
                        parts = {k: z.read(k) for k in z.namelist()}
                    copies = [k for k in parts if k.startswith('word/' + story) and '12' in xml(parts[k]).itertext(q('w:t'))]
                    self.assertEqual(len(copies), 2 if page else 1)
                    for mode in ('split', 'reverse'):
                        with self.subTest(story=story, scope=scope, page=page, mode=mode):
                            name = copies[-1]
                            root = xml(parts[name])
                            token = next(t for t in root.iter(q('w:t')) if t.text == '12')
                            if mode == 'split':
                                token.text = '1'
                                run = deepcopy(token.getparent())
                                run.find(q('w:t')).text = '2'
                                token.getparent().addnext(run)
                            else:
                                token.text = '21'
                            with ZipFile(edit, 'w') as z:
                                for key, value in parts.items():
                                    z.writestr(key, etree.tostring(root) if key == name else value)
                            result = verifier.verify(edit, src)
                            self.assertTrue(result['checks'][story + '_source_characters'])
                            self.assertEqual(result['checks'][story + '_text_order'], mode == 'split')
                            self.assertEqual(result['ok'], mode == 'split')


class NumberParity(unittest.TestCase):
    def build(self, path, start, restart, trailing=False):
        h = hwp5_builder
        info = []
        for tag, level, data in hwp5_records.records(h.doc_info([], [(0, 0), (2, 1)])):
            if tag == 0x3ff:
                continue
            if tag == 0x11:
                data = data[:44] + struct.pack('<I', 1) + data[48:]
            info.append(h.record(tag, data, level))
            if tag == 0x15:
                levels = b''.join(struct.pack('<IhhI', 0, 0, 100, 0) + h.bstr(f'^{i}.') for i in range(1, 8))
                info.append(h.record(0x17, levels + struct.pack('<H', start)))
        body = []
        for i in range(4):
            control = (struct.pack('<H4s8xH', 18, b'onwn', 18).decode('utf-16le')
                       if i == 2 and restart is not None else '')
            body.append(h.paragraph('동일' + control if trailing else control + '동일', 1, i * 1600))
            if control:
                body.append(h.record(0x47, struct.pack('<4sIH', b'onwn', 6, restart), 1))
        path.write_bytes(h.compound_file({'FileHeader': h.file_header(), 'DocInfo': h.pad_stream(b''.join(info)),
                                          'BodyText/Section0': h.pad_stream(b''.join(body))}))

    def test_numbering_starts_instances_and_effective_overrides(self):
        with tempfile.TemporaryDirectory() as tmp:
            src, out, edit = [Path(tmp) / n for n in ('source.hwp', 'base.docx', 'edit.docx')]
            for start, restart, trailing in [(3, None, False), (1, 5, False), (1, 1, False), (1, 5, True)]:
                self.build(src, start, restart, trailing)
                out.unlink(missing_ok=True)
                converter_hwp5.convert_to_docx(src, out)
                with ZipFile(out) as z:
                    parts = {n: z.read(n) for n in z.namelist()}
                cases = ['base', 'renumber', 'start', 'masked', 'format', 'marker'] if restart is None else [
                    'base', 'renumber', 'move', 'drop', 'override', 'join']
                for case in cases:
                    with self.subTest(start=start, restart=restart, trailing=trailing, case=case):
                        main, numbering = xml(parts['word/document.xml']), xml(parts['word/numbering.xml'])
                        refs = list(main.iter(q('w:numId')))
                        ids = [n.get(q('w:val')) for n in refs]
                        self.assertEqual(len(ids), 4)
                        self.assertEqual([i for i, n in enumerate(ids) if n != ids[0]],
                                         [] if restart is None else [3] if trailing else [2, 3])
                        nums = {n.get(q('w:numId')): n for n in numbering.findall(q('w:num'))}
                        first, last = nums[ids[0]], nums[ids[-1]]
                        aid = first.find(q('w:abstractNumId')).get(q('w:val'))
                        abstract = next(a for a in numbering.findall(q('w:abstractNum')) if a.get(q('w:abstractNumId')) == aid)
                        level = abstract.find(q('w:lvl'))
                        if case == 'renumber':
                            for n in refs:
                                n.set(q('w:val'), str(int(n.get(q('w:val'))) + 200))
                            for ident in set(ids):
                                nums[ident].set(q('w:numId'), str(int(ident) + 200))
                                nums[ident].find(q('w:abstractNumId')).set(q('w:val'), '811')
                            abstract.set(q('w:abstractNumId'), '811')
                        elif case in ('start', 'masked'):
                            level.find(q('w:start')).set(q('w:val'), '9')
                            if case == 'masked':
                                ov = etree.SubElement(first, q('w:lvlOverride'), {q('w:ilvl'): '0'})
                                etree.SubElement(ov, q('w:startOverride'), {q('w:val'): str(start)})
                        elif case == 'format':
                            level.find(q('w:numFmt')).set(q('w:val'), 'lowerRoman')
                        elif case == 'marker':
                            level.find(q('w:lvlText')).set(q('w:val'), 'X%1')
                        elif case == 'move':
                            refs[1].set(q('w:val'), ids[-1])
                        elif case == 'drop':
                            last.remove(last.find(q('w:lvlOverride')))
                        elif case == 'override':
                            last.find('w:lvlOverride/w:startOverride', NS).set(q('w:val'), '7')
                        elif case == 'join':
                            for n in refs:
                                n.set(q('w:val'), ids[0])
                        with ZipFile(edit, 'w') as z:
                            for name, data in parts.items():
                                changed = {'word/document.xml': main, 'word/numbering.xml': numbering}.get(name)
                                z.writestr(name, data if changed is None else etree.tostring(changed))
                        checks = verifier.verify(edit, src)['checks']
                        ok = case in ('base', 'renumber', 'masked') or (case == 'drop' and restart == 1)
                        self.assertEqual(checks['list_paragraphs'], ok)


if __name__ == "__main__":
    unittest.main()
