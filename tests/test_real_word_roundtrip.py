"""Regression tests for editable Word saves and hostile OPC metadata."""
from __future__ import annotations

import base64
from copy import deepcopy
from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
import tempfile
import unittest
import zlib
from zipfile import ZipFile

from lxml import etree as ET
from test_docx_to_hwpx import template_hwpx, main, ITEM, MAIN, W, P, CT, w


def package(path):
    with ZipFile(path) as z:
        return {item.filename: z.read(item) for item in z.infolist()}


def save(path, parts):
    with ZipFile(path, 'w') as z:
        for name, data in parts.items():
            z.writestr(name, data)


def xml(parts, name, callback):
    root = ET.fromstring(parts[name])
    callback(root)
    parts[name] = ET.tostring(root, encoding='utf-8', xml_declaration=True)


class WordSaveRegression(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix='word_roundtrip_')
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.template = self.folder / 'template.hwpx'
        self.docx = self.folder / 'edit.docx'
        template_hwpx(self.template)
        self.invoke('convert', self.template, '--roundtrip-anchors', '-o', self.docx)
        self.parts = package(self.docx)

    def invoke(self, *args):
        stdout = StringIO()
        with redirect_stdout(stdout):
            code = main([str(x) for x in args] + ['--json'])
        return code, json.loads(stdout.getvalue())

    def apply(self, parts=None):
        edited = self.folder / 'modified.docx'
        out = self.folder / 'result.hwpx'
        save(edited, self.parts if parts is None else parts)
        return self.invoke('roundtrip', edited, '--template', self.template, '-o', out, '--overwrite')

    def ok(self, parts=None):
        code, result = self.apply(parts)
        self.assertEqual(code, 0, result)
        self.assertTrue(result['ok'], result)
        return result

    def rejected(self, parts=None, expected=None):
        code, result = self.apply(parts)
        self.assertNotEqual(code, 0, result)
        self.assertFalse(result.get('published', False), result)
        if expected:
            self.assertIn(expected, json.dumps(result))
        return result

    def test_manifest_relocation_and_duplicate(self):
        parts = self.parts.copy()
        renamed = 'customXml/item73.xml'
        parts[renamed] = parts.pop(ITEM)
        # Preserve OPC references and declarations when moving the part.
        for name, data in list(parts.items()):
            if name.endswith('.rels') or name == '[Content_Types].xml':
                parts[name] = data.replace(b'hwpRoundtrip.xml', b'item73.xml')
        self.ok(parts)
        parts['customXml/item74.xml'] = parts[renamed]
        self.rejected(parts, 'ANCHORS_LOST')

    def test_unrelated_custom_xml_root_does_not_count_as_manifest(self):
        self.parts['customXml/itemProps1.xml'] = b'<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="urn:hwp-free:hwpx-roundtrip:1"/></ds:schemaRefs></ds:datastoreItem>'
        self.ok()

    def test_manifest_tampering_is_not_trusted(self):
        for key in ('template_sha256', 'baseline', 'anchors', 'protected'):
            with self.subTest(key=key):
                parts = self.parts.copy()
                root = ET.fromstring(parts[ITEM])
                manifest = json.loads(base64.b64decode(root.text))
                if key == 'template_sha256':
                    manifest[key] = '0' * 64
                elif key == 'baseline':
                    manifest[key] = base64.b64encode(b'not a compressed baseline').decode()
                elif key == 'anchors':
                    manifest[key][0]['name'] += 'tampered'
                else:
                    manifest[key][next(iter(manifest[key]))] = '0' * 64
                root.text = base64.b64encode(json.dumps(manifest).encode()).decode()
                parts[ITEM] = ET.tostring(root)
                self.rejected(parts)

    def test_manifest_entity_is_rejected(self):
        self.parts[ITEM] = b'<!DOCTYPE x [<!ENTITY a "AAAA">]><roundtrip xmlns="urn:hwp-free:hwpx-roundtrip:1">&a;</roundtrip>'
        self.rejected()

    def test_manifest_expansion_budget_rejects_compressed_bomb(self):
        root = ET.fromstring(self.parts[ITEM])
        manifest = json.loads(base64.b64decode(root.text))
        manifest['baseline'] = base64.b64encode(zlib.compress(b'A' * (64 * 1024 * 1024 + 1))).decode()
        root.text = base64.b64encode(json.dumps(manifest).encode()).decode()
        self.parts[ITEM] = ET.tostring(root)
        self.rejected(expected='ANCHORS_LOST')

    def test_source_font_profile_follows_exact_root_and_rejects_ambiguity(self):
        from hwp_docx_ai.source_fonts import read, ITEM as FONT_ITEM
        parts = self.parts.copy()
        expected = read(parts)
        self.assertIsNotNone(expected)
        parts['customXml/renamed-fonts.xml'] = parts.pop(FONT_ITEM)
        parts['customXml/itemProps8.xml'] = b'<item><schemaRef uri="urn:hwp-free:source-fonts"/></item>'
        self.assertEqual(read(parts), expected)
        parts['customXml/another-fonts.xml'] = parts['customXml/renamed-fonts.xml']
        with self.assertRaises(ValueError):
            read(parts)

    def test_metadata_changes_are_ignored(self):
        parts = self.parts.copy()
        for name in ('docProps/core.xml', 'word/settings.xml', 'word/webSettings.xml',
                     'word/fontTable.xml', 'word/theme/theme1.xml', 'word/stylesWithEffects.xml'):
            with self.subTest(part=name):
                altered = parts.copy()
                xml(altered, name, lambda root: root.set('testMetadata', 'changed'))
                self.ok(altered)

    def test_style_and_numbering_serialization_is_not_a_change(self):
        for name in ('word/styles.xml', 'word/numbering.xml'):
            with self.subTest(part=name):
                parts = self.parts.copy()
                root = ET.fromstring(parts[name])
                ET.indent(root)
                parts[name] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
                result = self.ok(parts)
                self.assertNotIn('FORMATTING_CHANGE_NOT_APPLIED', json.dumps(result))

    def test_real_style_change_warns_and_is_not_applied(self):
        def bold(root):
            style = next(root.iter(w('style')))
            props = style.find(w('rPr'))
            if props is None:
                props = ET.SubElement(style, w('rPr'))
            ET.SubElement(props, w('b'))
        xml(self.parts, 'word/styles.xml', bold)
        result = self.ok()
        self.assertIn('FORMATTING_CHANGE_NOT_APPLIED', json.dumps(result))
        self.assertEqual((self.folder / 'result.hwpx').read_bytes(), self.template.read_bytes())

    def test_style_or_numbering_part_addition_and_removal_warns(self):
        from hwp_docx_ai.roundtrip_opc import compare
        for kind in ('styles', 'numbering'):
            with self.subTest(kind=kind):
                reduced = self.parts.copy()
                name = 'word/' + kind + '.xml'
                del reduced[name]
                def remove_rel(root):
                    for child in list(root):
                        if child.get('Target') == kind + '.xml':
                            root.remove(child)
                xml(reduced, 'word/_rels/document.xml.rels', remove_rel)
                def remove_type(root):
                    for child in list(root):
                        if child.get('PartName') == '/' + name:
                            root.remove(child)
                xml(reduced, '[Content_Types].xml', remove_type)
                for before, after in ((self.parts, reduced), (reduced, self.parts)):
                    issues, formatting, _ = compare(before, after, ITEM)
                    self.assertFalse(issues, issues)
                    self.assertIn(name, formatting)

    def test_direct_font_change_allows_text_but_warns(self):
        # Colour of typed text is applied (and read back by the format gate);
        # its size follows Word's run styles and is still only reported.
        for prop, attrs in (('color', {w('val'): 'FF0000'}), ('sz', {w('val'): '40'})):
            with self.subTest(prop=prop):
                parts = self.parts.copy()

                def change(root):
                    t = next(t for t in root.iter(w('t')) if t.text)
                    t.text = 'font and text changed'
                    run = t.getparent()
                    props = run.find(w('rPr'))
                    if props is None:
                        props = ET.Element(w('rPr'))
                        run.insert(0, props)
                    ET.SubElement(props, w(prop), attrs)
                xml(parts, MAIN, change)
                result = self.ok(parts)
                if prop == 'color':
                    self.assertIn('colour', result.get('formatting_applied', []))
                    self.assertEqual(result['formatting_not_applied'], [])
                else:
                    self.assertIn('FORMATTING_CHANGE_NOT_APPLIED', json.dumps(result))
                from test_docx_to_hwpx import xmlpart, SECTION
                self.assertIn('font and text changed', ''.join(xmlpart(self.folder / 'result.hwpx', SECTION).itertext()))

    def test_table_grid_width_and_section_geometry_changes_block(self):
        # Stage F2 applies a column width change (regrid); page geometry still blocks.
        for kind in ('table', 'section'):
            with self.subTest(kind=kind):
                parts = self.parts.copy()
                def change(root):
                    if kind == 'table':
                        col = next(root.iter(w('gridCol')))
                        col.set(w('w'), str(int(col.get(w('w'), '0')) + 123))
                    else:
                        pg = next(root.iter(w('pgSz')))
                        pg.set(w('w'), str(int(pg.get(w('w'), '0')) + 123))
                xml(parts, MAIN, change)
                if kind == 'table':
                    self.assertEqual(self.ok(parts)['path'], 'aligned')
                else:
                    self.rejected(parts, 'PARTIAL_APPLY_BLOCKED')

    def test_header_prefix_and_split_runs_preserve_content(self):
        from hwp_docx_ai.roundtrip_opc import compare
        expected = self.parts.copy()
        name = 'word/header1.xml'
        expected[name] = ('<w:hdr xmlns:w="%s"><w:p><w:r><w:t>first second</w:t></w:r></w:p></w:hdr>' % W).encode()
        def declare(types):
            ET.SubElement(types, '{%s}Override' % CT, PartName='/' + name,
                ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml')
        xml(expected, '[Content_Types].xml', declare)
        def relate(rels):
            ET.SubElement(rels, '{%s}Relationship' % P, Id='rIdTestHeader',
                Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/header', Target='header1.xml')
        xml(expected, 'word/_rels/document.xml.rels', relate)
        for edited in (
            ('<x:hdr xmlns:x="%s"><x:p><x:r><x:t>first second</x:t></x:r></x:p></x:hdr>' % W).encode(),
            ('<w:hdr xmlns:w="%s"><w:p><w:r><w:t xml:space="preserve">first </w:t></w:r>'
             '<w:r><w:t>second</w:t></w:r></w:p></w:hdr>' % W).encode(),
        ):
            actual = expected.copy()
            actual[name] = edited
            issues, _, _ = compare(expected, actual, ITEM)
            self.assertFalse(issues, issues)
            actual[name] = edited.replace(b'second', b'changed')
            issues, _, _ = compare(expected, actual, ITEM)
            self.assertTrue(issues)

    def test_same_format_run_splitting_is_accepted(self):
        def change(root):
            t = next(t for t in root.iter(w('t')) if t.text and len(t.text) >= 2)
            run = t.getparent()
            clone = deepcopy(run)
            original = t.text
            t.text = original[:1]
            clone.find(w('t')).text = original[1:]
            run.addnext(clone)
        xml(self.parts, MAIN, change)
        self.ok()

    def test_added_note_separators_are_ignored_but_note_text_is_blocked(self):
        for kind in ('footnotes', 'endnotes'):
            with self.subTest(kind=kind):
                parts = self.parts.copy()
                singular = kind[:-1]
                name = 'word/' + kind + '.xml'
                root = ET.Element(w(kind), nsmap={'w': W})
                note = ET.SubElement(root, w(singular), {w('id'): '-1', w('type'): 'separator'})
                ET.SubElement(ET.SubElement(ET.SubElement(note, w('p')), w('r')), w('separator'))
                parts[name] = ET.tostring(root)
                def declare(types):
                    ET.SubElement(types, '{%s}Override' % CT, PartName='/' + name,
                        ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.' + kind + '+xml')
                xml(parts, '[Content_Types].xml', declare)
                def relate(rels):
                    ET.SubElement(rels, '{%s}Relationship' % P, Id='rIdAdded' + kind,
                        Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + kind,
                        Target=kind + '.xml')
                xml(parts, 'word/_rels/document.xml.rels', relate)
                self.ok(parts)
                note = ET.SubElement(root, w(singular), {w('id'): '1'})
                text = ET.SubElement(ET.SubElement(ET.SubElement(note, w('p')), w('r')), w('t'))
                text.text = 'actual note content'
                parts[name] = ET.tostring(root)
                self.rejected(parts, 'PARTIAL_APPLY_BLOCKED')

    def test_word_save_markup_does_not_change_text(self):
        def change(root):
            p = next(root.iter(w('p')))
            p.set(w('rsidR'), '00ABCDEF')
            p.set('{http://schemas.microsoft.com/office/word/2010/wordml}paraId', '12345678')
            p.set('{http://schemas.microsoft.com/office/word/2010/wordml}textId', '12345678')
            p.append(ET.Element(w('proofErr'), {w('type'): 'spellStart'}))
            run = ET.SubElement(p, w('r'))
            ET.SubElement(run, w('lastRenderedPageBreak'))
        xml(self.parts, MAIN, change)
        self.ok()

    def test_word_text_and_spaces_are_preserved(self):
        value = '  edited text  '
        def change(root):
            t = next(t for t in root.iter(w('t')) if t.text)
            t.text = value
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        xml(self.parts, MAIN, change)
        self.ok()
        from test_docx_to_hwpx import xmlpart, SECTION
        self.assertIn(value, ''.join(xmlpart(self.folder / 'result.hwpx', SECTION).itertext()))

    def test_duplicate_relationship_ids_are_rejected(self):
        rels = 'word/_rels/document.xml.rels'
        def duplicate(root):
            root.append(ET.fromstring(ET.tostring(root[0])))
        xml(self.parts, rels, duplicate)
        self.rejected()

    def test_relationship_reorder_and_id_renumber_is_accepted(self):
        rels = 'word/_rels/document.xml.rels'
        def reorder(root):
            for index, child in enumerate(root):
                child.set('Id', 'rIdRenumbered' + str(index))
            root[:] = list(reversed(root[:]))
        xml(self.parts, rels, reorder)
        self.ok()

    def test_duplicate_relationship_target_is_rejected(self):
        rels = 'word/_rels/document.xml.rels'
        def duplicate(root):
            extra = deepcopy(root[0])
            extra.set('Id', 'rIdDuplicateTarget')
            root.append(extra)
        xml(self.parts, rels, duplicate)
        self.rejected()

    def test_external_hyperlink_aliases_can_share_target(self):
        from hwp_docx_ai.roundtrip_opc import compare
        expected = self.parts.copy()
        rels = 'word/_rels/document.xml.rels'
        def add(root):
            ET.SubElement(root, '{%s}Relationship' % P, Id='rIdLinkA',
                          Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
                          Target='https://example.invalid/source', TargetMode='External')
        xml(expected, rels, add)
        actual = expected.copy()
        def alias(root):
            item = deepcopy(next(e for e in root if e.get('Id') == 'rIdLinkA'))
            item.set('Id', 'rIdLinkB')
            root.append(item)
        xml(actual, rels, alias)
        issues, _, _ = compare(expected, actual, ITEM)
        self.assertFalse(issues, issues)
        def change(root):
            next(e for e in root if e.get('Id') == 'rIdLinkB').set('Target', 'https://example.invalid/changed')
        xml(actual, rels, change)
        issues, _, _ = compare(expected, actual, ITEM)
        self.assertTrue(issues)

    def test_table_row_height_and_cell_padding_warn_and_keep_template(self):
        def change(root):
            row = next(root.iter(w('tr')))
            props = row.find(w('trPr'))
            if props is None:
                props = ET.Element(w('trPr'))
                row.insert(0, props)
            ET.SubElement(props, w('trHeight'), {w('val'): '500', w('hRule'): 'atLeast'})
            cell = next(row.iter(w('tc')))
            props = cell.find(w('tcPr'))
            margins = props.find(w('tcMar'))
            if margins is None:
                margins = ET.SubElement(props, w('tcMar'))
            side = margins.find(w('top'))
            if side is None:
                side = ET.SubElement(margins, w('top'))
            side.set(w('w'), '200')
            side.set(w('type'), 'dxa')
        xml(self.parts, MAIN, change)
        result = self.ok()
        self.assertIn('FORMATTING_CHANGE_NOT_APPLIED', json.dumps(result))
        self.assertEqual((self.folder / 'result.hwpx').read_bytes(), self.template.read_bytes())

    def test_table_row_height_without_other_row_properties_warns(self):
        from hwp_docx_ai.roundtrip_opc import document_view, semantic
        original = ET.fromstring(self.parts[MAIN])
        row = next(original.iter(w('tr')))
        old = row.find(w('trPr'))
        if old is not None: row.remove(old)
        changed = deepcopy(original)
        row = next(changed.iter(w('tr')))
        props = ET.Element(w('trPr'))
        ET.SubElement(props, w('trHeight'), {w('val'): '500', w('hRule'): 'atLeast'})
        row.insert(0, props)
        self.assertEqual(semantic(document_view(original)), semantic(document_view(changed)))

    def test_external_custom_xml_relationship_is_rejected(self):
        rels = 'word/_rels/document.xml.rels'
        def external(root):
            rel = next(x for x in root if x.get('Target') == '../customXml/hwpFreeSourceFonts.xml')
            rel.set('TargetMode', 'External')
            rel.set('Target', 'https://example.invalid/manifest.xml')
        xml(self.parts, rels, external)
        self.rejected()

    def test_external_custom_xml_in_ignored_relationships_is_rejected(self):
        rels = 'customXml/_rels/item1.xml.rels'
        def external(root):
            ET.SubElement(root, '{%s}Relationship' % P, Id='rIdMalicious',
                Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml',
                Target='https://example.invalid/item.xml', TargetMode='External')
        xml(self.parts, rels, external)
        self.rejected()

    def test_unknown_relation_type_in_ignored_relationships_is_rejected(self):
        rels = 'customXml/_rels/item1.xml.rels'
        def malicious(root):
            root[0].set('Type', 'urn:evil/foo')
        xml(self.parts, rels, malicious)
        self.rejected()

    def test_unknown_relation_type_to_ignored_part_is_rejected(self):
        rels = 'word/_rels/document.xml.rels'
        def malicious(root):
            rel = next(x for x in root if x.get('Target') == 'theme/theme1.xml')
            rel.set('Type', 'urn:evil/theme')
        xml(self.parts, rels, malicious)
        self.rejected()

    def test_dangling_and_traversal_relationships_are_rejected(self):
        rels = 'word/_rels/document.xml.rels'
        for target in ('missing-target.xml', '../../outside.xml'):
            with self.subTest(target=target):
                parts = self.parts.copy()
                xml(parts, rels, lambda root: root[0].set('Target', target))
                self.rejected(parts)

    def test_unsupported_drawing_is_blocked(self):
        def change(root):
            p = next(root.iter(w('p')))
            run = ET.SubElement(p, w('r'))
            ET.SubElement(run, w('drawing'))
        xml(self.parts, MAIN, change)
        self.rejected(expected='PARTIAL_APPLY_BLOCKED')

    def test_anchor_move_to_another_paragraph_is_blocked(self):
        def change(root):
            starts = list(root.iter(w('bookmarkStart')))
            start = next(x for x in starts if x.get(w('name'), '').startswith('Db'))
            paragraphs = list(root.iter(w('p')))
            other = next(p for p in paragraphs if p is not start.getparent())
            other.append(start)
        xml(self.parts, MAIN, change)
        self.rejected()


if __name__ == '__main__':
    unittest.main()
