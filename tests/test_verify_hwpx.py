"""Independent package-level tests for the HWPX verification contract.

No Word renderer is invoked. Synthetic ZIPs are built here, not by the writer.
"""
from __future__ import annotations

import hashlib
import io
import json
import os
from pathlib import Path
import subprocess
import struct
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile, ZipInfo

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.hwpx_package import HWPXPackage, build_minimal_hwpx, build_minimal_hwpx_bytes
from hwp_docx_ai.verify_hwpx import verify_hwpx

HH = 'http://www.hancom.co.kr/hwpml/2011/head'
HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph'
HS = 'http://www.hancom.co.kr/hwpml/2011/section'
HV = 'http://www.hancom.co.kr/hwpml/2011/version'
OPF = 'http://www.idpf.org/2007/opf/'
OCF = 'urn:oasis:names:tc:opendocument:xmlns:container'
HPF = 'http://www.hancom.co.kr/schema/2011/hpf'
CHECKS = ('mimetype_first_stored', 'container_rootfile',
          'hpf_manifest_and_spine', 'xml_wellformed_and_namespaces',
          'header_id_references', 'table_grid_occupancy', 'bindata_parity',
          'encryption_check', 'zip_entry_integrity')
HEADER = 'Contents/header.xml'
SECTION = 'Contents/section0.xml'
CONTENT = 'Contents/content.hpf'
CONTAINER = 'META-INF/container.xml'


def q(ns, name):
    return '{%s}%s' % (ns, name)


def xml(node):
    return ET.tostring(node, encoding='utf-8', xml_declaration=True)


def independent_parts():
    """A small hand-authored, resolvable package, independent of writer output."""
    container = ET.Element(q(OCF, 'container'))
    rootfiles = ET.SubElement(container, q(OCF, 'rootfiles'))
    ET.SubElement(rootfiles, q(OCF, 'rootfile'), {'full-path': CONTENT})
    package = ET.Element(q(OPF, 'package'))
    manifest = ET.SubElement(package, q(OPF, 'manifest'))
    for item_id, path in (('header', HEADER), ('section0', SECTION)):
        ET.SubElement(manifest, q(OPF, 'item'), id=item_id, href=path,
                      **{'media-type': 'application/xml'})
    spine = ET.SubElement(package, q(OPF, 'spine'))
    for item_id in ('header', 'section0'):
        ET.SubElement(spine, q(OPF, 'itemref'), idref=item_id)
    head = ET.Element(q(HH, 'head'), secCnt='1')
    refs = ET.SubElement(head, q(HH, 'refList'))
    faces = ET.SubElement(refs, q(HH, 'fontfaces'), itemCnt='7')
    for lang in ('HANGUL', 'LATIN', 'HANJA', 'JAPANESE', 'OTHER', 'SYMBOL', 'USER'):
        face = ET.SubElement(faces, q(HH, 'fontface'), lang=lang, fontCnt='1')
        ET.SubElement(face, q(HH, 'font'), id='0', face='Test')
    borders = ET.SubElement(refs, q(HH, 'borderFills'), itemCnt='1')
    ET.SubElement(borders, q(HH, 'borderFill'), id='1')
    chars = ET.SubElement(refs, q(HH, 'charProperties'), itemCnt='1')
    char = ET.SubElement(chars, q(HH, 'charPr'), id='0', borderFillIDRef='1')
    ET.SubElement(char, q(HH, 'fontRef'), **dict.fromkeys(
        ('hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user'), '0'))
    paras = ET.SubElement(refs, q(HH, 'paraProperties'), itemCnt='1')
    ET.SubElement(paras, q(HH, 'paraPr'), id='0')
    styles = ET.SubElement(refs, q(HH, 'styles'), itemCnt='1')
    ET.SubElement(styles, q(HH, 'style'), id='0', paraPrIDRef='0', charPrIDRef='0')
    section = ET.Element(q(HS, 'sec'))
    p = ET.SubElement(section, q(HP, 'p'), paraPrIDRef='0', styleIDRef='0')
    run = ET.SubElement(p, q(HP, 'run'), charPrIDRef='0')
    ET.SubElement(run, q(HP, 'secPr'))
    ET.SubElement(ET.SubElement(run, q(HP, 'ctrl')), q(HP, 'colPr'))
    return {'mimetype': b'application/hwp+zip', 'version.xml': xml(ET.Element(q(HV, 'HCFVersion'))),
            CONTAINER: xml(container), 'META-INF/manifest.xml': b'<manifest/>',
            CONTENT: xml(package), HEADER: xml(head), SECTION: xml(section)}


def write_zip(path, parts, *, first='mimetype', compressed_mimetype=False):
    names = [first] + [name for name in parts if name != first]
    with ZipFile(path, 'w') as z:
        for name in names:
            method = ZIP_STORED if name == 'mimetype' and not compressed_mimetype else ZIP_DEFLATED
            z.writestr(name, parts[name], compress_type=method)


def edit_xml(parts, name, edit):
    root = ET.fromstring(parts[name])
    edit(root)
    parts[name] = xml(root)


def add_table(parts, cells, row_count=2, col_count=2):
    def edit(section):
        run = section.find('.//' + q(HP, 'run'))
        tbl = ET.SubElement(run, q(HP, 'tbl'), rowCnt=str(row_count), colCnt=str(col_count))
        rows = [ET.SubElement(tbl, q(HP, 'tr')) for _ in range(row_count)]
        for row, col, rowspan, colspan in cells:
            tc = ET.SubElement(rows[min(row, row_count - 1)], q(HP, 'tc'))
            ET.SubElement(tc, q(HP, 'cellAddr'), rowAddr=str(row), colAddr=str(col))
            ET.SubElement(tc, q(HP, 'cellSpan'), rowSpan=str(rowspan), colSpan=str(colspan))
    edit_xml(parts, SECTION, edit)


class SyntheticVerifierTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix='hwpx_verify_')
        self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name) / 'case.hwpx'

    def check(self, parts, key=None, **zip_options):
        write_zip(self.path, parts, **zip_options)
        result = verify_hwpx(self.path)
        self.assertIsInstance(result, dict)
        self.assertEqual(set(CHECKS) - set(result['checks']), set())
        self.assertEqual(result['sha256'], hashlib.sha256(self.path.read_bytes()).hexdigest())
        self.assertIsInstance(result['counts'], dict)
        if key:
            self.assertFalse(result['checks'][key], result)
            self.assertFalse(result['ok'], result)
            self.assertTrue(result['issues'], result)
        else:
            self.assertTrue(result['ok'], result)
            self.assertTrue(all(result['checks'][k] is True for k in CHECKS), result)
        return result

    def test_independent_positive_all_checks(self):
        self.check(independent_parts())

    def test_spine_allows_resolved_non_section_resources(self):
        parts = independent_parts()
        parts['Scripts/header.js'] = b'// script'
        parts['Scripts/source.js'] = b'// source'
        def add_scripts(root):
            manifest = root.find(q(OPF, 'manifest'))
            spine = root.find(q(OPF, 'spine'))
            for ident, path in [('headersc', 'Scripts/header.js'), ('sourcesc', 'Scripts/source.js')]:
                ET.SubElement(manifest, q(OPF, 'item'), id=ident, href=path)
                ET.SubElement(spine, q(OPF, 'itemref'), idref=ident)
        edit_xml(parts, CONTENT, add_scripts)
        self.check(parts)
        edit_xml(parts, CONTENT, lambda r: ET.SubElement(r.find(q(OPF, 'spine')), q(OPF, 'itemref'), idref='missing'))
        self.check(parts, 'hpf_manifest_and_spine')

    def test_new_packages_must_meet_section_rules_under_both_modes(self):
        parts = independent_parts()
        write_zip(self.path, parts)
        for allow in (False, True):
            self.assertTrue(verify_hwpx(self.path, allow_legacy_fixtures=allow)['ok'])
        edit_xml(parts, SECTION, lambda section: section.clear())
        write_zip(self.path, parts)
        for allow in (False, True):
            result = verify_hwpx(self.path, allow_legacy_fixtures=allow)
            self.assertFalse(result['ok'])
            self.assertEqual(result['compatibility_notes'], [])

    def test_mimetype_extra_or_descriptor_is_rejected(self):
        class StreamingOutput(io.BytesIO):
            def seek(self, *args):
                raise io.UnsupportedOperation("stream is not seekable")

        for variant in ('extra', 'descriptor'):
            with self.subTest(variant=variant):
                output = StreamingOutput() if variant == 'descriptor' else io.BytesIO()
                with ZipFile(output, 'w') as z:
                    for name, data in independent_parts().items():
                        info = ZipInfo(name)
                        if name == 'mimetype' and variant == 'extra':
                            info.extra = struct.pack('<HH4s', 0xcafe, 4, b'TEST')
                        z.writestr(info, data)
                self.path.write_bytes(output.getvalue())
                result = verify_hwpx(self.path)
                self.assertFalse(result['checks']['mimetype_first_stored'])
                self.assertFalse(result['ok'])

    def test_empty_section_is_invalid(self):
        parts = independent_parts()
        edit_xml(parts, SECTION, lambda sec: sec.clear())
        self.check(parts, 'xml_wellformed_and_namespaces')

    def test_section_properties_belong_to_first_direct_paragraph_and_run(self):
        for variant in ('absent', 'later_run', 'later_paragraph'):
            with self.subTest(variant=variant):
                parts = independent_parts()
                def move(sec):
                    p = sec.find(q(HP, 'p'))
                    run = p.find(q(HP, 'run'))
                    props = run.find(q(HP, 'secPr'))
                    run.remove(props)
                    if variant == 'later_paragraph':
                        p = ET.SubElement(sec, q(HP, 'p'))
                    if variant != 'absent':
                        ET.SubElement(p, q(HP, 'run')).append(props)
                edit_xml(parts, SECTION, move)
                self.check(parts, 'xml_wellformed_and_namespaces')

    def test_seven_font_groups_and_slots_are_required_independently(self):
        for variant in ('group', 'slot', 'both', 'missing_font_ref'):
            with self.subTest(variant=variant):
                parts = independent_parts()
                def remove(head):
                    faces = head.find('.//' + q(HH, 'fontfaces'))
                    if variant in ('group', 'both'):
                        faces.remove(faces[-1])
                        faces.set('itemCnt', '6')
                    char = head.find('.//' + q(HH, 'charPr'))
                    ref = char.find(q(HH, 'fontRef'))
                    if variant in ('slot', 'both'):
                        del ref.attrib['user']
                    if variant == 'missing_font_ref':
                        char.remove(ref)
                edit_xml(parts, HEADER, remove)
                self.check(parts, 'header_id_references')

    def test_pool_counts_match_definitions(self):
        for kind, attr in (('fontfaces', 'itemCnt'), ('fontface', 'fontCnt'),
                           ('charProperties', 'itemCnt'), ('paraProperties', 'itemCnt')):
            with self.subTest(pool=kind):
                parts = independent_parts()
                edit_xml(parts, HEADER, lambda head: head.find('.//' + q(HH, kind)).set(attr, '9'))
                self.check(parts, 'header_id_references')

    def test_zero_border_id_fails_even_when_references_agree(self):
        parts = independent_parts()
        def zero(head):
            head.find('.//' + q(HH, 'borderFill')).set('id', '0')
            head.find('.//' + q(HH, 'charPr')).set('borderFillIDRef', '0')
        edit_xml(parts, HEADER, zero)
        self.check(parts, 'header_id_references')

    def test_duplicate_definition_rejected_with_correct_count(self):
        for pool, attr in (('charProperties', 'itemCnt'), ('styles', 'itemCnt'), ('fontface', 'fontCnt')):
            with self.subTest(pool=pool):
                parts = independent_parts()
                def duplicate(head):
                    group = head.find('.//' + q(HH, pool))
                    second = ET.fromstring(ET.tostring(group[0]))
                    second.set('id', '00')
                    group.append(second)
                    group.set(attr, '2')
                edit_xml(parts, HEADER, duplicate)
                self.check(parts, 'header_id_references')

    def test_resource_alias_rejected_but_shared_reference_allowed(self):
        parts = independent_parts()
        parts['BinData/item.png'] = b'resource'
        def declare(root, item_id, href):
            ET.SubElement(root.find(q(OPF, 'manifest')), q(OPF, 'item'), id=item_id, href=href)
        edit_xml(parts, CONTENT, lambda root: declare(root, 'image1', 'BinData/item.png'))
        def two_uses(section):
            run = section.find('.//' + q(HP, 'run'))
            for _ in range(2):
                ET.SubElement(run, q(HP, 'pic'), binaryItemIDRef='image1')
        edit_xml(parts, SECTION, two_uses)
        self.check(parts)
        edit_xml(parts, CONTENT, lambda root: declare(root, 'image2', 'BinData/%69tem.png'))
        self.check(parts, 'bindata_parity')

    def test_crc_checked_for_binary_and_optional_parts(self):
        for name in ('BinData/data.bin', 'Preview/PrvText.txt'):
            with self.subTest(part=name):
                parts = independent_parts()
                original = b'CRC_TEST_MEMBER_12345'
                parts[name] = original
                if name.startswith('BinData/'):
                    edit_xml(parts, CONTENT, lambda root: ET.SubElement(
                        root.find(q(OPF, 'manifest')), q(OPF, 'item'), id='data', href=name))
                with ZipFile(self.path, 'w', compression=ZIP_STORED) as archive:
                    for part, data in parts.items():
                        archive.writestr(part, data)
                self.assertTrue(verify_hwpx(self.path)['ok'])
                data = self.path.read_bytes()
                self.assertEqual(data.count(original), 1)
                self.path.write_bytes(data.replace(original, b'X' + original[1:]))
                result = verify_hwpx(self.path)
                self.assertFalse(result['checks']['zip_entry_integrity'])
                self.assertFalse(result['ok'])
                if name.startswith('BinData/'):
                    self.assertFalse(result['checks']['bindata_parity'])

    def test_mimetype_first_stored_and_exact(self):
        for case in ('order', 'compression', 'bytes'):
            with self.subTest(case=case):
                p = independent_parts()
                options = {}
                if case == 'order': options['first'] = 'version.xml'
                if case == 'compression': options['compressed_mimetype'] = True
                if case == 'bytes': p['mimetype'] += b'\n'
                self.check(p, 'mimetype_first_stored', **options)

    def test_container_missing_wrong_target_and_malformed(self):
        for case in ('missing', 'target', 'malformed'):
            with self.subTest(case=case):
                p = independent_parts()
                if case == 'missing': del p[CONTAINER]
                if case == 'target': edit_xml(p, CONTAINER, lambda r: r.find('.//' + q(OCF, 'rootfile')).set('full-path', 'missing.hpf'))
                if case == 'malformed': p[CONTAINER] = b'<bad'
                self.check(p, 'container_rootfile')

    def test_manifest_missing_item_and_spine_order_or_count(self):
        for case in ('missing', 'order', 'count'):
            with self.subTest(case=case):
                p = independent_parts()
                if case == 'missing':
                    edit_xml(p, CONTENT, lambda r: r.find('.//' + q(OPF, 'item')).set('href', 'Contents/missing.xml'))
                if case == 'order':
                    def reverse(r):
                        s = r.find(q(OPF, 'spine'))
                        s[:] = list(reversed(list(s)))
                    edit_xml(p, CONTENT, reverse)
                if case == 'count': edit_xml(p, HEADER, lambda r: r.set('secCnt', '2'))
                self.check(p, 'hpf_manifest_and_spine')

    def test_xml_invalid_and_wrong_root_namespace(self):
        for part in ('version.xml', HEADER, SECTION):
            for case in ('malformed', 'namespace'):
                with self.subTest(part=part, case=case):
                    p = independent_parts()
                    if case == 'malformed': p[part] = b'<broken'
                    else: edit_xml(p, part, lambda r: setattr(r, 'tag', q('urn:wrong', r.tag.split('}')[-1])))
                    self.check(p, 'xml_wellformed_and_namespaces')

    def test_typed_references_unresolved(self):
        for attr in ('charPrIDRef', 'paraPrIDRef', 'styleIDRef', 'borderFillIDRef', 'fontRef', 'binaryItemIDRef'):
            with self.subTest(attr=attr):
                p = independent_parts()
                if attr == 'fontRef':
                    edit_xml(p, HEADER, lambda r: r.find('.//' + q(HH, 'fontRef')).set('hangul', '999'))
                elif attr == 'borderFillIDRef':
                    edit_xml(p, HEADER, lambda r: r.find('.//' + q(HH, 'charPr')).set(attr, '999'))
                else:
                    edit_xml(p, SECTION, lambda r: r.find('.//' + q(HP, 'p')).set(attr, 'missing' if attr == 'binaryItemIDRef' else '999'))
                self.check(p, 'header_id_references')

    def test_character_style_ignores_unused_paragraph_reference_only(self):
        for style_type, para_id, char_id, expected in (
            ('CHAR', '1105', '0', None),
            ('PARA', '1105', '0', 'header_id_references'),
            ('CHAR', '1105', '999', 'header_id_references'),
        ):
            with self.subTest(style_type=style_type, para_id=para_id, char_id=char_id):
                p = independent_parts()
                def edit(root):
                    style = root.find('.//' + q(HH, 'style'))
                    style.set('type', style_type)
                    style.set('paraPrIDRef', para_id)
                    style.set('charPrIDRef', char_id)
                edit_xml(p, HEADER, edit)
                self.check(p, expected)

    def test_table_grid_merged_positive_and_bad_grids(self):
        p = independent_parts()
        add_table(p, [(0, 0, 2, 1), (0, 1, 1, 1), (1, 1, 1, 1)])
        self.check(p)
        for name, cells in {
            'overlap': [(0, 0, 2, 1), (0, 1, 1, 1), (1, 0, 1, 2)],
            'gap': [(0, 0, 2, 1), (0, 1, 1, 1)],
            'out_of_bounds': [(0, 0, 2, 1), (0, 1, 1, 2), (1, 1, 1, 1)],
            'zero_span': [(0, 0, 0, 1), (0, 1, 1, 1), (1, 0, 1, 1), (1, 1, 1, 1)],
        }.items():
            with self.subTest(case=name):
                p = independent_parts(); add_table(p, cells)
                self.check(p, 'table_grid_occupancy')

    def test_nested_table_is_checked_independently(self):
        for bad in (False, True):
            with self.subTest(bad_inner=bad):
                p = independent_parts()
                add_table(p, [(0, 0, 1, 1)], row_count=1, col_count=1)
                def nest(section):
                    outer_cell = section.find('.//' + q(HP, 'tc'))
                    sub = ET.SubElement(outer_cell, q(HP, 'subList'))
                    para = ET.SubElement(sub, q(HP, 'p'), paraPrIDRef='0', styleIDRef='0')
                    run = ET.SubElement(para, q(HP, 'run'), charPrIDRef='0')
                    table = ET.SubElement(run, q(HP, 'tbl'), rowCnt='1', colCnt='2')
                    row = ET.SubElement(table, q(HP, 'tr'))
                    for col in range(1 if bad else 2):
                        cell = ET.SubElement(row, q(HP, 'tc'))
                        ET.SubElement(cell, q(HP, 'cellAddr'), rowAddr='0', colAddr=str(col))
                        ET.SubElement(cell, q(HP, 'cellSpan'), rowSpan='1', colSpan='1')
                edit_xml(p, SECTION, nest)
                self.check(p, 'table_grid_occupancy' if bad else None)

    def test_physical_rows_match_declared_count_and_cell_row_addresses(self):
        for case in ('missing_tr', 'wrong_physical_row'):
            with self.subTest(case=case):
                p = independent_parts()
                add_table(p, [(0, 0, 1, 1), (1, 0, 1, 1)], row_count=2, col_count=1)
                def edit(section):
                    table = section.find('.//' + q(HP, 'tbl'))
                    first, second = table.findall(q(HP, 'tr'))
                    if case == 'missing_tr':
                        first.append(second.find(q(HP, 'tc')))
                        table.remove(second)
                    else:
                        table[:] = [second, first]
                edit_xml(p, SECTION, edit)
                self.check(p, 'table_grid_occupancy')

    def test_binary_reference_must_target_a_binary_manifest_item(self):
        for target in ('header', 'section0'):
            with self.subTest(target=target):
                p = independent_parts()
                edit_xml(p, SECTION, lambda r: r.find('.//' + q(HP, 'run')).set('binaryItemIDRef', target))
                self.check(p, 'header_id_references')

    def test_bindata_positive_and_orphan_or_missing(self):
        p = independent_parts()
        def declare(r):
            ET.SubElement(r.find(q(OPF, 'manifest')), q(OPF, 'item'), id='image1', href='BinData/image1.png', **{'media-type': 'image/png'})
        edit_xml(p, CONTENT, declare)
        p['BinData/image1.png'] = b'example'
        self.check(p)
        for case in ('orphan', 'missing'):
            with self.subTest(case=case):
                parts = independent_parts()
                if case == 'orphan': parts['BinData/image1.png'] = b'example'
                else:
                    edit_xml(parts, CONTENT, declare)
                    edit_xml(parts, SECTION, lambda r: r.find('.//' + q(HP, 'run')).set('binaryItemIDRef', 'image1'))
                self.check(parts, 'bindata_parity')

    def test_distribution_encryption_detected(self):
        p = independent_parts()
        edit_xml(p, CONTENT, lambda r: r.set(q(HPF, 'distribution'), '1'))
        p[HEADER] = b'\x8c\xbd\x39\xfe' + bytes(range(32))
        result = self.check(p, 'encryption_check')
        self.assertTrue(any(word in str(result['issues']).lower() for word in ('encrypt', 'distribution', '암호', '배포')), result)

    def test_manifest_encryption_marker_without_distribution(self):
        namespace = 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0'
        for case in ('empty', 'encrypted', 'malformed', 'missing', 'missing_unreadable'):
            with self.subTest(case=case):
                p = independent_parts()
                manifest = ET.Element(q(namespace, 'manifest'))
                if case == 'encrypted':
                    entry = ET.SubElement(manifest, q(namespace, 'file-entry'), {'full-path': HEADER})
                    ET.SubElement(entry, q(namespace, 'encryption-data'))
                p['META-INF/manifest.xml'] = xml(manifest)
                if case == 'malformed':
                    p['META-INF/manifest.xml'] = b'<manifest'
                if case in ('missing', 'missing_unreadable'):
                    del p['META-INF/manifest.xml']
                if case == 'missing_unreadable':
                    p[HEADER] = b'\x8c\xbd\x39\xfe'
                result = self.check(p, None if case in ('empty', 'missing') else 'encryption_check')
                if case == 'encrypted':
                    self.assertIn('encrypted', str(result['issues']).lower())


class WriterAndCliTests(unittest.TestCase):
    def test_bindata_literal_filenames_round_trip_as_distinct_uri_targets(self):
        filenames = ('sample%20name.png', 'sample name.png', '예산 100%.png')
        hrefs = ('BinData/sample%2520name.png', 'BinData/sample%20name.png',
                 'BinData/%EC%98%88%EC%82%B0%20100%25.png')
        package = HWPXPackage()
        for i, name in enumerate(filenames):
            self.assertEqual(package.register_bindata(f'image{i}', name, 'image/png', name.encode()),
                             'BinData/' + name)
        with tempfile.TemporaryDirectory() as tmp:
            path = package.publish(Path(tmp) / 'names.hwpx', verify=verify_hwpx)
            with ZipFile(path) as z:
                manifest = ET.fromstring(z.read(CONTENT)).find(q(OPF, 'manifest'))
                targets = {el.get('id'): el.get('href') for el in manifest}
                for i, name in enumerate(filenames):
                    self.assertEqual(targets[f'image{i}'], hrefs[i])
                    self.assertEqual(z.read('BinData/' + name), name.encode())

    def test_writer_bytes_and_cli_verify_and_convert_without_word(self):
        with tempfile.TemporaryDirectory(prefix='hwpx_cli_') as tmp:
            folder = Path(tmp); src = folder / 'minimal.hwpx'; doc = folder / 'minimal.docx'
            raw = build_minimal_hwpx_bytes()
            self.assertIsInstance(raw, bytes)
            with ZipFile(io.BytesIO(raw)) as z:
                self.assertEqual(z.infolist()[0].filename, 'mimetype')
                self.assertEqual(z.infolist()[0].compress_type, ZIP_STORED)
                self.assertEqual(z.read('mimetype'), b'application/hwp+zip')
            build_minimal_hwpx(src)
            self.assertTrue(verify_hwpx(src)['ok'])
            env = os.environ.copy()
            env['PYTHONPATH'] = str(Path(__file__).resolve().parents[1] / 'scripts') + os.pathsep + env.get('PYTHONPATH', '')
            def cli(*args):
                return subprocess.run([sys.executable, '-m', 'hwp_docx_ai.cli', *map(str, args)],
                                      capture_output=True, text=True, encoding='utf-8', env=env, timeout=120)
            result = cli('verify-hwpx', src, '--json')
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            self.assertTrue(json.loads(result.stdout)['ok'])
            result = cli('convert', src, '-o', doc, '--json')
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            with ZipFile(doc) as z:
                self.assertIsNone(z.testzip())
                self.assertIsNotNone(ET.fromstring(z.read('word/document.xml')))
            bad = folder / 'invalid.hwpx'; parts = independent_parts(); parts['mimetype'] = b'wrong'
            write_zip(bad, parts)
            result = cli('verify-hwpx', bad, '--json')
            self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)
            self.assertFalse(json.loads(result.stdout)['ok'])


if __name__ == '__main__':
    unittest.main()
