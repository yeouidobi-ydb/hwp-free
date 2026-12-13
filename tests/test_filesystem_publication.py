"""Exercise disposable documents on the filesystem that will receive them."""
import contextlib
import errno
import io
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai import cli, filesystem
from hwp_docx_ai.hwpx_package import publish_hwpx
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from hwp_docx_ai.verify_hwpx import verify_hwpx


class FilesystemPublicationTests(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        self.root = Path(self.folder.name).resolve()
        self.word = self.root / 'source.docx'
        doc = Document()
        doc.add_paragraph('원본 보존 시험')
        doc.add_table(1, 1).cell(0, 0).text = '편집할 셀'
        doc.save(self.word)

    def run_cli(self, *args):
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            status = cli.main([*map(str, args), '--json'])
        return status, json.loads(output.getvalue())

    def hwpx(self, name, text=None):
        if text:
            doc = Document()
            doc.add_paragraph(text)
            doc.save(self.word)
        path = self.root / name
        self.assertTrue(docx_to_hwpx(self.word, path)['published'])
        return path

    def require_case_insensitive_volume(self):
        probe = self.root / 'CASE-SENSITIVITY-PROBE'
        probe.touch()
        if not probe.with_name(probe.name.lower()).exists():
            self.skipTest('Test volume distinguishes filenames by case')

    def test_case_alias_cannot_replace_hwp_source(self):
        self.require_case_insensitive_volume()
        source = self.hwpx('Source.hwpx')
        before = source.read_bytes()
        for options in ((), ('--verify',)):
            status, report = self.run_cli('convert', source, '-o', source.with_name('source.hwpx'), '--overwrite', *options)
            self.assertEqual(status, 1, report)
            self.assertIn('Input and output coincide', report['error'])
            self.assertEqual(source.read_bytes(), before)

    def test_hardlink_is_never_an_output_for_word_or_template(self):
        template = self.hwpx('template.hwpx')
        anchored = self.root / 'edited.docx'
        status, report = self.run_cli('convert', template, '-o', anchored, '--verify', '--roundtrip-anchors')
        self.assertEqual(status, 0, report)
        edited = Document(anchored)
        edited.tables[0].cell(0, 0).paragraphs[0].runs[0].text += ' 수정'
        edited.save(anchored)
        aliases = (self.root / 'template-alias.hwpx', self.root / 'word-alias.hwpx')
        for source, alias in zip((template, anchored), aliases):
            try:
                os.link(source, alias)
            except OSError as error:
                if not filesystem.unsupported_link(error):
                    raise
                self.skipTest('The temporary volume cannot create hard links')
            before = source.read_bytes()
            status, report = self.run_cli('roundtrip', anchored, '--template', template, '-o', alias, '--overwrite', '--verify')
            self.assertEqual(status, 1, report)
            self.assertEqual(report['error_code'], 'DESTINATION_COLLISION')
            self.assertTrue(source.samefile(alias))
            self.assertEqual(source.read_bytes(), before)
        before = anchored.read_bytes()
        status, report = self.run_cli('docx-to-hwpx', anchored, '-o', aliases[1], '--overwrite')
        self.assertEqual(status, 1, report)
        self.assertEqual(report['error']['message'], 'Input and output must be different files')
        self.assertTrue(anchored.samefile(aliases[1]))
        self.assertEqual(anchored.read_bytes(), before)

    def test_case_alias_cannot_replace_roundtrip_template_or_word(self):
        self.require_case_insensitive_volume()
        template = self.hwpx('Template.hwpx')
        before = template.read_bytes()
        anchored = self.root / 'Edited.docx'
        status, report = self.run_cli('convert', template, '-o', anchored, '--roundtrip-anchors', '--verify')
        self.assertEqual(status, 0, report)
        edited = Document(anchored)
        edited.tables[0].cell(0, 0).paragraphs[0].runs[0].text += ' 수정'
        edited.save(anchored)
        status, report = self.run_cli('roundtrip', anchored, '--template', template, '-o', template.with_name('template.hwpx'), '--overwrite', '--verify')
        self.assertEqual(status, 1, report)
        self.assertEqual(report['error_code'], 'DESTINATION_COLLISION')
        self.assertEqual(template.read_bytes(), before)
        before = anchored.read_bytes()
        status, report = self.run_cli('docx-to-hwpx', anchored, '-o', anchored.with_name('edited.docx'), '--overwrite')
        self.assertEqual(status, 1, report)
        self.assertEqual(anchored.read_bytes(), before)

    def test_batch_versions_two_case_aliases(self):
        self.require_case_insensitive_volume()
        sources = self.root / 'input'
        sources.mkdir()
        self.hwpx('양식-A.hwp', '첫 원본').rename(sources / 'Form.hwp')
        self.hwpx('양식-B.hwpx', '둘째 원본').rename(sources / 'form.hwpx')
        out = self.root / 'output'
        status, report = self.run_cli('batch', sources, '-d', out, '--verify', '--overwrite')
        self.assertEqual(status, 0, report)
        outputs = [Path(item['output_path']) for item in report['results']]
        self.assertEqual(len(outputs), 2)
        self.assertFalse(outputs[0].samefile(outputs[1]))
        self.assertEqual({p.name.lower() for p in outputs}, {'form.docx', 'form_v2.docx'})
        self.assertEqual({Document(p).paragraphs[0].text for p in outputs}, {'첫 원본', '둘째 원본'})

    @unittest.skipUnless(hasattr(os, 'pathconf'), 'Requires POSIX filename limits')
    def test_batch_versions_maximum_name_and_continues(self):
        limit = os.pathconf(self.root, 'PC_NAME_MAX')
        if not 32 <= limit <= 255:
            self.skipTest('Unexpected filename limit')
        sources, out = self.root / 'inputs', self.root / 'output'
        sources.mkdir()
        out.mkdir()
        stem = 'a' * (limit - len('.hwpx'))
        self.hwpx('first.hwpx', '첫 문서').rename(sources / (stem + '.hwpx'))
        self.hwpx('second.hwpx', '후속 문서').rename(sources / 'z.hwpx')
        existing = out / (stem + '.docx')
        existing.write_bytes(b'SENTINEL')
        status, report = self.run_cli('batch', sources, '-d', out, '--verify')
        self.assertEqual(status, 0, report)
        self.assertEqual(existing.read_bytes(), b'SENTINEL')
        self.assertEqual(Document(out / (stem[:-3] + '_v2.docx')).paragraphs[0].text, '첫 문서')
        self.assertEqual(Document(out / 'z.docx').paragraphs[0].text, '후속 문서')

    @unittest.skipUnless(sys.platform == 'darwin', 'macOS permits multibyte names beyond NAME_MAX bytes')
    def test_batch_keeps_valid_long_korean_names(self):
        sources, out = self.root / 'inputs', self.root / 'new' / 'folder'
        sources.mkdir()
        stem = '가' * 90
        try:
            source = self.hwpx('short.hwpx', '한글').rename(sources / (stem + '.hwpx'))
        except OSError as error:
            if error.errno != errno.ENAMETOOLONG:
                raise
            self.skipTest('Volume limits filename bytes')
        for suffix in ('', '_v2'):
            status, report = self.run_cli('batch', sources, '-d', out, '--verify')
            self.assertEqual(status, 0, report)
            self.assertEqual(Document(out / (source.stem + suffix + '.docx')).paragraphs[0].text, '한글')

    def test_batch_name_error_does_not_cancel_later_inputs(self):
        sources, out = self.root / 'inputs', self.root / 'output'
        sources.mkdir()
        bad = self.hwpx('first.hwpx').rename(sources / 'a.hwpx')
        self.hwpx('second.hwpx', '후속 문서').rename(sources / 'z.hwpx')
        with patch.object(cli, 'output_name', side_effect=[ValueError('name unavailable'), out / 'z.docx']):
            status, report = self.run_cli('batch', sources, '-d', out, '--verify')
        self.assertEqual(status, 1, report)
        self.assertEqual(report['errors'], [{'input': str(bad), 'error': 'name unavailable'}])
        self.assertEqual(Document(out / 'z.docx').paragraphs[0].text, '후속 문서')

    def test_output_alias_pair_rejected_before_writing(self):
        self.require_case_insensitive_volume()
        output = self.root / 'Output.docx'
        alias = output.with_name('output.docx')
        for flags in ((), ('--verify',)):
            status, report = self.run_cli('convert', self.word, '-o', output, '--pdf', alias, '--overwrite', *flags)
            self.assertEqual(status, 1, report)
            self.assertIn('destinations collide', report['error'])
            self.assertFalse(output.exists())

    def test_hardlink_unavailable_still_verifies_and_publishes_exclusively(self):
        target = self.root / 'output.hwpx'
        staged_probe = self.root / 'probe-stage'
        target_probe = self.root / 'probe-target'
        staged_probe.touch()
        try:
            filesystem.rename_exclusive(staged_probe, target_probe)
        except OSError as error:
            if not filesystem.unsupported_link(error):
                raise
            self.skipTest('The temporary volume cannot install an exclusive rename')
        unavailable = OSError(errno.ENOTSUP, 'hard links unavailable')
        with patch.object(filesystem.os, 'link', side_effect=unavailable):
            report = docx_to_hwpx(self.word, target)
            self.assertTrue(report['published'], report)
            before = target.read_bytes()
            with self.assertRaises(FileExistsError):
                publish_hwpx(before, target, verify=verify_hwpx)
        self.assertTrue(verify_hwpx(target, source_docx=self.word)['ok'])
        self.assertEqual(target.read_bytes(), before)
        self.assertFalse(list(self.root.glob('.hwpx-stage-*')))

    def test_unsupported_exclusive_operations_never_expose_a_partial_hwpx(self):
        target = self.root / 'output.hwpx'
        unavailable = OSError(errno.ENOTSUP, 'exclusive operation unavailable')
        with patch.object(filesystem.os, 'link', side_effect=unavailable), patch.object(filesystem, 'rename_exclusive', side_effect=unavailable):
            report = docx_to_hwpx(self.word, target)
        self.assertFalse(report['published'])
        self.assertTrue(report['verification']['ok'])
        self.assertFalse(target.exists())
        self.assertFalse(list(self.root.glob('.hwpx-stage-*')))
