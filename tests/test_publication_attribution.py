"""Non-Word regressions for staged publication, attribution, and visual warnings."""
import contextlib
from concurrent.futures import ThreadPoolExecutor
import errno
import io
import json
import sys
import tempfile
import unittest
from argparse import Namespace
from pathlib import Path
from threading import Barrier
from unittest.mock import patch

sys.path.insert(0,str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai import ai_pack, cli, verifier
from hwp_docx_ai.aiview import sync_view, page_index, read_page
import pymupdf


def fake_build(local, folder, evidence, dpi, source_name=None):
    manifest={"schema":"ai-pack/1", "page_count":1,"engine":"lo", "source":{"name":source_name,"sha256":"x"}, "files":{}}
    (folder/"manifest.json").write_text(json.dumps(manifest),encoding="utf8")
    return manifest


def fake_render(src, folder, engine):
    (folder/"document.pdf").write_bytes(b"fake pdf")
    return {"engine":"lo"}


class PublicationTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name).resolve()
        from docx import Document
        self.src=self.root/"input.docx";Document().save(self.src)
        self.render=patch.object(ai_pack,"render",side_effect=fake_render);self.render.start();self.addCleanup(self.render.stop)
        self.builder=patch.object(ai_pack.view,"build_view",side_effect=fake_build);self.builder.start();self.addCleanup(self.builder.stop)
        self.cli_render=patch.object(cli,"render",side_effect=fake_render);self.cli_render.start();self.addCleanup(self.cli_render.stop)

    def run_cli(self, args, ok):
        with patch.object(cli,"verify",return_value={"ok":ok,"docx":"stage"}) as check, contextlib.redirect_stdout(io.StringIO()) as stdout, contextlib.redirect_stderr(io.StringIO()):
            code=cli.main(args+["--json"])
        return code,json.loads(stdout.getvalue()),check

    def test_direct_pack_verify_failure_preserves_existing_and_absent(self):
        out=self.root/"pack";out.mkdir();(out/"manifest.json").write_text('{"schema":"ai-pack/1"}')
        (out/"approved").write_text("keep")
        code,_,check=self.run_cli(["ai-pack",str(self.src),str(out),"--overwrite","--verify","--engine","lo"],False)
        self.assertEqual(code,1);self.assertEqual((out/"approved").read_text(),"keep")
        self.assertNotEqual(check.call_args.args[0],out)
        missing=self.root/"newpack"
        code,_,_=self.run_cli(["ai-pack",str(self.src),str(missing),"--verify","--engine","lo"],False)
        self.assertEqual(code,1);self.assertFalse(missing.exists())

    def test_convert_verify_failure_keeps_all_approved_outputs(self):
        doc=self.root/"result.docx";doc.write_bytes(b"approved doc")
        out=self.root/"pack";out.mkdir();(out/"manifest.json").write_text('{"schema":"ai-pack/1"}');(out/"approved").write_text("keep")
        pdf=self.root/"result.pdf";pdf.write_bytes(b"approved pdf")
        args=["convert",str(self.src),"-o",str(doc),"--ai-pack",str(out),"--pdf",str(pdf),"--verify","--overwrite","--engine","lo"]
        code,result,check=self.run_cli(args,False)
        self.assertEqual(code,1);self.assertFalse(result["verification"]["ok"])
        self.assertEqual(doc.read_bytes(),b"approved doc");self.assertEqual(pdf.read_bytes(),b"approved pdf");self.assertEqual((out/"approved").read_text(),"keep")
        self.assertNotEqual(check.call_args.args[0],out)

    def test_verified_convert_prints_a_path_only_when_published(self):
        from docx import Document
        source = self.root / "input.hwpx"
        dest = self.root / "result.docx"
        args = ["convert", str(source), "-o", str(dest), "--overwrite", "--verify"]

        def run(*command):
            with contextlib.redirect_stdout(io.StringIO()) as stdout, contextlib.redirect_stderr(io.StringIO()) as stderr:
                code = cli.main(list(command))
            return code, stdout.getvalue(), stderr.getvalue()

        for valid in (False, True):
            doc = Document()
            doc.add_paragraph("가" if valid else "\U00100001")
            doc.save(self.src)
            self.assertEqual(run("docx-to-hwpx", str(self.src), "-o", str(source), "--overwrite")[0], 0)
            original = source.read_bytes()
            if not valid:
                for exists in (False, True):
                    if exists:
                        dest.write_bytes(b"previous")
                    code, output, error = run(*args)
                    self.assertEqual((code, output), (1, ""))
                    self.assertIn("no_unmapped_pua", error)
                    code, output, error = run(*args, "--json")
                    self.assertEqual((code, error), (1, ""))
                    report = json.loads(output)
                    self.assertFalse(report["published"])
                    self.assertFalse(report["verification"]["checks"]["no_unmapped_pua"])
                    self.assertEqual(report["output_path"], str(dest))
                    self.assertEqual(dest.exists(), exists)
                    if exists:
                        self.assertEqual(dest.read_bytes(), b"previous")
            else:
                self.assertEqual(run(*args), (0, str(dest) + "\n", ""))
                self.assertNotEqual(dest.read_bytes(), b"previous")
            self.assertEqual(source.read_bytes(), original)
            self.assertEqual(list(self.root.glob(".verify_stage_*")), [])

    def test_verifier_exception_preserves_approved_document(self):
        dest=self.root/"result.docx";dest.write_bytes(b"approved")
        with patch.object(cli,"verify",side_effect=RuntimeError("verifier crashed")), contextlib.redirect_stdout(io.StringIO()) as output:
            code=cli.main(["convert",str(self.src),"-o",str(dest),"--overwrite","--verify","--json"])
        self.assertEqual(code,1);self.assertIn("verifier crashed",output.getvalue());self.assertEqual(dest.read_bytes(),b"approved")

    def test_verify_rejects_hwp_or_hwpx_same_source_and_destination(self):
        for kind in ("hwp5", "hwpx"):
            for overwrite in (False, True):
                with self.subTest(kind=kind, overwrite=overwrite):
                    src=self.root/(kind+".hwp");src.write_bytes(b"original source")
                    args=["convert",str(src),"-o",str(src),"--verify"]
                    if overwrite:args.append("--overwrite")
                    with patch.object(cli,"detect",return_value=kind), patch.object(cli,"convert") as convert:
                        code,result,check=self.run_cli(args,True)
                    self.assertEqual(code,1);self.assertIn("Input and output coincide",result["error"])
                    self.assertEqual(src.read_bytes(),b"original source")
                    convert.assert_not_called();check.assert_not_called()

    def test_verify_native_docx_same_path_remains_valid(self):
        before=self.src.read_bytes()
        for args in (["convert",str(self.src),"--verify"],
                     ["convert",str(self.src),"-o",str(self.src),"--verify","--overwrite"]):
            with self.subTest(args=args):
                code,result,check=self.run_cli(args,True)
                self.assertEqual(code,0);self.assertEqual(result["output_path"],str(self.src))
                self.assertEqual(self.src.read_bytes(),before);check.assert_called_once()

    def test_overwrite_staged_output_named_previous(self):
        output=self.root/"previous";output.write_bytes(b"old output")
        code,result,_=self.run_cli(["convert",str(self.src),"-o",str(output),"--verify","--overwrite"],True)
        self.assertEqual(code,0);self.assertEqual(result["output_path"],str(output))
        self.assertEqual(output.read_bytes(),self.src.read_bytes())

    def test_overwrite_staged_pack_named_previous(self):
        parent=self.root/"packs";parent.mkdir();out=parent/"previous";out.mkdir()
        (out/"manifest.json").write_text('{"schema":"ai-pack/1"}',encoding="utf8")
        (out/"old").write_text("old",encoding="utf8")
        code,result,_=self.run_cli(["convert",str(self.src),"-o",str(self.root/"out.docx"),"--ai-pack",str(out),"--verify","--overwrite","--engine","lo"],True)
        self.assertEqual(code,0);self.assertEqual(result["ai_pack"]["pack"],str(out))
        self.assertTrue((out/"source.docx").exists());self.assertFalse((out/"old").exists())

    def test_later_promotion_failure_restores_previous_named_output(self):
        output=self.root/"previous";output.write_bytes(b"approved doc")
        pdf=self.root/"out.pdf";pdf.write_bytes(b"approved pdf")
        original_publish=cli.publish
        def fail_pdf_promotion(path, target, overwrite):
            if Path(target)==pdf and path.parent.name.startswith(".verify_stage_"):
                raise OSError("simulated promotion failure")
            return original_publish(path,target,overwrite)
        with patch.object(cli,"publish",fail_pdf_promotion):
            code,result,_=self.run_cli(["convert",str(self.src),"-o",str(output),"--pdf",str(pdf),"--verify","--overwrite","--engine","lo"],True)
        self.assertEqual(code,1);self.assertIn("simulated promotion failure",result["error"])
        self.assertEqual(output.read_bytes(),b"approved doc");self.assertEqual(pdf.read_bytes(),b"approved pdf")

    def test_competing_verified_conversions_publish_exactly_one(self):
        from docx import Document

        second=self.root/"two.docx"
        document=Document();document.add_paragraph("competing content");document.save(second)
        output=self.root/"output.docx"
        both_verified=Barrier(2, timeout=5)

        def verify(*args):
            both_verified.wait()
            return {"ok":True}

        def convert(source):
            arguments=Namespace(input=source, output=output, verify=True, overwrite=False,
                                ai_pack=None, pdf=None, strict=False, outdir=None)
            try:
                cli.convert_command(arguments)
            except FileExistsError:
                return None
            return source

        with patch.object(cli,"verify",side_effect=verify), ThreadPoolExecutor(2) as workers:
            winners=[source for source in workers.map(convert, (self.src, second)) if source is not None]
        self.assertEqual(len(winners),1)
        self.assertEqual(output.read_bytes(),winners[0].read_bytes())

    def test_destination_claimed_after_backup_preserves_both_outputs(self):
        output=self.root/"output.docx";output.write_bytes(b"approved doc")
        original_rename=Path.rename

        def claim_after_backup(path, target):
            renamed=original_rename(path,target)
            if path==output and Path(target).parent.name.startswith(".backup_"):
                output.write_bytes(b"other writer")
            return renamed

        with patch.object(Path,"rename",claim_after_backup):
            code,result,_=self.run_cli(["convert",str(self.src),"-o",str(output),"--verify","--overwrite"],True)
        self.assertEqual(code,1);self.assertEqual(result["type"],"FileExistsError")
        self.assertEqual(output.read_bytes(),b"other writer")
        backup,=self.root.glob(".backup_*/previous")
        self.assertEqual(backup.read_bytes(),b"approved doc")
        self.assertIn(str(backup),result["error"])

    def test_rollback_restores_conflicting_file_moved_after_identity_check(self):
        output=self.root/"output.docx"
        pdf=self.root/"out.pdf"
        replacement=self.root/"other-writer.docx";replacement.write_bytes(b"other writer")
        original_same=cli._same_entry
        original_publish=cli.publish

        def replace_after_check(path, identity):
            same=original_same(path,identity)
            if path==output and same:
                replacement.replace(output)
            return same

        def fail_pdf(path, target, overwrite):
            if target==pdf:
                raise OSError("simulated promotion failure")
            return original_publish(path,target,overwrite)

        with patch.object(cli,"_same_entry",replace_after_check), patch.object(cli,"publish",fail_pdf):
            code,result,_=self.run_cli(["convert",str(self.src),"-o",str(output),"--pdf",str(pdf),"--verify"],True)
        self.assertEqual(code,1);self.assertIn("simulated promotion failure",result["error"])
        self.assertEqual(output.read_bytes(),b"other writer")
        self.assertFalse(pdf.exists())
        self.assertFalse(list(self.root.glob(".rollback_*")))

    def test_exclusive_copy_fallback_preserves_existing_file(self):
        output=self.root/"fallback.docx"
        unavailable=OSError(errno.ENOTSUP,"hard links not supported")
        with patch.object(ai_pack.os,"link",side_effect=unavailable):
            identity=ai_pack.publish(self.src,output,False)
            self.assertEqual(identity.st_ino,output.stat().st_ino)
            with self.assertRaises(FileExistsError):
                ai_pack.publish(self.src,output,False)
        self.assertEqual(output.read_bytes(),self.src.read_bytes())

    def test_copy_fallback_never_removes_a_conflicting_replacement(self):
        output=self.root/"fallback.docx"
        replacement=self.root/"other.docx";replacement.write_bytes(b"other writer")
        link=ai_pack.os.link
        quarantine=ai_pack.quarantine_artifact

        def no_initial_hardlink(path, target):
            if path==self.src:
                raise OSError(errno.ENOTSUP,"hard links not supported")
            return link(path,target)

        def replace_before_quarantine(target):
            replacement.replace(output)
            return quarantine(target)

        with patch.object(ai_pack.os,"link",no_initial_hardlink), patch.object(ai_pack.shutil,"copyfileobj",side_effect=OSError("simulated copy failure")), patch.object(ai_pack,"quarantine_artifact",replace_before_quarantine):
            with self.assertRaisesRegex(OSError,"simulated copy failure"):
                ai_pack.publish(self.src,output,False)
        self.assertEqual(output.read_bytes(),b"other writer")

    def test_convert_verify_success_promotes_all_and_reports_final_paths(self):
        dest=self.root/"output.docx";out=self.root/"pack";pdf=self.root/"out.pdf"
        args=["convert",str(self.src),"-o",str(dest),"--ai-pack",str(out),"--pdf",str(pdf),"--verify","--engine","lo"]
        code,result,_=self.run_cli(args,True)
        self.assertEqual(code,0);self.assertTrue(dest.exists());self.assertTrue((out/"manifest.json").exists());self.assertEqual(pdf.read_bytes(),b"fake pdf")
        self.assertEqual(result["output_path"],str(dest));self.assertEqual(result["ai_pack"]["pack"],str(out));self.assertEqual(result["verification"]["docx"],str(out/"source.docx"))

    def test_direct_pack_success_and_empty_batch(self):
        out=self.root/"pack"
        code,result,_=self.run_cli(["ai-pack",str(self.src),str(out),"--verify","--engine","lo"],True)
        self.assertEqual(code,0);self.assertEqual(result["verification"]["docx"],str(out/"source.docx"))
        empty=self.root/"empty";empty.mkdir()
        code,result,_=self.run_cli(["batch",str(empty)],True)
        self.assertEqual(code,1);self.assertIn("No matching",result["error"])

    def test_batch_verify_failure_does_not_publish(self):
        inp=self.root/"inputs";inp.mkdir();(inp/"x.hwp").write_bytes(b"hwp")
        out=self.root/"out";out.mkdir();existing=out/"x.docx";existing.write_bytes(b"approved")
        def fake_convert(src,dest,overwrite=False,**options):
            Path(dest).write_bytes(b"new")
            return {"format":"hwp5","input_path":str(src),"input_sha256":"x","output_sha256":"y","output_path":str(dest),"issues":[]}
        with patch.object(cli,"detect",return_value="hwp5"),patch.object(cli,"convert",side_effect=fake_convert):
            code,_,_=self.run_cli(["batch",str(inp),"-d",str(out),"--overwrite","--verify"],False)
        self.assertEqual(code,1);self.assertEqual(existing.read_bytes(),b"approved")


class PackInventoryTests(unittest.TestCase):
    @staticmethod
    def render(src, folder, engine):
        with pymupdf.open() as pdf:
            page = pdf.new_page(width=180, height=180)
            page.insert_text((25, 55), 'Line 1')
            pdf.save(folder / 'document.pdf')
        return {'engine': 'lo'}

    def invoke(self, *args):
        with contextlib.redirect_stdout(io.StringIO()) as stdout:
            code = cli.main([str(a) for a in args] + ['--json'])
        return code, json.loads(stdout.getvalue())

    def test_pack_sections_ignore_previous_properties_and_keep_inherited_header(self):
        from copy import deepcopy
        from docx import Document
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls, qn

        with tempfile.TemporaryDirectory() as tmp, patch.object(ai_pack, 'render', self.render):
            for count, wrapped in ((1, False), (2, False), (2, True)):
                with self.subTest(count=count, wrapped=wrapped):
                    src = Path(tmp) / f'input{count}{wrapped}.docx'
                    pack = src.with_suffix('.pack')
                    doc = Document()
                    doc.sections[0].header.paragraphs[0].text = 'A'
                    # Keep the alternate story in the package with a valid first-page reference.
                    # PreviousSectionProperties supports layout properties such as titlePg, not header references.
                    doc.sections[0].first_page_header.paragraphs[0].text = 'B'
                    p = doc.add_paragraph('Line 1')._p
                    final = doc._element.body.sectPr
                    live = final
                    if count == 2:
                        live = deepcopy(final)
                        p.get_or_add_pPr().append(live)
                        for reference in final.findall(qn('w:headerReference')):
                            final.remove(reference)
                    if wrapped:
                        wrapper = parse_xml(f'<w:sdt {nsdecls("w")}><w:sdtContent/></w:sdt>')
                        p.addprevious(wrapper)
                        wrapper[0].append(p)
                    doc.add_paragraph('Last')
                    live.append(parse_xml(
                        f'<w:sectPrChange {nsdecls("w")} w:id="7" w:author="tester"><w:sectPr>'
                        '<w:cols w:num="4"/><w:titlePg/></w:sectPr></w:sectPrChange>'))
                    doc.save(src)
                    original = src.read_bytes()
                    code, report = self.invoke('ai-pack', src, pack, '--verify', '--dpi', 72)
                    self.assertEqual(code, 0, report)
                    self.assertEqual((pack / 'source.docx').read_bytes(), original)
                    data = json.loads((pack / 'document.json').read_text())
                    self.assertEqual([b['section'] for b in data['body']], [1, count])
                    self.assertEqual(len(data['sections']), count)
                    for section in data['sections']:
                        self.assertFalse(section['different_first'])
                        self.assertNotIn('num', section['columns'])
                        self.assertEqual(section['effective_references']['headerReference/default'], 'word/header1.xml')
                        self.assertEqual(section['effective_references']['headerReference/first'], 'word/header2.xml')
                    self.assertEqual(data['stories']['word/header2.xml']['blocks'][0]['text'], 'B')

    def test_page_index_matches_json_even_after_rehash(self):
        import sqlite3
        import zlib
        from docx import Document
        from hwp_docx_ai.hwpx_xml import digest

        with tempfile.TemporaryDirectory() as tmp, patch.object(ai_pack, 'render', self.render):
            source, pack = Path(tmp) / 'source.docx', Path(tmp) / 'pack'
            doc = Document()
            doc.add_table(1, 1).cell(0, 0).text = 'Line 1'
            doc.save(source)
            status, report = self.invoke('ai-pack', source, pack, '--verify', '--dpi', 72)
            self.assertEqual(status, 0, report)
            index, manifest = pack / 'read_index.sqlite', pack / 'manifest.json'
            original = index.read_bytes()
            inventory = json.loads(manifest.read_text())
            for case in ('repack', 'text', 'bool', 'field', 'key', 'missing', 'extra', 'summary', 'kind'):
                with self.subTest(case=case):
                    index.write_bytes(original)
                    with contextlib.closing(sqlite3.connect(index)) as db:
                        page = page_index.unpack(db.execute('select data from pages').fetchone()[0])
                        if case == 'text':
                            page['text_lines'][0] = 'Line 2'
                        elif case == 'bool':
                            page['page'] = True
                        elif case == 'field':
                            del page['story_evidence']
                        data = zlib.compress(json.dumps(page, sort_keys=True, indent=2).encode(), 9)
                        db.execute('update pages set data=?', (data,))
                        if case == 'key':
                            db.execute('update pages set page=2')
                        elif case == 'missing':
                            db.execute('delete from pages')
                        elif case == 'extra':
                            db.execute('insert into pages select 2,data from pages')
                        elif case == 'summary':
                            summary, = db.execute("select summary from blocks where kind='table'").fetchone()
                            record = page_index.unpack(summary)
                            record['row_count'] = 2
                            db.execute("update blocks set summary=? where kind='table'", (page_index.pack(record),))
                        elif case == 'kind':
                            db.execute("update blocks set kind='chart' where kind='table'")
                        db.commit()
                    inventory['files'][index.name] = digest(index)
                    manifest.write_text(json.dumps(inventory))
                    code, result = self.invoke('verify', pack, '--source', source)
                    self.assertTrue(result['checks']['artifact_hashes'])
                    self.assertEqual(code, int(case != 'repack'), result)
                    if code:
                        check = 'block_page_index' if case in ('kind', 'summary') else 'page_index'
                        self.assertEqual([k for k, v in result['checks'].items() if not v], [check])
                    if case == 'text':
                        self.assertEqual(self.invoke('read-page', pack, '--page', 1)[1]['text_lines'], ['Line 2'])
                        index.unlink()
                        self.assertEqual(self.invoke('read-page', pack, '--page', 1)[1]['text_lines'], ['Line 1'])

    def test_pack_paragraph_text_matches_original_even_after_reindex(self):
        from docx import Document
        from hwp_docx_ai.hwpx_xml import digest

        with tempfile.TemporaryDirectory() as tmp, patch.object(ai_pack, 'render', self.render):
            for with_table in (True, False):
                src, pack = Path(tmp) / f'{with_table}.docx', Path(tmp) / f'pack{with_table}'
                doc = Document()
                p = doc.add_paragraph('1,000')
                p.add_run('hidden').font.hidden = True
                doc.add_paragraph('0.0100')
                if with_table:
                    doc.add_table(1, 1).cell(0, 0).text = 'Line 1'
                doc.sections[0].header.paragraphs[0].text = 'Header'
                doc.sections[0].footer.paragraphs[0].text = 'Footer'
                doc.add_comment(p.runs[0], text='Note', author='tester')
                doc.save(src)
                status, report = self.invoke('ai-pack', src, pack, '--verify', '--dpi', 72)
                self.assertEqual(status, 0, report)
                data, index, manifest = (pack / name for name in ('document.json', 'read_index.sqlite', 'manifest.json'))
                original = data.read_text()
                inventory = json.loads(manifest.read_text())
                for case in ('split', 'swap', 'comma', 'space', 'precision', 'text', 'token', 'header', 'footer', 'comment'):
                    with self.subTest(table=with_table, case=case):
                        model = json.loads(original)
                        target = model['body'][int(case == 'precision')]
                        if case in ('header', 'footer'):
                            target = model['stories'][f'word/{case}1.xml']['blocks'][0]
                        if case == 'comment':
                            target = model['stories']['word/comments.xml']['entries'][0]['blocks'][0]
                        token = next(t for t in target['tokens'] if t['kind'] == 'text')
                        if case == 'split':
                            token['text'] = '1,'
                            target['tokens'].insert(target['tokens'].index(token)+1, dict(token, text='000'))
                        elif case == 'swap':
                            model['body'][:2] = model['body'][1::-1]
                        else:
                            replacement = {'comma': '1000', 'space': ' 1,000', 'precision': '0.01'}.get(case, 'changed')
                            if case != 'token':
                                target['text'] = replacement
                            if case != 'text':
                                token['text'] = replacement
                        data.write_text(json.dumps(model))
                        index.unlink()
                        page_index.build(pack, model, inventory)
                        inventory['files'].update({f.name: digest(f) for f in (data, index)})
                        manifest.write_text(json.dumps(inventory))
                        code, result = self.invoke('verify', pack, '--source', src)
                        self.assertEqual(code, int(case != 'split'), result)
                        self.assertEqual([k for k, v in result['checks'].items() if not v],
                                         [] if case == 'split' else ['pack_paragraph_text'])
                        if code:
                            self.assertEqual(set(result['issues'][0]), {'check', 'story', 'ref', 'block'})

    def test_pack_cell_values_match_source_when_index_and_hashes_are_rebuilt(self):
        from docx import Document
        from docx.shared import Inches
        from hwp_docx_ai.hwpx_xml import digest

        with tempfile.TemporaryDirectory() as tmp, patch.object(ai_pack, 'render', self.render):
            source, pack = Path(tmp) / 'source.docx', Path(tmp) / 'pack'
            doc = Document()
            first = doc.add_table(1, 2)
            second = doc.add_table(1, 2)
            nested = second.cell(0, 0).add_table(1, 2)
            header = doc.sections[0].header.add_table(1, 2, Inches(4))
            for table, values in ((first, ('0.0100', '0.01')), (second, ('-0', '0')),
                                  (nested, ('１２', '12')), (header, ('1,000', '1000'))):
                for cell, text in zip(table.rows[0].cells, values):
                    cell.paragraphs[0].add_run(text)
            first.cell(0, 0).paragraphs[0].add_run('secret').font.hidden = True
            doc.save(source)
            status, report = self.invoke('ai-pack', source, pack, '--verify', '--dpi', 72)
            self.assertEqual(status, 0, report)
            data, index, manifest = (pack / name for name in ('document.json', 'read_index.sqlite', 'manifest.json'))
            original = data.read_text()
            inventory = json.loads(manifest.read_text())
            for case in ('repack', 'swap', 'text', 'tokens', 'nested', 'header', 'reorder', 'numeric'):
                with self.subTest(case=case):
                    model = json.loads(original)
                    tables = [b for b in read_page.document_blocks(model) if b['kind'] == 'table']
                    table = tables[{'nested': 2, 'header': 3}.get(case, 0)]
                    a, b = [cell['blocks'][0] for cell in table['rows'][0]['cells']]
                    if case == 'reorder':
                        model['body'].reverse()
                    elif case == 'numeric':
                        a['tokens'][0]['text'] = 0.01
                    elif case != 'repack':
                        for key in ('text', 'tokens'):
                            if case not in ('text', 'tokens') or case == key:
                                a[key], b[key] = b[key], a[key]
                    data.write_text(json.dumps(model))
                    index.unlink()
                    page_index.build(pack, model, inventory)
                    inventory['files'].update({f.name: digest(f) for f in (data, index)})
                    manifest.write_text(json.dumps(inventory))
                    code, result = self.invoke('verify', pack, '--source', source)
                    self.assertTrue(result['checks']['artifact_hashes'])
                    self.assertTrue(result['checks']['block_page_index'])
                    self.assertEqual(code, int(case != 'repack'))
                    if code:
                        self.assertEqual([k for k, v in result['checks'].items() if not v], ['pack_table_cell_text'])
                        item = next(i for i in result['issues'] if i['check'] == 'pack_table_cell_text')
                        self.assertEqual((item['row'], item['col']), (0, 0))
                        self.assertNotIn('0.0100', str(item))

    def test_pack_geometry_follows_row_and_cell_content_controls(self):
        from docx import Document
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        def wrap(node, custom=False):
            parent = node.getparent()
            wrapper = OxmlElement('w:customXml' if custom else 'w:sdt')
            parent.replace(node, wrapper)
            if custom:
                wrapper.set(qn('w:element'), 'item')
                wrapper.append(node)
            else:
                wrapper.append(OxmlElement('w:sdtPr'))
                body = OxmlElement('w:sdtContent')
                wrapper.append(body)
                body.append(node)
            return wrapper

        for case in ('row', 'cell', 'nested', 'merge', 'deleted', 'orphan'):
            with self.subTest(case=case), tempfile.TemporaryDirectory() as tmp, patch.object(ai_pack, 'render', self.render):
                source, pack = Path(tmp) / 'source.docx', Path(tmp) / 'pack'
                doc = Document()
                table = doc.add_table(3, 2)
                for i in range(3):
                    table.cell(i, 1).text = str((i + 1) * 100)
                if case == 'nested':
                    table.cell(1, 1).add_table(1, 1).cell(0, 0).text = 'inner'
                if case in ('merge', 'deleted'):
                    table.cell(0, 0).merge(table.cell(2, 0)).text = 'Group'
                row = table.rows[1]._tr
                if case == 'deleted':
                    mark = OxmlElement('w:del')
                    mark.set(qn('w:id'), '7')
                    mark.set(qn('w:author'), 'T')
                    row.get_or_add_trPr().append(mark)
                if case == 'orphan':
                    row.tc_lst[0].get_or_add_tcPr().append(OxmlElement('w:vMerge'))
                if case != 'row':
                    wrap(row.tc_lst[0 if case == 'orphan' else 1])
                if case != 'cell':
                    wrapped = wrap(row)
                    if case == 'nested':
                        wrap(wrapped, custom=True)
                doc.save(source)
                status, report = self.invoke('ai-pack', source, pack, '--verify', '--dpi', 72)
                if case == 'orphan':
                    self.assertNotEqual(status, 0)
                    self.assertFalse(pack.exists())
                    with self.assertRaisesRegex(ValueError, 'Orphan vertical continuation'):
                        verifier.read_doc(source)
                    continue
                self.assertEqual(status, 0, report)
                status, result = self.invoke('verify', pack, '--source', source)
                self.assertEqual(status, 0, result)
                self.assertEqual(result['counts']['logical_cells'], {'nested': 7, 'merge': 4, 'deleted': 4}.get(case, 6))
                self.assertTrue(result['checks']['pack_logical_cell_coordinates'])
                rows = json.loads((pack / 'document.json').read_text())['body'][0]['rows']
                expected = ['100', '300'] if case == 'deleted' else ['100', '200', '300']
                self.assertEqual([r['cells'][-1]['blocks'][0]['text'] for r in rows], expected)

    def test_pack_print_rows_are_independent_of_source_table_inventory(self):
        from docx import Document
        from docx.oxml import parse_xml
        from hwp_docx_ai.hwpx_xml import NS

        with tempfile.TemporaryDirectory() as tmp, patch.object(ai_pack, 'render', self.render):
            source, pack = Path(tmp) / 'source.docx', Path(tmp) / 'pack'
            doc = Document()
            table = doc.add_table(3, 2)
            table.cell(0, 0).merge(table.cell(2, 0)).text = 'Group'
            for i, value in enumerate(('100', '200', '300')):
                table.cell(i, 1).text = value
            table.cell(1, 1).add_table(1, 1).cell(0, 0).text = 'Nested'
            table.rows[1]._tr.get_or_add_trPr().append(parse_xml(
                f'<w:del xmlns:w="{NS["w"]}" w:id="7" w:author="T"/>'))
            doc.save(source)
            original = source.read_bytes()
            code, report = self.invoke('ai-pack', source, pack, '--verify', '--dpi', 72)
            self.assertEqual(code, 0, report)
            self.assertEqual((pack / 'source.docx').read_bytes(), original)
            result = report['verification']
            self.assertEqual(result['counts']['tables'], 2)
            self.assertEqual(result['counts']['logical_cells'], 5)
            self.assertTrue(result['checks']['pack_logical_cell_coordinates'])
            model = json.loads((pack / 'document.json').read_text())
            grid, = model['body']
            self.assertEqual(len(grid['rows']), 2)
            self.assertEqual(grid['rows'][0]['cells'][0]['rowspan'], 2)
            self.assertNotIn('Nested', (pack / 'document.md').read_text())
            self.assertNotIn('200', (pack / 'document.md').read_text())
            for indexed in (True, False):
                if not indexed:
                    (pack / 'read_index.sqlite').rename(Path(tmp) / 'index')
                status, detail = self.invoke('read-page', pack, '--block', grid['id'], '--start', 1, '--count', 1)
                self.assertEqual(status, 0)
                self.assertEqual(detail['total_rows'], 2)
                row, = detail['rows']
                cell, = row['cells']
                self.assertEqual((row['row'], cell['col'], cell['blocks'][0]['text']), (1, 1, '300'))
            (Path(tmp) / 'index').rename(pack / 'read_index.sqlite')
            grid['rows'][0]['cells'][0]['rowspan'] = 3
            (pack / 'document.json').write_text(json.dumps(model))
            self.assertFalse(verifier.verify(pack, source)['checks']['pack_logical_cell_coordinates'])

    def test_pack_rejects_a_deleted_merge_owner_without_publishing(self):
        from docx import Document
        from docx.oxml import parse_xml
        from hwp_docx_ai.hwpx_xml import NS

        with tempfile.TemporaryDirectory() as tmp, patch.object(ai_pack, 'render', self.render):
            source, pack = Path(tmp) / 'source.docx', Path(tmp) / 'pack'
            doc = Document()
            table = doc.add_table(4, 2)
            table.cell(0, 0).merge(table.cell(1, 0))
            table.cell(2, 0).merge(table.cell(3, 0))
            table.rows[2]._tr.get_or_add_trPr().append(parse_xml(
                f'<w:del xmlns:w="{NS["w"]}" w:id="7" w:author="T"/>'))
            doc.save(source)
            code, report = self.invoke('ai-pack', source, pack, '--verify', '--dpi', 72)
            self.assertNotEqual(code, 0)
            self.assertIn('vertical merge', str(report['error']))
            self.assertFalse(pack.exists())

    def test_pack_equation_text_keeps_operator_scope_and_original_omml(self):
        from docx import Document
        from docx.oxml import parse_xml
        from lxml import etree as ET
        from hwp_docx_ai.docx_math import M

        def run(text):
            return f'<m:r><m:t>{text}</m:t></m:r>'

        def power(base):
            return f'<m:sSup><m:e>{base}</m:e><m:sup>{run("2")}</m:sup></m:sSup>'

        fraction = f'<m:num>{run("2")}</m:num><m:den>{run("3")}</m:den>'
        scripts = f'<m:sub>{run("i")}</m:sub><m:sup>{run("2")}</m:sup>'
        base = f'<m:e>{run("x")}</m:e>'
        root = f'<m:deg>{run("3")}</m:deg><m:e>{run("8")}</m:e>'
        cases = [
            (f'<m:f>{fraction}</m:f>', '(2)/(3)'),
            (f'<m:f><m:fPr><m:type m:val="noBar"/></m:fPr>{fraction}</m:f>', 'stack(2, 3)'),
            (power(run('x+') + run('y')), '(x+y)^{2}'),
            (run('x+') + power(run('y')), 'x+y^{2}'),
            (power(power(run('x'))), '(x^{2})^{2}'),
            (f'<m:sPre>{scripts}{base}</m:sPre>', '{}_{i}^{2}x'),
            (f'<m:sSubSup>{base}{scripts}</m:sSubSup>', 'x_{i}^{2}'),
            (f'<m:rad>{root}</m:rad>', 'root[3](8)'),
            (f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>{root}</m:rad>', 'sqrt(8)'),
            (f'<m:nary><m:naryPr><m:subHide m:val="true"/></m:naryPr>{scripts}{base}</m:nary>', '∫^{2} x'),
            (f'<m:nary><m:naryPr><m:supHide m:val="1"/></m:naryPr>{scripts}{base}</m:nary>', '∫_{i} x'),
        ]
        doc = Document()
        for expr, _ in cases:
            doc.add_paragraph()._p.append(parse_xml(f'<m:oMath xmlns:m="{M}">{expr}</m:oMath>'))
        with tempfile.TemporaryDirectory() as tmp:
            source, pack = Path(tmp) / 'source.docx', Path(tmp) / 'pack'
            doc.save(source)
            original = source.read_bytes()
            with patch.object(ai_pack, 'render', self.render):
                code, report = self.invoke('ai-pack', source, pack, '--verify', '--dpi', 72)
            self.assertEqual(code, 0, report)
            self.assertEqual((pack / 'source.docx').read_bytes(), original)
            body = json.loads((pack / 'document.json').read_text())['body']
            self.assertEqual([p['text'] for p in body], [text for _, text in cases])
            md = (pack / 'document.md').read_text()
            for block, (expr, expected) in zip(body, cases):
                token, = (t for t in block['tokens'] if t['kind'] == 'equation')
                self.assertEqual(token['text'], expected)
                self.assertIn('<code>' + expected + '</code>', md)
                raw = parse_xml(f'<m:oMath xmlns:m="{M}">{expr}</m:oMath>')
                self.assertEqual(ET.tostring(ET.fromstring(token['omml']), method='c14n', exclusive=True),
                                 ET.tostring(raw, method='c14n', exclusive=True))
                status, item = self.invoke('read-page', pack, '--block', block['id'])
                self.assertEqual(status, 0)
                self.assertEqual(item['text'], expected)

    def test_pack_hides_effective_vanish_without_losing_field_boundaries(self):
        from docx import Document
        from docx.enum.style import WD_STYLE_TYPE
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        doc = Document()
        hidden = doc.styles.add_style('HiddenChar', WD_STYLE_TYPE.CHARACTER)
        hidden.font.hidden = True
        child = doc.styles.add_style('Derived', WD_STYLE_TYPE.CHARACTER)
        child.base_style = hidden
        visible = doc.styles.add_style('Toggle', WD_STYLE_TYPE.CHARACTER)
        visible.base_style = child
        visible.font.hidden = True
        paragraph = doc.styles.add_style('HiddenPara', WD_STYLE_TYPE.PARAGRAPH)
        paragraph.font.hidden = True
        p = doc.add_paragraph()
        p.add_run('L')
        p.add_run('omitted-direct').font.hidden = True
        p.add_run('omitted-style', style=child)
        p.add_run('i', style=child).font.hidden = False
        p.add_run('n', style=visible)

        def marker(kind, masked=False):
            run = p.add_run()
            if masked:
                run.font.hidden = True
            node = OxmlElement('w:fldChar')
            node.set(qn('w:fldCharType'), kind)
            run._r.append(node)

        def instruction(value, masked=False):
            node = OxmlElement('w:instrText')
            node.text = value
            p.add_run(style=child if masked else None)._r.append(node)

        marker('begin', True)
        instruction(' REF key ')
        p.add_run('omitted-instruction')
        marker('separate', True)
        p.add_run('e')
        marker('end')
        marker('begin')
        p.add_run('omitted-no-cache')
        marker('end', True)
        marker('begin')
        instruction(' HYPERLINK "https://example.invalid/')
        instruction('omitted-address', True)
        instruction('" ')
        marker('separate')
        p.add_run(' ')
        marker('end')
        p = doc.add_paragraph(style=paragraph)
        p.add_run('omitted-paragraph')
        p.add_run('1', style=child)
        with tempfile.TemporaryDirectory() as tmp:
            source, pack = Path(tmp) / 'source.docx', Path(tmp) / 'pack'
            doc.save(source)
            original = source.read_bytes()
            with patch.object(ai_pack, 'render', self.render):
                code, report = self.invoke('ai-pack', source, pack, '--verify', '--dpi', 72)
            self.assertEqual(code, 0, report)
            self.assertEqual(source.read_bytes(), original)
            self.assertEqual((pack / 'source.docx').read_bytes(), original)
            for name in ('document.json', 'document.md'):
                self.assertNotIn('omitted-', (pack / name).read_text())
            body = json.loads((pack / 'document.json').read_text())['body']
            self.assertEqual([p['text'] for p in body], ['Line ', '1'])
            self.assertEqual([t['code'] for t in body[0]['tokens'] if t['kind'] == 'field'], ['REF key'])
            for indexed in (True, False):
                if not indexed:
                    (pack / 'read_index.sqlite').unlink()
                for block in body:
                    status, result = self.invoke('read-page', pack, '--block', block['id'])
                    self.assertEqual(status, 0)
                    self.assertEqual(result['text'], block['text'])
                    self.assertNotIn('omitted-', json.dumps(result))

    def test_pack_hyperlink_fields_distinguish_static_and_nested_addresses(self):
        from docx import Document
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        def marker(kind):
            node = OxmlElement('w:fldChar')
            node.set(qn('w:fldCharType'), kind)
            p.add_run()._r.append(node)

        def instruction(text):
            node = OxmlElement('w:instrText')
            node.text = text
            p.add_run()._r.append(node)

        def cached(code, value):
            if simple:
                node = OxmlElement('w:fldSimple')
                node.set(qn('w:instr'), code)
                node.append(p.add_run(value)._r)
                p._p.append(node)
            else:
                marker('begin')
                instruction(code)
                marker('separate')
                p.add_run(value)
                marker('end')

        doc = Document()
        expected = []
        url = 'https://example.invalid/root'
        for simple in (True, False):
            for address in ('""', ''):
                p = doc.add_paragraph()
                cached(f'HYPERLINK {address} \\l "bm1"', 'Link')
                expected.append('#bm1')
            for where in ('address', 'fragment', 'tooltip', 'display'):
                p = doc.add_paragraph()
                marker('begin')
                instruction('HYPER')
                instruction('LINK "' + url)
                if where == 'address':
                    cached('DOCPROPERTY Ref', 'hidden')
                    instruction('tail')
                if where in ('tooltip', 'fragment'):
                    instruction(r'" \o "' if where == 'tooltip' else r'" \l "')
                    cached('DOCPROPERTY Ref', 'hidden')
                instruction('"')
                marker('separate')
                if where == 'display':
                    cached('DOCPROPERTY Ref', 'Link')
                else:
                    p.add_run('Link')
                marker('end')
                expected.append(None if where in ('address', 'fragment') else url)
        with tempfile.TemporaryDirectory() as tmp, patch.object(ai_pack, 'render', self.render):
            source, pack = Path(tmp) / 'source.docx', Path(tmp) / 'pack'
            doc.save(source)
            code, report = self.invoke('ai-pack', source, pack, '--verify', '--dpi', 72)
            self.assertEqual(code, 0, report)
            self.assertEqual(source.read_bytes(), (pack / 'source.docx').read_bytes())
            self.assertNotIn(url + 'tail', (pack / 'document.md').read_text())
            body = json.loads((pack / 'document.json').read_text())['body']
            self.assertEqual(len(body), len(expected))
            for block, target in zip(body, expected):
                self.assertEqual(block['text'], 'Link')
                token = block['tokens'][0]
                self.assertEqual(token.get('target'), target)
                if target is None:
                    self.assertTrue(token['dynamic'])
                    self.assertNotIn(url + 'tail', token['code'])

    def test_required_artifacts_and_source_hashes(self):
        from docx import Document
        import shutil
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            doc = Document()
            doc.add_paragraph('Line 1')
            source, hwpx = root / 'input.docx', root / 'source.hwpx'
            doc.save(source)
            self.assertEqual(self.invoke('docx-to-hwpx', source, '-o', hwpx, '--verify')[0], 0)
            for src in (source, hwpx):
                pack = root / ('pack' + src.suffix)
                with patch.object(ai_pack, 'render', self.render):
                    code, report = self.invoke('ai-pack', src, pack, '--verify', '--dpi', 72)
                self.assertEqual(code, 0, report)
                manifest = json.loads((pack / 'manifest.json').read_text())
                cases = [('no-entry', name) for name in manifest['files']]
                cases += [('both', 'document.md'), ('both', 'overview_grid.png'),
                          ('empty', None), ('hash', 'source'), ('optional-file', None)]
                if src == hwpx:
                    cases += [('both', 'conversion_report.json'), ('hash', 'original_source')]
                for case, item in cases:
                    with self.subTest(src=src.name, case=case, item=item), tempfile.TemporaryDirectory(dir=root) as folder:
                        copy = Path(folder) / 'pack'
                        shutil.copytree(pack, copy)
                        path = copy / 'manifest.json'
                        changed = json.loads(path.read_text())
                        if case in ('no-entry', 'both'):
                            del changed['files'][item]
                        if case == 'both':
                            (copy / item).unlink()
                        if case == 'empty':
                            changed['files'] = {}
                        if case == 'hash':
                            changed[item]['sha256'] = '0' * 64
                        if case == 'optional-file':
                            (copy / 'word_unavailable.json').write_text('{}')
                        path.write_text(json.dumps(changed))
                        code, report = self.invoke('verify', copy)
                        self.assertEqual(code, 0 if case == 'optional-file' else 1, report)
                        if case in ('no-entry', 'both', 'empty'):
                            self.assertFalse(report['checks']['artifact_hashes'])
                # Packing the converted DOCX separately does not imply it came
                # with the prior conversion report. Readers can use JSON only.
                if src == hwpx:
                    other = root / 'independent'
                    with patch.object(ai_pack, 'render', self.render):
                        self.assertEqual(self.invoke('ai-pack', pack / 'source.docx', other, '--dpi', 72)[0], 0)
                    self.assertEqual(self.invoke('verify', other, '--source', src)[0], 0)
                    (other / 'read_index.sqlite').unlink()
                    self.assertEqual(self.invoke('read-page', other, '--page', 1)[0], 0)


class AttributionTests(unittest.TestCase):
    def test_read_page_lists_match_with_and_without_index(self):
        body = {"id":"t3","kind":"table","pages":[1],"rows":[{"cells":[]}],"grid":[]}
        header = {"id":"t1","kind":"table","rows":[],"grid":[]}
        chart = {"id":"c2","kind":"chart","title":"Costs","series":[{}],"pages":[1]}
        note = {"id":"p2","kind":"paragraph","tokens":[chart]}
        doc = {"body":[body],"pdf_pages":[{"pdf_lines":[]}],"stories":{
            "word/header1.xml":{"kind":"header","blocks":[header]},
            "word/footnotes.xml":{"kind":"footnotes","entries":[{"ref":"2","blocks":[note]}]}}}
        manifest = {"page_count":1,"engine":"lo","source":{"sha256":"x"},
                    "pages":[{"page":1,"png":"1.png","story_evidence":[{"part":"word/header1.xml"}]}]}
        with tempfile.TemporaryDirectory() as td:
            folder = Path(td)
            for name, data in (("document", doc), ("manifest", manifest)):
                (folder / (name + ".json")).write_text(json.dumps(data), encoding="utf8")

            def query(*args):
                with contextlib.redirect_stdout(io.StringIO()) as output:
                    status = cli.main(["read-page", td, *args, "--json"])
                self.assertEqual(status, 0, output.getvalue())
                return json.loads(output.getvalue())

            cases = [("--tables-only",), ("--charts-only",), ("--tables-only", "--charts-only"),
                     ("--page", "1"), ("--page", "1", "--tables-only"), ("--page", "1", "--charts-only")]
            plain = [query(*args)["objects"] for args in cases]
            page_index.build(folder, doc, manifest)
            indexed = [query(*args)["objects"] for args in cases]
            self.assertEqual(plain, indexed)
            self.assertEqual([[b["id"] for b in row] for row in plain],
                             [["t1","t3"], ["c2"], ["c2","t1","t3"], ["t3","c2"], ["t3"], ["c2"]])
            self.assertEqual(plain[0][0]["pages"], [])
            self.assertEqual(plain[0][1]["row_count"], 1)
            self.assertEqual((plain[1][0]["title"], plain[1][0]["series_count"]), ("Costs", 1))

    def test_repeated_text_propagates_to_index_and_read_page(self):
        block={"id":"p1","kind":"paragraph","text":"??","tokens":[]}
        doc={"body":[block],"stories":{},"issues":[]}
        pages=[{"page":i,"size_pt":[100,100],"pdf_lines":[{"bbox":[5,5,30,15],"spans":[{"text":"??"}]}]} for i in (1,2)]
        sync_view.synchronize(doc,pages,{"page_ranges":[{"text":"??\r","start":0},{"text":"??\r","start":3}]})
        self.assertEqual(block["ambiguous_pages"],[1,2]);self.assertEqual(block["page_confidence"],"medium")
        doc["pdf_pages"]=pages
        manifest={"page_count":2,"pages":[{"page":i,"png":f"{i}.png"} for i in (1,2)],"engine":"lo","source":{"sha256":"x"}}
        with tempfile.TemporaryDirectory() as td:
            folder=Path(td);page_index.build(folder,doc,manifest)
            for i in (1,2):
                indexed=page_index.query(folder,i,i)
                plain=read_page.read_page(folder,i,document=doc,manifest=manifest)
                self.assertEqual(indexed["ambiguous_text"],plain["ambiguous_text"])
                self.assertEqual(indexed["ambiguous_text"][0]["ambiguous_pages"],[1,2])
            self.assertEqual(page_index.query(folder,2,2,block="p1")["page_confidence"],"medium")


class VisualTests(unittest.TestCase):
    def test_blank_edge_and_font_warnings_are_structured(self):
        pdf=pymupdf.open();page=pdf.new_page(width=200,height=200)
        page.insert_text((20,40),"hello",fontname="helv")
        page.draw_line((199.8,30),(199.8,150),color=(0,0,0),width=2)
        pdf.new_page(width=200,height=200)
        model={"body":[{"id":"p","kind":"paragraph","text":"missing","pages":[2],"tokens":[]}]}
        warnings=verifier.visual_sanity(pdf,model,{"MadeUpRequestedFont"});pdf.close()
        codes={w["code"] for w in warnings}
        self.assertTrue({"unexpected_blank_page","page_edge_ink","possible_font_substitution","font_not_embedded"} <= codes)
        self.assertEqual(next(w for w in warnings if w["code"]=="unexpected_blank_page")["page"],2)
        self.assertEqual(next(w for w in warnings if w["code"]=="page_edge_ink")["edge"],"right")

    def test_fallback_font_name_and_bottom_edge(self):
        class FakePdf:
            def __len__(self):return 1
            def __iter__(self):return iter([self.page])
            def extract_font(self,xref):return ("x","n/a","Type1",b"embedded")
        pdf=FakePdf();original=pymupdf.open();page=original.new_page(width=100,height=100)
        page.draw_line((10,99.8),(80,99.8),color=(0,0,0),width=2)
        class PageProxy:
            number=0
            def get_pixmap(self,**kw):return page.get_pixmap(**kw)
            def get_fonts(self):return [(1,"n/a","Type1","LastResort","F1")]
        pdf.page=PageProxy()
        warnings=verifier.visual_sanity(pdf,{"body":[]});original.close()
        self.assertIn("font_fallback_indicator",{w["code"] for w in warnings})
        self.assertIn("bottom",{w.get("edge") for w in warnings if w["code"]=="page_edge_ink"})

    def test_clean_single_page_has_no_blank_or_edge_warning(self):
        pdf=pymupdf.open();page=pdf.new_page(width=200,height=200);page.insert_text((20,40),"hello")
        warnings=verifier.visual_sanity(pdf,{"body":[]});pdf.close()
        self.assertFalse({"unexpected_blank_page","page_edge_ink"} & {w["code"] for w in warnings})


class ChartLevelTests(unittest.TestCase):
    def test_chart_category_levels_keep_their_own_indices_and_lexical_values(self):
        from copy import deepcopy
        from zipfile import ZipFile
        from hwp_docx_ai.aiview.pack_text import chart
        from hwp_docx_ai.aiview.verify_pack import check_chart_points

        number = '0.1000000000000000055511151231257827'
        levels = [[{'idx': 0, 'v': 'x&y'}, {'idx': 1, 'v': 'leaf'}], [{'idx': 0, 'v': '<group>'}]]
        cat = {'points': levels[0] + levels[1], 'levels': levels, 'formula': 'Sheet1!A1:B2'}
        values = {'points': [{'idx': 1, 'v': number}], 'formula': None}
        block = {'kind': 'chart', 'target': 'word/charts/chart1.xml', 'title': 'Series',
                 'series': [{'channels': {'cat': cat, 'val': values}}]}
        markup = chart(block)
        self.assertIn('lvl[0] x&amp;y<br>lvl[1] &lt;group&gt;', markup)
        self.assertIn('<td>1</td><td>lvl[0] leaf</td><td>' + number + '</td>', markup)
        xml = f'''<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart><c:plotArea><c:lineChart><c:ser>
          <c:cat><c:multiLvlStrRef><c:f>Sheet1!A1:B2</c:f><c:multiLvlStrCache><c:ptCount val="2"/>
          <c:lvl><c:pt idx="0"><c:v>x&amp;y</c:v></c:pt><c:pt idx="1"><c:v>leaf</c:v></c:pt></c:lvl>
          <c:lvl><c:pt idx="0"><c:v>&lt;group&gt;</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>
          <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="1"><c:v>{number}</c:v></c:pt></c:numLit></c:val>
          </c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>'''
        with ZipFile(io.BytesIO(), 'w') as archive:
            archive.writestr(block['target'], xml)
            self.assertEqual(check_chart_points(archive, [block]), 4)
            for changed in (None, levels[::-1], [cat['points']], [levels[0], [{'idx': 1, 'v': '<group>'}]]):
                edited = deepcopy(block)
                category = edited['series'][0]['channels']['cat']
                if changed is None:
                    del category['levels']
                else:
                    category['levels'] = changed
                with self.assertRaisesRegex(ValueError, 'level'):
                    check_chart_points(archive, [edited])


if __name__=="__main__":unittest.main()
