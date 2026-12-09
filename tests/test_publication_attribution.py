"""Non-Word regressions for staged publication, attribution, and visual warnings."""
import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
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
        self.root=Path(self.tmp.name)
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
        original_rename=Path.rename
        def fail_pdf_promotion(path, target):
            if Path(target)==pdf and path.parent.name.startswith(".verify_stage_"):
                raise OSError("simulated promotion failure")
            return original_rename(path,target)
        with patch.object(Path,"rename",fail_pdf_promotion):
            code,result,_=self.run_cli(["convert",str(self.src),"-o",str(output),"--pdf",str(pdf),"--verify","--overwrite","--engine","lo"],True)
        self.assertEqual(code,1);self.assertIn("simulated promotion failure",result["error"])
        self.assertEqual(output.read_bytes(),b"approved doc");self.assertEqual(pdf.read_bytes(),b"approved pdf")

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


class AttributionTests(unittest.TestCase):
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

if __name__=="__main__":unittest.main()
