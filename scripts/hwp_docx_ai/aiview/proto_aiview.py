"""Local Word print-layout and OOXML evidence pack."""
import argparse
import csv
from contextlib import contextmanager
import gc
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time
from urllib.parse import quote
from zipfile import ZipFile

if __name__ == "__main__" and not __package__:
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    from bundled_runtime import activate
    activate()

import pymupdf


@contextmanager
def office_scratch(parent,prefix):
    parent=Path(parent).resolve(strict=True)
    tmp=Path(tempfile.mkdtemp(dir=parent,prefix=prefix))
    try:
        yield str(tmp)
    finally:
        resolved=tmp.resolve()
        if resolved.parent!=parent or not resolved.name.startswith(prefix):
            raise ValueError("Unexpected Office scratch directory")
        path=str(resolved)
        if os.name=="nt":
            slash=chr(92)
            path=(slash*2+"?"+slash+"UNC"+slash+path[2:] if path.startswith(slash*2)
                  else slash*2+"?"+slash+path)
        shutil.rmtree(path)


def write_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def sha(path):
    with path.open("rb") as src:
        return hashlib.file_digest(src, "sha256").hexdigest()


def winword_pids():
    rows = subprocess.check_output(
        ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
        creationflags=subprocess.CREATE_NO_WINDOW,
    ).decode("ascii", "replace").splitlines()
    return sorted(int(row[1]) for row in csv.reader(rows) if row and row[0].lower() == "winword.exe")


def native_chart_evidence(doc,src):
    with ZipFile(src) as source_package:
        has_charts=any(name.startswith("word/charts/") and name.endswith(".xml") for name in source_package.namelist())
    charts=[]
    if has_charts:
        for collection,inline in ((doc.InlineShapes,True),(doc.Shapes,False)):
            for shape in collection:
                if int(shape.HasChart)!=-1:continue
                anchor=shape.Range if inline else shape.Anchor
                entry={"page":int(anchor.Information(3)),"start":int(anchor.Start),"mode":"inline" if inline else "anchor"}
                if not inline:entry["name"]=str(shape.Name)
                try:entry["series"]=int(shape.Chart.SeriesCollection().Count)
                except Exception as exc:entry["series_error"]=str(exc)
                charts.append(entry)
    return sorted(charts,key=lambda row:row["start"])


def word_export(src, out, reference=False):
    try:
        import pythoncom
    except ImportError as exc:
        write_json(out / "word_unavailable.json", {"error": str(exc)})
        raise
    import win32api
    import win32com.client
    import win32event
    import win32process

    before = winword_pids()
    info = {"engine": "Microsoft Word", "pids_before": before, "reference_errors": []}
    started = time.perf_counter()
    pythoncom.CoInitialize()
    app = doc = blank = handle = rg = para = pages = None
    # DispatchEx is a fresh COM activation. On a contradictory PID or document count
    # release the proxy without ever closing a possibly shared application.
    private = False
    try:
        try:
            app = win32com.client.DispatchEx("Word.Application")
        except Exception as exc:
            write_json(out / "word_unavailable.json", {"error": str(exc)})
            raise
        if app.Documents.Count:
            raise RuntimeError("Fresh COM activation had existing documents")
        blank = app.Documents.Add(Visible=False)
        pid = win32process.GetWindowThreadProcessId(blank.Windows(1).Hwnd)[1]
        if pid in before or pid not in winword_pids():
            private = False
            raise RuntimeError("Could not establish new WINWORD PID ownership")
        handle = win32api.OpenProcess(0x100000 | 0x1000 | 0x0001, False, pid)
        creation = str(win32process.GetProcessTimes(handle)["CreationTime"])
        write_json(out / "word_owner.json", {"pid": pid, "creation": creation, "before": before})
        private = True
        app.Visible = False
        app.DisplayAlerts = 0
        app.AutomationSecurity = 3
        info.update(pid=pid, process_creation=creation, word_version=app.Version, word_build=app.Build)
        blank.Close(SaveChanges=0)
        blank = None
        write_json(out / "word_stage.json", {"stage": "open"})
        doc = app.Documents.Open(FileName=str(src), ConfirmConversions=False, ReadOnly=True,
                                 AddToRecentFiles=False, Visible=False, NoEncodingDialog=True)
        write_json(out / "word_stage.json", {"stage": "layout"})
        doc.Windows(1).View.Type = 3
        write_json(out / "word_stage.json", {"stage": "repagination"})
        try:
            doc.Repaginate()
        except pythoncom.com_error as exc:
            # Fixed-format printing paginates independently of the interactive
            # command. Accept success only when an actual complete PDF exists.
            info["explicit_repagination_error"]=str(exc)
        t = time.perf_counter()
        write_json(out / "word_stage.json", {"stage": "PDF export"})
        pdf_path=out/"document.pdf"
        def complete_pdf(path):
            if not path.is_file():return False
            try:
                with path.open("rb") as stream:
                    if stream.seek(0,2)<64:return False
                    stream.seek(max(0,stream.tell()-2048))
                    return b"%%EOF" in stream.read()
            except (OSError,PermissionError):return False
        attempts = []
        for attempt in range(2):
            target=pdf_path if attempt==0 else out/"word_retry.pdf"
            if attempt==0:
                try:
                    doc.ExportAsFixedFormat(OutputFileName=str(target),ExportFormat=17,OpenAfterExport=False,
                                            OptimizeFor=0,Item=0,CreateBookmarks=1)
                except pythoncom.com_error as exc:
                    info["fixed_format_error"]=str(exc)
                    continue
            else:
                info["pdf_retry"]="Word SaveAs2 PDF after incomplete fixed-format export"
                try:
                    doc.SaveAs2(FileName=str(target),FileFormat=17,AddToRecentFiles=False)
                except pythoncom.com_error as exc:
                    attempts.append(str(exc))
                    continue
            deadline=time.monotonic()+15
            while not complete_pdf(target) and time.monotonic()<deadline:
                pythoncom.PumpWaitingMessages()
                time.sleep(.25)
            if complete_pdf(target):
                if attempt:target.replace(pdf_path)
                break
            attempts.append({"method": attempt, "bytes": target.stat().st_size if target.exists() else 0})
        else:
            # Some large documents exceed Word's full-document print export buffer.
            # Fixed-format page ranges retain the layout of the already paginated document.
            total_pages = int(doc.ComputeStatistics(2))
            if total_pages < 1:
                raise RuntimeError(f"Word could not determine the page count: {attempts}")
            write_json(out / "word_stage.json", {"stage":"PDF range export", "pages":total_pages})
            with office_scratch(out, "ranges_") as scratch, pymupdf.open() as merged:
                for first in range(1, total_pages+1, 24):
                    last = min(total_pages, first+23)
                    piece = Path(scratch) / f"{first}-{last}.pdf"
                    doc.ExportAsFixedFormat(OutputFileName=str(piece), ExportFormat=17, OpenAfterExport=False,
                                            OptimizeFor=0, Range=3, From=first, To=last, Item=0, CreateBookmarks=0)
                    if not complete_pdf(piece):
                        raise RuntimeError(f"Word PDF export failed on physical pages {first}-{last}: {attempts}")
                    with pymupdf.open(piece) as pdf:
                        if len(pdf) != last-first+1:
                            raise RuntimeError(f"Unexpected PDF page count for {first}-{last}: {len(pdf)}")
                        merged.insert_pdf(pdf)
                merged.save(pdf_path, garbage=3, deflate=True)
            info["pdf_retry"] = "Joined verified Word physical-page range exports"
            info["full_export_attempts"] = attempts
        info["pdf_export_s"] = round(time.perf_counter() - t, 3)
        info["launch_open_layout_export_s"] = round(time.perf_counter() - started, 3)
        with pymupdf.open(out / "document.pdf") as pdf:
            n = len(pdf)
        write_json(out / "word_stage.json", {"stage": "Word page ranges"})
        total = doc.ComputeStatistics(2)
        info["word_page_count"] = total
        info["pdf_page_count"] = n
        info["page_ranges"] = []
        if total==n:
            try:
                lo=int(doc.Content.Start)
                hi=int(doc.Content.End)
                starts=[lo]
                repairs=[]
                for i in range(2,n+1):
                    anchor=doc.GoTo(What=1,Which=1,Count=i)
                    start=int(anchor.Start)
                    valid=(int(anchor.StoryType)==1 and starts[-1]<=start<=hi and
                           int(anchor.Information(3))==i)
                    if not valid:
                        # GoTo can return a textbox-story character position. Query
                        # physical pages only on collapsed ranges of the main story.
                        left,right=starts[-1],hi
                        while left<right:
                            mid=(left+right)//2
                            if int(doc.Range(mid,mid).Information(3))<i:left=mid+1
                            else:right=mid
                        start=left;repairs.append(i)
                    starts.append(start)
                ends=starts[1:]+[hi]
                info["page_ranges"]=[{"start":a,"end":b,"text":doc.Range(a,b).Text or ""}
                                     for a,b in zip(starts,ends)]
                info["main_story_page_searches"]=repairs
            except Exception as exc:
                info["page_range_error"]=str(exc)
                info["page_ranges"]=[]
            finally:
                anchor=None
        info["native_charts"] = native_chart_evidence(doc,src)
        info["list_labels"] = []
        # ListParagraphs includes automatically numbered body paragraphs, in reverse in some builds.
        for para in doc.ListParagraphs:
            rg = para.Range
            info["list_labels"].append({"pos": rg.Start, "text": rg.Text or "", "label": rg.ListFormat.ListString})
        info["list_labels"].sort(key=lambda x: x["pos"])
        if reference:
            pages = doc.Windows(1).Panes(1).Pages
            refs = list(range(1, n + 1)) if reference=="all" or n <= 18 else sorted({1, 2, n // 2, n - 1, n})
            (out / "word_reference").mkdir(exist_ok=True)
            for i in refs:
                try:
                    bits = bytes(pages(i).EnhMetaFileBits)
                    (out / "word_reference" / f"page_{i:03}.emf").write_bytes(bits)
                except Exception as exc:
                    info["reference_errors"].append([i, str(exc)])
    finally:
        try:
            if private:
                try:
                    if doc is not None:
                        doc.Close(SaveChanges=0)
                    if blank is not None:
                        blank.Close(SaveChanges=0)
                finally:
                    if app is not None:
                        app.Quit(SaveChanges=0)
        finally:
            app = doc = blank = rg = para = pages = None
            gc.collect()
            pythoncom.CoUninitialize()
            if handle is not None:
                if win32event.WaitForSingleObject(handle, 10000) == 258:
                    win32api.TerminateProcess(handle, 1)
                    info["owned_process_required_termination"] = True
                    if win32event.WaitForSingleObject(handle, 5000) == 258:
                        raise RuntimeError("Owned Word process did not exit")
                handle.Close()
            info["pids_after"] = winword_pids()
            info["total_word_s"] = round(time.perf_counter() - started, 3)
            write_json(out / "word_evidence.json", info)


def export_guarded(src, out, reference):
    # Word also creates deeply nested scratch paths. Keep its working filenames
    # short and independent of the caller's UNC, Unicode or long output path.
    with office_scratch(Path(tempfile.gettempdir()), "hwp_word_") as name:
        stage = Path(name)
        local = stage / "source.docx"
        shutil.copyfile(src, local)
        try:
            evidence = _export_word_child(local, stage, reference)
        except BaseException:
            for item in stage.glob("word_*.json"):
                shutil.copyfile(item, out / item.name)
                if item.name in ("word_owner.json", "word_evidence.json", "word_stage.json"):
                    diagnostic = json.loads(item.read_text("utf8"))
                    for key in ("page_ranges","list_labels"):
                        diagnostic.pop(key, None)
                    print(item.name, json.dumps(diagnostic, ensure_ascii=True), file=sys.stderr)
            raise
        for item in stage.iterdir():
            if item.name == "document.pdf" or (item.name.startswith("word_") and item.suffix == ".json"):
                shutil.copyfile(item, out / item.name)
            elif item.name == "word_reference" and item.is_dir():
                shutil.copytree(item, out / item.name)
        return evidence


def _export_word_child(src, out, reference):
    # Concurrent pack builders can rasterize independently. Serialize the Word
    # ownership audit so another converter cannot change its PID inventory.
    import win32event
    mutex=win32event.CreateMutex(None,False,r"Local\HwpDocxAiPrivateWordExport")
    try:
        acquired=win32event.WaitForSingleObject(mutex,win32event.INFINITE)
        if acquired not in (0,128):
            raise RuntimeError(f"Could not acquire Word export mutex ({acquired})")
        try:
            return _run_word_child(src,out,reference)
        finally:
            win32event.ReleaseMutex(mutex)
    finally:
        mutex.Close()


def _run_word_child(src, out, reference):
    args = [sys.executable, *(["-S"] if sys.flags.no_site else []), "-B", __file__, str(src), str(out), "--word-child"]
    if reference:
        args.append("--reference-all" if reference=="all" else "--reference")
    try:
        with office_scratch(out,"office_") as tmp:
            env = dict(os.environ, TMP=tmp, TEMP=tmp, PYTHONDONTWRITEBYTECODE="1")
            subprocess.run(args, check=True, timeout=1200, env=env)
    except BaseException:
        # A process handle pins identity across PID reuse. Compare its exact creation
        # timestamp against the child ticket before terminating after a timeout.
        ticket = out / "word_owner.json"
        if ticket.exists():
            import win32api, win32process, win32event
            owner = json.loads(ticket.read_text("utf-8"))
            if owner["pid"] not in owner["before"] and owner["pid"] in winword_pids():
                h = win32api.OpenProcess(0x101001, False, owner["pid"])
                try:
                    if str(win32process.GetProcessTimes(h)["CreationTime"]) == owner["creation"]:
                        win32api.TerminateProcess(h, 1)
                        win32event.WaitForSingleObject(h, 5000)
                finally:
                    h.Close()
        raise
    evidence = json.loads((out / "word_evidence.json").read_text("utf-8"))
    if set(evidence["pids_after"]) - set(evidence["pids_before"]) or evidence["pid"] in evidence["pids_after"]:
        raise RuntimeError("Word process inventory changed during private export")
    return evidence


def wsl_export(src, out):
    def unix(p):
        return subprocess.check_output(["wsl", "-e", "wslpath", "-u", str(p)], encoding="utf-8").strip()
    t = time.perf_counter()
    # Unique HOME/profile/temp/output under this run. A temporary same-name PDF
    # emitted by LibreOffice cannot collide with a previous run.
    with office_scratch(out,"lo_") as tmp:
        root = unix(Path(tmp))
        cmd = ["wsl", "-e", "env", "HOME=" + root, "TMPDIR=" + root,
               "XDG_CACHE_HOME=" + root + "/cache", "XDG_CONFIG_HOME=" + root + "/config",
               "libreoffice", "-env:UserInstallation=file://" + quote(root + "/profile"),
               "--headless", "--convert-to", "pdf", "--outdir", root, unix(src)]
        proc = subprocess.run(cmd, capture_output=True, timeout=600)
        candidate = Path(tmp) / (src.stem + ".pdf")
        if proc.returncode or not candidate.is_file():
            raise RuntimeError((proc.stdout + proc.stderr).decode("utf-8", "replace"))
        candidate.replace(out / "document.pdf")
    return {"engine": "LibreOffice WSL", "export_s": round(time.perf_counter()-t, 3),
            "version": subprocess.check_output(["wsl","-e","libreoffice","--version"], encoding="utf-8").strip()}


if __name__ == "__main__" and "--word-child" in sys.argv:
    word_export(Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve(), "all" if "--reference-all" in sys.argv else "--reference" in sys.argv)
    raise SystemExit


def build_view(src, out, evidence, dpi, rendered=None, source_name=None):
    from .ooxml_view import Reader
    from .sync_view import synchronize, flatten
    from .pack_text import markdown
    from .render_view import render
    from .visual_match import match_images

    if rendered is None:
        pages, render_s = render(out / "document.pdf", out, dpi)
    else:
        pages, render_s = rendered["pages"], rendered["render_s"]
    t = time.perf_counter()
    with ZipFile(src) as z:
        doc = Reader(z).read()
        match_images(z,doc["body"],out/"document.pdf")
    doc["source"] = {"name": source_name or src.name, "sha256": sha(src), "copy": "source.docx"}
    doc["renderer"]=evidence["engine"]
    if evidence.get("page_range_error"):
        doc["issues"].append({"word_main_story_page_ranges":evidence["page_range_error"]})
    synchronize(doc, pages, evidence)
    doc["pdf_pages"] = [{"page":p["page"],"pdf_lines":p["pdf_lines"]} for p in pages]
    if not (out/"source.docx").exists():
        shutil.copyfile(src,out/"source.docx")
    write_json(out / "document.json", doc)
    (out / "document.md").write_text(markdown(doc,pages), encoding="utf-8")
    blocks=list(flatten(doc["body"],True))
    timer = {"pdf_to_png_and_layout_s":render_s, "ooxml_sync_serialize_s":round(time.perf_counter()-t,3)}
    timer.update({k:v for k,v in evidence.items() if k.endswith("_s")})
    manifest = {
        "schema": "ai-pack/0.1", "source": doc["source"], "engine":evidence["engine"],
        "view":"Final text, print-optimized fixed format; revision and comment markup excluded from page export",
        "dpi": dpi, "page_count":len(pages), "timing":timer, "structural_counts":doc["features"],
        "unlocated_body_ids":[b["id"] for b in blocks if not b.get("pages") and
                              (b["kind"]!="paragraph" or b["text"].strip() or any(t["kind"] not in ("text","field") for t in b.get("tokens",[])))],
        "paragraph_alignment":doc["sync_counts"], "issues":doc["issues"],
        "files":{name:sha(out/name) for name in ["source.docx","document.pdf","document.json","document.md","overview_grid.png"]},
        "renderer_evidence":{k:v for k,v in evidence.items() if k not in ("list_labels","page_ranges")},
        "pages":[{k:v for k,v in p.items() if k!="pdf_lines"} for p in pages],
    }
    from .page_index import build as build_index
    build_index(out,doc,manifest)
    manifest["files"]["read_index.sqlite"]=sha(out/"read_index.sqlite")
    write_json(out / "manifest.json",manifest)
    return manifest


def pack(src,out,engine="word",dpi=150,reference=False):
    src=Path(src).resolve(strict=True);out=Path(out).resolve()
    if src.suffix.lower()!=".docx":raise ValueError("Expected a .docx")
    if out.exists():raise FileExistsError("Choose a new output directory: "+str(out))
    if not 150<=dpi<=200:raise ValueError("DPI must be 150–200")
    with ZipFile(src) as z:
        if any(v.flag_bits & 1 for v in z.infolist()):raise ValueError("Password-protected package")
        if not any(v.endswith("/document.xml") for v in z.namelist()):raise ValueError("Missing document part")
    out.parent.mkdir(parents=True,exist_ok=True)
    # An atomic rename publishes a pack only after every artifact is present.
    with tempfile.TemporaryDirectory(dir=out.parent,prefix=".aipack_") as scratch:
        staged=Path(scratch)/"pack";staged.mkdir();local=staged/"source.docx";shutil.copyfile(src,local)
        if engine=="lo":evidence=wsl_export(local,staged)
        else:
            try:evidence=export_guarded(local,staged,reference)
            except (OSError,subprocess.SubprocessError) as err:
                if engine!="auto" or (os.name=="nt" and not (staged/"word_unavailable.json").is_file()):raise
                evidence=wsl_export(local,staged);evidence["word_error"]=str(err)
        build_view(local,staged,evidence,dpi,source_name=src.name)
        staged.rename(out)
    return out

if __name__=="__main__":
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument("source",type=Path);cli.add_argument("output",type=Path)
    cli.add_argument("--engine",choices=["word","lo","auto"],default="word")
    cli.add_argument("--dpi",type=int,default=150);cli.add_argument("--reference",action="store_true",
                    help="Capture an independent Word page EMF for visual comparison")
    cli.add_argument("--reference-all",action="store_true",help="Capture an independent Word EMF for every physical page")
    args=cli.parse_args()
    print(pack(args.source,args.output,args.engine,args.dpi,"all" if args.reference_all else args.reference))
