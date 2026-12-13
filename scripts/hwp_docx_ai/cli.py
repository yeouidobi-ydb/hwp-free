"""Convert HWP/HWPX, export Word print views and inspect a physical page."""
from __future__ import annotations

import argparse
import errno
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
from contextlib import ExitStack
from itertools import combinations

if __package__:
    from .ai_pack import convert, create_pack, detect, publish, quarantine_artifact, render
    from .filesystem import same_path, within_path
    from .verifier import verify
else:
    from ai_pack import convert, create_pack, detect, publish, quarantine_artifact, render
    from filesystem import same_path, within_path
    from verifier import verify

COMMANDS=("convert","ai-pack","read-page","verify","verify-hwpx","batch","docx-to-hwpx","roundtrip")


def _entry_exists(path):
    return path.exists() or path.is_symlink()


def output_name(path, overwrite=False, reserved=(), *, stem_suffix=""):
    # A new batch destination may not exist until the first conversion.
    parent = path.parent
    while not parent.exists() and parent.parent != parent:
        parent = parent.parent
    limit = os.pathconf(parent, "PC_NAME_MAX") if hasattr(os, "pathconf") else None
    for version in range(1, sys.maxsize):
        tail = stem_suffix + (f"_v{version}" if version > 1 else "") + path.suffix
        stem = path.stem
        shorten = limit and limit > 0 and len(os.fsencode(stem + tail)) > limit
        if shorten and not stem_suffix and sys.platform == "darwin":
            # APFS may accept more than NAME_MAX UTF-8 bytes. Ask the volume
            # before shortening an otherwise valid automatic DOCX name.
            try:
                (parent / (stem + tail)).lstat()
            except FileNotFoundError:
                shorten = False
            except OSError as exc:
                if exc.errno != errno.ENAMETOOLONG:
                    raise
            else:
                shorten = False
        if shorten:
            room = limit - len(os.fsencode(tail))
            if room < 0:
                raise ValueError("Output suffix exceeds the filesystem filename limit")
            stem = os.fsencode(stem)[:room].decode(sys.getfilesystemencoding(), "ignore")
        name = path.with_name(stem + tail)
        if (overwrite or not _entry_exists(name)) and not any(same_path(name, entry) for entry in reserved):
            return name
    raise FileExistsError(path)


def printer(data,as_json):
    if as_json:print(json.dumps(data,ensure_ascii=False))
    elif isinstance(data,dict) and "output_path" in data:print(data["output_path"])
    elif isinstance(data,dict) and "pack" in data:print(data["pack"])
    else:print(json.dumps(data,ensure_ascii=False,indent=2))


def conversion_args(p):
    p.add_argument("input",type=Path);p.add_argument("-o","--output",type=Path);p.add_argument("-d","--outdir",type=Path)
    p.add_argument("--overwrite",action="store_true");p.add_argument("--ai-pack",nargs="?",const="",default=None)
    p.add_argument("--pdf",nargs="?",const="",default=None)
    p.add_argument("--verify",action="store_true");p.add_argument("--strict",action="store_true")
    p.add_argument("--engine",choices=("auto","word","lo"),default="auto");p.add_argument("--dpi",type=int,default=150)
    p.add_argument("--json",action="store_true")
    p.add_argument("--roundtrip-anchors",action="store_true")


def _conversion_targets(a, src, kind):
    dest = a.output
    if dest is None:
        dest = src if kind == "docx" and not a.outdir else output_name((a.outdir or src.parent) / (src.stem + ".docx"), a.overwrite)
    dest = _output_path(dest, a.overwrite)
    if same_path(dest, src):
        if kind != "docx":
            raise ValueError("Input and output coincide")
        dest = src
    pack = (_output_path(a.ai_pack, a.overwrite) if a.ai_pack else dest.with_name(dest.stem + "_ai_pack")) if a.ai_pack is not None else None
    pdf = (_output_path(a.pdf, a.overwrite) if a.pdf else dest.with_suffix(".pdf")) if a.pdf is not None else None
    targets = [path for path in (dest, pack, pdf) if path is not None]
    if any(same_path(first, second) for first, second in combinations(targets, 2)):
        raise ValueError("Input and output destinations collide")
    if any(within_path(first, second) or within_path(second, first) for first, second in combinations(targets, 2)):
        raise ValueError("Output destinations cannot contain one another")
    sources = (src, *getattr(a, "_batch_inputs", ()))
    if ((pdf is not None and any(same_path(pdf, source) for source in sources))
            or (pack is not None and any(within_path(source, pack) for source in sources))):
        raise ValueError("Input and output destinations collide")
    return dest, pack, pdf


def _convert_command(a):
    src = a.input.resolve(strict=True)
    kind = detect(src)
    dest, pack, pdf = _conversion_targets(a, src, kind)
    options={"strict":a.strict}
    if getattr(a,"roundtrip_anchors",False):
        if kind!="hwpx":raise ValueError("--roundtrip-anchors requires an HWPX input")
        options["roundtrip_anchors"]=True
    if getattr(a, "recalculate_sum", False):
        if kind != "hwpx":
            raise ValueError("--recalculate-sum requires an HWPX input for convert")
        options["recalculate_sum"] = True
    if getattr(a, "preserve_linked_textboxes", False):
        if kind != "hwpx":
            raise ValueError("--preserve-linked-textboxes requires an HWPX input for convert")
        options["preserve_linked_textboxes"] = True
    report=convert(src,dest,a.overwrite,**options)
    result=dict(report)
    if pack is not None:
        if within_path(dest, pack) or within_path(src, pack):
            raise ValueError("Input and output destinations collide")
        result["ai_pack"]=create_pack(dest,pack,a.engine,a.dpi,a.overwrite,source_report=report, published_path=getattr(a,"_published_pack",None))
    if pdf is not None:
        if same_path(pdf, src) or same_path(pdf, dest) or (pack is not None and within_path(pdf, pack)):
            raise ValueError("PDF destination collides with the source or another output")
        pdf.parent.mkdir(exist_ok=True,parents=True)
        if pdf.exists() and not a.overwrite:raise FileExistsError(pdf)
        with tempfile.TemporaryDirectory(dir=pdf.parent) as tmp:
            folder=Path(tmp)
            if "ai_pack" in result:
                shutil.copyfile(Path(result["ai_pack"]["pack"])/"document.pdf",folder/"document.pdf")
            else:
                evidence=render(dest,folder,a.engine)
                keys=("engine","pid","process_creation","pids_before","pids_after","word_page_count","pdf_page_count")
                result["pdf_renderer"]={key:evidence[key] for key in keys if key in evidence}
            publish(folder/"document.pdf",pdf,a.overwrite)
        result["pdf"]=str(pdf)
    if a.verify:result["verification"]=verify(result.get("ai_pack",{}).get("pack",dest),src)
    return result



def _output_path(path, overwrite):
    path = Path(path)
    # The unoccupied leaf is the destination, including when a symlink races in.
    return path.resolve() if overwrite else path.parent.resolve() / path.name


def _same_entry(path, identity):
    try:
        return os.path.samestat(path.lstat(), identity)
    except FileNotFoundError:
        return False


def _publish_new_artifact(staged, target):
    if staged.is_symlink():
        target.symlink_to(staged.readlink(), target_is_directory=staged.is_dir())
        return target.lstat()
    if not staged.is_dir():
        return publish(staged, target, False)
    identity = staged.lstat()
    if os.name == "nt":
        staged.rename(target)  # A Windows rename refuses an existing destination.
    else:
        # An exclusive empty directory prevents competing publishers from claiming
        # this name before POSIX rename installs the verified pack in one step.
        target.mkdir()
        reservation = target.lstat()
        try:
            if not _same_entry(target, reservation):
                raise FileExistsError(target)
            staged.rename(target)
        except BaseException as failure:
            retained = _withdraw_artifact(target, reservation, empty_directory=True)
            if retained is not None:
                raise OSError(f"{failure}. Output is preserved at: {retained}") from failure
            raise
    return identity


def _withdraw_artifact(target, identity, *, empty_directory=False):
    if not _same_entry(target, identity):
        return None
    moved = quarantine_artifact(target)
    if moved is None:
        return None
    folder = moved.parent
    if _same_entry(moved, identity):
        if not empty_directory:
            shutil.rmtree(folder)
            return None
        try:
            moved.rmdir()
            folder.rmdir()
            return None
        except OSError:
            # Someone may have written into the reserved directory.
            pass
    try:
        _publish_new_artifact(moved, target)
    except OSError:
        return moved
    shutil.rmtree(folder)
    return None


def _promote_verified(pairs, overwrite, sources=()):
    completed = []
    try:
        for staged, target in pairs:
            if any(within_path(source, target) for source in sources):
                raise ValueError("Input and output destinations collide")
            if any(within_path(target, previous) or within_path(previous, target) for previous, _, _ in completed):
                raise ValueError("Output destinations collide or contain one another")
            backup = None
            if overwrite and _entry_exists(target):
                folder = Path(tempfile.mkdtemp(dir=target.parent, prefix=".backup_"))
                backup = folder / "previous"
                try:
                    target.rename(backup)
                except BaseException:
                    folder.rmdir()
                    raise
            state = [target, backup, None]
            completed.append(state)
            state[2] = _publish_new_artifact(staged, target)
    except BaseException as failure:
        retained = []
        for target, backup, identity in reversed(completed):
            try:
                if identity is not None:
                    moved = _withdraw_artifact(target, identity)
                    if moved is not None:
                        retained.append(str(moved))
                if backup is not None:
                    _publish_new_artifact(backup, target)
                    shutil.rmtree(backup.parent)
            except OSError as rollback_error:
                retained.append(str(backup or rollback_error.filename or target))
        if retained:
            message = f"{failure}. Outputs preserved for recovery at: {', '.join(retained)}"
            if isinstance(failure, FileExistsError):
                raise FileExistsError(errno.EEXIST, message, failure.filename) from failure
            raise OSError(message) from failure
        raise
    for _, backup, _ in completed:
        if backup is not None:
            shutil.rmtree(backup.parent)


def convert_command(a):
    if not a.verify:
        return _convert_command(a)
    src = a.input.resolve(strict=True)
    kind = detect(src)
    dest, pack, pdf = _conversion_targets(a, src, kind)
    targets = [path for path in (dest, pack, pdf) if path is not None]
    for target in targets:
        if _entry_exists(target) and target != src and not a.overwrite:raise FileExistsError(target)
        if target != pack and target.exists() and not target.is_file():raise ValueError("File destination is not a file: "+str(target))
        if target == pack and target.exists():
            if not target.is_dir() or not (target/"manifest.json").is_file() or not json.loads((target/"manifest.json").read_text("utf8")).get("schema", "").startswith("ai-pack/"):
                raise ValueError("Existing directory is not an AI pack: "+str(target))
        target.parent.mkdir(parents=True, exist_ok=True)
    with ExitStack() as stack:
        def staging(target):
            folder = Path(stack.enter_context(tempfile.TemporaryDirectory(dir=target.parent,prefix=".verify_stage_")))
            return folder / target.name
        staged_dest=staging(dest)
        staged_pack=staging(pack) if pack else None
        staged_pdf=staging(pdf) if pdf else None
        single=argparse.Namespace(**vars(a))
        single.output=staged_dest;single.outdir=None;single.overwrite=False;single.verify=False
        single.ai_pack=str(staged_pack) if staged_pack else None
        single.pdf=str(staged_pdf) if staged_pdf else None
        single._published_pack=pack
        result=_convert_command(single)
        verification=verify(staged_pack or staged_dest,src)
        result["verification"]=verification
        if not verification.get("ok",False):
            result["output_path"]=str(dest)
            if pack:result["ai_pack"]["pack"]=str(pack)
            if pdf:result["pdf"]=str(pdf)
            result["published"]=False
            verification.pop("docx",None)
            return result
        # Back up approved outputs until every staged artifact has been promoted.
        pairs=[(staged_dest,dest)] if dest != src else []
        if pack:pairs.append((staged_pack,pack))
        if pdf:pairs.append((staged_pdf,pdf))
        _promote_verified(pairs, a.overwrite, (src, *getattr(a, "_batch_inputs", ())))
        result["output_path"]=str(dest)
        if pack:result["ai_pack"]["pack"]=str(pack)
        if pdf:result["pdf"]=str(pdf)
        if verification.get("docx"):verification["docx"]=str((pack/"source.docx") if pack else dest)
        return result


def block_slice(result,a):
    if a.series is not None and result.get("kind")!="chart":
        raise ValueError("--series requires a chart block")
    if result.get("kind")=="table":
        return {"id":result["id"],"grid":result["grid"],"total_rows":len(result["rows"]),
                "rows":[{"row":i,**row} for i,row in enumerate(result["rows"]) if a.start<=i<a.start+a.count]}
    if result.get("kind")=="chart":
        series=0 if a.series is None else a.series
        if not 0<=series<len(result["series"]):raise ValueError("Series out of range")
        channels=result["series"][series]["channels"]
        return {"block":result["id"],"chart":result["target"],"series":series,
                "channels":{k:{**v,"points":[pt for pt in v["points"] if k=="tx" or a.start<=pt["idx"]<a.start+a.count]} for k,v in channels.items()}}
    return result


def read_command(a):
    if a.series is not None and not a.block:raise ValueError("--series requires a chart block")
    if __package__:
        from .aiview.read_page import block_summary, document_blocks, read_page
    else:
        from aiview.read_page import block_summary, document_blocks, read_page
    manifest=json.loads((a.pack/"manifest.json").read_text("utf8"))
    selecting=a.page is not None or a.pages is not None
    if a.pages:
        import re
        if not re.fullmatch(r"\d+(?:-\d+)?",a.pages):raise ValueError("Page range must be N or N-M")
        bounds=[int(v) for v in a.pages.split("-")];start,end=bounds[0],bounds[-1]
    else:start=end=1 if a.page is None else a.page
    if not 1<=start<=end<=manifest["page_count"]:raise ValueError("Physical page range out of bounds")
    kinds=({"table"} if a.tables_only else set())|({"chart"} if a.charts_only else set())
    if (a.pack/"read_index.sqlite").exists():
        if __package__:
            from .aiview.page_index import query
        else:
            from aiview.page_index import query
        result=query(a.pack,start,end,a.block,kinds,not selecting)
        return block_slice(result,a) if a.block else result
    document=json.loads((a.pack/"document.json").read_text("utf8"))
    if kinds and not selecting and not a.block:
        objects=[block_summary(b) for b in document_blocks(document) if b["kind"] in kinds]
        return {"objects":sorted(objects,key=lambda b:b["id"])}
    if a.block:
        for b in document_blocks(document):
            if b.get("id")==a.block:
                if selecting and not set(range(start,end+1)).intersection(b.get("pages",[])+b.get("ambiguous_pages",[])):
                    raise ValueError("Block absent from selected pages")
                return block_slice(b,a)
        raise ValueError("Unknown block "+a.block)
    rows=[]
    for i in range(start,end+1):
        result=read_page(a.pack,i,a.block,a.series,a.start,a.count,document=document,manifest=manifest)
        if a.tables_only or a.charts_only:
            kinds=({"table"} if a.tables_only else set())|({"chart"} if a.charts_only else set())
            result={"page":i,"objects":[o for o in result.get("objects",[]) if o["kind"] in kinds]}
        rows.append(result)
    return rows[0] if len(rows)==1 else rows


def _font_timestamp_filter(record):
    message=record.getMessage()
    return not any(note in message for note in ("timestamp seems very low; regarding as unix timestamp",
                                                "timestamp out of range; ignoring top bytes"))


def main(argv=None):
    # Scanning installed Korean fonts reads legacy head timestamps unrelated to layout.
    import logging
    clock_log=logging.getLogger("fontTools.ttLib.tables._h_e_a_d")
    if _font_timestamp_filter not in clock_log.filters:clock_log.addFilter(_font_timestamp_filter)
    args=list(sys.argv[1:] if argv is None else argv)
    if args and args[0] not in (*COMMANDS,"-h","--help"):args.insert(0,"convert")
    p=argparse.ArgumentParser(description=__doc__);sub=p.add_subparsers(dest="command",required=True)
    c=sub.add_parser("convert")
    conversion_args(c)
    c.add_argument("--recalculate-sum", action="store_true",
                   help="Restore validated Word SUM fields saved with --recalculate-sum in HWPX")
    b=sub.add_parser("batch");conversion_args(b)
    b.add_argument("--recursive",action="store_true")
    a=sub.add_parser("ai-pack");a.add_argument("input",type=Path);a.add_argument("destination",type=Path,nargs="?")
    a.add_argument("-o","--output",type=Path);a.add_argument("--engine",choices=("word","lo","auto"),default="auto")
    a.add_argument("--dpi",type=int,default=150);a.add_argument("--overwrite",action="store_true");a.add_argument("--verify",action="store_true");a.add_argument("--json",action="store_true")
    r=sub.add_parser("read-page");r.add_argument("pack",type=Path)
    pages=r.add_mutually_exclusive_group();pages.add_argument("--page",type=int);pages.add_argument("--pages")
    r.add_argument("--tables-only",action="store_true");r.add_argument("--charts-only",action="store_true");r.add_argument("--block")
    r.add_argument("--start",type=int,default=0);r.add_argument("--count",type=int,default=20);r.add_argument("--series",type=int);r.add_argument("--json",action="store_true")
    v=sub.add_parser("verify");v.add_argument("input",type=Path);v.add_argument("--source",type=Path);v.add_argument("--json",action="store_true")
    v.add_argument("--recalculate-sum", action="store_true",
                   help="Require preserved Word SUM fields to match the HWPX source")
    h=sub.add_parser("verify-hwpx");h.add_argument("input",type=Path);h.add_argument("--source-docx",type=Path);h.add_argument("--json",action="store_true")
    h.add_argument("--rendered-pdf",type=Path,help="Check a matching viewer PDF for possible layout problems")
    d=sub.add_parser("docx-to-hwpx");d.add_argument("input",type=Path);d.add_argument("-o","--output",type=Path,required=True);d.add_argument("--overwrite",action="store_true");d.add_argument("--json",action="store_true");d.add_argument("--verify",action="store_true")
    font_group=d.add_mutually_exclusive_group();font_group.add_argument("--match-source-font",action="store_true");font_group.add_argument("--keep-docx-fonts",action="store_true");font_group.add_argument("--target-font")
    t=sub.add_parser("roundtrip");t.add_argument("input",type=Path);t.add_argument("--template",type=Path,required=True);t.add_argument("-o","--output",type=Path,required=True);t.add_argument("--verify",action="store_true");t.add_argument("--allow-partial",action="store_true");t.add_argument("--overwrite",action="store_true");t.add_argument("--json",action="store_true")
    for command in (d,c,h):
        command.add_argument("--preserve-linked-textboxes", action="store_true",
                             help="Preserve supported pairs of linked Word text boxes for re-export")
    for command in (d,t):
        command.add_argument("--preserve-comment-threads", action="store_true",
                             help="Store Word replies and resolved states as supplemental HWPX data for re-export")
    t.add_argument("--recover-detached-replies", action="store_true",
                   help="Restore missing detached Word replies from the verified original HWPX")
    for command in (d,h,t):
        command.add_argument("--editable-equations", action="store_true",
                             help="Use editable HWPX equations for supported Word math")
        command.add_argument("--advanced-equations", action="store_true",
                             help="Include editable indexed roots and barless fractions (implies --editable-equations)")
        command.add_argument("--apply-picture-edits", action="store_true",
                             help="Apply supported picture crop, rotation and flips")
        command.add_argument("--recalculate-sum",action="store_true",
                             help="Resolve plain Word table SUM fields to static text from literal numbers"
                             + (" and refresh supported native HWPX same-row integer SUMs" if command is t else ""))
    a=p.parse_args(args)
    options = {key: True for key in ("editable_equations", "preserve_comment_threads", "apply_picture_edits", "preserve_linked_textboxes")
               if getattr(a, key, False)}
    if getattr(a, "advanced_equations", False):
        options["editable_equations"] = "advanced"
    try:
        if a.command=="convert":result=convert_command(a)
        elif a.command=="ai-pack":
            out=a.output or a.destination or a.input.with_name(a.input.stem+"_ai_pack")
            result=create_pack(a.input,out,a.engine,a.dpi,a.overwrite, verify_callback=(lambda staged: verify(staged,a.input)) if a.verify else None)
            if a.verify and result["verification"].get("docx"):result["verification"]["docx"]=str(Path(out).resolve()/"source.docx")
        elif a.command=="verify":
            if a.recalculate_sum:
                if not a.source or detect(a.source) != "hwpx":
                    raise ValueError("--recalculate-sum requires --source with an HWPX input")
                result = verify(a.input, a.source, recalculate_sum=True)
            else:
                result = verify(a.input, a.source)
        elif a.command=="verify-hwpx":
            if __package__:
                from .verify_hwpx import verify_hwpx
            else:
                from verify_hwpx import verify_hwpx
            if not a.source_docx:
                for key in ("advanced_equations", "editable_equations", "apply_picture_edits", "preserve_linked_textboxes", "recalculate_sum"):
                    if getattr(a, key):
                        raise ValueError(f"--{key.replace('_', '-')} requires --source-docx for verification")
            result=verify_hwpx(a.input,source_docx=a.source_docx,recalculate_sum=a.recalculate_sum,**options)
            if a.rendered_pdf and result["ok"]:
                if __package__:
                    from .render_check import check_printout
                else:
                    from render_check import check_printout
                report = check_printout(a.rendered_pdf)
                result["rendered_pdf"] = report
                result["checks"]["rendered_pdf"] = report["ok"]
                result["ok"] = report["ok"]
        elif a.command=="docx-to-hwpx":
            if __package__:
                from .hwpx_writer import docx_to_hwpx
            else:
                from hwpx_writer import docx_to_hwpx
            result=docx_to_hwpx(a.input,a.output,overwrite=a.overwrite,keep_docx_fonts=a.keep_docx_fonts,match_source_font=a.match_source_font or None,target_font=a.target_font,recalculate_sum=a.recalculate_sum,**options)
        elif a.command=="roundtrip":
            if __package__:
                from .hwpx_roundtrip import roundtrip
            else:
                from hwpx_roundtrip import roundtrip
            result=roundtrip(a.input,a.template,a.output,verify=a.verify,allow_partial=a.allow_partial,overwrite=a.overwrite,
                             recalculate_sum=a.recalculate_sum,recover_detached_replies=a.recover_detached_replies,**options)
        elif a.command=="read-page":
            if a.start<0 or a.count<1:raise ValueError("Invalid block slice")
            result=read_command(a)
        else:
            if not a.input.is_dir():raise ValueError("Batch input must be a directory")
            if a.output or a.ai_pack not in (None,"") or a.pdf not in (None,""):raise ValueError("Use -d for batch outputs; each input needs its own destination")
            inputs=sorted(f for f in (a.input.rglob("*") if a.recursive else a.input.iterdir()) if f.is_file() and f.suffix.lower() in (".hwp",".hwpx"))
            if not inputs:raise ValueError("No matching .hwp or .hwpx input files found in "+str(a.input))
            results=[];errors=[]
            reserved=set(inputs)
            for f in inputs:
                single=argparse.Namespace(**vars(a));single.input=f
                single._batch_inputs=tuple(inputs)
                try:
                    single.output=output_name((a.outdir or f.parent)/(f.stem+".docx"), a.overwrite, reserved)
                    reserved.add(single.output)
                    results.append(convert_command(single))
                except Exception as exc:errors.append({"input":str(f),"error":str(exc)})
            result={"ok":not errors and all(r.get("verification",{}).get("ok",True) for r in results),"results":results,"errors":errors}
        if a.command == "convert" and not a.json and result.get("published") is False:
            checks = result.get("verification", {}).get("checks", {})
            failed = ", ".join(name for name, passed in checks.items() if not passed)
            detail = f" ({failed})" if failed else ""
            print(f"Verification failed{detail}. No output was published.", file=sys.stderr)
            return 1
        printer(result,a.json)
        if isinstance(result,dict) and (not result.get("ok",True) or not result.get("verification",{}).get("ok",True)):return 1
        return 0
    except Exception as exc:
        if a.json:print(json.dumps({"ok":False,"error":str(exc),"type":type(exc).__name__},ensure_ascii=False))
        else:print(f"{type(exc).__name__}: {exc}",file=sys.stderr)
        return 1


if __name__=="__main__":
    if hasattr(sys.stdout,"reconfigure"):sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())

