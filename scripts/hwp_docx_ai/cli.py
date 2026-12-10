"""Convert HWP/HWPX, export Word print views and inspect a physical page."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import shutil
import sys
import tempfile
from contextlib import ExitStack

if __package__:
    from .ai_pack import convert, create_pack, detect, publish, render
    from .verifier import verify
else:
    from ai_pack import convert, create_pack, detect, publish, render
    from verifier import verify

COMMANDS=("convert","ai-pack","read-page","verify","verify-hwpx","batch","docx-to-hwpx","roundtrip")


def output_name(path,overwrite=False,reserved=()):
    if path not in reserved and (overwrite or not path.exists()):return path
    n=2
    while True:
        name=path.with_name(f"{path.stem}_v{n}{path.suffix}")
        if name not in reserved and (overwrite or not name.exists()):return name
        n+=1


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


def _convert_command(a):
    src=a.input.resolve(strict=True);kind=detect(src);dest=a.output
    if dest is None:
        if kind=="docx" and not a.outdir:dest=src
        else:dest=output_name((a.outdir or src.parent)/(src.stem+".docx"),a.overwrite)
    options={"strict":a.strict}
    if getattr(a,"roundtrip_anchors",False):
        if kind!="hwpx":raise ValueError("--roundtrip-anchors requires an HWPX input")
        options["roundtrip_anchors"]=True
    report=convert(src,dest,a.overwrite,**options)
    result=dict(report)
    dest=Path(dest).resolve()
    if a.ai_pack is not None:
        pack=Path(a.ai_pack) if a.ai_pack else dest.with_name(dest.stem+"_ai_pack")
        result["ai_pack"]=create_pack(dest,pack,a.engine,a.dpi,a.overwrite,source_report=report, published_path=getattr(a,"_published_pack",None))
    if a.pdf is not None:
        pdf=Path(a.pdf).resolve() if a.pdf else dest.with_suffix(".pdf")
        if pdf in (src,dest):raise ValueError("PDF destination collides with the source or DOCX")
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



def convert_command(a):
    if not a.verify:
        return _convert_command(a)
    src = a.input.resolve(strict=True)
    kind = detect(src)
    dest = a.output
    if dest is None:
        dest = src if kind == "docx" and not a.outdir else output_name((a.outdir or src.parent)/(src.stem+".docx"), a.overwrite)
    dest = Path(dest).resolve()
    if dest == src and kind != "docx":raise ValueError("Input and output coincide")
    pack = (Path(a.ai_pack).resolve() if a.ai_pack else dest.with_name(dest.stem+"_ai_pack")) if a.ai_pack is not None else None
    pdf = (Path(a.pdf).resolve() if a.pdf else dest.with_suffix(".pdf")) if a.pdf is not None else None
    targets = [x for x in (dest, pack, pdf) if x is not None]
    if len(set(targets)) != len(targets) or (pdf is not None and pdf == src) or (pack is not None and (src == pack or src.is_relative_to(pack))):
        raise ValueError("Input and output destinations collide")
    if any(x != y and x.is_relative_to(y) for x in targets for y in targets):
        raise ValueError("Output destinations cannot contain one another")
    for target in targets:
        if target.exists() and target != src and not a.overwrite:raise FileExistsError(target)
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
        completed=[]
        try:
            for staged,target in pairs:
                backup=None
                if target.exists():
                    if not a.overwrite:raise FileExistsError(target)
                    backup_dir=Path(stack.enter_context(tempfile.TemporaryDirectory(dir=staged.parent,prefix=".backup_")))
                    backup=backup_dir / "previous"
                    target.rename(backup)
                try:staged.rename(target)
                except BaseException:
                    if backup is not None:backup.rename(target)
                    raise
                completed.append((target,backup))
        except BaseException:
            for target,backup in reversed(completed):
                if target.is_dir():shutil.rmtree(target)
                else:target.unlink()
                if backup is not None:backup.rename(target)
            raise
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
        from .aiview.read_page import read_page
        from .aiview.sync_view import flatten
    else:
        from aiview.read_page import read_page
        from aiview.sync_view import flatten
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
        return {"objects":[{"id":b["id"],"kind":b["kind"],"pages":b.get("pages",[])} for b in flatten(document["body"],True) if b["kind"] in kinds]}
    if a.block:
        roots=[document["body"]]
        for s in document["stories"].values():
            roots.append(s.get("blocks",[]))
            roots.extend(x["blocks"] for x in s.get("entries",[]))
        for root in roots:
            for b in flatten(root,True):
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
    conversion_args(sub.add_parser("convert"));b=sub.add_parser("batch");conversion_args(b)
    b.add_argument("--recursive",action="store_true")
    a=sub.add_parser("ai-pack");a.add_argument("input",type=Path);a.add_argument("destination",type=Path,nargs="?")
    a.add_argument("-o","--output",type=Path);a.add_argument("--engine",choices=("word","lo","auto"),default="auto")
    a.add_argument("--dpi",type=int,default=150);a.add_argument("--overwrite",action="store_true");a.add_argument("--verify",action="store_true");a.add_argument("--json",action="store_true")
    r=sub.add_parser("read-page");r.add_argument("pack",type=Path)
    pages=r.add_mutually_exclusive_group();pages.add_argument("--page",type=int);pages.add_argument("--pages")
    r.add_argument("--tables-only",action="store_true");r.add_argument("--charts-only",action="store_true");r.add_argument("--block")
    r.add_argument("--start",type=int,default=0);r.add_argument("--count",type=int,default=20);r.add_argument("--series",type=int);r.add_argument("--json",action="store_true")
    v=sub.add_parser("verify");v.add_argument("input",type=Path);v.add_argument("--source",type=Path);v.add_argument("--json",action="store_true")
    h=sub.add_parser("verify-hwpx");h.add_argument("input",type=Path);h.add_argument("--source-docx",type=Path);h.add_argument("--json",action="store_true")
    d=sub.add_parser("docx-to-hwpx");d.add_argument("input",type=Path);d.add_argument("-o","--output",type=Path,required=True);d.add_argument("--overwrite",action="store_true");d.add_argument("--json",action="store_true");d.add_argument("--verify",action="store_true")
    font_group=d.add_mutually_exclusive_group();font_group.add_argument("--match-source-font",action="store_true");font_group.add_argument("--keep-docx-fonts",action="store_true");font_group.add_argument("--target-font")
    t=sub.add_parser("roundtrip");t.add_argument("input",type=Path);t.add_argument("--template",type=Path,required=True);t.add_argument("-o","--output",type=Path,required=True);t.add_argument("--verify",action="store_true");t.add_argument("--allow-partial",action="store_true");t.add_argument("--overwrite",action="store_true");t.add_argument("--json",action="store_true")
    a=p.parse_args(args)
    try:
        if a.command=="convert":result=convert_command(a)
        elif a.command=="ai-pack":
            out=a.output or a.destination or a.input.with_name(a.input.stem+"_ai_pack")
            result=create_pack(a.input,out,a.engine,a.dpi,a.overwrite, verify_callback=(lambda staged: verify(staged,a.input)) if a.verify else None)
            if a.verify and result["verification"].get("docx"):result["verification"]["docx"]=str(Path(out).resolve()/"source.docx")
        elif a.command=="verify":result=verify(a.input,a.source)
        elif a.command=="verify-hwpx":
            if __package__:
                from .verify_hwpx import verify_hwpx
            else:
                from verify_hwpx import verify_hwpx
            result=verify_hwpx(a.input,source_docx=a.source_docx)
        elif a.command=="docx-to-hwpx":
            if __package__:
                from .hwpx_writer import docx_to_hwpx
            else:
                from hwpx_writer import docx_to_hwpx
            result=docx_to_hwpx(a.input,a.output,overwrite=a.overwrite,keep_docx_fonts=a.keep_docx_fonts,target_font=a.target_font)
        elif a.command=="roundtrip":
            if __package__:
                from .hwpx_roundtrip import roundtrip
            else:
                from hwpx_roundtrip import roundtrip
            result=roundtrip(a.input,a.template,a.output,verify=a.verify,allow_partial=a.allow_partial,overwrite=a.overwrite)
        elif a.command=="read-page":
            if a.start<0 or a.count<1:raise ValueError("Invalid block slice")
            result=read_command(a)
        else:
            if not a.input.is_dir():raise ValueError("Batch input must be a directory")
            if a.output or a.ai_pack not in (None,"") or a.pdf not in (None,""):raise ValueError("Use -d for batch outputs; each input needs its own destination")
            inputs=sorted(f for f in (a.input.rglob("*") if a.recursive else a.input.iterdir()) if f.is_file() and f.suffix.lower() in (".hwp",".hwpx"))
            if not inputs:raise ValueError("No matching .hwp or .hwpx input files found in "+str(a.input))
            results=[];errors=[]
            reserved=set()
            for f in inputs:
                single=argparse.Namespace(**vars(a));single.input=f
                single.output=output_name((a.outdir or f.parent)/(f.stem+".docx"), a.overwrite, reserved)
                reserved.add(single.output)
                try:results.append(convert_command(single))
                except Exception as exc:errors.append({"input":str(f),"error":str(exc)})
            result={"ok":not errors and all(r.get("verification",{}).get("ok",True) for r in results),"results":results,"errors":errors}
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

