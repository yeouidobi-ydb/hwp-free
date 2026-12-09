"""Format dispatch, atomic document publication and physical page packs."""
from __future__ import annotations

import errno
import json
import os
from pathlib import Path
import shutil
import tempfile
from zipfile import ZipFile

if __package__:
    from .aiview import proto_aiview as view
    from .hwpx_xml import digest
else:
    from aiview import proto_aiview as view
    from hwpx_xml import digest


def detect(path):
    if __package__:
        from .resource_guard import reject_hwpml
    else:
        from resource_guard import reject_hwpml
    reject_hwpml(path)
    path=Path(path)
    with path.open("rb") as f:magic=f.read(8)
    if magic==bytes.fromhex("D0 CF 11 E0 A1 B1 1A E1"):return "hwp5"
    if magic.startswith(b"PK"):
        with ZipFile(path) as z:
            names={s.lower() for s in z.namelist()}
            if "contents/content.hpf" in names:return "hwpx"
            if "word/document.xml" in names and "[content_types].xml" in names:return "docx"
    raise ValueError(f"Unrecognized HWP5, HWPX or DOCX container: {path}")


def engine_for(kind):
    if kind=="hwpx":
        if __package__:
            from .converter_hwpx import convert_to_docx
        else:
            from converter_hwpx import convert_to_docx
        return convert_to_docx
    if kind != "hwp5":
        raise ValueError(f"Unknown conversion format {kind}")
    if __package__:
        from .converter_hwp5 import convert_to_docx
    else:
        from converter_hwp5 import convert_to_docx
    return convert_to_docx


def publish(path, target, overwrite):
    if overwrite:
        os.replace(path, target)
        return
    try:
        os.link(path, target)
        return
    except FileExistsError:
        raise
    except OSError as exc:
        unsupported = {errno.EXDEV, errno.ENOSYS, errno.ENOTSUP, errno.EOPNOTSUPP, errno.EPERM}
        if exc.errno not in unsupported and getattr(exc, "winerror", None) not in (1, 17, 50):
            raise
    with open(path, "rb") as original:
        output = open(target, "xb")
        try:
            with output:
                shutil.copyfileobj(original, output)
        except BaseException:
            os.unlink(target)
            raise

def convert(src,dest,overwrite=False,**options):
    src=Path(src).resolve(strict=True);dest=Path(dest).resolve();kind=detect(src)
    if src==dest:
        if kind!="docx":raise ValueError("Input and output coincide")
        return {"format":kind,"input_path":str(src),"output_path":str(dest),"input_sha256":digest(src),"output_sha256":digest(src),"issues":[]}
    if dest.exists() and not overwrite:raise FileExistsError(dest)
    dest.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest.parent,prefix=".convert_") as temp:
        local=Path(temp)/"out.docx"
        if kind=="docx":
            shutil.copyfile(src,local);sha=digest(local)
            report={"format":kind,"input_path":str(src),"input_sha256":sha,"output_sha256":sha,"issues":[]}
        else:report=engine_for(kind)(src,local,**options)
        publish(local,dest,overwrite)
    report["output_path"]=str(dest)
    return report


def render(src,folder,engine):
    if engine=="lo":return view.wsl_export(src,folder)
    if os.name!="nt" and engine=="auto":return view.wsl_export(src,folder)
    try:return view.export_guarded(src,folder,False)
    except (OSError,view.subprocess.SubprocessError):
        if engine!="auto" or not (folder/"word_unavailable.json").exists():raise
        return view.wsl_export(src,folder)


class VerificationError(ValueError):
    def __init__(self, result):
        self.result = result
        super().__init__("Verification failed; staged AI pack was not published")


def create_pack(src,out,engine="auto",dpi=150,overwrite=False,source_report=None,verify_callback=None,published_path=None):
    src=Path(src).resolve(strict=True);out=Path(out).resolve()
    if dpi<72 or dpi>600:raise ValueError("DPI must be between 72 and 600")
    if out.exists():
        if not overwrite:raise FileExistsError(out)
        if not out.is_dir() or not (out/"manifest.json").is_file() or not json.loads((out/"manifest.json").read_text("utf8")).get("schema","").startswith("ai-pack/"):
            raise ValueError("Existing directory is not an AI pack: "+str(out))
        if src.is_relative_to(out):raise ValueError("Replacing this pack would remove its input")
    out.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out.parent,prefix=".aipack_") as scratch:
        folder=Path(scratch)/"pack";folder.mkdir()
        local=folder/"source.docx";report=convert(src,local)
        if source_report:report=dict(source_report)
        if report["format"]!="docx":
            report["output_path"]=str((Path(published_path) if published_path else out)/"source.docx")
            view.write_json(folder/"conversion_report.json",report)
        evidence=render(local,folder,engine)
        manifest=view.build_view(local,folder,evidence,dpi,source_name=src.name)
        if (folder/"conversion_report.json").exists():
            manifest["files"]["conversion_report.json"]=digest(folder/"conversion_report.json")
            manifest["original_source"]={"name":Path(report["input_path"]).name,"sha256":report["input_sha256"],"format":report["format"]}
            view.write_json(folder/"manifest.json",manifest)
        verification = verify_callback(folder) if verify_callback else None
        if verification is not None and not verification.get("ok", False):
            raise VerificationError(verification)
        backup=Path(scratch)/"previous"
        if out.exists():
            if not overwrite:raise FileExistsError(out)
            out.rename(backup)
        try:folder.rename(out)
        except BaseException:
            if backup.exists():backup.rename(out)
            raise
    result = {"pack":str(out),"pages":manifest["page_count"],"engine":manifest["engine"],"original_source":manifest.get("original_source",manifest["source"])}
    if verification is not None:result["verification"] = verification
    return result

