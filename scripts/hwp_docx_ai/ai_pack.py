"""Format dispatch, atomic document publication and physical page packs."""
from __future__ import annotations

import json
import os
from pathlib import Path
import shutil
import tempfile
from zipfile import ZipFile

if __package__:
    from .aiview import proto_aiview as view
    from .filesystem import publish_exclusive, same_path, unsupported_link, within_path
    from .hwpx_xml import digest
else:
    from aiview import proto_aiview as view
    from filesystem import publish_exclusive, same_path, unsupported_link, within_path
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


def quarantine_artifact(path):
    """Move an entry to a private sibling before inspecting or removing it."""
    path = Path(path)
    folder = Path(tempfile.mkdtemp(dir=path.parent, prefix=".rollback_"))
    moved = folder / "artifact"
    try:
        path.rename(moved)
    except FileNotFoundError:
        folder.rmdir()
        return None
    except OSError:
        folder.rmdir()
        raise
    return moved


def publish(path, target, overwrite):
    """Publish a file and return the file identity for an owning rollback."""
    identity = os.stat(path)
    if overwrite:
        os.replace(path, target)
        return identity
    if target.suffix.lower() == ".hwpx":
        publish_exclusive(path, target)
        return identity
    try:
        os.link(path, target)
        return identity
    except OSError as exc:
        if not unsupported_link(exc):
            raise
    created = None
    try:
        with open(path, "rb") as original, open(target, "xb") as output:
            created = os.fstat(output.fileno())
            shutil.copyfileobj(original, output)
    except BaseException as failure:
        if created is not None:
            moved = quarantine_artifact(target)
            if moved is not None:
                if not os.path.samestat(moved.lstat(), created):
                    try:
                        if moved.is_symlink():
                            os.symlink(os.readlink(moved), target, target_is_directory=moved.is_dir())
                        elif moved.is_file():
                            publish(moved, target, False)
                        else:
                            raise OSError("A different directory occupies the failed publication target")
                    except OSError as conflict:
                        raise OSError(f"{failure}. Conflicting output preserved at: {moved}") from conflict
                shutil.rmtree(moved.parent)
        raise
    return created

def convert(src,dest,overwrite=False,**options):
    src=Path(src).resolve(strict=True);dest=Path(dest);kind=detect(src)
    dest=dest.resolve() if overwrite else dest.parent.resolve()/dest.name
    if same_path(src, dest):
        if kind!="docx":raise ValueError("Input and output coincide")
        return {"format":kind,"input_path":str(src),"output_path":str(dest),"input_sha256":digest(src),"output_sha256":digest(src),"issues":[]}
    if (dest.exists() or dest.is_symlink()) and not overwrite:raise FileExistsError(dest)
    dest.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest.parent,prefix=".convert_") as temp:
        local=Path(temp)/"out.docx"
        if kind=="docx":
            shutil.copyfile(src,local);sha=digest(local)
            report={"format":kind,"input_path":str(src),"input_sha256":sha,"output_sha256":sha,"issues":[]}
        else:report=engine_for(kind)(src,local,**options)
        if same_path(src, dest):raise ValueError("Input and output coincide")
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
    if within_path(src, out):raise ValueError("Replacing this pack would remove its input")
    if out.exists():
        if not overwrite:raise FileExistsError(out)
        if not out.is_dir() or not (out/"manifest.json").is_file() or not json.loads((out/"manifest.json").read_text("utf8")).get("schema","").startswith("ai-pack/"):
            raise ValueError("Existing directory is not an AI pack: "+str(out))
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
        if within_path(src, out):raise ValueError("Replacing this pack would remove its input")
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

