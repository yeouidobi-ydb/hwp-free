"""Small, clean 2011 HWPX package builder for future document writers.

No template or source metadata is copied. Publish installs a verified temporary
file beside the destination in one filesystem operation.
"""
from __future__ import annotations

import io
import os
from pathlib import Path, PurePosixPath
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from urllib.parse import quote
from collections.abc import Callable

if __package__:
    from .filesystem import publish_exclusive, same_path
else:
    from filesystem import publish_exclusive, same_path

hh = "http://www.hancom.co.kr/hwpml/2011/head"
hp = "http://www.hancom.co.kr/hwpml/2011/paragraph"
hs = "http://www.hancom.co.kr/hwpml/2011/section"
hc = "http://www.hancom.co.kr/hwpml/2011/core"
hv = "http://www.hancom.co.kr/hwpml/2011/version"
opf = "http://www.idpf.org/2007/opf/"
ocf = "urn:oasis:names:tc:opendocument:xmlns:container"
hpf = "http://www.hancom.co.kr/schema/2011/hpf"
odf = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"
NAMESPACES = {name: globals()[name] for name in ("hh", "hp", "hs", "hc", "hv", "opf", "ocf", "hpf", "odf")}
for _prefix, _uri in NAMESPACES.items():
    ET.register_namespace(_prefix, _uri)


def qn(prefix: str, local: str) -> str:
    """Return an expanded QName from a registered prefix and local name."""
    return f"{{{NAMESPACES[prefix]}}}{local}"


def _el(parent: ET.Element, prefix: str, local: str, **attributes: object) -> ET.Element:
    return ET.SubElement(parent, qn(prefix, local), {k: str(v) for k, v in attributes.items()})


def _xml(root: ET.Element) -> bytes:
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding="utf-8", short_empty_elements=True)


def _header(section_count: int) -> bytes:
    root = ET.Element(qn("hh", "head"), version="1.5", secCnt=str(section_count))
    _el(root, "hh", "beginNum", page=1, footnote=1, endnote=1, pic=1, tbl=1, equation=1)
    refs = _el(root, "hh", "refList")
    fonts = _el(refs, "hh", "fontfaces", itemCnt=7)
    for language in ("HANGUL", "LATIN", "HANJA", "JAPANESE", "OTHER", "SYMBOL", "USER"):
        pool = _el(fonts, "hh", "fontface", lang=language, fontCnt=1)
        font = _el(pool, "hh", "font", id=0, face="Arial", type="TTF", isEmbedded=0)
        _el(font, "hh", "typeInfo", familyType="FCAT_GOTHIC", weight=6, proportion=0, contrast=0, strokeVariation=1, armStyle=1, letterform=1, midline=1, xHeight=1)
    borders = _el(refs, "hh", "borderFills", itemCnt=1)
    border = _el(borders, "hh", "borderFill", id=1, threeD=0, shadow=0, centerLine="NONE", breakCellSeparateLine=0)
    _el(border, "hh", "slash", type="NONE", Crooked=0, isCounter=0)
    _el(border, "hh", "backSlash", type="NONE", Crooked=0, isCounter=0)
    for side in ("leftBorder", "rightBorder", "topBorder", "bottomBorder", "diagonal"):
        _el(border, "hh", side, type="NONE", width="0.1 mm", color="#000000")
    chars = _el(refs, "hh", "charProperties", itemCnt=1)
    char = _el(chars, "hh", "charPr", id=0, height=1000, textColor="#000000", shadeColor="none", useFontSpace=0, useKerning=0, symMark="NONE", borderFillIDRef=1)
    slots = ("hangul", "latin", "hanja", "japanese", "other", "symbol", "user")
    for name, value in (("fontRef", 0), ("ratio", 100), ("spacing", 0), ("relSz", 100), ("offset", 0)):
        _el(char, "hh", name, **{slot: value for slot in slots})
    _el(char, "hh", "underline", type="NONE", shape="SOLID", color="#000000")
    _el(char, "hh", "strikeout", shape="NONE", color="#000000")
    _el(char, "hh", "outline", type="NONE")
    _el(char, "hh", "shadow", type="NONE", color="#B2B2B2", offsetX=10, offsetY=10)
    tabs = _el(refs, "hh", "tabProperties", itemCnt=1)
    _el(tabs, "hh", "tabPr", id=0, autoTabLeft=0, autoTabRight=0)
    paras = _el(refs, "hh", "paraProperties", itemCnt=1)
    para = _el(paras, "hh", "paraPr", id=0, tabPrIDRef=0, condense=0, fontLineHeight=0, snapToGrid=1, suppressLineNumbers=0, checked=0)
    _el(para, "hh", "align", horizontal="JUSTIFY", vertical="BASELINE")
    _el(para, "hh", "heading", type="NONE", idRef=0, level=0)
    _el(para, "hh", "breakSetting", breakLatinWord="KEEP_WORD", breakNonLatinWord="KEEP_WORD", widowOrphan=0, keepWithNext=0, keepLines=0, pageBreakBefore=0, lineWrap="BREAK")
    _el(para, "hh", "autoSpacing", eAsianEng=0, eAsianNum=0)
    margin = _el(para, "hh", "margin")
    for name in ("intent", "left", "right", "prev", "next"):
        _el(margin, "hc", name, value=0, unit="HWPUNIT")
    _el(para, "hh", "lineSpacing", type="PERCENT", value=160, unit="HWPUNIT")
    _el(para, "hh", "border", borderFillIDRef=1, offsetLeft=0, offsetRight=0, offsetTop=0, offsetBottom=0, connect=0, ignoreMargin=0)
    styles = _el(refs, "hh", "styles", itemCnt=1)
    _el(styles, "hh", "style", id=0, type="PARA", name="Normal", engName="Normal", paraPrIDRef=0, charPrIDRef=0, nextStyleIDRef=0, langID=1042, lockForm=0)
    return _xml(root)


def minimal_section() -> bytes:
    """Create a blank section with page and column properties on its first run."""
    root = ET.Element(qn("hs", "sec"))
    para = _el(root, "hp", "p", id=0, paraPrIDRef=0, styleIDRef=0, pageBreak=0, columnBreak=0, merged=0)
    run = _el(para, "hp", "run", charPrIDRef=0)
    sec = _el(run, "hp", "secPr", id="", textDirection="HORIZONTAL", spaceColumns=1134, tabStop=8000, tabStopVal=4000, tabStopUnit="HWPUNIT", outlineShapeIDRef=0, memoShapeIDRef=0, textVerticalWidthHead=0, masterPageCnt=0)
    _el(sec, "hp", "grid", lineGrid=0, charGrid=0, wonggojiFormat=0)
    _el(sec, "hp", "startNum", pageStartsOn="BOTH", page=0, pic=0, tbl=0, equation=0)
    _el(sec, "hp", "visibility", hideFirstHeader=0, hideFirstFooter=0, hideFirstMasterPage=0, border="SHOW_ALL", fill="SHOW_ALL", hideFirstPageNum=0, hideFirstEmptyLine=0, showLineNumber=0)
    _el(sec, "hp", "lineNumberShape", restartType=0, countBy=0, distance=0, startNumber=0)
    page = _el(sec, "hp", "pagePr", landscape="WIDELY", width=59528, height=84188, gutterType="LEFT_ONLY")
    _el(page, "hp", "margin", header=2834, footer=2834, gutter=0, left=5669, right=5669, top=4251, bottom=4251)
    for kind, place in (("footNotePr", "EACH_COLUMN"), ("endNotePr", "END_OF_DOCUMENT")):
        note = _el(sec, "hp", kind)
        _el(note, "hp", "autoNumFormat", type="DIGIT", userChar="", prefixChar="", suffixChar=")", supscript=0)
        _el(note, "hp", "noteLine", length=-1, type="SOLID", width="0.12 mm", color="#000000")
        _el(note, "hp", "noteSpacing", betweenNotes=283, belowLine=567, aboveLine=850)
        _el(note, "hp", "numbering", type="CONTINUOUS", newNum=1)
        _el(note, "hp", "placement", place=place, beneathText=0)
    for typ in ("BOTH", "EVEN", "ODD"):
        border = _el(sec, "hp", "pageBorderFill", type=typ, borderFillIDRef=1, textBorder="PAPER", headerInside=0, footerInside=0, fillArea="PAPER")
        _el(border, "hp", "offset", left=1417, right=1417, top=1417, bottom=1417)
    ctrl = _el(run, "hp", "ctrl")
    _el(ctrl, "hp", "colPr", id="", type="NEWSPAPER", layout="LEFT", colCount=1, sameSz=1, sameGap=0)
    _el(run, "hp", "t")
    return _xml(root)


def _package_hpf(section_count: int, resources: list[tuple[str, str, str, bytes]]) -> bytes:
    root = ET.Element(qn("opf", "package"), version="", id="", **{"unique-identifier": ""})
    metadata = _el(root, "opf", "metadata")
    _el(metadata, "opf", "title")
    _el(metadata, "opf", "language").text = "ko"
    manifest = _el(root, "opf", "manifest")
    _el(manifest, "opf", "item", id="header", href="Contents/header.xml", **{"media-type": "application/xml"})
    for i in range(section_count):
        _el(manifest, "opf", "item", id=f"section{i}", href=f"Contents/section{i}.xml", **{"media-type": "application/xml"})
    for item_id, href, media_type, _ in resources:
        _el(manifest, "opf", "item", id=item_id, href=quote(href, safe="/"), isEmbeded=1, **{"media-type": media_type})
    spine = _el(root, "opf", "spine")
    _el(spine, "opf", "itemref", idref="header")
    for i in range(section_count):
        _el(spine, "opf", "itemref", idref=f"section{i}")
    return _xml(root)


def _zip_entry(z: zipfile.ZipFile, name: str, data: bytes, compression: int = zipfile.ZIP_DEFLATED) -> None:
    info = zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0))
    info.compress_type = compression
    info.extra = b""
    z.writestr(info, data)


class HWPXPackage:
    """Own section and embedded resource registrations for a new package."""
    def __init__(self) -> None:
        self._sections: list[bytes] = [minimal_section()]
        self._resources: list[tuple[str, str, str, bytes]] = []
        self._parts: list[tuple[str, bytes]] = []

    def register_section(self, section: bytes | str | ET.Element, *, index: int | None = None) -> int:
        """Append a section or replace an existing section by zero-based index."""
        data = _xml(section) if isinstance(section, ET.Element) else section.encode("utf-8") if isinstance(section, str) else bytes(section)
        root = ET.fromstring(data)
        if root.tag != qn("hs", "sec") or root.find(qn("hp", "p")) is None:
            raise ValueError("section must have an hs:sec root and at least one hp:p")
        if index is None:
            self._sections.append(data)
            return len(self._sections) - 1
        if not isinstance(index, int) or index < 0 or index >= len(self._sections):
            raise IndexError("section index out of range")
        self._sections[index] = data
        return index

    def register_bindata(self, item_id: str, filename: str, media_type: str, data: bytes) -> str:
        """Register one embedded resource and return its root-relative ZIP path."""
        if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.-]*", item_id) or item_id == "header" or re.fullmatch(r"section\d+", item_id):
            raise ValueError("invalid or reserved manifest ID")
        if not filename or filename in (".", "..") or '/' in filename or '\\' in filename or PurePosixPath(filename).name != filename or any(ord(c) < 32 for c in filename):
            raise ValueError("filename must be a single safe path component")
        if not media_type or not re.fullmatch(r"[A-Za-z0-9!#$&^_.+-]+/[A-Za-z0-9!#$&^_.+-]+", media_type):
            raise ValueError("invalid media type")
        href = "BinData/" + filename
        if any(item_id == item[0] or href.casefold() == item[1].casefold() for item in self._resources):
            raise ValueError("duplicate resource ID or path")
        self._resources.append((item_id, href, media_type, bytes(data)))
        return href

    def register_part(self, name: str, data: bytes) -> str:
        """Add a ZIP entry that is not listed in ``content.hpf`` (e.g. ``Chart/chart1.xml``).

        Hancom stores OOXML charts this way: the section's ``hp:chart chartIDRef``
        names the ZIP path directly. Reserved package paths, sections, BinData
        and duplicate names (case ignored) are refused.
        """
        if not isinstance(name, str) or not re.fullmatch(r"[A-Za-z0-9_][A-Za-z0-9_.-]*(/[A-Za-z0-9_][A-Za-z0-9_.-]*)+", name):
            raise ValueError("part name must be a safe relative path with a folder")
        folded = name.casefold()
        if folded.startswith(("meta-inf/", "contents/", "bindata/")) or folded in ("mimetype", "version.xml"):
            raise ValueError("reserved part name: " + name)
        if any(folded == other.casefold() for other, _ in self._parts):
            raise ValueError("duplicate part name: " + name)
        self._parts.append((name, bytes(data)))
        return name

    def part_names(self) -> list[str]:
        """Names registered with ``register_part``, in order."""
        return [name for name, _ in self._parts]

    def to_bytes(self, *, header: bytes | None = None, application: str = "") -> bytes:
        version = ET.Element(qn("hv", "HCFVersion"), tagetApplication="WORDPROCESSOR", major="5", minor="1", micro="1", buildNumber="0", os="1", xmlVersion="1.5", application=application, appVersion="")
        container = ET.Element(qn("ocf", "container"))
        roots = _el(container, "ocf", "rootfiles")
        _el(roots, "ocf", "rootfile", **{"full-path": "Contents/content.hpf", "media-type": "application/hwpml-package+xml"})
        manifest = ET.Element(qn("odf", "manifest"))
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w") as z:
            _zip_entry(z, "mimetype", b"application/hwp+zip", zipfile.ZIP_STORED)
            _zip_entry(z, "version.xml", _xml(version), zipfile.ZIP_STORED)
            _zip_entry(z, "META-INF/container.xml", _xml(container))
            _zip_entry(z, "META-INF/manifest.xml", _xml(manifest))
            _zip_entry(z, "Contents/content.hpf", _package_hpf(len(self._sections), self._resources))
            _zip_entry(z, "Contents/header.xml", _header(len(self._sections)) if header is None else header)
            for i, section in enumerate(self._sections):
                _zip_entry(z, f"Contents/section{i}.xml", section)
            for _, href, _, data in self._resources:
                _zip_entry(z, href, data)
            for name, data in self._parts:
                _zip_entry(z, name, data)
        return out.getvalue()

    def publish(self, output_path: os.PathLike | str, *, verify: Callable[[Path], object] | None = None) -> Path:
        """Stage beside destination, optionally verify, then publish exclusively.

        Verification must return True or a mapping whose ``ok`` is True.
        An existing destination is never replaced, including in a concurrent race.
        """
        return publish_hwpx(self.to_bytes(), output_path, verify=verify)


def publish_hwpx(data: bytes, output_path: os.PathLike | str, *, verify: Callable[[Path], object] | None = None,
                 overwrite: bool = False, protected: tuple[Path, ...] = ()) -> Path:
    """Verify the staged bytes before atomically creating or replacing the target."""
    target = Path(output_path)
    if not target.parent.is_dir():
        raise FileNotFoundError(f"destination directory does not exist: {target.parent}")
    fd, temporary = tempfile.mkstemp(prefix=".hwpx-stage-", suffix=".hwpx", dir=target.parent)
    staged = Path(temporary)
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        if verify is not None:
            result = verify(staged)
            passed = result is True or (isinstance(result, dict) and result.get("ok") is True)
            if not passed:
                raise ValueError("staged HWPX verification failed")
        if any(same_path(source, target) for source in protected):
            raise ValueError("Output must differ from its inputs")
        if overwrite:
            os.replace(staged, target)
        else:
            publish_exclusive(staged, target)
        return target
    finally:
        staged.unlink(missing_ok=True)


def build_minimal_hwpx_bytes() -> bytes:
    return HWPXPackage().to_bytes()


def build_minimal_hwpx(output_path: os.PathLike | str) -> Path:
    return HWPXPackage().publish(output_path)

