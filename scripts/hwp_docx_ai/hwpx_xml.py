"""Namespace-independent OWPML reading and Open Packaging Convention writing."""
from __future__ import annotations

import hashlib
import io
import os
import posixpath
import re
from pathlib import Path
from urllib.parse import unquote
from zipfile import ZIP_DEFLATED, ZipFile

from docx import Document
from lxml import etree as ET

if __package__:
    from .pua_map import translate_pua
else:
    from pua_map import translate_pua

BASE = "http://schemas.openxmlformats.org/"
REL = BASE + "officeDocument/2006/relationships"
PKG = BASE + "package/2006/relationships"
CT = BASE + "package/2006/content-types"
NS = {"w": BASE+"wordprocessingml/2006/main", "r": REL, "m": BASE+"officeDocument/2006/math",
      "a": BASE+"drawingml/2006/main", "wp": BASE+"drawingml/2006/wordprocessingDrawing",
      "pic": BASE+"drawingml/2006/picture", "c": BASE+"drawingml/2006/chart",
      "wps":"http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
      "wpg":"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
      "v":"urn:schemas-microsoft-com:vml", "o":"urn:schemas-microsoft-com:office:office",
      "xml":"http://www.w3.org/XML/1998/namespace"}
CONTENT = "application/vnd.openxmlformats-officedocument."
MAIN = "word/document.xml"


def q(tag):
    pre, local = tag.split(":")
    return "{%s}%s" % (NS[pre], local)


def local(e):
    return e.tag.rsplit("}", 1)[-1]


def elem(tag, **attrs):
    item = ET.Element(q(tag))
    for key, value in attrs.items():
        if value is not None:
            item.set(q(key) if ":" in key else key, str(value))
    return item


def add(parent, tag, **attrs):
    item = elem(tag, **attrs)
    parent.append(item)
    return item


def w(parent, tag, **attrs):
    return add(parent, "w:"+tag, **{"w:"+k:v for k,v in attrs.items()})


def set_page_break_before(pr, val="1"):
    """Insert or update w:pageBreakBefore in valid ECMA-376 CT_PPr sequence."""
    brk = pr.find(q("w:pageBreakBefore"))
    if brk is not None:
        brk.set(q("w:val"), str(val))
        return brk
    after = {q("w:pStyle"), q("w:keepNext"), q("w:keepLines")}
    pos = 0
    for i, child in enumerate(pr):
        if child.tag in after:
            pos = i + 1
        else:
            break
    brk = elem("w:pageBreakBefore", **{"w:val": str(val)})
    pr.insert(pos, brk)
    return brk


def single_page_form(table, ratio):
    """Whether a top-level table is a one-page form that Word may need to compact.

    A contents frame qualifies only as a long listing that fills the page.
    One- to four-row contents frames with few items keep their source height.
    """
    labels="".join("".join(table.itertext(q("w:t"))).split())
    if "목차" in labels[:60]:
        return (len(table.findall(q("w:tr")))>=10 or len(list(table.iter(q("w:p"))))>=14) and ratio>.88
    return ("동의서" in labels[:100]
            or "확약서" in labels[:100]
            or (ratio>=.92 and any(k in labels[:120] for k in ("연구개발계획서","신청서","계획서")))
            or any(word in labels[-140:] for word in ("(인)","(인감)","(서명)","귀하","(서명또는인)","날인")))


def hard_stop_after(node):
    """Whether only blank paragraphs separate node from a page break, a section end or the document end.

    Compacting a one-page form then cannot pull later content onto its page.
    """
    nxt=node.getnext()
    while nxt is not None:
        if nxt.tag==q("w:sectPr"):
            return True
        if nxt.tag!=q("w:p"):
            return False
        props=nxt.find(q("w:pPr"))
        if props is not None:
            brk=props.find(q("w:pageBreakBefore"))
            if brk is not None and brk.get(q("w:val"),"1") not in ("0","false"):
                return True
        if any(b.get(q("w:type"))=="page" for b in nxt.iter(q("w:br"))):
            return True
        if props is not None and props.find(q("w:sectPr")) is not None:
            return True
        if ("".join(nxt.itertext(q("w:t"))).strip() or nxt.find(".//"+q("w:drawing")) is not None
                or nxt.find(".//"+q("w:pict")) is not None or nxt.find(".//"+q("w:object")) is not None):
            return False
        nxt=nxt.getnext()
    return True


def fit_form_height(table, tight=False, *, preserve=()):
    # Saved cell heights already include padding. Retain growing rows and
    # glyph sizes while reserving room for Word's end-of-cell paragraph marks.
    h_factor = .82 if tight else .88
    line_factor = .84 if tight else .88
    line_floor = 185
    mar_factor = .45 if tight else .75
    for row in table.iter(q("w:tr")):
        if row in preserve:
            continue
        if any(a.get("behindDoc")=="1" and a.get("layoutInCell")=="1" for a in row.iter(q("wp:anchor"))):
            continue
        props=first(row,"trPr")
        height=first(props,"trHeight")
        if height is not None and height.get(q("w:hRule"))=="atLeast":
            value=int(height.get(q("w:val")))
            height.set(q("w:val"),str(max(1,round(value*h_factor))))
    for spacing in table.iter(q("w:spacing")):
        if spacing.getparent().tag!=q("w:pPr"):continue
        if spacing.get(q("w:lineRule"))=="auto":
            line=int(spacing.get(q("w:line"),"240"))
            if line>line_floor:spacing.set(q("w:line"),str(max(line_floor,round(line*line_factor))))
        for side in ("before","after"):
            value=spacing.get(q("w:"+side))
            if value:spacing.set(q("w:"+side),str(round(int(value)*.8)))
    for margins in table.iter(q("w:tcMar"),q("w:tblCellMar")):
        for side in margins:
            if side.tag in (q("w:top"),q("w:bottom")) and side.get(q("w:type"))=="dxa":
                side.set(q("w:w"),str(round(int(side.get(q("w:w")))*mar_factor)))


def table_frame(table):
    props = first(table, "tblPr")
    return tuple(attr(first(props, name), q("w:" + key)) for name, key in (("tblW", "w"), ("tblInd", "w"), ("jc", "val")))


def align_table_border(table, alignment):
    """Word's legacy layout uses the *left* padding of the first cell.

    With right alignment each row offsets independently. With left alignment
    the first row positions the whole grid. Keep the same text area in each
    affected cell, and let the physical table border be the anchor.
    """
    rows=table.findall("{*}tr")
    inherited=first(first(first(table,"tblPr"),"tblCellMar"),"left")
    for row in rows if alignment=="right" else rows[:1]:
        cell=first(row,"tc")
        if cell is not None:
            move_left_padding_to_paragraphs(cell,inherited)


def move_left_padding_to_paragraphs(cell,inherited):
    cp=first(cell,"tcPr")
    if cp is None or first(cp,"textDirection") is not None or any(local(x) not in ("tcPr","p") for x in cell):
        return
    margins=first(cp,"tcMar")
    edge=first(margins,"left")
    padding=num(edge if edge is not None else inherited,q("w:w"))
    if padding<=0:return
    if margins is None:
        margins=elem("w:tcMar")
        after=next((e for e in cp if local(e) in ("textDirection","tcFitText","vAlign","hideMark")),None)
        if after is None:cp.append(margins)
        else:after.addprevious(margins)
    if edge is None:
        edge=w(margins,"left",type="dxa")
        margins.insert(int(first(margins,"top") is not None),edge)
    edge.set(q("w:w"),"0")
    for p in cell.findall("{*}p"):
        pp=first(p,"pPr")
        if pp is None:
            pp=elem("w:pPr");p.insert(0,pp)
        ind=first(pp,"ind")
        if ind is None:
            ind=elem("w:ind")
            after=next((e for e in pp if local(e) in ("jc","rPr","sectPr")),None)
            if after is None:pp.append(ind)
            else:after.addprevious(ind)
        ind.set(q("w:left"),str(num(ind,q("w:left"))+padding))


def repeats_header(table):
    row = first(table, "tr")
    mark = first(first(row, "trPr"), "tblHeader")
    return mark is not None and mark.get(q("w:val"), "1") not in ("0", "false")


def separate_table(table):
    """Keep Word from merging two adjacent tables when the merge would lose layout.

    Word joins back-to-back tables into one grid. That clips a wider table to the
    narrower one's frame, and the second table's header row stops repeating on
    continuation pages. Other adjacent tables merge without loss, so they keep
    the source's direct adjacency.
    """
    previous = table.getprevious()
    if (previous is None or previous.tag != q("w:tbl")
            or table_frame(previous) == table_frame(table) and not repeats_header(table)):
        return
    para = elem("w:p")
    props = w(para, "pPr")
    w(props, "spacing", before=0, after=0, line=20, lineRule="exact")
    mark = w(props, "rPr")
    w(mark, "sz", val=2)
    w(mark, "szCs", val=2)
    table.addprevious(para)


def unique_style_names(root):
    used = set()
    for style in root.findall(q("w:style")):
        name = first(style, "name")
        if name is None:
            continue
        base = translate_pua(name.get(q("w:val"))).replace(",", "·")
        candidate = base
        suffix = 2
        while candidate.casefold() in used:
            candidate = f"{base} ({suffix})"
            suffix += 1
        name.set(q("w:val"), candidate)
        used.add(candidate.casefold())


def first(e, name):
    return e.find("{*}"+name) if e is not None else None


def attr(e, key, default=""):
    return e.get(key, default) if e is not None else default


def button_label(node):
    """Return the printable mark and caption in source order."""
    if node.get("printable", "1").lower() in ("0", "false"):
        return ""
    checked = node.get("value", "UNCHECKED").upper() in ("CHECKED", "1", "TRUE")
    marks = ("○", "◉") if local(node) == "radioBtn" else ("☐", "☑")
    caption = node.get("caption", "").strip()
    return marks[checked] + (" " + caption if caption else "")


def button_char_key(node, parent_key):
    style = first(node, "formCharPr")
    if attr(style, "followContext", "1") in ("0", "false"):
        return attr(style, "charPrIDRef", parent_key)
    return parent_key


def num(e, key, default=0):
    return round(float(attr(e, key, default)))


def signed_num(element, key, default=0):
    value=num(element,key,default)
    return value-2**32 if 2**31<=value<2**32 else value


def twips(value):
    return round(value / 5)


def selected(e):
    cases = e.findall("{*}case")
    for case in cases:
        if any(local(ch) == "chart" for ch in case):
            return case
    default = first(e, "default")
    return default if default is not None else cases[0] if cases else ()


def children(e):
    for ch in e:
        if local(ch) == "switch":
            yield from children(selected(ch))
        else:
            yield ch


def advance_revision_markers(node, deleted, inserted=None):
    """Advance ranges crossing an omitted object, excluding independent stories."""
    def walk(item):
        name=local(item)
        if name in ("drawText","header","footer","footNote","endNote") or (name=="fieldBegin" and item.get("type")=="MEMO"):
            return
        if name in ("deleteBegin","deleteEnd","insertBegin","insertEnd"):
            target=deleted if name.startswith("delete") else inserted
            token=attr(item,"Id",attr(item,"id"))
            if target is not None:
                if name.endswith("Begin"):
                    if isinstance(target,dict):target[token]=attr(item,"TcId")
                    else:target.add(token)
                elif isinstance(target,dict):target.pop(token,None)
                else:target.discard(token)
        for child in children(item):walk(child)
    for child in children(node):walk(child)


def xml(data):
    return ET.fromstring(data, parser=ET.XMLParser(resolve_entities=False, no_network=True, remove_comments=True, remove_pis=True))


def digest(path):
    with open(path, "rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


PROTECTED_HWPX = "Distribution-encrypted HWPX (hpf:distribution=1) cannot be converted without decryption"


def part_kind(archive, path):
    with archive.open(path) as stream:
        try:
            root = next(ET.iterparse(stream, events=("start",), resolve_entities=False))[1]
            return local(root)
        except ET.XMLSyntaxError as exc:
            # Binary header/section streams also occur in unflagged protected files.
            # Keep the original diagnostic when a plaintext XML part is malformed.
            with archive.open(path) as stream:
                lead = stream.read(256)
            binary = re.search(rb"[\x00-\x08\x0b\x0c\x0e-\x1f]", lead) or "\ufffd" in lead.decode("utf-8","replace")
            xml_prefix = lead.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff", b"\x00<")) or lead.lstrip().startswith(b"<")
            if re.fullmatch(r"(?:header|section\d+)\.xml", posixpath.basename(path), re.I) and binary and not xml_prefix:
                raise ValueError(PROTECTED_HWPX) from exc
            raise


class Source:
    def __init__(self, z):
        self.z = z
        self.paths = {n.casefold(): n for n in z.namelist()}
        package = xml(z.read(self.resolve("Contents/content.hpf")))
        if package.get("{http://www.hancom.co.kr/schema/2011/hpf}distribution") in ("1", "true"):
            raise ValueError(PROTECTED_HWPX)
        self.items = {n.get("id"): (n.get("href"),n.get("media-type", ""))
                      for n in first(package,"manifest") if local(n)=="item"}
        spine = first(package, "spine")
        self.sections = []
        self.header = None
        for ref in spine:
            key = ref.get("idref")
            path = self.lookup(key)
            if path is None:
                raise ValueError(f"Unresolved spine item {key}")
            if path.lower().endswith(".xml") and self.items[key][1] in ("application/xml","text/xml",""):
                # The header and scripts may also appear in the spine.
                kind = part_kind(z, path)
                if kind == "sec":
                    self.sections.append(path)
                elif kind == "head":
                    self.header = path
        if self.header is None:
            header = self.lookup("header") or self.resolve("Contents/header.xml")
            if header and part_kind(z,header) == "head":
                self.header = header
        if not self.sections or not self.header:
            raise ValueError("Package lacks a header or an ordered section spine")

    def resolve(self, href):
        for name in [unquote(href).replace("\\","/").lstrip("/"), "Contents/"+unquote(href).replace("\\","/")]:
            path = self.paths.get(posixpath.normpath(name).casefold())
            if path:
                return path
        return None

    def lookup(self, key):
        return self.resolve(self.items.get(key, (key or "", ""))[0])


class Package:
    def __init__(self):
        buf=io.BytesIO()
        Document().save(buf)
        with ZipFile(buf) as z:
            self.parts={n:z.read(n) for n in z.namelist()}
        self.trees={}
        self.rel_cache={}
        self.types=self.tree("[Content_Types].xml")

    def tree(self, path):
        if path not in self.trees:
            self.trees[path]=xml(self.parts[path])
        return self.trees[path]

    def part(self, path, data, content_type):
        if isinstance(data,ET._Element):
            self.trees[path]=data
        else:
            self.parts[path]=data
        ET.SubElement(self.types, "{%s}Override"%CT, PartName="/"+path, ContentType=content_type)

    def rel(self, owner, target, kind, external=False):
        key=owner,target,kind,external
        if key in self.rel_cache:
            return self.rel_cache[key]
        relpath=posixpath.join(posixpath.dirname(owner),"_rels",posixpath.basename(owner)+".rels")
        if relpath not in self.trees and relpath not in self.parts:
            self.trees[relpath]=ET.Element("{%s}Relationships"%PKG,nsmap={None:PKG})
        rels=self.tree(relpath)
        rid="hRel"+str(len(rels)+1)
        node=ET.SubElement(rels,"{%s}Relationship"%PKG,Id=rid,Type=REL+"/"+kind,
                           Target=target if external else posixpath.relpath(target,posixpath.dirname(owner)))
        if external:
            node.set("TargetMode","External")
        self.rel_cache[key]=rid
        return rid

    def save(self, path):
        with ZipFile(path,"w",ZIP_DEFLATED,compresslevel=4) as z:
            for name in self.parts.keys() | self.trees.keys():
                data=ET.tostring(self.trees[name],encoding="UTF-8",xml_declaration=True,standalone=True) if name in self.trees else self.parts[name]
                z.writestr(name,data)

def arrange_blocks(paragraph,numbered):
    """Place floating blocks after host content, keeping inline objects in reading order."""
    # Moving an object past a revision boundary changes whether it is deleted.
    if any(local(n) in ("deleteBegin", "deleteEnd", "insertBegin", "insertEnd") for n in paragraph.iter()):
        return
    ordered=[]
    def walk(node):
        for child in children(node):
            kind=local(child)
            if kind in ("run","ctrl","case","default"):walk(child)
            else:ordered.append(child)
    walk(paragraph)
    if not numbered and not any(local(n)=="t" and "".join(n.itertext()).strip() for n in ordered):
        return
    pending=[]
    def flush(before=None):
        for node in pending:
            if before is None:
                paragraph.append(node)
            else:
                before.addprevious(node)
        pending.clear()
    for node in ordered:
        pos=first(node,"pos")
        if pos is None:continue
        if attr(pos,"treatAsChar")=="0":
            pending.append(node)
        else:flush(node)
    flush()


