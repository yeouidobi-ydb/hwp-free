"""Independent package, table-grid, accepted-text, media and PDF parity checks."""
from __future__ import annotations

from collections import Counter, defaultdict
from hashlib import sha256
import json
import os
from pathlib import Path
import posixpath
import re
import shutil
import subprocess
from zipfile import ZipFile

import pymupdf
from PIL import Image
from lxml import etree as E

if __package__:
    from .pua_map import PUA, hwpx_pua_font, is_pua, translate_pua
    from .hwpx_xml import NS, Source, attr, button_char_key, button_label, digest, first, local, num, q, xml, advance_revision_markers
    from .hwpx_charts import series_signature
    from .ai_pack import detect
else:
    from pua_map import PUA, hwpx_pua_font, is_pua, translate_pua
    from hwpx_xml import NS, Source, attr, button_char_key, button_label, digest, first, local, num, q, xml, advance_revision_markers
    from hwpx_charts import series_signature
    from ai_pack import detect


def require(test,message):
    if not test:raise ValueError(message)


def sha_text(s):
    return sha256(s.encode("utf8")).hexdigest()


def source_model(source):
    if __package__:
        from .hwpx_drawings import SHAPES
    else:
        from hwpx_drawings import SHAPES
    tables=[];images=[];charts=[];text=defaultdict(list);sizes=[];list_count=0
    with ZipFile(source) as z:
        pkg=Source(z)
        head=xml(z.read(pkg.header))
        charprs={p.get("id"):p for p in head.iterfind(".//{*}charPr")}
        faces={p.get("lang","").lower():{f.get("id"):f.get("face") for f in p}
               for p in head.iterfind(".//{*}fontface")}
        headed={p.get("id") for p in head.iterfind(".//{*}paraPr")
                if attr(first(p,"heading"),"type","NONE") in ("BULLET","NUMBER","OUTLINE")}
        borders={f.get("id"):f for f in head.iterfind(".//{*}borderFill")}
        symbols={"tab":"\t","fwSpace":" ","nbSpace":"\u00a0","hyphen":"-","lineBreak":"\n"}
        def visit(n,deleted,story,inside=False,char_key=None):
            nonlocal list_count
            t=local(n)
            if t=="run":char_key=n.get("charPrIDRef",char_key)
            if t=="switch":
                options=n.findall("{*}case")
                chosen=next((v for v in options if v.find("{*}chart") is not None),None)
                if chosen is None:chosen=first(n,"default")
                if chosen is None and options:chosen=options[0]
                if chosen is not None:visit(chosen,deleted,story,inside,char_key)
                return
            if t in ("header","footer","footNote","endNote"):
                story=t.lower();deleted=set()
            if t=="fieldBegin" and n.get("type")=="MEMO":story="comment";deleted=set()
            if t=="pageNum" and attr(n,"pos","BOTTOM_CENTER")!="NONE":
                target="header" if attr(n,"pos","BOTTOM_CENTER").startswith("TOP") else "footer"
                # The converter replaces an earlier page-number paragraph in
                # the same section and story, while retaining other story text.
                previous=page_fields.get(target)
                if previous is not None:
                    del text[target][previous:previous+2]
                page_fields[target]=len(text[target])
                text[target].extend([attr(n,"sideChar"), attr(n,"sideChar")])
            if t=="drawText":deleted=set()
            if deleted and (t=="tbl" or t in SHAPES):
                advance_revision_markers(n,deleted)
                return
            if t=="p":
                from .hwpx_xml import arrange_blocks
                numbered=n.get("paraPrIDRef") in headed
                list_count+=int(numbered)
                arrange_blocks(n,numbered)
            if t=="pagePr":
                wd=num(n,"width");ht=num(n,"height")
                if n.get("landscape")=="NARROWLY" and wd<ht:wd,ht=ht,wd
                sizes.append([round(wd/5),round(ht/5)])
            if t=="tbl":
                caption=first(n,"caption")
                if caption is not None and attr(caption,"side").upper()!="BOTTOM":
                    visit(caption,deleted,story,inside,char_key)
                cells=[]
                for row in n.findall("{*}tr"):
                    for tc in row.findall("{*}tc"):
                        a=first(tc,"cellAddr");sp=first(tc,"cellSpan")
                        cells.append((num(a,"rowAddr"),num(a,"colAddr"),num(sp,"rowSpan",1),num(sp,"colSpan",1)))
                tables.append((sum(local(a)=="tc" for a in n.iterancestors()),cells))
            if t=="pic":images.append(attr(first(n,"img"),"binaryItemIDRef"))
            if t=="ole" and pkg.lookup(n.get("binaryItemIDRef")):
                preview=n.find(".//{*}img")
                if preview is not None:
                    if pkg.lookup(preview.get("binaryItemIDRef")):images.append(preview.get("binaryItemIDRef"))
                else:
                    from .hwpx_ole_preview import extract_preview
                    from .hwpx_drawings import box
                    import struct
                    try:extract_preview(z.read(pkg.lookup(n.get("binaryItemIDRef"))),box(n)[0])
                    except (ValueError,OSError,struct.error):pass
                    else:images.append(n.get("binaryItemIDRef"))
            if t=="tc":
                fill=borders.get(n.get("borderFillIDRef"))
                img=fill.find(".//{*}imgBrush/{*}img") if fill is not None else None
                if img is not None and pkg.lookup(img.get("binaryItemIDRef")):images.append(img.get("binaryItemIDRef"))
            if t=="chart":charts.append(series_signature(z.read(pkg.lookup(n.get("chartIDRef")))))
            if t=="deleteBegin":deleted.add(attr(n,"Id",attr(n,"id")))
            if t=="deleteEnd":deleted.discard(attr(n,"Id",attr(n,"id")))
            if not deleted:
                if t in ("checkBtn","radioBtn"):
                    form_key=button_char_key(n,char_key)
                    text[story].append(translate_pua(button_label(n),hwpx_pua_font(charprs.get(form_key),faces)))
                    return
                if t in symbols:text[story].append(symbols[t])
                if (inside or t=="t") and n.text:text[story].append(translate_pua(n.text,hwpx_pua_font(charprs.get(char_key),faces)))
            content=list(n)
            if t=="tbl" and caption is not None:
                content.remove(caption)
                if attr(caption,"side").upper()=="BOTTOM":content.append(caption)
            for ch in content:
                visit(ch,deleted,story,inside or t=="t",char_key)
                if (inside or t=="t") and ch.tail and not deleted:text[story].append(translate_pua(ch.tail,hwpx_pua_font(charprs.get(char_key),faces)))
        for path in pkg.sections:
            page_fields={}
            visit(xml(z.read(path)),set(),"body")
    return tables,images,charts,{k:"".join(v) for k,v in text.items()},sizes,list_count


def geometry(t):
    rows=t.findall(q("w:tr"));out=[];active={}
    for i,row in enumerate(rows):
        start=row.find("w:trPr/w:gridBefore",NS)
        col=int(start.get(q("w:val"),0)) if start is not None else 0
        next_active={}
        for tc in row.findall(q("w:tc")):
            csp=tc.find("w:tcPr/w:gridSpan",NS);vm=tc.find("w:tcPr/w:vMerge",NS)
            width=int(csp.get(q("w:val"))) if csp is not None else 1
            if vm is not None and vm.get(q("w:val"),"continue")=="continue":
                require((col,width) in active,"Orphan vertical continuation")
                owner=active[col,width];owner[2]+=1
            else:
                owner=[i,col,1,width];out.append(owner)
            if vm is not None:next_active[col,width]=owner
            col+=width
        active=next_active
    return sum(a.tag==q("w:tbl") for a in t.iterancestors()),[tuple(c) for c in out]


def accepted_word_text(root):
    out=[]
    def walk(n):
        if n.tag in {q("w:del"),q("w:moveFrom"),q("w:pPr"),q("w:rPr"),q("m:oMath")}:return
        if n.tag==q("w:fldSimple") and n.get(q("w:instr"),"").strip()=="PAGE":return
        if n.tag==q("w:t"):out.append(n.text or "")
        elif n.tag==q("w:tab"):out.append("\t")
        elif n.tag==q("w:br") and n.get(q("w:type")) not in ("column","page"):out.append("\n")
        else:
            for c in n:walk(c)
    walk(root)
    return "".join(out)


def read_doc(path):
    with ZipFile(path) as z:
        require(z.testzip() is None,"ZIP CRC mismatch")
        names=set(z.namelist())
        for name in names:
            if not name.endswith(".rels"):continue
            folder=posixpath.dirname(posixpath.dirname(name))
            for r in xml(z.read(name)):
                if r.get("TargetMode")=="External":continue
                dest=posixpath.normpath(posixpath.join(folder,r.get("Target"))).lstrip("/")
                require(dest in names,f"Dangling relationship {name} -> {dest}")
        main=xml(z.read("word/document.xml"))
        texts={"body":accepted_word_text(main)}
        roots=[main];root_parts=["word/document.xml"]
        for name in sorted(names):
            m=re.fullmatch(r"word/(header|footer|footnotes|endnotes|comments)\d*\.xml",name)
            if m:
                root=xml(z.read(name));roots.append(root);root_parts.append(name)
                k=m[1].removesuffix("s")
                texts[k]=texts.get(k,"")+accepted_word_text(root)
        tables=[geometry(t) for root in roots for t in root.iter(q("w:tbl"))]
        imgs=sum(sum(1 for _ in root.iter(q("a:blip"),q("v:imagedata")))+sum(bool(f.get(q("r:id"))) for f in root.iter(q("v:fill"))) for root in roots)
        chartrefs=sum(len(list(root.iter(q("c:chart")))) for root in roots)
        chartpaths=sorted(n for n in names if re.fullmatch(r"word/charts/[^/]+\.xml",n))
        chart_hashes=[]
        for owner,root in zip(root_parts,roots):
            refs=list(root.iter(q("c:chart")))
            if not refs:continue
            relationships=posixpath.join(posixpath.dirname(owner),"_rels",posixpath.basename(owner)+".rels")
            targets={r.get("Id"):posixpath.normpath(posixpath.join(posixpath.dirname(owner),r.get("Target"))).lstrip("/")
                     for r in xml(z.read(relationships)) if r.get("TargetMode")!="External"}
            chart_hashes.extend(series_signature(z.read(targets[r.get(q("r:id"))])) for r in refs)
        sizes=[[int(e.get(q("w:w"))),int(e.get(q("w:h")))] for e in main.iter(q("w:pgSz"))]
        counts={"tables":len(tables),"nested_tables":sum(bool(d) for d,c in tables),
                "logical_cells":sum(len(c) for d,c in tables),"merged_regions":sum(rs*cs>1 for d,c in tables for _,_,rs,cs in c),
                "images":imgs,"charts":chartrefs,"chart_series":sum(len(list(xml(z.read(n)).iter(q("c:ser")))) for n in chartpaths),
                "chart_values":sum(len(list(xml(z.read(n)).iter(q("c:v")))) for n in chartpaths),
                "list_paragraphs":sum(len(root.findall(".//w:p/w:pPr/w:numPr",NS)) for root in roots),
                "groups":sum(len(list(main.iter(q(tag)))) for tag in ("wpg:wgp","wpg:grpSp")),
                "textboxes":len(list(main.iter(q("w:txbxContent")))),"sizes_twips":sizes}
        return counts,tables,texts,chart_hashes


def controls_match(source,docx):
    if __package__:
        from .hwpx_equations import equation
    else:
        from hwpx_equations import equation
    def math_tree(n):
        return n.tag,tuple(sorted(n.attrib.items())),n.text or "",tuple(math_tree(x) for x in n)
    expected=[];actual=[];src_pages=0;dst_pages=0
    source_notes = Counter()
    anchors = defaultdict(list)
    note_ids = defaultdict(list)
    with ZipFile(source) as z:
        pkg=Source(z)
        for path in pkg.sections:
            root=xml(z.read(path))
            for kind in ("footNote", "endNote"):
                source_notes[kind.lower()] += len(root.findall(".//{*}"+kind))
            for el in root.findall(".//{*}equation"):
                node=first(el,"script")
                parsed,_=equation(node.text or "" if node is not None else "")
                expected.append(math_tree(parsed))
            src_pages+=len({"header" if attr(n,"pos","BOTTOM_CENTER").startswith("TOP") else "footer"
                            for n in root.findall(".//{*}pageNum") if attr(n,"pos","BOTTOM_CENTER")!="NONE"})
            src_pages+=sum(el.get("numType")=="PAGE" for el in root.findall(".//{*}autoNum"))
    with ZipFile(docx) as z:
        for path in z.namelist():
            if not re.fullmatch(r"word/(document|(?:header|footer)\d+|footnotes|endnotes|comments)\.xml",path):continue
            root=xml(z.read(path))
            for kind in ("footnote", "endnote"):
                anchors[kind].extend(n.get(q("w:id")) for n in root.iter(q("w:"+kind+"Reference")))
                note_ids[kind].extend(n.get(q("w:id")) for n in root.iter(q("w:"+kind)) if n.get(q("w:type"),"normal")=="normal")
            actual.extend(math_tree(n) for n in root.iter(q("m:oMath")))
            dst_pages+=sum(n.get(q("w:instr"),"").strip().split()[:1]==["PAGE"] for n in root.iter(q("w:fldSimple")))
    notes = {k+"_references": len(anchors[k]) == source_notes[k] and Counter(anchors[k]) == Counter(note_ids[k]) for k in ("footnote","endnote")}
    return {"equation_structures":Counter(expected)==Counter(actual),"page_fields":src_pages==dst_pages, **notes}

def unmapped_pua(docx):
    """Report private-use characters in story text, list labels and style names."""
    found=[]
    labels={q("w:lvlText"),q("w:name")}
    val=q("w:val")
    with ZipFile(docx) as archive:
        for part in sorted(archive.namelist()):
            if not part.startswith("word/") or not part.endswith(".xml"):continue
            codes=Counter()
            for node in xml(archive.read(part)).iter():
                value=node.get(val,"") if node.tag in labels else node.text or ""
                codes.update(ord(c) for c in value if is_pua(ord(c)))
            found.extend({"part":part,"codepoint":f"U+{cp:04X}","count":count}
                         for cp,count in sorted(codes.items()))
    return found


def sdk_validation(docx):
    script = Path(__file__).resolve().with_name("sdk") / "validate.ps1"
    if os.name != "nt" or not shutil.which("powershell.exe"):
        return {"skipped": True, "reason": "Open XML SDK validation needs Windows PowerShell", "errors": None}
    if not (script.with_name("DocumentFormat.OpenXml.dll")).is_file():
        return {"skipped": True, "reason": "sdk/DocumentFormat.OpenXml.dll not installed (NuGet DocumentFormat.OpenXml 2.9.1)", "errors": None}
    proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy",
                           "Bypass", "-File", str(script), str(Path(docx).resolve())],
                          capture_output=True, timeout=600)
    if proc.returncode:
        raise RuntimeError("Open XML SDK failed: " + proc.stderr.decode("utf8", "replace")[-1500:])
    return json.loads(proc.stdout.decode("utf-8-sig"))


def _font_name(name):
    name=re.sub(r"^[A-Z]{6}\+", "", name or "")
    return "".join(ch for ch in name.casefold() if ch.isalnum())


_FONT_ALIASES=(
    ("HY헤드라인M", "HYHeadLine-Medium", "H2hdrM"),
    ("HY중고딕", "HYGothic-Medium", "H2gtrM"),
    ("HY견고딕", "HYGothic-Extra", "H2gtrE"),
    ("함초롬바탕", "HCR Batang", "HCRBatang"),
    ("함초롬돋움", "HCR Dotum", "HCRDotum"),
    ("맑은 고딕", "Malgun Gothic", "MalgunGothic"),
    ("굴림", "Gulim"), ("굴림체", "GulimChe"), ("돋움", "Dotum"),
    ("휴먼둥근헤드라인", "Headline R", "HeadlineR-HM"),
)
_FONT_CANONICAL={_font_name(alias):_font_name(group[0])
                 for group in _FONT_ALIASES for alias in group}


def _canonical_font(name):
    normalized=_font_name(name)
    return _FONT_CANONICAL.get(normalized, normalized)


def explicit_docx_fonts(docx):
    """Collect explicit run fonts only; style and script substitutions remain uncertain."""
    names=set()
    with ZipFile(docx) as z:
        if "word/document.xml" not in z.namelist():return names
        root=E.fromstring(z.read("word/document.xml"))
        ns={"w":"http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        for run in root.xpath(".//w:r[w:t]",namespaces=ns):
            for font in run.xpath("./w:rPr/w:rFonts",namespaces=ns):
                for attr_name in ("ascii","hAnsi","eastAsia","cs"):
                    value=font.get("{"+ns["w"]+"}"+attr_name)
                    if value:names.add(value)
    return names


def visual_sanity(pdf, model, expected_fonts=()):
    """Return advisory observations; text attribution and font substitutions are heuristic."""
    if __package__:
        from .aiview.sync_view import flatten
    else:
        from aiview.sync_view import flatten
    blocks=list(flatten(model.get("body",[]),True))
    expected_pages={page for b in blocks if b.get("kind")=="paragraph" and b.get("text","").strip()
                    for page in b.get("pages",[])}
    warnings=[]; observed_fonts=set()
    for page in pdf:
        page_no=page.number+1
        pix=page.get_pixmap(dpi=72,colorspace=pymupdf.csRGB,alpha=False)
        image=Image.frombytes("RGB",(pix.width,pix.height),pix.samples).convert("L")
        ink=image.point(lambda value: 255 if value < 245 else 0)
        ink_count=ink.histogram()[255]
        fraction=ink_count/(pix.width*pix.height) if pix.width and pix.height else 0
        if fraction < 0.00002 and (page_no in expected_pages or (len(pdf)>1 and page_no==len(pdf))):
            warnings.append({"code":"unexpected_blank_page","page":page_no,"ink_fraction":fraction,
                             "basis":"assigned_source_text" if page_no in expected_pages else "trailing_blank_page"})
        for edge,box in (("right",(max(0,pix.width-1),0,pix.width,pix.height)),
                         ("bottom",(0,max(0,pix.height-1),pix.width,pix.height))):
            count=ink.crop(box).histogram()[255]
            if count>=3:warnings.append({"code":"page_edge_ink","page":page_no,"edge":edge,"ink_pixels":count})
        for font in page.get_fonts():
            xref,extension,kind,base=font[:4]
            observed_fonts.add(base)
            if re.search(r"last.?resort|fallback|replacement|notdef",base,re.I):
                warnings.append({"code":"font_fallback_indicator","page":page_no,"font":base})
            if xref and kind != "Type3":
                try:embedded=bool(pdf.extract_font(xref)[-1])
                except (ValueError,RuntimeError):embedded=None
                if embedded is False:warnings.append({"code":"font_not_embedded","page":page_no,"font":base})
    normalized={_canonical_font(font) for font in observed_fonts}
    missing=sorted(name for name in expected_fonts if _canonical_font(name)
                   and _canonical_font(name) not in normalized)
    if missing and observed_fonts:
        warnings.append({"code":"possible_font_substitution","requested_fonts":missing,
                         "pdf_fonts":sorted(observed_fonts),
                         "basis":"Explicit DOCX run fonts absent from PDF font names; aliases and unused script fonts can cause false positives."})
    return warnings


def verify(path, source=None, *, source_path=None):
    if source_path is not None:
        if source is not None and Path(source) != Path(source_path):
            raise ValueError("Conflicting source paths")
        source = source_path
    path=Path(path)
    folder=path if path.is_dir() else None
    docx=folder/"source.docx" if folder else path
    counts,grid,texts,charts=read_doc(docx)
    checks={"package_crc":True,"internal_relationships":True,"merged_cell_continuations":True};issues=[]
    result={"ok":True,"docx":str(docx.resolve()),"counts":counts,"checks":checks,"issues":issues}
    result["unmapped_pua"]=unmapped_pua(docx)
    result["open_xml_sdk"] = sdk_validation(docx)
    if result["open_xml_sdk"].get("skipped"):
        result["skipped_checks"] = {"open_xml_schema": result["open_xml_sdk"]["reason"]}
    else:
        checks["open_xml_schema"] = result["open_xml_sdk"]["errors"] == 0
    if source:
        source=Path(source);kind=detect(source)
        # Native Word documents can intentionally use a symbol font's private
        # character map. Only HWP conversion promises Unicode normalization.
        if kind in ("hwpx","hwp5"):
            checks["no_unmapped_pua"]=not result["unmapped_pua"]
        if kind=="hwpx":
            if __package__:
                from .hwpx_image_checks import check_images
            else:
                from hwpx_image_checks import check_images
            checks.update(controls_match(source,docx))
            image_evidence=check_images(source,docx)
            checks["picture_content_crop_order"]=image_evidence["ok"]
            result["picture_parity"]=image_evidence
            grid_src,img,chart_src,src_text,sizes,lists=source_model(source)
            checks.update(cell_coordinates=grid_src==grid,picture_instances=len(img)==counts["images"],
                          chart_parts=chart_src==charts and len(chart_src)==counts["charts"],
                          list_paragraphs=lists==counts["list_paragraphs"],section_geometry=all(s in counts["sizes_twips"] for s in sizes))
            for k,s in src_text.items():
                # PAGE field caches/decorations are generated and verified separately.
                value=texts.get(k,"")
                checks["accepted_"+k+"_text"]=s==value
                if s!=value:
                    pos=next((i for i,(a,b) in enumerate(zip(s,value)) if a!=b),min(len(s),len(value)))
                    issues.append({"story":k,"first_difference":pos,"source":s[max(0,pos-12):pos+30],"docx":value[max(0,pos-12):pos+30],
                                   "source_chars":len(s),"docx_chars":len(value)})
            result["accepted_text_sha256"]={k:sha_text(v) for k,v in src_text.items()}
        elif kind=="hwp5":
            from .hwp5_parity import verify_source
            parity, result["source_records"] = verify_source(source, docx, counts, grid)
            checks.update(parity)
        else:
            rc,rg,rt,rh=read_doc(source)
            checks.update(source_document_bytes=digest(source)==digest(docx), cell_coordinates=rg==grid,accepted_text=rt==texts,chart_parts=rh==charts,images=rc["images"]==counts["images"])
    if folder:
        manifest=json.loads((folder/"manifest.json").read_text("utf8"))
        def member(name):
            item=(folder/name).resolve(strict=True)
            require(item.is_relative_to(folder.resolve()) and item.is_file(),f"Invalid pack member {name}")
            return item
        checks["artifact_hashes"]=all(digest(member(name))==val for name,val in manifest["files"].items())
        conversion=folder/"conversion_report.json"
        if conversion.is_file():
            report=json.loads(conversion.read_text("utf8"))
            checks["conversion_output_hash"]=report["output_sha256"]==digest(docx)
            if source and detect(source)!="docx":
                checks["original_source_hash"]=report["input_sha256"]==digest(source)
        evidence=manifest["renderer_evidence"]
        if "pid" in evidence:
            checks["private_word_pid"]=evidence["pid"] not in evidence["pids_before"]+evidence["pids_after"]
            before=set(evidence["pids_before"])
            after=set(evidence["pids_after"])
            checks["preexisting_word_pids"]=not (after-before)
            if before-after:result["concurrent_word_exits"]=sorted(before-after)
        model=json.loads((folder/"document.json").read_text("utf8"))
        with pymupdf.open(folder/"document.pdf") as pdf:
            result["visual_warnings"]=visual_sanity(pdf, model, explicit_docx_fonts(docx))
            checks["page_inventory"]=len(pdf)==len(manifest["pages"])==manifest["page_count"]
            png_ok=True;pdf_text_ok=len(model["pdf_pages"])==len(pdf)
            for page,item in zip(pdf,manifest["pages"]):
                source_text=page.get_text("dict",flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES)
                actual=[span["text"] for block in source_text["blocks"] for line in block.get("lines",[]) for span in line["spans"]]
                stored=[span["text"] for line in model["pdf_pages"][page.number]["pdf_lines"] for span in line["spans"]]
                pdf_text_ok=pdf_text_ok and actual==stored
                path=member(item["png"])
                if digest(path)!=item["png_sha256"]:png_ok=False;break
                with Image.open(path) as im:
                    pix=page.get_pixmap(dpi=manifest["dpi"],colorspace=pymupdf.csRGB,alpha=False)
                    if im.size!=(pix.width,pix.height) or im.convert("RGB").tobytes()!=pix.samples:png_ok=False;break
            checks["pdf_png_pixels"]=png_ok
            checks["pdf_page_text_spans"]=pdf_text_ok
        if __package__:
            from .aiview.sync_view import flatten
        else:
            from aiview.sync_view import flatten
        blocks=list(flatten(model["body"],True))
        for s in model["stories"].values():
            blocks.extend(flatten(s.get("blocks",[]),True))
            for entry in s.get("entries",[]):blocks.extend(flatten(entry["blocks"],True))
        from .aiview.page_index import unpack
        import sqlite3
        from contextlib import closing
        def valid_pages(value):
            return isinstance(value,list) and all(type(i) is int and 1<=i<=manifest["page_count"] for i in value)
        def page_lists(block):
            yield block.get("pages",[])
            if block["kind"]=="table":
                for row in block["rows"]:
                    yield row.get("pages",[])
                    for cell in row["cells"]:yield cell.get("pages",[])
        checks["block_page_bounds"]=all(valid_pages(v) for b in blocks for v in page_lists(b))
        by_id={b["id"]:b for b in blocks}
        indexed=set()
        consistent=True
        uri=member("read_index.sqlite").as_uri()+"?mode=ro&immutable=1"
        with closing(sqlite3.connect(uri,uri=True)) as db:
            for bid,summary,detail in db.execute("select id,summary,detail from blocks"):
                indexed.add(bid)
                b=by_id.get(bid)
                stored=unpack(detail)
                summary_pages=unpack(summary).get("pages",[])
                consistent=(consistent and b is not None and valid_pages(summary_pages)
                            and all(valid_pages(v) for v in page_lists(stored))
                            and b.get("pages",[])==summary_pages and stored==b)
        checks["block_page_index"]=consistent and indexed==set(by_id)
        inventory=Counter(b["kind"] for b in blocks)
        for kind,key in [("chart","charts"),("table","tables"),("image","images")]:checks["pack_"+key]=inventory[kind]==counts[key]
        def topology_signature(cells):
            return tuple(sorted(tuple(cell) for cell in cells))
        pack_tables = [b for b in blocks if b["kind"] == "table"]
        pack_grids = [topology_signature((ri, cell["col"], cell["rowspan"], cell["colspan"])
                                         for ri, row in enumerate(table["rows"]) for cell in row["cells"])
                      for table in pack_tables]
        checks["pack_logical_cell_coordinates"] = Counter(pack_grids) == Counter(topology_signature(cells) for _, cells in grid)
        word_pages = evidence.get("word_page_count")
        if word_pages is not None:
            checks["word_pdf_page_count"] = word_pages == manifest["page_count"] == evidence["pdf_page_count"]
        checks["pack_chart_series"]=sum(len(b["series"]) for b in blocks if b["kind"]=="chart")==counts["chart_series"]
        if __package__:
            from .aiview.verify_pack import check_chart_points
        else:
            from aiview.verify_pack import check_chart_points
        with ZipFile(docx) as z:
            result["verified_chart_points"]=check_chart_points(z,blocks)
        checks["pack_chart_caches"]=True
        result["pdf_pages"]=len(manifest["pages"])
    result["ok"]=all(checks.values())
    return result

