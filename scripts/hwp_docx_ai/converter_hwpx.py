"""Convert a manifest-ordered HWPX into an editable Word document."""
from __future__ import annotations

from collections import Counter
from functools import lru_cache
from itertools import groupby
import unicodedata
from copy import deepcopy
from dataclasses import dataclass, field
from datetime import datetime
import os
from pathlib import Path
import re
import tempfile
from zipfile import ZipFile

if __package__:
    from . import row_height_bindings
    from .resource_guard import guarded_conversion, current_budget, checkpoint
else:
    import row_height_bindings
    from resource_guard import guarded_conversion, current_budget, checkpoint

if __package__:
    from .hwpx_xml import button_char_key, button_label, unique_style_names, fit_form_height, hard_stop_after, set_page_break_before, advance_revision_markers
    from .hyperlinks import command_target,external_uri
    from .ai_pack import publish
    from .hwpx_xml import CONTENT, MAIN, Package, Source, add, attr, children, digest, elem, first, local, num, q, selected, twips, w, xml, arrange_blocks
    from .font_metrics import contextual_groups
    from .hwp5_ooxml import fit_line,numeric_line,unicode_list_labels,line_runs
    from .pua_map import PUA, hwpx_pua_font, legacy_symbol_font, pua_spans, translate_pua
    from .hwpx_styles import Styles, BORDER, color as hwpx_color
    from .hwpx_tables import table, fit_attachment_page
    from .hwpx_drawings import SHAPES, box, drawing, reserve_inline_picture_left, signed
else:
    from hwpx_xml import button_char_key, button_label, unique_style_names, fit_form_height, hard_stop_after, set_page_break_before, advance_revision_markers
    from hyperlinks import command_target,external_uri
    from ai_pack import publish
    from hwpx_xml import CONTENT, MAIN, Package, Source, add, attr, children, digest, elem, first, local, num, q, selected, twips, w, xml, arrange_blocks
    from font_metrics import contextual_groups
    from hwp5_ooxml import fit_line,numeric_line,unicode_list_labels,line_runs
    from pua_map import PUA, hwpx_pua_font, legacy_symbol_font, pua_spans, translate_pua
    from hwpx_styles import Styles, BORDER, color as hwpx_color
    from hwpx_tables import table, fit_attachment_page
    from hwpx_drawings import SHAPES, box, drawing, reserve_inline_picture_left, signed

VERSION="1.0"
FIELDS=("sections paragraphs tables nested_tables logical_cells merged_Regions numbered_paragraphs "
        "bullet_paragraphs images_emitted images_missing_in_source ole_objects ole_previews_emitted "
        "shapes_or_textboxes equations charts footnotes endnotes headers footers hyperlinks "
        "multi_column_switches page_numbers group_containers draw_texts corrected_cell_directions vector_resources_rasterized "
        "deleted_tables_dropped deleted_shapes_dropped").split()
SPECIAL={"fwSpace":" ","nbSpace":"\u00a0","tab":"\t","lineBreak":"\n","hyphen":"-"}


def final_empty_paragraph(p):
    allowed={"p","run","t","linesegarray","lineseg"}
    return (local(p)=="p" and p.get("pageBreak","0")=="0" and p.get("columnBreak","0")=="0"
            and all(local(n) in allowed for n in p.iter())
            and all(not (n.text or "") for n in p.iter() if local(n)=="t"))


def same_parity_story(root, kind):
    """Conservatively identify identical odd/even stories in one section."""
    controls=root.findall("./{*}p/{*}run/{*}ctrl/{*}"+kind)
    odd=[first(node,"subList") for node in controls if attr(node,"applyPageType")=="ODD_PAGE"]
    even=[first(node,"subList") for node in controls if attr(node,"applyPageType")=="EVEN_PAGE"]
    if len(odd)!=1 or len(even)!=1 or odd[0] is None or even[0] is None:return False
    def structure(node):
        # Paragraph identifiers are package-local identities, not content.
        attrs=tuple(sorted((k,v) for k,v in node.attrib.items() if not (local(node)=="p" and k=="id")))
        return node.tag,attrs,node.text,node.tail,tuple(structure(child) for child in node)
    return structure(odd[0])==structure(even[0])


def final_table_tail(root):
    """Return only the table host and trailing candidate paragraphs, if any."""
    count=len(root)
    end=count
    while end and final_empty_paragraph(root[end-1]):end-=1
    if count-end<2 or not end or local(root[end-1])!="p":return ()
    if len(root[end-1].findall(".//{*}tbl"))!=1:return ()
    return tuple(root[end-1:])


@lru_cache(maxsize=8192)
def script_of(c):
    n=ord(c)
    if 0xac00<=n<=0xd7ff or 0x1100<=n<=0x11ff or 0x3130<=n<=0x318f:return "hangul"
    if 0x3400<=n<=0x9fff or 0xf900<=n<=0xfaff or 0x20000<=n<=0x323af:return "hanja"
    if 0x3040<=n<=0x30ff or 0x31f0<=n<=0x31ff or 0xff66<=n<=0xff9f:return "japanese"
    if 0xe000<=n<=0xf8ff or n>=0xf0000:return "user"
    if n<256 or "LATIN" in unicodedata.name(c,""):return "latin"
    return "symbol" if unicodedata.category(c)[0] in "SP" else "other"


@dataclass
class Story:
    deleted:dict=field(default_factory=dict)
    inserted:dict=field(default_factory=dict)
    fields:dict=field(default_factory=dict)
    mark:str|None=None
    in_textbox:bool=False

    def nested(self):
        return Story(in_textbox=True)


class Engine:
    def __init__(self,source,accepted,roundtrip_anchors=False,*,legacy_page_origin=False,
                 legacy_underline_color=False,legacy_form_position=False,legacy_form_pagination=False,
                 legacy_split_links=False,legacy_inline_rotation=False,fallback_line_metrics=False,
                 legacy_inline_cell_padding=False):
        self.legacy_layout=False
        self.layout_changed=False
        self.page_records=[]
        self.legacy_inline_rotation=legacy_inline_rotation
        self.inline_rotation_changed=False
        self.legacy_inline_cell_padding=legacy_inline_cell_padding
        self.inline_cell_padding_changed=False
        self.legacy_split_links=legacy_split_links
        self.grouped_hyperlinks=False
        self.legacy_form_pagination=legacy_form_pagination
        self.form_pagination_changed=False
        self.legacy_underline_color=legacy_underline_color
        self.legacy_form_position=legacy_form_position
        self.legacy_page_origin=legacy_page_origin
        self.has_page_origin=False
        self.src=source
        self.roundtrip_anchors=roundtrip_anchors
        self.anchor_candidates=[]
        self.thread_fields=[]
        self.anchor_paths={}
        self.accept=accepted
        self.pkg=Package()
        compat = self.pkg.tree("word/settings.xml").find(q("w:compat"))
        compat.insert(0, elem("w:doNotExpandShiftReturn"))
        self.body=self.pkg.tree(MAIN).find(q("w:body"))
        for ch in list(self.body):self.body.remove(ch)
        self.stats=dict.fromkeys(FIELDS,0)
        self.subst={};self.issues=[];self.issue_seen=set()
        self.media={};self.drawing_id=0;self.owner=MAIN
        self.form_candidates=[];self.form_titles=[]
        self.location="header";self.section=None;self.header_parts={}
        head=xml(source.z.read(source.header))
        version=source.resolve("version.xml")
        self.version=xml(source.z.read(version)).attrib if version else {}
        # Comparing paired records showed a margin-bit bug in this exact producer
        # signature. Native Windows HWPX and genuinely vertical cells are independent.
        self.derivative=(self.version.get("appVersion")=="12.30.0.6313 MAC64LEDarwin_24.6.0" and
                         not any(head.iterfind(".//{*}bullets/{*}bullet")) and
                         any(x.get("shape")=="CONTINUOUS" for x in head.iterfind(".//{*}strikeout")))
        strike_shapes=Counter(el.get("shape") for el in head.iterfind(".//{*}strikeout"))
        self.default_3d=(strike_shapes["3D"]>0.95*sum(strike_shapes.values()) and strike_shapes["3D"]>100)
        self.styles=Styles(self,head,fallback_line_metrics=fallback_line_metrics)
        self.char_refs={};self.rendered_styles={}
        self.style_fonts={}
        self.revision_id=0
        self.text_width=self.available=42520
        self.text_height=70000
        self.page_width,self.page_height=59528,84189
        self.margin_left=self.margin_top=0
        self.cell_left=0
        self.style_by_id={}
        self.final_body_records=None
        self.final_body_record_targets=set()

    def notice(self,code,detail,severity="info"):
        issue=(code,detail,self.location)
        if issue not in self.issue_seen:
            self.issues.append(dict(severity=severity,code=code,detail=detail,location=self.location))
            self.issue_seen.add(issue)

    def run_style(self,r,key,script,mark):
        cache=key,script
        sid=self.char_refs.get(cache)
        if sid is None:
            from lxml.etree import tostring
            props=self.styles.run(key,script)
            refs=first(self.styles.maps["charPr"].get(key),"fontRef")
            originals={lang:faces.get(attr(refs,lang)) for lang,faces in self.styles.faces.items()}
            originals={k:v for k,v in originals.items() if v}
            signature=tostring(props)
            # Two unavailable faces can produce identical visible Word styles.
            # Preserve legacy style numbering in protected template projections.
            if not self.roundtrip_anchors:
                signature=(signature,tuple(sorted(originals.items())))
            sid=self.rendered_styles.get(signature)
            if sid is None:
                sid="HRun"+str(len(self.rendered_styles)+1)
                self.rendered_styles[signature]=sid
                style=w(self.styles.style_root,"style",type="character",styleId=sid)
                w(style,"name",val=sid)
                style.append(deepcopy(props))
                self.style_by_id[sid]=props
            fonts=first(props,"rFonts")
            baseline=fonts.get(q("w:eastAsia")) if fonts is not None else None
            if baseline and originals:
                previous=self.style_fonts.setdefault(sid,(baseline,originals))[1]
                # A shared legacy style cannot identify a conflicting source slot.
                for lang in list(previous):
                    if previous[lang]!=originals.get(lang):
                        del previous[lang]
            self.char_refs[cache]=sid
        rp=w(r,"rPr");w(rp,"rStyle",val=sid)
        if mark:w(rp,"shd",val="clear",fill=mark.lstrip("#"))

    def blocks(self,source,parent,story,depth=0):
        checkpoint()
        prompt=None
        prev_bottom_end=False
        toc_props=[]
        for el in children(source):
            if local(el)=="p":
                lines=el.findall("{*}linesegarray/{*}lineseg") if parent is self.body else []
                start=len(parent)
                track=parent is self.body and el in self.final_body_record_targets
                clear_story=not (story.fields or story.deleted or story.inserted or story.mark) if track else False
                self.paragraph(el,parent,story,depth)
                if parent is self.body and len(self.src.sections)==1 and not self.legacy_layout:
                    self.page_records.append((el, parent[start:]))
                if (lines and not self.legacy_form_pagination and len(parent)>start
                        and parent[-1].tag==q("w:tbl") and len(self.src.sections)==1):
                    if fit_attachment_page(el,parent[-1],self.text_height):
                        self.form_pagination_changed=True
                if self.roundtrip_anchors and el in self.anchor_paths:
                    emitted = parent[start:]
                    if len(emitted)==1 and emitted[0].tag==q("w:p"):
                        self.anchor_candidates.append((self.anchor_part,self.anchor_paths[el],el,emitted[0]))
                if track:
                    self.final_body_records[el]=(parent[start:],clear_story and not (story.fields or story.deleted or story.inserted or story.mark))
                if parent is self.body and lines and len(parent)>start:
                    y0=num(lines[0],"vertpos")
                    y_end=num(lines[-1],"vertpos")+num(lines[-1],"vertsize")
                    emitted_first=parent[start]
                    first_txt="".join(emitted_first.itertext(q("w:t"))).strip()
                    norm_txt="".join(first_txt.split())
                    if y0==0 and start>0 and emitted_first.tag==q("w:p"):
                        fp=first(emitted_first,"pPr")
                        if fp is not None:
                            self.form_titles.append(fp)
                            if prev_bottom_end and re.match(r"^[\[<\(]?(?:붙임|별지|별첨|서식|양식)\s*\d*",first_txt):
                                set_page_break_before(fp)
                    elif y0==0 and start>0 and emitted_first.tag==q("w:tbl"):
                        self.form_titles.append(emitted_first)
                    # Keep consecutive single-page text TOC entries together on one page.
                    if el.get("pageBreak")=="1" or y0==0 and toc_props:
                        toc_props=[]
                    if norm_txt=="목차":
                        toc_props=[first(p_el,"pPr") for p_el in parent[start:] if p_el.tag==q("w:p") and first(p_el,"pPr") is not None]
                    elif toc_props:
                        if emitted_first.tag==q("w:p") and (not first_txt or (len(first_txt)<=80 and re.match(r"^(?:[Ⅰ-ⅫIVX]+|\d+|[가-하])[.\s)]",first_txt))):
                            fp=first(emitted_first,"pPr")
                            if fp is not None:toc_props.append(fp)
                        else:
                            if len(toc_props)>=3:
                                for tp in toc_props[:-1]:
                                    keep=first(tp,"keepNext")
                                    if keep is None:tp.insert(int(first(tp,"pStyle") is not None),elem("w:keepNext"))
                                    else:keep.set(q("w:val"),"1")
                            toc_props=[]
                    prev_bottom_end=bool(y_end>.82*self.text_height and (first_txt.endswith("끝.") or emitted_first.tag==q("w:tbl")))
                # Word binds keep-with-next to the table's first row. A top-of-page
                # prompt travels only with a table that leaves room on the page and
                # starts with a header-sized row; a tall first row (a picture frame or
                # a whole form) would strand the prompt or one spilled row.
                source_table=el.find(".//{*}tbl")
                cells=source_table.findall("{*}tr[1]/{*}tc") if source_table is not None else []
                first_row=([num(first(tc,"cellSz"),"height") for tc in cells if num(first(tc,"cellSpan"),"rowSpan",1)==1]
                           or [num(first(tc,"cellSz"),"height") for tc in cells])
                if (prompt is not None and lines and el.get("pageBreak")!="1"
                        and num(lines[0],"vertpos")>0 and len(parent)>start and parent[start].tag==q("w:tbl")
                        and source_table is not None and num(first(source_table,"sz"),"height")<=.75*self.text_height
                        and max(first_row,default=0)<=.1*self.text_height):
                    keep=first(prompt,"keepNext")
                    if keep is None:prompt.insert(int(first(prompt,"pStyle") is not None),elem("w:keepNext"))
                    else:keep.set(q("w:val"),"1")
                prompt=None
                if len(lines)==1 and num(lines[0],"vertpos")==0 and len(parent)==start+1 and parent[-1].tag==q("w:p"):
                    label="".join(parent[-1].itertext(q("w:t"))).strip()
                    if 0<len(label)<=110:prompt=first(parent[-1],"pPr")
            elif local(el) in ("subList","caption"):
                self.blocks(el,parent,story,depth)
        if len(toc_props)>=3:
            for tp in toc_props[:-1]:
                keep=first(tp,"keepNext")
                if keep is None:tp.insert(int(first(tp,"pStyle") is not None),elem("w:keepNext"))
                else:keep.set(q("w:val"),"1")

    def fit_forms(self):
        """Compact one-page forms whose following content starts on a new page.

        The next page begins after a page break, the section end, or a form
        title that the source lays out at the top of the next page. Compaction
        then cannot pull later content onto the form's page.
        """
        titles=set(self.form_titles)
        for t,tight in self.form_candidates:
            title=t.getnext()
            while (title is not None and title.tag==q("w:p") and first(title,"pPr") not in titles
                   and not "".join(title.itertext(q("w:t"))).strip() and title.find(".//"+q("w:drawing")) is None):
                title=title.getnext()
            if title is not None and title.tag==q("w:p") and first(title,"pPr") in titles:
                set_page_break_before(first(title,"pPr"))
                fit_form_height(t,tight=tight,preserve=self.word_minima)
            elif title is not None and title.tag==q("w:tbl") and title in titles:
                spacer=elem("w:p")
                spp=w(spacer,"pPr")
                w(spp,"pageBreakBefore")
                w(spp,"spacing",before=0,after=0,line=1,lineRule="exact")
                w(w(spp,"rPr"),"sz",val=2)
                title.addprevious(spacer)
                fit_form_height(t,tight=tight,preserve=self.word_minima)
            elif hard_stop_after(t):
                fit_form_height(t,tight=tight,preserve=self.word_minima)
        self.form_candidates=[];self.form_titles=[]

    def paragraph(self,el,parent,story,depth):
        self.stats["paragraphs"]+=1
        base,heading=self.styles.para(el.get("paraPrIDRef"))
        if heading:
            kind,reason=heading
            self.stats["bullet_paragraphs" if kind=="BULLET" else "numbered_paragraphs"]+=1
            if reason:self.notice(reason,f"Paragraph {self.stats['paragraphs']} uses fallback for paraPr {el.get('paraPrIDRef')}")
        arrange_blocks(el,bool(heading))
        runs=el.findall("{*}run")
        key0=next((r.get("charPrIDRef") for r in runs if r.find("{*}t") is not None),runs[0].get("charPrIDRef") if runs else None)
        text_keys=[r.get("charPrIDRef") for r in runs
                   if any("".join(t.itertext()) for t in r.findall("{*}t"))]
        current=None;emitted=False
        # A table and the next page's form title can occupy two layout lines
        # of the same source paragraph, both at the top of their own pages.
        layout=el.findall("{*}linesegarray/{*}lineseg")
        # Printed forms sometimes position a line of fields with literal
        # half-em blanks. Preserve their advances when Word substitutes a font.
        padded_line=(parent.tag==q("w:tc") and len(layout)==1 and
                     "".join(el.itertext()).startswith("  "))
        title_after_table=(parent is self.body and len(layout)>=2 and num(layout[-1],"vertpos")==0
                           and num(layout[-2],"vertsize")>.8*self.text_height)
        def p():
            nonlocal current,emitted
            if current is None:
                current=w(parent,"p");pr=deepcopy(base);current.append(pr)
                self.styles.calibrate(pr,el.get("paraPrIDRef"),key0,text_keys,el.get("styleIDRef"))
                if parent.tag==q("w:tc") and not heading:
                    ind=first(pr,"ind")
                    if ind is not None and int(ind.get(q("w:left"),0))>.75*self.available/5:
                        # Wide source hanging indents can put every continuation past the cell border.
                        ind.set(q("w:left"),"0")
                        ind.set(q("w:hanging"),"0")
                        ind.attrib.pop(q("w:firstLine"),None)
                if el.get("styleIDRef") in self.styles.maps["style"]:
                    pr.insert(0,elem("w:pStyle",**{"w:val":self.styles.paragraph_style(el.get("styleIDRef"),bool(heading) and not emitted)}))
                if emitted:
                    numbering=pr.find(q("w:numPr"))
                    if numbering is not None:pr.remove(numbering)
                    if title_after_table:
                        # Starts a new page only after a compacted one-page form (fit_forms).
                        self.form_titles.append(pr)
                elif el.get("pageBreak")=="1":
                    set_page_break_before(pr)
                emitted=True
            return current

        last_link=None
        def target():
            nonlocal last_link
            dst=p()
            for field_type,data in story.fields.values():
                if field_type=="hyperlink":
                    # Each fieldBegin creates its own data dict, even for the
                    # same URL. Only reuse the immediate paragraph child so
                    # range markers and other intervening objects stay put.
                    if (not self.legacy_split_links and last_link is not None
                            and last_link[0] is data and len(dst) and dst[-1] is last_link[1]):
                        dst=last_link[1]
                        self.grouped_hyperlinks=True
                    else:
                        dst=add(dst,"w:hyperlink",**data)
                        last_link=(data,dst)
            if not self.accept and (story.deleted or story.inserted):
                self.revision_id+=1
                dst=w(dst,"del" if story.deleted else "ins",id=self.revision_id,author="HWPX")
            return dst

        def text(value,key,field_blank=False):
            if not value or (self.accept and story.deleted):return
            char=self.styles.maps["charPr"].get(key)
            if padded_line and not field_blank and attr(char,"useFontSpace")=="0" and "  " in value:
                for piece in re.split("( {2,})",value):
                    text(piece,key,field_blank=piece.startswith("  "))
                return
            face=hwpx_pua_font(char,self.styles.faces)
            for fragment,changed in pua_spans(value,face):
                for script,letters in contextual_groups(fragment,script_of,"latin"):
                    val="".join(letters)
                    r=w(target(),"r");self.run_style(r,key,script,story.mark)
                    if changed and legacy_symbol_font(face):
                        rp=first(r,"rPr")
                        rp.insert(1,elem("w:rFonts",**{"w:"+slot:"Segoe UI Symbol" for slot in ("ascii","hAnsi","eastAsia","cs")}))
                    inherited=self.styles.run(key,script)
                    if field_blank:
                        point_twips=num(first(inherited,"sz"),q("w:val"))*10
                        ratio=num(first(inherited,"w"),q("w:val"),100)
                        width=round(len(val)*point_twips*ratio/200)
                        w(first(r,"rPr"),"fitText",val=max(1,min(width,31680)))
                    sp=first(inherited,"spacing")
                    if re.search(r"[\d,.]",val) and sp is not None and int(sp.get(q("w:val")))<-8:
                        rp=first(r,"rPr")
                        rp.insert(1,elem("w:spacing",**{"w:val":"-8"}))
                    for token in re.split("([\t\n])",val):
                        if token=="\t":w(r,"tab")
                        elif token=="\n":w(r,"br")
                        elif token:w(r,"delText" if story.deleted else "t").text=token
                    for n in r:
                        if n.tag in (q("w:t"),q("w:delText")) and n.text!=n.text.strip():
                            n.set(q("xml:space"),"preserve")

        def visit(node,key=None,mixed=False):
            nonlocal current,emitted
            name=local(node)
            if name in ("deleteBegin","deleteEnd","insertBegin","insertEnd"):
                coll=story.deleted if name.startswith("delete") else story.inserted
                token=attr(node,"Id",attr(node,"id"))
                if name.endswith("Begin"):coll[token]=attr(node,"TcId")
                else:coll.pop(token,None)
                text(node.text,key)
                return
            if name in ("markpenBegin","markpenEnd"):
                story.mark=node.get("color") if name=="markpenBegin" else None
                text(node.text,key)
            elif name in SPECIAL:
                text(SPECIAL[name],key)
                text(node.text,key)
            elif name in ("checkBtn","radioBtn"):
                label=button_label(node)
                if label and not (self.accept and story.deleted):
                    face_key=button_char_key(node,key)
                    r=w(target(),"r")
                    self.run_style(r,face_key,"symbol",story.mark)
                    rp=first(r,"rPr")
                    rf=w(rp,"rFonts",**dict.fromkeys(("ascii","hAnsi","eastAsia","cs"),"Segoe UI Symbol"))
                    rp.insert(1,rf)
                    w(r,"delText" if story.deleted else "t").text=label[0]
                    text(label[1:],face_key)
            elif name=="switch":
                branch=selected(node)
                if hasattr(branch,"tag"):visit(branch,key,mixed)
            elif name in ("run","t","ctrl","titleMark","default","case") or mixed:
                if name=="run":key=node.get("charPrIDRef",key)
                content=mixed or name=="t"
                if content or (node.text and node.text.strip()):text(node.text,key)
                for ch in node:
                    visit(ch,key,content)
                    if content or (ch.tail and ch.tail.strip()):text(ch.tail,key)
            elif name=="tbl":
                if self.accept and story.deleted:
                    self.stats["deleted_tables_dropped"]=self.stats.get("deleted_tables_dropped",0)+1
                    self.notice("deleted_table_dropped",f"Deleted table {node.get('id','')} omitted")
                    update_skipped_revisions(node)
                    return
                if not emitted and (heading or el.get("pageBreak")=="1"):p()
                cap=first(node,"caption")
                bottom=cap is not None and attr(cap,"side").upper()=="BOTTOM"
                if cap is not None and not bottom:self.blocks(cap,parent,story,depth)
                where=self.location
                self.location=f"{where}/tbl[{node.get('id',self.stats['tables']+1)}]"
                try:table(self,node,parent,story,depth,base)
                finally:self.location=where
                if bottom:self.blocks(cap,parent,story,depth)
                emitted=True;current=None
            elif name in SHAPES:
                if self.accept and story.deleted:
                    self.stats["deleted_shapes_dropped"]=self.stats.get("deleted_shapes_dropped",0)+1
                    self.notice("deleted_shape_dropped",f"Deleted {name} {node.get('id','')} omitted")
                    update_skipped_revisions(node)
                    return
                cap=first(node,"caption")
                if cap is not None and attr(cap,"side")!="BOTTOM":self.blocks(cap,parent,story,depth)
                separate=node.getparent() is el and emitted
                destination=w(parent,"p") if separate else p()
                drawing(self,node,destination,story,depth)
                if cap is not None and attr(cap,"side")=="BOTTOM":
                    current=None;self.blocks(cap,parent,story,depth)
            elif name=="secPr":self.page_setup(node)
            elif name=="colPr":self.columns(node,parent)
            elif name in ("header","footer"):
                apply={"EVEN_PAGE":"even","ODD_PAGE":"default"}.get(attr(node,"applyPageType"),"default")
                if apply=="even" or attr(node,"applyPageType")=="ODD_PAGE":
                    settings=self.pkg.tree("word/settings.xml")
                    if settings.find(q("w:evenAndOddHeaders")) is None:
                        # The default settings template has later schema entries;
                        # appending here makes the resulting DOCX invalid.
                        successor=first(settings,"characterSpacingControl")
                        settings.insert(settings.index(successor) if successor is not None else 0,elem("w:evenAndOddHeaders"))
                part,root=self.header(name,apply)
                self.story_part(node,part,root,depth)
            elif name=="pageNum":self.page_number(node)
            elif name in ("footNote","endNote"):
                kind=name.lower();self.stats[kind+"s"]+=1;index=self.stats[kind+"s"]
                root,part=self.collection(kind+"s")
                note=w(root,kind,id=index);self.story_part(node,part,note,0)
                prefix=note.find(q("w:p"))
                if prefix is None:prefix=w(note,"p")
                r=elem("w:r");w(r,kind+"Ref");prefix.insert(int(first(prefix,"pPr") is not None),r)
                w(w(p(),"r"),kind+"Reference",id=index)
            elif name=="equation":
                if __package__:
                    from .hwpx_equations import equation
                else:
                    from hwpx_equations import equation
                script=first(node,"script")
                parsed,problem=equation((script.text or "") if script is not None else "")
                p().append(parsed)
                if problem:self.notice("unsupported_equation_token" if problem.startswith("Unsupported Hancom construct ") else "equation_literal_fallback",problem,"warning")
                self.stats["equations"]+=1
            elif name=="fieldBegin":
                fields={ch.get("name"):ch.text for ch in node.iterfind("./{*}parameters/*")}
                typ=node.get("type");keyid=attr(node,"id")
                previous = story.fields.get(keyid)
                if previous and previous[0] == "comment":
                    self._orphan_memo_as_point(previous[1])
                    story.fields.pop(keyid)
                if typ=="HYPERLINK":
                    url=command_target(fields["Command"]) if fields.get("Command") else fields.get("URL") or ""
                    if url:
                        if url.startswith("#"):
                            data={"w:anchor":url[1:]}
                        else:
                            uri=external_uri(url)
                            if uri is None:
                                self.notice("malformed_hyperlink_skipped","Invalid external hyperlink target","warning")
                                return
                            data={"r:id":self.pkg.rel(self.owner,uri,"hyperlink",True)}
                        story.fields[keyid]=("hyperlink",data);self.stats["hyperlinks"]+=1
                elif typ=="MEMO":
                    root,part=self.collection("comments");idx=len(root)
                    author = fields.get("Author", "HWPX") or ""
                    comment = w(root, "comment", id=idx, author=author)
                    created = fields.get("CreateDateTime")
                    if created:
                        try:
                            timestamp = datetime.fromisoformat(created)
                        except ValueError:
                            self.notice("memo_date_not_applied", "Memo timestamp cannot be represented in Word", "warning")
                        else:
                            # Keep Word timestamps exactly. Hancom may use a
                            # space instead of the OOXML date/time separator.
                            ooxml_timestamp = re.fullmatch(
                                r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}"
                                r"(?:\.[0-9]+)?(?:Z|[+-][0-9]{2}:[0-9]{2})?", created)
                            comment.set(q("w:date"), created if ooxml_timestamp else timestamp.isoformat())
                    self.story_part(node,part,comment,0)
                    self.thread_fields.append((keyid, comment, node.get("metaTag", "")))
                    start = w(p(), "commentRangeStart", id=idx)
                    story.fields[keyid] = ("comment", (idx, start))
                else:story.fields[keyid]=(typ,None)
            elif name=="fieldEnd":
                field=story.fields.pop(attr(node,"beginIDRef"),None)
                if field and field[0]=="comment":
                    idx, _ = field[1]
                    w(p(), "commentRangeEnd", id=idx)
                    w(w(p(), "r"), "commentReference", id=idx)
            elif name=="autoNum" and attr(node,"numType") in ("PAGE", "TOTAL_PAGE"):
                code = "PAGE" if attr(node,"numType") == "PAGE" else "NUMPAGES"
                w(p(),"fldSimple",instr=f" {code} ");self.stats["page_numbers"]+=1
        def update_skipped_revisions(node):
            # A range can end inside an omitted object; retain marker state for
            # the following content without converting that object's payload.
            advance_revision_markers(node,story.deleted,story.inserted)

        if el.get("columnBreak")=="1":w(w(p(),"r"),"br",type="column")
        for node in children(el):
            if local(node)!="linesegarray":visit(node)
        if not emitted:p()
        if current is not None:
            runs=el.findall("{*}run")
            if runs:
                mark_props=deepcopy(self.styles.run(runs[-1].get("charPrIDRef"),"hangul"))
                first(current,"pPr").append(mark_props)
            if depth and parent.tag==q("w:tc"):
                if (not self.legacy_inline_cell_padding and first(first(parent, "tcPr"), "textDirection") is None
                        and reserve_inline_picture_left(current, self.available)):
                    self.inline_cell_padding_changed=True
                pr=first(current,"pPr")
                spacing=first(pr,"spacing")
                if spacing is not None and spacing.get(q("w:lineRule"))=="exact":
                    spacing.set(q("w:lineRule"),"atLeast")
                anchors=current.findall("./{*}r/{*}drawing/{*}anchor")
                if (anchors and not any(current.itertext(q("w:t"))) and
                    len(current.findall(".//{*}blip"))>1 and current.find(".//{*}inline") is None):
                    # The pictures share one otherwise empty anchor paragraph.
                    # Square wrapping would push that same paragraph and its cell
                    # below the first picture even with allowOverlap enabled.
                    # Exception: two space-taking pictures that the source does not let
                    # overlap keep their wrapping, so Word arranges them side by side
                    # instead of hiding one under the other.
                    solid=[]
                    for obj in el.iter(*("{*}"+name for name in SHAPES)):
                        o_pos=first(obj,"pos")
                        if (o_pos is None or o_pos.get("treatAsChar")!="0" or o_pos.get("allowOverlap")=="1" or
                                obj.get("textWrap") in ("IN_FRONT_OF_TEXT","BEHIND_TEXT") or
                                next(p for p in obj.iterancestors() if local(p)=="p") is not el):
                            continue
                        x0,y0=signed(num(o_pos,"horzOffset")),signed(num(o_pos,"vertOffset"))
                        o_width,o_height=box(obj)
                        solid.append((x0,y0,x0+o_width,y0+o_height))
                    apart=any(a[0]<b[2] and b[0]<a[2] and a[1]<b[3] and b[1]<a[3]
                              for i,a in enumerate(solid) for b in solid[i+1:])
                    for anchor in () if apart else anchors:
                        anchor.set("allowOverlap","1")
                        for wrap in list(anchor):
                            if local(wrap) in ("wrapSquare","wrapTopAndBottom","wrapTight","wrapThrough"):
                                anchor.replace(wrap,elem("wp:wrapNone"))
                    # A gallery or grouped picture can sit in a 2.82pt source frame.
                    # Reserve its actual height so paragraph-relative pictures paginate
                    # with each other when Word moves their anchor near the paper edge.
                    cell=next((p for p in el.iterancestors() if local(p)=="tc"),None)
                    nominal=num(first(cell,"cellSz"),"height") if cell is not None else 0
                    ends=[]
                    for anchor in anchors:
                        pos=first(anchor,"positionV")
                        if pos is None or pos.get("relativeFrom")!="paragraph":continue
                        offset=first(pos,"posOffset")
                        extent=first(anchor,"extent")
                        if extent is not None:
                            ends.append(int(extent.get("cy","0"))+int(offset.text if offset is not None else 0))
                    required=max(ends,default=0)
                    if required>127*(nominal+400) and spacing is not None:
                        spacing.set(q("w:lineRule"),"atLeast")
                        spacing.set(q("w:line"),str(min(31680,(required+634)//635)))
                segments=el.findall("{*}linesegarray/{*}lineseg")
                groups=[[]]
                for run in line_runs(current):
                    if first(run,"br") is not None:groups.append([])
                    elif first(run,"t") is not None:groups[-1].append(run)
                if len(groups)==len(segments) or len(groups)==1 and numeric_line(current):
                    def inherited(rp):
                        style=first(rp,"rStyle")
                        return self.style_by_id.get(attr(style,q("w:val")),rp)
                    for i,group in enumerate(groups):
                        length=num(segments[i],"horzsize") if len(groups)==len(segments) else self.available
                        if length>0 and group:fit_line(current,min(self.available,length),inherited,group)

    def collection(self,name):
        path=f"word/{name}.xml"
        if path not in self.pkg.trees:
            root=elem("w:"+name)
            self.pkg.part(path,root,CONTENT+"wordprocessingml."+name+"+xml")
            self.pkg.rel(MAIN,path,name)
            if name in ("footnotes","endnotes"):
                for i,typ in [(-1,"separator"),(0,"continuationSeparator")]:
                    w(w(w(w(root,name[:-1],id=i,type=typ),"p"),"r"),typ)
        return self.pkg.tree(path),path

    def header(self,kind,apply="default"):
        key=kind,apply
        if key not in self.header_parts:
            self.stats[kind+"s"]+=1
            path=f"word/{kind}{self.stats[kind+'s']}.xml";root=elem("w:"+("hdr" if kind=="header" else "ftr"))
            self.pkg.part(path,root,CONTENT+"wordprocessingml."+kind+"+xml")
            rid=self.pkg.rel(MAIN,path,kind)
            self.section.insert(0,elem("w:"+kind+"Reference",**{"w:type":apply,"r:id":rid}))
            self.header_parts[key]=(path,root)
        return self.header_parts[key]

    def _orphan_memo_as_point(self, data):
        idx, start = data
        end = elem("w:commentRangeEnd", **{"w:id": str(idx)})
        start.addnext(end)
        reference = elem("w:r")
        w(reference, "commentReference", id=idx)
        end.addnext(reference)
        self.notice("memo_range_not_closed", "Memo %s kept at its start because the range end is missing" % idx, "warning")

    def _close_story_memos(self, story):
        for kind, data in story.fields.values():
            if kind == "comment":
                self._orphan_memo_as_point(data)

    def story_part(self,src,path,parent,depth):
        previous=self.owner
        self.owner=path
        try:
            story = Story()
            self.blocks(src, parent, story, depth)
            self._close_story_memos(story)
        finally:self.owner=previous

    def page_number(self,node):
        pos=attr(node,"pos","BOTTOM_CENTER")
        if pos=="NONE":return
        kind="header" if pos.startswith("TOP") else "footer"
        _,parent=self.header(kind)
        previous=self.page_fields.get(parent)
        if previous is not None:
            parent.remove(previous)
        p=w(parent,"p")
        self.page_fields[parent]=p
        w(w(p,"pPr"),"jc",val="right" if "RIGHT" in pos else "left" if "LEFT" in pos else "center")
        side=attr(node,"sideChar")
        if side:w(w(p,"r"),"t").text=side
        field=w(p,"fldSimple",instr=" PAGE ");w(w(field,"r"),"t").text="1"
        if side:w(w(p,"r"),"t").text=side
        self.stats["page_numbers"]+=1

    def page_setup(self,src):
        page=first(src,"pagePr")
        if page is None:return
        visibility=first(src,"visibility")
        if visibility is not None:
            hidden={kind:attr(visibility,"hideFirst"+kind.capitalize(),"0") in ("1","true") for kind in ("header","footer")}
            if any(hidden.values()):
                w(self.section,"titlePg")
                for kind in ("header","footer"):
                    if hidden[kind]:
                        _,root=self.header(kind,"first")
                        w(root,"p")
                    else:
                        # The regular story is selected after its controls have
                        # been processed, at the end of the section.
                        self._first_unhidden.add(kind)
        width=num(page,"width");height=num(page,"height")
        if attr(page,"landscape")=="NARROWLY" and width<height:width,height=height,width
        w(self.section,"pgSz",w=twips(width),h=twips(height),orient="landscape" if width>height else "portrait")
        margin=first(page,"margin")
        w(self.section,"pgMar",top=twips(num(margin,"top")+num(margin,"header")),bottom=twips(num(margin,"bottom")+num(margin,"footer")),
          header=twips(num(margin,"top")),footer=twips(num(margin,"bottom")),left=twips(num(margin,"left")),right=twips(num(margin,"right")),gutter=twips(num(margin,"gutter")))
        self.page_width,self.page_height=width,height
        self.margin_left=num(margin,"left")+num(margin,"gutter")
        self.margin_top=num(margin,"top")+num(margin,"header")
        self.cell_left=self.margin_left
        self.text_width=width-self.margin_left-num(margin,"right")
        self.available=self.text_width
        self.text_height=height-self.margin_top-num(margin,"bottom")-num(margin,"footer")
        for pbf in src.findall("{*}pageBorderFill"):
            bf=self.styles.maps["borderFill"].get(pbf.get("borderFillIDRef"))
            if bf is None:continue
            sides=[("top","topBorder"),("left","leftBorder"),("bottom","bottomBorder"),("right","rightBorder")]
            if not any(attr(first(bf,s),"type","NONE")!="NONE" for _,s in sides):continue
            old_bdr=self.section.find(q("w:pgBorders"))
            if old_bdr is not None:self.section.remove(old_bdr)
            pgb=w(self.section,"pgBorders",offsetFrom="page" if attr(pbf,"textBorder")=="PAPER" else "text")
            off=first(pbf,"offset")
            for dst,src_side in sides:
                bnode=first(bf,src_side)
                if bnode is None or attr(bnode,"type","NONE")=="NONE":continue
                w(pgb,dst,val=BORDER.get(bnode.get("type"),"single"),
                  sz=max(2,min(96,round(float(bnode.get("width","0.1").split()[0])*72/25.4*8))),
                  space=max(0,min(31,round(num(off,dst)/100))),
                  color=hwpx_color(bnode.get("color")) or "auto")
            if attr(pbf,"type")=="BOTH":break
        start=num(first(src,"startNum"),"page")
        if start:w(self.section,"pgNumType",start=start)

    def columns(self,src,parent):
        count=max(1,num(src,"colCount",1))
        prev=self.section.find(q("w:cols"))
        if prev is not None:
            if prev.get(q("w:num"))==str(count) and prev.get(q("w:space"))==str(twips(num(src,"sameGap"))):return
            if parent is self.body:
                self.section_break(continuous=True)
            self.section.remove(self.section.find(q("w:cols")))
        c=w(self.section,"cols",num=count,space=twips(num(src,"sameGap")),equalWidth=attr(src,"sameSz","1"))
        for col in src.findall("{*}colSz"):w(c,"col",w=twips(num(col,"width")),space=twips(num(col,"gap")))
        if parent is self.body:
            col=first(src,"colSz")
            self.available=(num(col,"width") if col is not None and num(col,"width")>0 else
                            max(1,(self.text_width-(count-1)*num(src,"sameGap"))//count))
        if count>1:self.stats["multi_column_switches"]+=1

    def section_break(self,continuous=False):
        if not len(self.body) or self.body[-1].tag!=q("w:p"):p=w(self.body,"p")
        else:p=self.body[-1]
        pr=first(p,"pPr")
        if pr is None:
            pr=elem("w:pPr");p.insert(0,pr)
        pr.append(deepcopy(self.section))
        if continuous:
            old=first(self.section,"type")
            if old is None:self.section.insert(0,elem("w:type",**{"w:val":"continuous"}))
            else:old.set(q("w:val"),"continuous")

    def compact_final_table_blanks(self, root):
        """Compact only final empty paragraphs proven to follow a table on its page."""
        paras=list(root)
        if not paras or any(local(p)!="p" for p in paras):return
        end=len(paras)
        while end and final_empty_paragraph(paras[end-1]):end-=1
        if len(paras)-end<2 or not end:return
        host=paras[end-1]
        if len(host.findall(".//{*}tbl"))!=1:return
        cols=first(self.section,"cols")
        if cols is not None and num(cols,q("w:num"),1)!=1:return
        def line(p):
            lines=p.findall("{*}linesegarray/{*}lineseg")
            if len(lines)!=1:return None
            try:
                y=int(lines[0].get("vertpos")); size=int(lines[0].get("vertsize")); gap=int(lines[0].get("spacing"))
            except (ValueError,TypeError):return None
            return (y,size,gap) if y>=0 and size>0 and gap>=0 else None
        anchor=line(host)
        host_record=self.final_body_records.get(host)
        if not anchor or not host_record or not host_record[0] or host_record[0][-1].tag!=q("w:tbl"):return
        previous=anchor[0]+anchor[1]+anchor[2]
        out=[]
        for p in paras[end:]:
            placement=line(p)
            record=self.final_body_records.get(p)
            if not placement or placement[0]!=previous or placement[0]+placement[1]>self.text_height or not record or not record[1] or len(record[0])!=1:return
            previous=placement[0]+placement[1]+placement[2]
            target=record[0][0]
            if target.tag!=q("w:p"):return
            props=first(target,"pPr")
            if props is None or first(props,"sectPr") is not None or first(props,"numPr") is not None:return
            br=first(props,"pageBreakBefore")
            if br is not None and attr(br,q("w:val"),"1") not in ("0","false","off"):return
            for source_key in (p.get("paraPrIDRef"), attr(self.styles.maps["style"].get(p.get("styleIDRef")),"paraPrIDRef")):
                source_props,heading=self.styles.para(source_key)
                br=first(source_props,"pageBreakBefore")
                if heading or br is not None and attr(br,q("w:val"),"1") not in ("0","false","off"):return
            if any(local(n) not in ("p","pPr","r","rPr","t") for n in target if local(n)!="pPr"):return
            if any(local(n) not in ("rPr","t") or local(n)=="t" and (n.text or "") for r in target.findall(q("w:r")) for n in r):return
            out.append(target)
        body=list(self.body)
        if len(body)<len(out)+1 or body[-len(out)-1] is not host_record[0][-1] or body[-len(out):]!=out:return
        for p in out:
            props=first(p,"pPr")
            spacing=first(props,"spacing")
            if spacing is None:spacing=w(props,"spacing")
            for key,value in (("before","0"),("after","0"),("line","20"),("lineRule","exact")):
                spacing.set(q("w:"+key),value)
            rpr=first(props,"rPr")
            if rpr is None:rpr=w(props,"rPr")
            for size_name in ("sz","szCs"):
                size=first(rpr,size_name)
                if size is None:
                    size=elem("w:"+size_name)
                    later={"highlight","u","effect","bdr","shd","fitText","vertAlign","rtl","cs","em","lang","eastAsianLayout","specVanish","oMath"}
                    index=next((i for i,n in enumerate(rpr) if local(n) in later),len(rpr))
                    rpr.insert(index,size)
                size.set(q("w:val"),"2")

    def convert(self):
        previous_headers={}
        minima=row_height_bindings.read(self.src.z)
        for index,path in enumerate(self.src.sections):
            checkpoint()
            if self.section is not None:self.section_break()
            self.stats["sections"]+=1
            self.location=path;self.section=elem("w:sectPr");self.header_parts={};self.page_fields={};self._first_unhidden=set()
            data=self.src.z.read(path)
            root=xml(data)
            self.source_minima=row_height_bindings.resolve(minima,path,data,root)
            self.word_minima=set()
            if self.roundtrip_anchors:
                self.anchor_part=path
                self.anchor_paths={node: root.getroottree().getelementpath(node) for node in root.iter("{http://www.hancom.co.kr/hwpml/2011/paragraph}p")}
            tail=final_table_tail(root) if index==len(self.src.sections)-1 else ()
            self.final_body_record_targets=set(tail)
            self.final_body_records={} if tail else None
            story = Story()
            self.blocks(root, self.body, story)
            self._close_story_memos(story)
            for kind in self._first_unhidden:
                ref=next((n for n in self.section.findall(q("w:"+kind+"Reference")) if n.get(q("w:type"))=="default"),None)
                if ref is None:ref=previous_headers.get((kind,"default"))
                even_ref=next((n for n in self.section.findall(q("w:"+kind+"Reference")) if n.get(q("w:type"))=="even"),None)
                if even_ref is None:even_ref=previous_headers.get((kind,"even"))
                if even_ref is not None and (ref is None or ref.get(q("r:id")) != even_ref.get(q("r:id"))) and not same_parity_story(root,kind):
                    page_type=first(self.section,"pgNumType")
                    start=attr(page_type,q("w:start")) if page_type is not None else ""
                    if not start or not start.isdigit() or int(start) < 1:
                        raise ValueError("Cannot resolve first-page header/footer parity across sections")
                    if int(start) % 2 == 0:ref=even_ref
                if ref is None:
                    _,empty=self.header(kind,"first");w(empty,"p")
                else:
                    copy=deepcopy(ref);copy.set(q("w:type"),"first");self.section.insert(0,copy)
            for kind in ("header","footer"):
                for typ in ("default","even"):
                    ref=next((n for n in self.section.findall(q("w:"+kind+"Reference")) if n.get(q("w:type"))==typ),None)
                    if ref is not None:previous_headers[kind,typ]=deepcopy(ref)
            self.fit_forms()
            if __package__:
                from .hwpx_form_layout import fit_pages
            else:
                from hwpx_form_layout import fit_pages
            fit_pages(self)
            if self.final_body_records is not None:self.compact_final_table_blanks(root)
        if self.thread_fields or "META-INF/hwp-free-comment-threads-v1.json" in self.src.z.namelist():
            if __package__:
                from .comment_threads import restore
            else:
                from comment_threads import restore
            restore(self)
        unicode_list_labels(self.styles.numbering)
        unique_style_names(self.styles.style_root)
        self.body.append(self.section)
        order="headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid".split()
        for sec in self.body.iter(q("w:sectPr")):
            sec[:]=sorted(sec,key=lambda el:order.index(local(el)))


@guarded_conversion
def convert_to_docx(input_path: str | os.PathLike, output_path: str | os.PathLike, *,
                    accept_revisions: bool=True, strict: bool=False, roundtrip_anchors: bool=False,
                    recalculate_sum=False, preserve_linked_textboxes=False) -> dict:
    if preserve_linked_textboxes and roundtrip_anchors:
        raise ValueError("--preserve-linked-textboxes is incompatible with --roundtrip-anchors")
    src=Path(input_path).resolve(strict=True);dest=Path(output_path).resolve()
    if dest.exists():raise FileExistsError(dest)
    dest.parent.mkdir(parents=True,exist_ok=True)
    with ZipFile(src) as z:
        budget=current_budget()
        budget.zip_directory(z)
        budget.xml_parts(z)
        source=Source(z)
        eng=Engine(source,accept_revisions,roundtrip_anchors)
        eng.convert()
        if preserve_linked_textboxes:
            if __package__:
                from .linked_textboxes import restore_boxes
            else:
                from linked_textboxes import restore_boxes
            restore_boxes(eng)
        if __package__:
            from .source_fonts import add_to_package
        else:
            from source_fonts import add_to_package
        add_to_package(eng)
        if roundtrip_anchors:
            if __package__:
                from .hwpx_roundtrip import embed_anchors
            else:
                from hwpx_roundtrip import embed_anchors
            embed_anchors(eng, digest(src))
        if recalculate_sum:
            if __package__:
                from .word_sum_bindings import restore as restore_sums
            else:
                from word_sum_bindings import restore as restore_sums
            restore_sums(eng)
        if strict and any(v["severity"] in ("warning","error") for v in eng.issues):
            raise ValueError(f"Strict conversion rejected issues: {eng.issues[-1]}")
        fd,tmp=tempfile.mkstemp(dir=dest.parent,suffix=".docx");os.close(fd)
        try:
            eng.pkg.save(tmp)
            sha=digest(tmp)
            checkpoint()
            publish(tmp, dest, False)
        finally:Path(tmp).unlink(missing_ok=True)
    return {"format":"hwpx","input_path":str(src),"input_sha256":digest(src),"output_path":str(dest),
            "output_sha256":sha,"version":VERSION,"stats":eng.stats,"font_substitutions":eng.subst,"issues":eng.issues}

