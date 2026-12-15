"""HWP 5.x → DOCX."""
from __future__ import annotations

import hashlib
import os
import re
import tempfile
from itertools import groupby
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.opc.part import XmlPart
from docx.opc.packuri import PackURI

if __package__:
    from .resource_guard import guarded_conversion, reject_hwpml, checkpoint
else:
    from resource_guard import guarded_conversion, reject_hwpml, checkpoint

if __package__:
    from .docx_source import follows_floating_table, is_table_clearance
    from .pua_map import PUA, translate_control
    from .hwpx_xml import unique_style_names,fit_form_height,hard_stop_after
    from .hyperlinks import command_target,external_uri
    from .ai_pack import publish
    from . import hwp5_records as hw
    from .hwp5_eq_omml import equation
    from .hwp5_ooxml import line_runs,numeric_line,unicode_list_labels,Format,Lists,NUMFORMAT,REL,CTYPE,add,el,field,fit_line,fit_literal_leader,literal,q,list_geometry,advance as marker_advance,text_em,win_span,language
    from .hwp5_shapes import shape
    from .hwp5_tables import first_row_height,keep_row_with_next,list_groups,name_field,table
else:
    from docx_source import follows_floating_table, is_table_clearance
    from pua_map import PUA, translate_control
    from hwpx_xml import unique_style_names,fit_form_height,hard_stop_after
    from hyperlinks import command_target,external_uri
    from ai_pack import publish
    import hwp5_records as hw
    from hwp5_eq_omml import equation
    from hwp5_ooxml import line_runs,numeric_line,unicode_list_labels,Format,Lists,NUMFORMAT,REL,CTYPE,add,el,field,fit_line,fit_literal_leader,literal,q,list_geometry,advance as marker_advance,text_em,win_span,language
    from hwp5_shapes import shape
    from hwp5_tables import first_row_height,keep_row_with_next,list_groups,name_field,table


STATS = """sections paragraphs tables nested_tables logical_cells merged_Regions numbered_paragraphs
bullet_paragraphs images_emitted images_missing_in_source ole_objects ole_previews_emitted
shapes_or_textboxes equations charts footnotes endnotes headers footers hyperlinks multi_column_switches
page_numbers max_width_residual_hwpunit""".split()


def sha(path):
    with open(path,"rb") as f:
        return hashlib.file_digest(f,"sha256").hexdigest()


PPR_ORDER = ("pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers "
             "pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE "
             "autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents "
             "suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle "
             "rPr sectPr pPrChange")


def set_prop(parent,name,**attrs):
    prev=parent.find(q("w:"+name))
    child=el("w:"+name,**attrs)
    if prev is None:
        parent.append(child)
        if parent.tag==q("w:pPr"):
            sort_props(parent,PPR_ORDER)
    else:
        parent.replace(prev,child)
    return child


def sort_props(parent,order):
    idx={q("w:"+key):i for i,key in enumerate(order.split())}
    parent[:]=sorted(parent,key=lambda x:idx.get(x.tag,99))


def adjacent_table(items, index):
    if 0<=index<len(items):
        kind,ctrl,_=items[index]
        if kind=="ctrl" and ctrl.id=="tbl " and len(ctrl.data)>=24:
            return ctrl
    return None


def title_following_kind(node, following, width, page_height):
    """Identify a short title followed by text or a paragraph-relative float."""
    if following.data[11]&12:
        return False
    items=list(hw.paragraph_tokens(node))
    controls=[v for k,v,_ in items if k in ("ctrl","unanchored")]
    if len(controls)!=1 or controls[0].id!="tbl " or any(k not in ("ctrl","unanchored") for k,_,_ in items):
        return False
    ctrl=controls[0]
    if len(ctrl.data)<24 or not (hw.u32(ctrl.data,4)&1 or hw.flow_offset(ctrl) is not None):
        return False
    source=next((c for c in ctrl.children if c.tag==0x4d),None)
    if source is None or len(source.data)<8 or hw.read("2H",source.data,4)!=(1,1):
        return False
    w,h=hw.read("2I",ctrl.data,16)
    if not (0<w<=width*.55 and 0<h<=page_height*.06):
        return False
    cells=[p for header,paras in list_groups(ctrl) if header.index>source.index for p in paras]
    if len(cells)!=1:
        return False
    pieces=list(hw.paragraph_tokens(cells[0]))
    if any(k!="text" for k,_,_ in pieces):
        return False
    text="".join(v for _,v,_ in pieces).strip()
    if not text or len(text)>50 or "\n" in text:
        return False
    next_items=list(hw.paragraph_tokens(following))
    if next_items and all(k=="ctrl" and v.id=="tbl " and len(v.data)>=24 and not hw.u32(v.data,4)&1
                          and (hw.u32(v.data,4)>>3)&3==2 and hw.flow_offset(v) is None for k,v,_ in next_items):
        kind="float"
    elif any(k=="text" and v.strip() for k,v,_ in next_items) and not any(k in ("ctrl","unanchored","break") for k,_,_ in next_items):
        kind="text"
    else:
        return False
    a=next((n.data for n in node.children if n.tag==0x45 and len(n.data)>=36),None)
    b=next((n.data for n in following.children if n.tag==0x45 and len(n.data)>=36),None)
    return kind if a and b and hw.read("i",b,4)[0]>hw.read("i",a,4)[0] else None


def side_by_side(a,b):
    """Preserve an explicit peer at the same vertical position on a separate column."""
    if a is None or b is None:
        return False
    fa,fb=(hw.u32(ctrl.data,4) for ctrl in (a,b))
    if any(flags&1 or (flags>>3)&3!=2 or (flags>>5)&7 or (flags>>10)&7 or (flags>>8)&3!=2
           for flags in (fa,fb)):
        return False
    ay,ax,aw=hw.read("iiI",a.data,8)
    by,bx,bw=hw.read("iiI",b.data,8)
    return ay==by and aw and bw and (ax+aw<=bx or bx+bw<=ax)


def page_controls(paragraph):
    """Body/cell controls, excluding repeating stories, notes and text frames."""
    for child in paragraph.children:
        if child.tag==0x47:
            yield child
            if child.id=="tbl ":
                source=next((c for c in child.children if c.tag==0x4d),None)
                if source is not None:
                    for header,paras in list_groups(child):
                        if header.index>source.index:
                            for para in paras:yield from page_controls(para)
        elif child.tag==0x42:
            yield from page_controls(child)


class Engine:
    def __init__(self,source,report):
        self.source=source
        self.info=source.info
        self.source_font_counts = {}
        self.source_font_fallback_counts = {}
        self.report=report
        self.stats=report["stats"]
        self.doc=Document()
        # The bundled Word template already contains compat/useFELayout and compatSetting.
        compat = self.doc.settings.element.find(q("w:compat"))
        compat.insert(0, el("w:doNotExpandShiftReturn"))
        # HWP enables a stop at the hanging indent only through TAB_DEF flags.
        # Word otherwise synthesizes one even between two explicit tab stops.
        compat.insert(0, el("w:noTabHangInd"))
        self.body=self.doc.element.body
        self.sec=self.body.sectPr
        self.body.remove(self.sec)
        self.width=42520
        self.page_text_height=70000
        self.column_width=self.width
        self.fmt=Format(self.info,report)
        self.lists=Lists(self.doc,self.fmt)
        self.drawing_id=self.bookmark_id=self.part_id=self.comment_id=0
        self.bookmark_names=set()
        self.bookmark_targets={}
        self.explicit_bookmarks={}
        self.bookmark_definitions=set()
        self.notes={}
        self.memo_defs={}
        self.sec_index=0
        self.cols=None
        self.scope_seen=set()
        self.header_refs={}
        self.hf_updated=set()
        self.page_display=None
        self.hide_first=0
        self.start=1
        self.default_tab=4000
        self.restart=None
        self.seq_restart={}
        self.outline=1
        self.section_begin=0
        self.flow_frames=[]
        self.padded_tables=[]
        self.form_candidates=[]
        self.compact_floating_pair=False
        self.unsafe_floating_table=False
        self.form_line_fit=False
        self.hf_cache={}
        self.hf_new_hides=False
        self.last_empty_body=None
        self.cell_column=0
        self.style_ids={}
        self.style_tabs={}
        self.make_styles()

    def issue(self,severity,code,node,detail):
        self.report["issues"].append(dict(severity=severity,code=code,location=f"Section{self.sec_index}@{node.index}",detail=detail))

    def make_styles(self):
        root=self.doc.styles.element
        for i,s in enumerate(self.info.styles):
            key=f"HWPStyle{i}"
            self.style_ids[i]=key
            block=add(root,"w:style",type="character" if s["kind"] else "paragraph",styleId=key,customStyle=1)
            add(block,"w:name",val=f"HWP {s['name']} ({i})")
            if not s["kind"]:
                add(block,"w:basedOn",val="Normal")
                if s["next"]<len(self.info.styles) and not self.info.styles[s["next"]]["kind"]:
                    add(block,"w:next",val=f"HWPStyle{s['next']}")
                # A reusable style has no physical column or cell width.
                pp=self.fmt.ppr(s["para"],s["char"],0)
                self.style_tabs[i]={int(t.get(q("w:pos"))) for t in pp.findall(q("w:tabs")+"/"+q("w:tab"))}
                mark=pp.find(q("w:rPr"))
                if mark is not None:
                    pp.remove(mark)
                shading=pp.find(q("w:shd"))
                if shading is not None:pp.remove(shading)
                block.append(pp)
            block.append(self.fmt.rpr(s["char"],0))

    def new_part(self,name,root,numbered=True):
        self.part_id+=1
        uri=PackURI("/word/"+name+(str(self.part_id) if numbered else "")+".xml")
        return XmlPart(uri,CTYPE+name+"+xml",root,self.doc.part.package)

    def bookmark(self,p,name):
        self.bookmark_id+=1
        actual=self._bookmark_definition(name, cell=True)
        pos=1 if len(p) and p[0].tag==q("w:pPr") and p.tag==q("w:p") else 0
        p.insert(pos,el("w:bookmarkStart",id=self.bookmark_id,name=actual))
        add(p,"w:bookmarkEnd",id=self.bookmark_id)

    @staticmethod
    def bookmark_name(name):
        result=re.sub(r"\W","_",name)[:40] or "HWPBookmark"
        return result if result[0].isalpha() or result[0]=="_" else "_"+result[:39]

    @staticmethod
    def _source_bookmark(node):
        data=next((c.data for c in node.children if c.tag==0x57),b"")
        return name_field(data,0)

    def _unique_bookmark(self, name):
        base = candidate = self.bookmark_name(name)
        number = len(self.bookmark_names) + 1
        while candidate.casefold() in self.bookmark_names:
            suffix = "_" + str(number)
            candidate = base[:40-len(suffix)] + suffix
            number += 1
        self.bookmark_names.add(candidate.casefold())
        return candidate

    def _bookmark_target(self, name):
        if name not in self.bookmark_targets:
            self.bookmark_targets[name] = self._unique_bookmark(name)
        return self.bookmark_targets[name]

    def _bookmark_definition(self, name, *, cell=False):
        # Named cells generate automatic bookmarks. An explicit source bookmark
        # with the same literal name remains the target of internal links.
        if (cell and name in self.explicit_bookmarks) or name in self.bookmark_definitions:
            return self._unique_bookmark(name)
        self.bookmark_definitions.add(name)
        return self._bookmark_target(name)

    def apply_geometry(self,node):
        self.outline=hw.u16(node.data,18)
        default=hw.read("i",node.data,14)[0]
        if default>0:
            self.default_tab=default/2
            set_prop(self.doc.settings.element,"defaultTabStop",val=round(self.default_tab/5))
        self.hide_first=hw.u32(node.data,4)&35
        start=hw.u16(node.data,20)
        if start or self.sec_index==0:
            self.page_start(start or self.info.properties["page"] or 1)
        pd=next((n.data for n in node.children if n.tag==0x49),None)
        if pd:
            w,h,l,r,t,b,hd,ft,gut,orient=hw.read("10I",pd)
            w,h=(max(w,h),min(w,h)) if orient&1 else (min(w,h),max(w,h))
            set_prop(self.sec,"pgSz",w=round(w/5),h=round(h/5),orient="landscape" if orient&1 else "portrait")
            set_prop(self.sec,"pgMar",left=round((l+gut)/5),right=round(r/5),top=round((t+hd)/5),
                     bottom=round((b+ft)/5),header=round(t/5),footer=round(b/5),gutter=0)
            self.width=w-l-r-gut
            self.page_text_height=h-t-b-hd-ft
            self.column_width=self.width
        for tag,key in (("footnotePr","footnote"),("endnotePr","endnote")):
            s=self.info.properties[key]
            if s>1:
                add(set_prop(self.sec,tag),"w:numStart",val=s)
        masters=list_groups(node)
        if masters:
            # HWP master-page paragraphs are repeating page furniture.
            for i,(_,paras) in enumerate(masters):
                root=el("w:hdr")
                part=self.new_part("header",root)
                self.paras(root,paras,part,self.width,0)
                slots=("default","even") if len(masters)==1 else (("default",) if i==0 else ("even",))
                for slot in slots:
                    self.header_refs["header",slot]=part
                if len(masters)>1:
                    self.doc.settings.odd_and_even_pages_header_footer=True

    def page_start(self,val):
        self.start=val
        set_prop(self.sec,"pgNumType",start=val)

    def new_section(self,kind):
        self.finish_section()
        if kind=="nextPage" and len(self.body) and self.body[-1].tag==q("w:tbl"):
            # A page-filling floating form may end in a decorative blank row.
            # Reserve a line for Word's required section mark on the same page.
            rows=self.body[-1].findall(q("w:tr"))
            heights=[r.find(q("w:trPr")+"/"+q("w:trHeight")) for r in rows]
            if heights and sum(int(h.get(q("w:val"))) for h in heights if h is not None)>.90*self.page_text_height/5:
                last_height=heights[-1]
                if last_height is not None and last_height.get(q("w:hRule"))=="exact":
                    last_height.set(q("w:val"),str(max(1,int(last_height.get(q("w:val")))-240)))
        last=self.body[-1] if len(self.body) else None
        if last is None or last.tag!=q("w:p") or last.find(".//"+q("w:sectPr")) is not None:
            last=add(self.body,"w:p")
            add(add(last,"w:pPr"),"w:spacing",before=0,after=0,line=20,lineRule="exact")
        pp=last.find(q("w:pPr"))
        if pp is None:
            pp=el("w:pPr")
            last.insert(0,pp)
        pp.append(self.sec)
        self.sec=deepcopy(self.sec)
        for key in ("headerReference","footerReference","pgNumType","titlePg"):
            for child in self.sec.findall(q("w:"+key)):
                self.sec.remove(child)
        set_prop(self.sec,"type",val=kind)
        self.hide_first=0
        self.scope_seen.clear()
        self.section_begin=len(self.body)
        # A formerly empty line now owns sectPr and must survive the next
        # paragraph's hard-page-break cleanup (notably cover-page restarts).
        self.last_empty_body=None

    def columns(self,node):
        raw=node.data
        flags=hw.u16(raw,4)
        count=max(1,(flags>>2)&255)
        equal=bool(flags&4096) or count==1
        if self.cols==raw[4:]:
            return
        if self.cols is not None and len(self.body)>self.section_begin:
            self.new_section("continuous")
            self.stats["multi_column_switches"]+=1
        self.cols=raw[4:]
        gap=hw.u16(raw,6)
        idx=10 if equal else 8+4*count
        sep=idx<len(raw) and raw[idx]!=0
        cols=set_prop(self.sec,"cols",num=count,space=round(gap/5) if equal else None,
                      equalWidth=int(equal),sep=int(sep))
        self.column_width=max(1,(self.width-(count-1)*gap)//count)
        if not equal:
            for i in range(count):
                cw=hw.u16(raw,8+4*i)
                if i==0:
                    self.column_width=cw
                add(cols,"w:col",w=round(cw/5),space=round(hw.u16(raw,10+4*i)/5) if i<count-1 else 0)

    def header(self,node):
        kind="header" if node.id=="head" else "footer"
        scope=hw.u32(node.data,4)&3
        slots=("default","even") if scope==0 else ("even",) if scope==1 else ("default",)
        if scope:
            self.doc.settings.odd_and_even_pages_header_footer=True
        if any((kind,slot) in self.scope_seen for slot in slots) and len(self.body)>self.section_begin:
            self.new_section("continuous")
        root=el("w:hdr" if kind=="header" else "w:ftr")
        part=self.new_part(kind,root)
        self.paras(root,hw.paragraphs(node),part,self.width,0)
        if not len(root):
            add(root,"w:p")
        for slot in slots:
            self.header_refs[kind,slot]=part
            self.scope_seen.add((kind,slot))
        self.stats[kind+"s"]+=1

    def finish_section(self):
        settings=self.doc.settings
        page=self.page_display
        parity=settings.odd_and_even_pages_header_footer or bool(page and page[0] in (7,8,9,10))
        if parity:
            settings.odd_and_even_pages_header_footer=True
        if self.hide_first:
            set_prop(self.sec,"titlePg")
        for kind in ("header","footer"):
            for slot in (("default","even") if parity else ("default",))+ (("first",) if self.hide_first else ()):
                base=self.header_refs.get((kind,"default" if slot=="first" else slot))
                hide_content=slot=="first" and self.hide_first&(1 if kind=="header" else 2)
                hide_num=slot=="first" and self.hide_first&32
                base=None if hide_content else base
                display=page if page and not hide_num and (page[0] in (1,2,3,7,9))==(kind=="header") else None
                if base is None and not display and not ((kind,"default") in self.header_refs or self.page_display or slot=="first"):
                    continue
                align=None
                if display:
                    pos=display[0]
                    even=slot=="even"
                    align={1:"left",2:"center",3:"right",4:"left",5:"center",6:"right",
                           7:"left" if even else "right",8:"left" if even else "right",
                           9:"right" if even else "left",10:"right" if even else "left"}[pos]
                key=(kind,base,display,align,self.start if display else None)
                if key not in self.hf_cache:
                    if base is not None and not display:
                        part=base
                    else:
                        root=deepcopy(base.element) if base is not None else el("w:hdr" if kind=="header" else "w:ftr")
                        part=self.new_part(kind,root)
                        if base is not None:
                            for rel in base.rels.values():
                                part.rels.add_relationship(rel.reltype,rel.target_ref if rel.is_external else rel.target_part,rel.rId,rel.is_external)
                        if display:
                            _,fmt,prefix,suffix,side=display
                            p=add(root,"w:p")
                            pp=add(p,"w:pPr")
                            add(pp,"w:spacing",before=0,after=0,line=240,lineRule="auto")
                            add(pp,"w:jc",val=align)
                            literal(add(p,"w:r"),(side+" " if side else "")+prefix)
                            field(p,"PAGE",self.start)
                            literal(add(p,"w:r"),suffix+(" "+side if side else ""))
                            pg=self.sec.find(q("w:pgNumType"))
                            if pg is None:
                                pg=add(self.sec,"w:pgNumType")
                            pg.set(q("w:fmt"),NUMFORMAT[min(fmt,len(NUMFORMAT)-1)])
                        if not len(root):
                            add(root,"w:p")
                    self.hf_cache[key]=part
                part=self.hf_cache[key]
                rid=self.doc.part.relate_to(part,REL+kind)
                add(self.sec,"w:"+kind+"Reference",type=slot,**{"r:id":rid})
        sort_props(self.sec,"headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid")

    def note(self,p,node,kind,cs):
        if kind not in self.notes:
            root=el("w:"+kind+"s")
            part=self.new_part(kind+"s",root,False)
            self.doc.part.relate_to(part,REL+kind+"s")
            self.notes[kind]=part
            for i,typ in ((-1,"separator"),(0,"continuationSeparator")):
                sep=add(root,"w:"+kind,id=i,type=typ)
                add(add(add(sep,"w:p"),"w:r"),"w:"+typ)
        part=self.notes[kind]
        self.stats[kind+"s"]+=1
        idx=self.stats[kind+"s"]
        target=add(part.element,"w:"+kind,id=idx)
        r=add(p,"w:r")
        add(add(r,"w:rPr"),"w:vertAlign",val="superscript")
        add(r,"w:"+kind+"Reference",id=idx)
        self.paras(target,hw.paragraphs(node),part,self.width,0)
        if not len(target):
            add(target,"w:p")
        if target.find(".//"+q("w:"+kind+"Ref")) is None:
            para=next(target.iter(q("w:p")))
            r=el("w:r")
            add(r,"w:"+kind+"Ref")
            para.insert(int(len(para)>0 and para[0].tag==q("w:pPr")),r)

    def start_comment(self,p,memo_id,author):
        paras=self.memo_defs.get(memo_id)
        if not paras:
            return None
        if "comment" not in self.notes:
            root=el("w:comments")
            part=self.new_part("comments",root,False)
            self.doc.part.relate_to(part,REL+"comments")
            self.notes["comment"]=part
        part=self.notes["comment"]
        cid=self.comment_id
        self.comment_id+=1
        target=add(part.element,"w:comment",id=cid,author=author or "HWP")
        self.paras(target,paras,part,self.width,0)
        if not len(target):
            add(target,"w:p")
        add(p,"w:commentRangeStart",id=cid)
        return cid

    @staticmethod
    def end_comment(p,cid):
        add(p,"w:commentRangeEnd",id=cid)
        add(add(p,"w:r"),"w:commentReference",id=cid)

    def paras(self,parent,nodes,part,width,depth):
        checkpoint()
        if parent.tag==q("w:tc"):
            target=parent
            inner_width=width
            previous = None
            leading_credit = 0
            for node in nodes:
                col=next((c for c in node.children if c.tag==0x47 and c.id=="cold"),None)
                if col is not None:
                    count=max(1,hw.u16(col.data,4)>>2&255)
                    target=parent
                    inner_width=width
                    if count>1:
                        # Word forbids sectPr inside cells. A text frame has its own
                        # column flow and leaves document-level section geometry intact.
                        gap=hw.u16(col.data,6)
                        self.drawing_id+=1
                        inline=add(add(add(add(parent,"w:p"),"w:r"),"w:drawing"),"wp:inline")
                        height=max((hw.u32(c.data,20) for c in node.children if c.tag==0x47 and c.id=="gso "),default=1000)
                        w,h=max(1,width)*127,max(500,height)*127
                        add(inline,"wp:extent",cx=w,cy=h)
                        add(inline,"wp:docPr",id=self.drawing_id,name=f"Column frame {self.drawing_id}")
                        graphic=add(inline,"a:graphic")
                        data=add(graphic,"a:graphicData",uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape")
                        box=add(data,"wps:wsp")
                        add(box,"wps:cNvSpPr",txBox=1)
                        sp=add(box,"wps:spPr")
                        xfrm=add(sp,"a:xfrm")
                        add(xfrm,"a:off",x=0,y=0)
                        add(xfrm,"a:ext",cx=w,cy=h)
                        add(add(sp,"a:prstGeom",prst="rect"),"a:avLst")
                        add(sp,"a:noFill")
                        target=add(add(box,"wps:txbx"),"w:txbxContent")
                        bp=add(box,"wps:bodyPr",numCol=count,spcCol=gap*127,lIns=0,rIns=0,tIns=0,bIns=0)
                        add(bp,"a:spAutoFit")
                        inner_width=max(1,(width-gap*(count-1))//count)
                        self.stats["multi_column_switches"]+=1
                leading_credit = self.paragraph(target,node,part,inner_width,depth,previous,leading_credit)
                previous = node
            return
        covers=set()
        cover_starts=set()
        duplicate_restarts={}
        page_hides={}
        compact_body=set()
        sig_keep=set()
        page_top_paras=set()
        if parent is self.body:
            # Reconstruct only page-sensitive controls and sparse, explicitly
            # positioned form covers. Ordinary paragraphs continue to flow.
            groups=[]
            previous_y=None
            previous_box=0
            previous_cover=False
            cover_page_height=self.page_text_height
            cols=self.sec.find(q("w:cols"))
            column_count=int(cols.get(q("w:num"),"1")) if cols is not None else 1
            for node in nodes:
                seg=next((n.data for n in node.children if n.tag==0x45 and len(n.data)>=36),None)
                y=hw.read("i",seg,4)[0] if seg else None
                last_y=hw.read("i",seg,len(seg)-32)[0] if seg else None
                cols_control=next((c for c in node.children if c.tag==0x47 and c.id=="cold" and len(c.data)>=6),None)
                if cols_control is not None:
                    column_count=max(1,hw.u16(cols_control.data,4)>>2&255)
                section_control=next((c for c in node.children if c.tag==0x47 and c.id=="secd"),None)
                page_def=next((c.data for c in section_control.children if c.tag==0x49 and len(c.data)>=40),None) if section_control is not None else None
                if page_def:
                    w,h,_,_,t,b,hd,ft,_,orient=hw.read("10I",page_def)
                    h=min(w,h) if orient&1 else max(w,h)
                    cover_page_height=h-t-b-hd-ft
                source_text=any(k=="text" and v.strip() for k,v,_ in hw.paragraph_tokens(node))
                rollover=bool(previous_cover and column_count==1 and y==0 and source_text and not node.data[11]&4)
                if rollover:
                    cover_starts.add(node.index)
                if not groups or node.data[11]&4 or rollover or (y==0 and previous_y is not None and (previous_y>0 or previous_box>.75*self.page_text_height)):
                    groups.append([])
                groups[-1].append(node)
                if last_y==0 and y and len(seg)>36:
                    groups.append([node])
                previous_y=last_y
                previous_box=hw.read("i",seg,len(seg)-28)[0] if seg else 0
                tables=[c for c in node.children if c.tag==0x47 and c.id=="tbl " and len(c.data)>=24]
                previous_cover=bool(column_count==1 and seg and len(seg)==36 and y==0 and len(tables)==1
                                    and hw.u32(tables[0].data,4)&1
                                    and cover_page_height>0 and .8*cover_page_height<=hw.u32(tables[0].data,20)<=cover_page_height
                                    and not any(k=="text" and v.strip() for k,v,_ in hw.paragraph_tokens(node)))
            previous_toc=False
            page_header=any(kind=="header" for kind,_ in self.header_refs)
            page_footer=any(kind=="footer" for kind,_ in self.header_refs)
            page_display=self.page_display
            for gi,group in enumerate(groups):
                controls=[c for p in group for c in page_controls(p)]
                direct={c.index for p in group for c in p.children if c.tag==0x47}
                restarts=[c for c in controls if c.id=="nwno" and hw.u32(c.data,4)&15==0]
                if len(restarts)>1 or (previous_toc and restarts) or any(c.index not in direct for c in restarts) or (gi>0 and restarts and not any(c.tag==0x47 and c.id=="pgnp" for p in group for c in p.children)):
                    # These controls change the number of the *same* source
                    # page. Only its final value is observable in print.
                    duplicate_restarts[group[0].index]=hw.u16(restarts[-1].data,8)
                    self.coalesced_restarts.update(c.index for c in restarts)
                hide=0
                for ctrl in controls:
                    if ctrl.id=="pghd":hide|=hw.u32(ctrl.data,4)&35
                    elif ctrl.id=="head" or ctrl.id=="secd" and list_groups(ctrl):page_header=True
                    elif ctrl.id=="foot":page_footer=True
                    elif ctrl.id=="pgnp":
                        pos=(hw.u32(ctrl.data,4)>>8)&15
                        page_display=(pos,) if 1<=pos<=10 else None
                # Hiding absent page furniture is a no-op, not a page break.
                # A header-only hide must not repaginate a document without headers.
                if not page_header and not (page_display and page_display[0] in (1,2,3,7,9)):hide&=~1
                if not page_footer and not (page_display and page_display[0] in (4,5,6,8,10)):hide&=~2
                if hide:
                    # Page hiding applies to the whole source page, even when
                    # its control follows cover text or lives inside a table.
                    # titlePg must start at that page's section boundary.
                    page_hides[group[0].index]=hide
                previous_toc=False
                if len(group)<=3 and any(c.id=="tbl " and hw.u32(c.data,20)>.75*self.page_text_height
                                         for p in group for c in p.children if c.tag==0x47):
                    labels="".join(v for p in group for item in p.walk() if item.tag==0x42
                                   for k,v,_ in hw.paragraph_tokens(item) if k=="text")
                    previous_toc="목차" in "".join(labels.split())[:55]
                tail="".join(v for p in group[-3:] for k,v,_ in hw.paragraph_tokens(p) if k=="text").strip()
                last_lines=next((n.data for n in group[-1].children if n.tag==0x45 and len(n.data)>=36),None)
                near_bottom=last_lines and sum(hw.read("2i",last_lines,len(last_lines)-32))>.75*self.page_text_height
                # Compact a single-page body only when the next source page starts
                # after a hard page break, the section ends, or a one-page form with a signature block
                # naturally rolled over to y=0 on the following source page.
                hard_stop=gi==len(groups)-1 or bool(groups[gi+1][0].data[11]&4)
                next_top=gi+1<len(groups) and any(c.tag==0x45 and len(c.data)>=36 and hw.read("i",c.data,4)[0]==0 for c in groups[gi+1][0].children)
                signed_page=bool(5<=len(group)<=30 and near_bottom and re.search(r"[(（](?:인감|서명|인)[)）]\s*$",tail))
                if (hard_stop and len(self.source.sections)==1 and len(groups)==1 and near_bottom) or (signed_page and (hard_stop or next_top)):
                    compact_body.update(p.index for p in group)
                    if signed_page and not hard_stop and gi+1<len(groups):
                        cover_starts.add(groups[gi+1][0].index)
                    for sig_p in group[-3:-1]:
                        sig_keep.add(sig_p.index)
                if len(group)<8:continue
                objects=[c for item in group for c in item.children if c.tag==0x47 and c.id=="tbl "]
                if not any(0<hw.u32(c.data,20)<20000 and hw.u32(c.data,4)&1 for c in objects):continue
                blank=[not any(k=="text" and v.strip() or k in ("ctrl","unanchored","break","tab")
                               for k,v,_ in hw.paragraph_tokens(p)) for p in group]
                if sum(not v for v in blank)>8 or max((len(list(run)) for value,run in groupby(blank) if value),default=0)<6:continue
                covers.update(p.index for p,empty in zip(group,blank) if empty)
                first_seg=next((n.data for n in group[0].children if n.tag==0x45 and len(n.data)>=36),None)
                if first_seg and hw.read("i",first_seg,4)[0]==0:cover_starts.add(group[0].index)
        if parent is self.body:
            if __package__:
                from .hwp5_float_blanks import overlapped_blank_runs
            else:
                from hwp5_float_blanks import overlapped_blank_runs
        overlap_blanks=set()
        overlap_paras={}
        overlap_next={}
        title_float_next=set()
        pending_caption=None
        candidates=len(self.form_candidates)
        for node_index,node in enumerate(nodes):
            if node.index in duplicate_restarts or node.index in page_hides:
                if len(self.body)>self.section_begin:self.new_section("nextPage")
            seg=next((n.data for n in node.children if n.tag==0x45 and len(n.data)>=36),b"") if parent is self.body else b""
            protect_table=False
            if pending_caption and seg and not node.data[11]&4:
                pp,last_y,needs_table,prompt_only=pending_caption
                page=self.page_text_height
                if hw.read("i",seg,4)[0]>last_y and (not needs_table or any(
                        n.tag==0x47 and n.id=="tbl " and (not prompt_only or hw.u32(n.data,20)<=.75*page and first_row_height(n)<=.1*page)
                        for n in node.children)):
                    keep=pp.find(q("w:keepNext"))
                    if keep is None:pp.insert(int(pp.find(q("w:pStyle")) is not None),el("w:keepNext"))
                    else:keep.set(q("w:val"),"1")
                    protect_table=needs_table
            count=len(parent)
            self.paragraph(parent,node,part,width,depth,page_start_override=duplicate_restarts.get(node.index),
                           page_hide_override=page_hides.get(node.index))
            if node.index in title_float_next:
                emitted=list(parent[count:])
                if len(emitted)>=2 and emitted[0].tag==q("w:p") and emitted[1].tag==q("w:tbl"):
                    props=emitted[0].find(q("w:pPr"))
                    if props is not None:set_prop(props,"keepNext",val=1)
            if parent is self.body:
                # Check both source peers became floating Word tables.
                floated=[e for e in parent[count:] if e.tag==q("w:tbl") and
                         e.find(q("w:tblPr")+"/"+q("w:tblpPr")) is not None]
                if len(floated)==2:
                    overlap_run=overlapped_blank_runs(nodes,self.info.paras,self.column_width,self.page_text_height,start=node_index)
                    overlap_blanks.update(overlap_run)
                    if overlap_run:
                        overlap_next[nodes[node_index+len(overlap_run)+1].index]=overlap_run
            if node.index in overlap_blanks and len(parent)==count+1:
                blank=parent[count]
                if blank.tag==q("w:p") and len(blank)==1 and blank[0].tag==q("w:pPr"):
                    overlap_paras[node.index]=blank
            if node.index in overlap_next:
                # Compact only after the following block actually emitted the
                # Word clear break. A floating title has no such break.
                ids=overlap_next.pop(node.index)
                clear=any(is_table_clearance(e,e.itersiblings(preceding=True),e.getnext())
                          for e in parent[count:] if e.tag==q("w:p"))
                if clear and all(i in overlap_paras for i in ids):
                    for i in ids:
                        set_prop(overlap_paras[i][0],"spacing",before=0,after=0,line=1,lineRule="exact")
            if (parent is self.body and node_index+1<len(nodes)
                    and nodes[node_index+1].index not in cover_starts
                    and nodes[node_index+1].index not in duplicate_restarts
                    and nodes[node_index+1].index not in page_hides
                    and not (hw.u16(nodes[node_index+1].data,8)<len(self.info.paras) and
                             self.info.paras[hw.u16(nodes[node_index+1].data,8)]["prop"]&(1<<19))):
                emitted=[x for x in parent[count:] if x.tag==q("w:tbl")]
                if len(emitted)==1 and emitted[0].find(q("w:tblPr")+"/"+q("w:tblpPr")) is None:
                    kind=title_following_kind(node,nodes[node_index+1],self.column_width,self.page_text_height)
                    if kind:
                        row=emitted[0].find(q("w:tr"))
                        if row is not None:keep_row_with_next(row)
                        if kind=="float":
                            title_float_next.add(nodes[node_index+1].index)
            if protect_table:
                # HWP sometimes stores a literal space before the table control.
                # Its Word paragraph must travel with the table too.
                for spacer in parent[count:]:
                    if spacer.tag!=q("w:p") or "".join(spacer.itertext(q("w:t"))).strip():break
                    props=spacer.find(q("w:pPr"))
                    if props is not None:
                        keep=props.find(q("w:keepNext"))
                        if keep is None:props.insert(int(props.find(q("w:pStyle")) is not None),el("w:keepNext"))
                        else:keep.set(q("w:val"),"1")
            if seg and len(parent)>count:
                if count and hw.read("i",seg,4)[0]==0:
                    first_emitted=parent[count]
                    if first_emitted.tag==q("w:p"):
                        top_pp=first_emitted.find(q("w:pPr"))
                        if top_pp is not None:page_top_paras.add(top_pp)
                    elif first_emitted.tag==q("w:tbl"):
                        page_top_paras.add(first_emitted)
                if node.index in cover_starts and count and parent[count].tag==q("w:tbl"):
                    spacer=el("w:p")
                    spp=add(spacer,"w:pPr")
                    add(spp,"w:pageBreakBefore",val=1)
                    add(spp,"w:spacing",before=0,after=0,line=1,lineRule="exact")
                    add(add(spp,"w:rPr"),"w:sz",val=2)
                    parent[count].addprevious(spacer)
                if node.index in compact_body:
                    for emitted in parent[count:]:
                        if emitted.tag==q("w:tbl"):
                            fit_form_height(emitted)
                if parent[count].tag==q("w:p"):
                    pp=parent[count].find(q("w:pPr"))
                    if pp is not None and node.index in cover_starts and count:
                        set_prop(pp,"pageBreakBefore",val=1)
                    if pp is not None and node.index in sig_keep:
                        set_prop(pp,"keepNext",val=1)
                    if pp is not None and node.index in compact_body and seg and not any(c.tag==0x47 and c.id in ("gso ","tbl ") for c in node.children):
                        # Use the source's physical baseline advance on a single-page
                        # one-page form. Keep taller text and inline objects free to grow.
                        advances=[hw.read("i",seg,i+8)[0]+hw.read("i",seg,i+20)[0] for i in range(0,len(seg)-35,36)]
                        line=max(advances,default=0)
                        if line>0 and not any(n.tag in (q("w:drawing"),q("w:pict"),q("w:object"),q("m:oMath")) for n in parent[count].iter()):
                            set_prop(pp,"spacing",line=max(1,round(line*.90/5)),lineRule="exact")
                    if pp is not None and node.index in covers and len(seg)==36:
                        _,_,box,_,_,leading=hw.read("6i",seg)
                        set_prop(pp,"spacing",before=0,after=0,line=max(1,round((box+max(0,leading)*.8)/5)),lineRule="exact")
            pending_caption=None
            if not seg or not len(parent) or parent[-1].tag!=q("w:p"):continue
            p=parent[-1]
            text="".join(p.itertext(q("w:t"))).strip()
            prompt=len(seg)==36 and hw.read("i",seg,4)[0]==0 and len(text)<=110
            if not text or (len(text)>48 and not prompt):continue
            shape_index=hw.u16(node.data,8)
            if shape_index>=len(self.info.paras):continue
            ps=self.info.paras[shape_index]
            bracketed=(text[0],text[-1]) in (("<",">"),("[","]"))
            numbered=ps["heading"]==2 and 0<ps["num"]<len(self.info.nums)
            level=self.info.nums[ps["num"]] if numbered else []
            circle=level and level[min(ps["level"],len(level)-1)]["template"] in ("○","◯")
            subsection=bool(re.match(r"^[가-하]\.\s+\S",text))
            if bracketed or circle or subsection or prompt:
                # Word binds keep-with-next to the table's first row. A plain
                # top-of-page prompt travels only with a table that leaves room on
                # the page and starts with a header-sized row; a tall first row (a
                # picture frame or a whole form) would leave most of the previous
                # page empty or strand one spilled row on a page of its own.
                prompt_only=not (bracketed or circle or subsection)
                pending_caption=(p.find(q("w:pPr")),hw.read("i",seg,len(seg)-32)[0],not (bracketed or circle),prompt_only)
        if parent is self.body:
            for tbl,tight in self.form_candidates[candidates:]:
                if hard_stop_after(tbl):
                    fit_form_height(tbl,tight=tight)
                    continue
                nxt=tbl.getnext()
                while (nxt is not None and nxt.tag==q("w:p") and nxt.find(q("w:pPr")) not in page_top_paras
                       and not "".join(nxt.itertext(q("w:t"))).strip() and nxt.find(".//"+q("w:drawing")) is None):
                    nxt=nxt.getnext()
                if nxt is not None and nxt.tag==q("w:p") and nxt.find(q("w:pPr")) in page_top_paras:
                    set_prop(nxt.find(q("w:pPr")),"pageBreakBefore",val=1)
                    fit_form_height(tbl,tight=tight)
                elif nxt is not None and nxt.tag==q("w:tbl") and nxt in page_top_paras:
                    spacer=el("w:p")
                    spp=add(spacer,"w:pPr")
                    add(spp,"w:pageBreakBefore",val=1)
                    add(spp,"w:spacing",before=0,after=0,line=1,lineRule="exact")
                    add(add(spp,"w:rPr"),"w:sz",val=2)
                    nxt.addprevious(spacer)
                    fit_form_height(tbl,tight=tight)
            del self.form_candidates[candidates:]

    def paragraph(self,parent,node,part,width,depth,previous=None,leading_credit=0,page_start_override=None,page_hide_override=None):
        self.stats["paragraphs"]+=1
        idx=hw.u16(node.data,8)
        style=node.data[10]
        divide=node.data[11]
        cs0=next((hw.u32(c.data,4) for c in node.children if c.tag==0x44 and len(c.data)>=8),0)
        mark_cs=hw.paragraph_mark_shape(node)
        items=list(hw.layout_tokens(node,idx<len(self.info.paras) and self.info.paras[idx]["heading"],body=parent is self.body))
        if __package__:
            from .source_fonts import weight
        else:
            from source_fonts import weight
        for kind, value, char_index in items:
            if kind == "text" and char_index < len(self.info.chars) and (parent is self.body or self.body in parent.iterancestors()):
                face_index = self.info.chars[char_index]["face"][0]
                names = self.info.fonts[0]
                if face_index < len(names) and names[face_index]:
                    name = names[face_index]
                    self.source_font_counts[name] = self.source_font_counts.get(name, 0) + weight(value)
                    self.source_font_fallback_counts[name] = self.source_font_fallback_counts.get(name, 0) + sum(not c.isspace() for c in value)
        body=parent is self.body
        if body:
            # Section controls sometimes follow the column marker in the same PARA_TEXT.
            for cid in ("secd","cold","head","foot"):
                for typ,ctrl,_ in items:
                    if typ not in ("ctrl","unanchored") or ctrl.id!=cid:
                        continue
                    if cid=="secd":
                        self.apply_geometry(ctrl)
                    elif cid=="cold":
                        self.columns(ctrl)
                    elif cid in ("head","foot"):
                        self.header(ctrl)
            if page_start_override is not None:self.page_start(page_start_override)
            if page_hide_override is not None:self.hide_first|=page_hide_override
            width=self.column_width
        if body and divide&4 and len(parent) and parent[-1].tag==q("w:p") and self.last_empty_body is parent[-1]:
            parent.remove(parent[-1])
        if body:self.last_empty_body=None
        page_break_pending=bool(divide&4) and page_start_override is None and page_hide_override is None
        pending_display=None
        p=link=None
        active_comments=[]
        emitted_block=False
        first=True
        shape_def=self.info.paras[idx] if idx<len(self.info.paras) else {}
        next_credit = 0
        def current():
            nonlocal p,first,next_credit,page_break_pending
            if p is None:
                p=add(parent,"w:p")
                pp=self.fmt.ppr(idx,cs0,width,inside_cell=parent.tag==q("w:tc"))
                if (first and mark_cs is not None and mark_cs!=cs0 and mark_cs<len(self.info.chars)
                        and not any(k=="text" and v.strip() for k,v,_ in items)):
                    mark=pp.find(q("w:rPr"))
                    if mark is not None:pp.remove(mark)
                    pp.append(self.fmt.rpr(mark_cs,0))
                if first and leading_credit and parent.tag==q("w:tc") and shape_def.get("line_type")==0:
                    seg = next((c.data for c in node.children if c.tag==0x45),b"")
                    if len(seg)==36:
                        height=hw.read("i",seg,12)[0]
                        spacing=pp.find(q("w:spacing"))
                        if height>0 and spacing is not None:
                            line=int(spacing.get(q("w:line")))
                            spacing.set(q("w:line"),str(max(1, line-round(leading_credit/height))))
                # HWP applies negative leading after this baseline; Word centers
                # the compressed line box on its text, which can cover the prior
                # row. Use the two saved baselines for a visible, single-line cell
                # paragraph whose source actually advanced a full glyph height.
                if (first and previous is not None and parent.tag==q("w:tc")
                        and shape_def.get("line_type")==0 and shape_def["line"]<50
                        and any(k=="text" and v.strip() for k,v,_ in items)):
                    seg=next((c.data for c in node.children if c.tag==0x45),b"")
                    prior=next((c.data for c in previous.children if c.tag==0x45),b"")
                    if len(seg)==36 and len(prior)>=36 and len(prior)%36==0:
                        _,y,_,height,baseline,leading=hw.read("6i",seg)
                        _,old_y,_,_,old_baseline=hw.read("5i",prior,len(prior)-36)
                        advance=y+baseline-old_y-old_baseline
                        if leading<0 and 0<height<=advance<=2*height:
                            spacing=pp.find(q("w:spacing"))
                            adjusted=round(240*advance/height*(32/41.5))
                            next_credit=(adjusted-int(spacing.get(q("w:line"))))*height
                            spacing.set(q("w:line"),str(adjusted))

                # Single spacing in the Word Korean compatibility layout has a measured
                # 41.5/32 line-box multiplier in addition to the font's Windows span.
                # Apply the measured renderer calibration only to proportional leading.
                sp=pp.find(q("w:spacing"))
                if sp is not None and sp.get(q("w:lineRule"))=="auto" and shape_def.get("line",0)>=50:
                    sp.set(q("w:line"),str(max(1,round(int(sp.get(q("w:line")))*32/41.5))))
                if self.form_line_fit and not any(k in ("ctrl","unanchored") for k,_,_ in items):
                    seg=next((n.data for n in node.children if n.tag==0x45 and len(n.data)>=36),None)
                    if seg and sp is not None:
                        lines=[hw.read("6i",seg,off) for off in range(0,len(seg)-35,36)]
                        visible=any(k=="text" and v.strip() for k,v,_ in items)
                        advance=max(line[2]+(max(0,line[5]) if visible else 0) for line in lines)
                        if advance>0:
                            sp.set(q("w:lineRule"),"exact")
                            sp.set(q("w:line"),str(max(1,round(advance/5))))
                # Word normally jumps to the hanging indent on the first tab.
                # Explicit native stops preserve intermediate HWP tabs before that indent.
                if shape_def and any(t=="tab" for t,_,_ in items) and shape_def["margins"][2]<0:
                    tabs=pp.find(q("w:tabs"))
                    if tabs is None:
                        tabs=el("w:tabs")
                        index=next((i for i,x in enumerate(pp) if x.tag in (q("w:autoSpaceDE"),q("w:snapToGrid"))),len(pp))
                        pp.insert(index,tabs)
                        limit=min(31680*5, max(self.default_tab,width-shape_def["margins"][1]/2))
                        for j in range(1,min(65,int(limit/self.default_tab)+1)):
                            add(tabs,"w:tab",val="left",pos=round(j*self.default_tab/5))
                if shape_def and not shape_def["tab"] and any(k=="tab" and v for k,v,_ in items):
                    tabs=pp.find(q("w:tabs"))
                    if tabs is None:
                        tabs=el("w:tabs")
                        pp.insert(list(pp).index(pp.find(q("w:autoSpaceDE"))),tabs)
                    pos=max(0,(shape_def["margins"][0]+max(shape_def["margins"][2],0))/200)
                    for k,v,ci in items:
                        if k=="text":
                            char=self.info.chars[ci]
                            for lg,letters in groupby(v,language):
                                word="".join(letters)
                                pos+=(text_em(self.fmt.font(char,lg),bool(char["prop"]&2),word) or 0)*char["size"]/100*(char["ratio"][lg] or 100)/100
                        elif k=="tab" and v:
                            pos+=v/100
                            stop=round(pos*20)
                            if 0<stop<=31680 and not any(t.get(q("w:pos"))==str(stop) for t in tabs):
                                add(tabs,"w:tab",val="left",pos=stop)
                        elif k=="break":pos=0
                    tabs[:]=sorted(tabs,key=lambda t:int(t.get(q("w:pos"))))
                p.append(pp)
                if style<len(self.info.styles) and not self.info.styles[style]["kind"]:
                    pp.insert(0,el("w:pStyle",val=self.style_ids[style]))
                    # Word merges paragraph and style tabs by position. A
                    # nearer inherited stop must not capture the source tab.
                    if any(k=="tab" for k,_,_ in items):
                        tabs=pp.find(q("w:tabs"))
                        if tabs is not None:
                            positions={int(t.get(q("w:pos"))) for t in tabs}
                            for stale in self.style_tabs[style]-positions:
                                add(tabs,"w:tab",val="clear",pos=stale)
                            tabs[:]=sorted(tabs,key=lambda t:int(t.get(q("w:pos"))))
                heading=shape_def.get("heading",0)
                if first and heading:
                    reference=self.outline if heading==1 else shape_def["num"]
                    resolved=self.lists.resolve(heading,reference,shape_def["level"],self.restart)
                    if resolved:
                        self.restart=None
                        num=el("w:numPr")
                        add(num,"w:ilvl",val=resolved[1])
                        add(num,"w:numId",val=resolved[0])
                        pos=next((i for i,c in enumerate(pp) if c.tag in (q("w:pBdr"),q("w:shd"),q("w:tabs"),q("w:autoSpaceDE"),q("w:snapToGrid"))),len(pp))
                        pp.insert(pos,num)
                        definitions=self.info.bullets if heading==3 else self.info.nums
                        definition=definitions[reference]
                        if heading!=3:
                            definition=definition[min(shape_def["level"],len(definition)-1)]
                        mark=definition["cs"]
                        if mark>=len(self.info.chars):
                            # An inherited label takes the format of the paragraph mark.
                            shapes=next((c.data for c in node.children if c.tag==0x44),b"")
                            mark=hw.u32(shapes,len(shapes)-4) if len(shapes)>=8 else cs0
                            if mark>=len(self.info.chars):mark=cs0
                        char=self.info.chars[mark]
                        label=definition.get("glyph",definition.get("template",""))
                        distance=marker_advance(label,self.fmt.font(char,0),char["size"]/100,definition["width"],
                                         definition["space"],not definition["prop"]&16,bool(char["prop"]&2),hwp5=True)
                        left,_,indent,_,_=shape_def["margins"]
                        list_geometry(pp,left/200,indent/200,distance,definition["prop"]&8)
                        self.stats["bullet_paragraphs" if heading==3 else "numbered_paragraphs"]+=1
                    else:
                        if heading==3 and reference==0:
                            self.report["issues"].append(dict(
                                severity="warning", code="unresolved_bullet_ref_zero",
                                location=f"Section{self.sec_index}@{node.index}",
                                para_shape_id=idx, head_type=heading, raw_ref=reference,
                                detail="Bullet reference 0 has no defined 1-based bullet; its displayed symbol is unknown."))
                        else:
                            self.issue("warning","undefined_numbering",node,f"Kind {heading}, reference {reference}")
                if first and page_break_pending:
                    set_prop(pp,"pageBreakBefore",val=1)
                    page_break_pending=False
                if first and divide&8 and body:
                    add(add(p,"w:r"),"w:br",type="column")
                first=False
            return p
        leading_list_text=bool(shape_def.get("heading"))
        previous_host_float=False
        block_bottom=title_bottom=float_bottom=0
        keep_spacer=False
        margins_pending=body and not shape_def.get("heading")
        shared_drawing_host=None
        for token_index,(typ,val,cs) in enumerate(items):
            if typ=="text":
                target=link if link is not None else current()
                if leading_list_text and val.startswith(" "):
                    blanks=len(val)-len(val.lstrip(" "))
                    self.fmt.text(target,val[:blanks],cs)
                    # A leading literal blank in an HWP label suffix occupies a half em.
                    rp=target[-1].find(q("w:rPr"))
                    font=rp.find(q("w:rFonts")).get(q("w:ascii"))
                    size=int(rp.find(q("w:sz")).get(q("w:val")))/2
                    delta=.5-(text_em(font,rp.find(q("w:b")) is not None," ") or .5)
                    spacing=rp.find(q("w:spacing"))
                    if delta>0:
                        if spacing is None:
                            spacing=el("w:spacing",val=0)
                            anchor=next(n for n in rp if n.tag in {q("w:w"),q("w:kern"),q("w:position"),q("w:sz")})
                            anchor.addprevious(spacing)
                        spacing.set(q("w:val"),str(int(spacing.get(q("w:val")))+round(20*size*delta)))
                    val=val[blanks:]
                if val:self.fmt.text(target,val,cs)
                leading_list_text=False
            elif typ in ("tab","break"):
                r=add(link if link is not None else current(),"w:r")
                r.append(self.fmt.rpr(cs,0))
                add(r,"w:tab" if typ=="tab" else "w:br")
            elif typ=="field_end":
                if active_comments:
                    self.end_comment(current(),active_comments.pop())
                else:
                    link=None
            elif typ in ("ctrl","unanchored"):
                cid=val.id
                if typ=="unanchored":
                    self.issue("warning","unanchored_control",val,cid)
                if cid=="tbl ":
                    if first and shape_def.get("heading"):
                        current()
                    previous_table=adjacent_table(items,token_index-1)
                    next_table=adjacent_table(items,token_index+1)
                    if previous_table is None:
                        block_bottom=title_bottom=float_bottom=0
                        keep_spacer=False
                    y=hw.flow_offset(val) if body else None
                    paired=y is not None and (side_by_side(val,previous_table) or side_by_side(val,next_table))
                    height=hw.u32(val.data,20)
                    inline=bool(hw.u32(val.data,4)&1)
                    flow=y is not None and not paired
                    follows_float=flow and not page_break_pending and follows_floating_table(parent.iterchildren(reversed=True))
                    if follows_float:
                        # The clear-all break already consumes the deepest peer
                        # from this host, so only reserve the remaining gap.
                        block_bottom=max(block_bottom,float_bottom)
                    gap=max(0,y-block_bottom) if flow and y+height<=self.page_text_height else 0
                    # A one-row heading must travel with its following box, not
                    # a chain of unrelated controls or full-page tables.
                    keep_title=bool(body and (flow or inline) and next_table is not None
                                    and not hw.u32(next_table.data,4)&1
                                    and 0<height<hw.u32(next_table.data,20)<self.page_text_height*.75
                                    and height<=self.page_text_height*.06
                                    and any(c.tag==0x4d and hw.u16(c.data,4)==1 for c in val.children))
                    # With no text paragraph, the first flow table (or its
                    # inline heading) owns both host margins. PARA_SHAPE uses
                    # doubled HWP units, just as in Format.ppr.
                    before=after=0
                    if margins_pending and (flow or inline):
                        margins_pending=False
                        if first and all(k in ("ctrl","unanchored") and c.id in ("tbl ","secd","cold","head","foot") for k,c,_ in items):
                            before,after=(max(0,round(m/10)) for m in shape_def.get("margins",(0,)*5)[3:])
                    has_margins=bool(before or after)
                    if body and (has_margins or gap or follows_float or p is None and (page_break_pending or len(parent) and parent[-1].tag==q("w:tbl"))):
                        spacer=add(parent,"w:p")
                        pp=add(spacer,"w:pPr")
                        if has_margins or keep_spacer or gap or follows_float:
                            add(pp,"w:keepNext")
                        if page_break_pending:
                            add(pp,"w:pageBreakBefore")
                        if has_margins:
                            add(pp,"w:snapToGrid",val=0)
                        line=min(31680,max(1,round(gap/5))) if gap else (1 if has_margins or page_break_pending or previous_host_float or keep_spacer else 20)
                        add(pp,"w:spacing",before=before,after=after,line=line,lineRule="exact")
                        page_break_pending=False
                        add(add(pp,"w:rPr"),"w:sz",val=2)
                        if follows_float:
                            # Force the following block below *both* sides of
                            # the previous float. This is a layout-only break.
                            add(add(spacer,"w:r"),"w:br",type="textWrapping",clear="all")
                    inline_indent=0
                    if body and hw.u32(val.data,4)&1 and shape_def.get("align",0) in (0,1):
                        left,_,first_line,*_=shape_def.get("margins",(0,)*5)
                        inline_indent=(left+max(0,first_line))/2
                        # A block table replaces an inline control. Preserve
                        # the half-em blanks that positioned it on its line.
                        for k,spaces,ci in reversed(items[:token_index]):
                            if k!="text" or spaces.strip(" ") or ci>=len(self.info.chars):break
                            inline_indent+=len(spaces)*self.info.chars[ci]["size"]/2
                    table(self,parent,val,part,width,depth,shape_def.get("align",0),inline_indent,
                          paired=paired,title_bottom=title_bottom,keep_title=keep_title)
                    if body and len(parent) and parent[-1].tag==q("w:tbl"):
                        position=parent[-1].find(q("w:tblPr")+"/"+q("w:tblpPr"))
                        if position is not None:
                            flags=hw.u32(val.data,4)
                            if ((flags>>3)&3!=2 or (flags>>5)&7 or height>=self.page_text_height*.5):
                                self.unsafe_floating_table=True
                            source=next((c for c in val.children if c.tag==0x4d and len(c.data)>=8),None)
                            if (title_bottom and source is not None and hw.u16(source.data,4)>1 and
                                    (flags>>21)&7==0 and next_table is not None and len(next_table.data)>=24):
                                nf=hw.u32(next_table.data,4)
                                if (not nf&1 and (nf>>21)&7==3 and (nf>>3)&3==2 and not (nf>>5)&7
                                        and 0<hw.u32(next_table.data,20)<self.page_text_height*.5):
                                    self.compact_floating_pair=True
                    if flow or inline:
                        block_bottom+=gap+height
                        title_bottom=block_bottom if keep_title else 0
                    keep_spacer=keep_title
                    previous_host_float=(len(parent)>0 and parent[-1].tag==q("w:tbl") and
                                         parent[-1].find(q("w:tblPr")+"/"+q("w:tblpPr")) is not None)
                    if previous_host_float:
                        pos=parent[-1].find(q("w:tblPr")+"/"+q("w:tblpPr"))
                        if pos.get(q("w:vertAnchor"))=="text" and pos.get(q("w:tblpY")) is not None:
                            float_bottom=max(float_bottom,block_bottom+int(pos.get(q("w:tblpY")))*5+height)
                    else:
                        float_bottom=0
                    p=link=None
                    emitted_block=True
                elif cid=="pgnp" and body:
                    prop=hw.u32(val.data,4)
                    pos=(prop>>8)&15
                    chars=[chr(x) if x else "" for x in hw.read("3H",val.data,10)]
                    pending_display=(pos,prop&255,*chars) if 1<=pos<=10 else None
                    self.stats["page_numbers"]+=int(bool(pending_display))
                    if not any(k in ("ctrl","unanchored") and c.id=="nwno" and c.index>val.index for k,c,_ in items):
                        if len(self.body)>self.section_begin:self.new_section("continuous")
                        self.page_display=pending_display
                elif cid=="nwno" and body:
                    if val.index in self.coalesced_restarts:
                        if pending_display:self.page_display=pending_display
                        continue
                    flags=hw.u32(val.data,4)&15
                    value=hw.u16(val.data,8)
                    if flags==0:
                        if len(self.body)>self.section_begin:
                            # A restart on the last heading line belongs to the whole
                            # heading group when that group already begins a new page.
                            group=[]
                            br=None
                            if p is not None and not emitted_block:
                                for candidate in reversed(self.body[self.section_begin:]):
                                    if candidate.tag!=q("w:p") or candidate.find(".//"+q("w:sectPr")) is not None:break
                                    group.insert(0,candidate)
                                    br=candidate.find(q("w:pPr")+"/"+q("w:pageBreakBefore"))
                                    if br is not None and br.get(q("w:val"),"1")!="0":break
                                    if len(group)>=4:break
                                else:br=None
                            if group and br is not None and br.get(q("w:val"),"1")!="0":
                                for item in group:self.body.remove(item)
                                self.new_section("nextPage")
                                br.set(q("w:val"),"0")
                                self.body.extend(group)
                            else:
                                self.new_section("nextPage" if (self.page_display or pending_display) else "continuous")
                        self.page_start(value)
                    elif flags in (1,2):
                        if len(self.body)>self.section_begin:
                            self.new_section("continuous")
                        kind="footnotePr" if flags==1 else "endnotePr"
                        single=set_prop(self.sec,kind)
                        add(single,"w:numStart",val=value)
                        add(single,"w:numRestart",val="eachSect")
                    elif flags in (3,4,5):
                        self.seq_restart[flags]=value
                    elif flags>5:
                        self.restart=value
                    if pending_display:self.page_display=pending_display
                elif cid=="gso ":
                    groups=list_groups(val)
                    block_text=(not hw.u32(val.data,4)&1 and p is not None and
                                (groups or any(child.tag==0x42 for child in val.walk())))
                    if block_text and shared_drawing_host is None:
                        # Paragraphs inside a drawing belong to its textbox.
                        # Only a separate caption list needs its own body flow.
                        shared_drawing_host=body and all(
                            k=="ctrl" and obj.id=="gso " and not hw.u32(obj.data,4)&1
                            and not list_groups(obj) for k,obj,_ in items)
                    if block_text and not shared_drawing_host:
                        dest=add(parent,"w:p")
                        # A split host inherits the line and paragraph mark,
                        # but numbering and page breaks belong to the first part.
                        if body:
                            pp=deepcopy(p.find(q("w:pPr")))
                            for key in ("numPr","sectPr"):
                                prop=pp.find(q("w:"+key))
                                if prop is not None:pp.remove(prop)
                            set_prop(pp,"pageBreakBefore",val=0)
                            spacing=pp.find(q("w:spacing"))
                            if spacing is not None:
                                spacing.set(q("w:before"),"0")
                                spacing.set(q("w:after"),"0")
                            dest.append(pp)
                        p=link=None
                        emitted_block=True
                    else:dest=current()
                    overlay=None
                    if body and token_index==0:
                        if __package__:
                            from .hwp5_shapes import table_overlay
                        else:
                            from hwp5_shapes import table_overlay
                        overlay=table_overlay(node,items,self.sec)
                    if overlay is not None:
                        set_prop(dest.find(q("w:pPr")),"keepNext",val=1)
                    shape(self,dest,val,part,width,depth,overlay=overlay)
                    for _,paras in groups:
                        if paras:
                            self.paras(parent,paras,part,width,depth)
                            p=link=None
                            emitted_block=True
                elif cid in ("fn  ","en  "):
                    self.note(current(),val,"footnote" if cid=="fn  " else "endnote",cs)
                elif cid in ("head","foot") and not body:
                    self.header(val)
                elif cid=="eqed":
                    for eq in (c for c in val.children if c.tag==0x58):
                        script=hw.bstr(eq.data,4)[0]
                        omml,problem=equation(script)
                        current().append(omml)
                        self.stats["equations"]+=1
                        self.issue("warning" if problem else "info","equation_fallback" if problem else "equation_script",
                                   eq,script+(" | "+problem if problem else ""))
                    for _,paras in list_groups(val):
                        self.paras(parent,paras,part,width,depth)
                        p=link=None
                        emitted_block=True
                elif cid=="%fmu":
                    command=hw.bstr(val.data,9)[0]
                    match=re.search(r"=?\s*SUM\s*\((ABOVE|[?A-Z]+\d+:[?A-Z]+\d+)\)",command,re.I)
                    if match:
                        col=self.cell_column+1
                        letters=""
                        while col:
                            col,n=divmod(col-1,26)
                            letters=chr(65+n)+letters
                        argument=match[1].upper().replace("?",letters)
                        link=add(current(),"w:fldSimple",instr=f'=SUM({argument}) \\# "#,##0"')
                    else:self.issue("warning","unsupported_cell_formula",val,command)
                elif cid=="%hlk":
                    command=hw.bstr(val.data,9)[0]
                    target=command_target(command)
                    if target:
                        if re.match(r"^[a-z][\w+.-]*:",target,re.I) or "://" in target:
                            target=external_uri(target)
                            if target is None:
                                self.issue("warning","malformed_hyperlink_skipped",val,"Invalid external hyperlink target")
                                link=None
                                continue
                            attrs={"r:id":part.relate_to(target,REL+"hyperlink",True)}
                        else:
                            attrs={"anchor":self._bookmark_target(target.lstrip("#?"))}
                        link=add(current(),"w:hyperlink",**attrs)
                        self.stats["hyperlinks"]+=1
                elif cid=="bokm":
                    name=self._source_bookmark(val)
                    if name:
                        self.bookmark_id+=1
                        safe=self._bookmark_definition(name)
                        add(current(),"w:bookmarkStart",id=self.bookmark_id,name=safe)
                        add(current(),"w:bookmarkEnd",id=self.bookmark_id)
                elif cid=="atno":
                    k=hw.u32(val.data,4)&15
                    num,_,pre,post=hw.read("4H",val.data,8)
                    parent_p=current()
                    if pre:
                        literal(add(parent_p,"w:r"),chr(pre))
                    if k in (1,2) and part is self.notes.get("footnote" if k==1 else "endnote"):
                        add(add(parent_p,"w:r"),"w:footnoteRef" if k==1 else "w:endnoteRef")
                    elif k==0:
                        field(parent_p,"PAGE",num)
                        self.stats["page_numbers"]+=1
                    elif k in (3,4,5):
                        start=self.seq_restart.pop(k,None)
                        command="SEQ "+{3:"Figure",4:"Table",5:"Equation"}[k]
                        field(parent_p,command+(f" \\r {start}" if start is not None else ""),num)
                    if post:
                        literal(add(parent_p,"w:r"),chr(post))
                elif cid in ("tdut","tcps"):
                    text,pos=hw.bstr(val.data,4)
                    self.fmt.text(current(),translate_control(text,cid),cs)
                    if cid=="tdut":
                        annotation=hw.bstr(val.data,pos)[0]
                        if annotation:
                            r=add(current(),"w:r")
                            add(add(r,"w:rPr"),"w:vertAlign",val="superscript")
                            literal(r,translate_control(annotation,"tdut"))
                elif cid=="form":
                    label=hw.form_control_text(val)
                    if label:
                        target=link if link is not None else current()
                        if label[0] in ("☐","☑","○","◉"):
                            r=add(target,"w:r")
                            rp=self.fmt.rpr(cs,0)
                            rf=rp.find(q("w:rFonts"))
                            if rf is not None:
                                for slot in ("ascii","hAnsi","eastAsia","cs"):
                                    rf.set(q("w:"+slot),"Segoe UI Symbol")
                            r.append(rp)
                            literal(r,label[0])
                            if len(label)>1:
                                self.fmt.text(target,label[1:],cs)
                        else:
                            self.fmt.text(target,label,cs)
                elif cid=="%unk":
                    command=hw.bstr(val.data,9)[0] if len(val.data)>=11 else ""
                    if command.startswith("MEMO/"):
                        parts=command.split("/")
                        memo_id=int(parts[2]) if len(parts)>2 and parts[2].isdigit() else None
                        author=parts[5] if len(parts)>5 and parts[5] else "HWP"
                        cid_num=self.start_comment(current(),memo_id,author) if memo_id is not None else None
                        if cid_num is not None:
                            active_comments.append(cid_num)
                elif cid not in ("secd","cold","head","foot","nwno","pghd","pgnp"):
                    for _,paras in list_groups(val):
                        self.paras(parent,paras,part,width,depth)
                        p=link=None
                        emitted_block=True
        while active_comments:
            self.end_comment(current(),active_comments.pop())
        if p is None and not emitted_block:
            current()
        if depth and p is not None and shape_def and not shape_def["tab"] and any(k=="tab" for k,_,_ in items):
            fit_literal_leader(p,width,[v for k,v,_ in items if k=="tab"])
        if body and p is not None and not items and not shape_def.get("heading") and not divide and len(p)==1:
            self.last_empty_body=p
        if depth and p is not None and items and all(k in ("text","break","field_end") or
                k in ("ctrl","unanchored") and v.id=="%fmu" or
                k in ("ctrl","unanchored") and v.id=="cold" and (hw.u16(v.data,4)>>2&255)<=1 for k,v,_ in items):
            seg=next((c.data for c in node.children if c.tag==0x45),b"")
            groups=[[]]
            for run in line_runs(p):
                if run.find(q("w:br")) is not None:groups.append([])
                else:groups[-1].append(run)
            if len(seg)==36*len(groups):
                for i,runs in enumerate(groups):
                    raw_width=hw.read("i",seg,36*i+28)[0]
                    if raw_width>0:fit_line(p,min(width,raw_width),runs=runs)
            elif len(groups)==1 and numeric_line(p):
                fit_line(p,width,runs=groups[0])
        for child in hw.paragraphs(node):
            self.paragraph(parent,child,part,width,depth)

        return next_credit

    def save(self,path):
        # Even/odd is a document-wide setting. Earlier "both" headers must already
        # carry their even reference if any later section uses separate page faces.
        for name in self.source.sections:
            if any((hw.fourcc(d) in ("head","foot") and hw.u32(d,4)&3 or
                    hw.fourcc(d)=="pgnp" and (hw.u32(d,4)>>8)&15 in (7,8,9,10))
                   for tag,_,d in hw.records(self.source.stream(name)) if tag==0x47):
                self.doc.settings.odd_and_even_pages_header_footer=True
                break
        for name in self.source.sections:
            root = hw.tree(self.source.stream(name))
            self.memo_defs.update(hw.memo_groups(root))
            for node in root.walk():
                if node.tag == 0x47 and node.id == "bokm":
                    raw = self._source_bookmark(node)
                    if raw:
                        self.explicit_bookmarks[raw] = None
            del root
        # Reserve names before emitting forward links. Keep already valid names
        # ahead of names that need punctuation replacement or truncation.
        for raw in sorted(self.explicit_bookmarks, key=lambda value: value != self.bookmark_name(value)):
            self._bookmark_target(raw)
        for i,name in enumerate(self.source.sections):
            if i:
                self.new_section("nextPage")
            self.sec_index=i
            self.coalesced_restarts=set()
            self.cols=None
            self.stats["sections"]+=1
            self.paras(self.body,hw.paragraphs(hw.tree(self.source.stream(name))),self.doc.part,self.width,0)
        self.finish_section()
        self.body.append(self.sec)
        if self.compact_floating_pair and not self.unsafe_floating_table:
            compat=self.doc.settings.element.find(q("w:compat"))
            before=compat.find(q("w:useFELayout"))
            compat.insert(compat.index(before) if before is not None else len(compat),el("w:doNotBreakWrappedTables"))
        for frame in self.flow_frames:
            # Some floating full-page boxes sit over dozens of otherwise empty
            # positioning lines. Word already consumed their height in its table.
            blanks=[]
            for item in frame.itersiblings():
                if item.tag!=q("w:p") or any(c.tag!=q("w:pPr") for c in item):break
                pp=item.find(q("w:pPr"))
                if pp is None or pp.find(q("w:numPr")) is not None:break
                blanks.append(pp)
            if len(blanks)>=6:
                for pp in blanks:
                    set_prop(pp,"spacing",before=0,after=0,line=20,lineRule="exact")
                set_prop(blanks[-1],"pageBreakBefore",val=1)
        for tbl,tall in self.padded_tables:
            following=tbl.getnext()
            if not tall:
                if following is None or following.tag!=q("w:p"):continue
                text="".join(following.itertext(q("w:t"))).lstrip()
                if not re.match(r"주\s*\)\s*1[.)]",text):continue
            for row in tbl.findall(q("w:tr")):
                if any(a.get("behindDoc")=="1" and a.get("layoutInCell")=="1" for a in row.iter(q("wp:anchor"))):
                    continue
                h=row.find(q("w:trPr")+"/"+q("w:trHeight"))
                if h is None or h.get(q("w:hRule"))!="atLeast":continue
                pads=[]
                for mar in row.findall(q("w:tc")+"/"+q("w:tcPr")+"/"+q("w:tcMar")):
                    pads.append(sum(int(m.get(q("w:w"),0)) for m in mar if m.tag in (q("w:top"),q("w:bottom"))))
                h.set(q("w:val"),str(max(1,int(h.get(q("w:val")))-min(pads,default=0))))
        unicode_list_labels(self.lists.root)
        # Identity-only character styles keep direct run formatting intact.
        # Matching the name to the ID keeps it stable when Word resaves it.
        for style_id in self.fmt.style_fonts:
            style = add(self.doc.styles.element, "w:style", type="character",
                        styleId=style_id, customStyle=1)
            add(style, "w:name", val=style_id)
            add(style, "w:semiHidden")
        unique_style_names(self.doc.styles.element)
        self.doc.save(path)


@guarded_conversion
def convert_to_docx(input_path: str | os.PathLike, output_path: str | os.PathLike, *,
                    accept_revisions: bool = True, strict: bool = False) -> dict:
    """Convert a binary HWP into a new DOCX, published atomically without replacing a caller file."""
    src=Path(input_path).resolve(strict=True)
    out=Path(output_path).resolve()
    if out.exists():
        raise FileExistsError(str(out))
    reject_hwpml(src)
    checkpoint()
    source=hw.HwpFile(src)
    tmp=None
    try:
        report=dict(format="hwp5",input_path=str(src),input_sha256=sha(src),output_path=str(out),version=source.version,
                    stats=dict.fromkeys(STATS,0),font_substitutions={},issues=[])
        if not accept_revisions and source.flags & (1<<14):
            report["issues"].append(dict(severity="warning",code="hwp_revision_history_unavailable",
                location="FileHeader",detail="Stored paragraph text is exported. Binary revision history cannot be reconstructed from the verified record layouts."))
        engine=Engine(source,report)
        with tempfile.NamedTemporaryFile(dir=out.parent,prefix="."+out.name+".",suffix=".tmp",delete=False) as f:
            tmp=Path(f.name)
        engine.save(tmp)
        if __package__:
            from .source_fonts import embed
        else:
            from source_fonts import embed
        counts = engine.source_font_counts if any(engine.source_font_counts.values()) else engine.source_font_fallback_counts
        embed(tmp, counts, report["font_substitutions"], style_fonts=engine.fmt.style_fonts)
        if strict and any(item["severity"]!="info" for item in report["issues"]):
            raise ValueError("Strict conversion: "+str([i for i in report["issues"] if i["severity"]!="info"][:3]))
        with ZipFile(tmp) as z:
            bad=z.testzip()
            if bad:
                raise ValueError("Invalid DOCX output part "+bad)
        report["output_sha256"]=sha(tmp)
        checkpoint()
        publish(tmp, out, False)
        return report
    finally:
        source.ole.close()
        if tmp is not None:
            tmp.unlink(missing_ok=True)
