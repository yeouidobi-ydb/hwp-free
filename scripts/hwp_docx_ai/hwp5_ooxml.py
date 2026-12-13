"""WordprocessingML formatting, list definitions and picture containers."""
import re
import unicodedata
from copy import deepcopy
from functools import lru_cache
from pathlib import Path

from docx.oxml.ns import nsmap as DOCX_NS
from lxml import etree as ET

if __package__:
    from .pua_map import PUA, hwp5_pua_font, legacy_symbol_font, pua_spans, translate_pua
else:
    from pua_map import PUA, hwp5_pua_font, legacy_symbol_font, pua_spans, translate_pua

NS = dict(DOCX_NS, v="urn:schemas-microsoft-com:vml", o="urn:schemas-microsoft-com:office:office",
          wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
          xml="http://www.w3.org/XML/1998/namespace")
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CTYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml."
INVALID = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


@lru_cache(maxsize=512)
def q(tag):
    ns, local=tag.split(":")
    return "{%s}%s"%(NS[ns],local)


def el(tag, **attrs):
    ns=tag.split(":")[0]
    elem=ET.Element(q(tag),nsmap={ns:NS[ns]})
    for key,value in attrs.items():
        if value is not None:
            elem.set(q(key) if ":" in key else q(ns+":"+key) if ns in ("w","m") else key,str(value))
    return elem


def add(parent,tag,**attrs):
    child=el(tag,**attrs)
    parent.append(child)
    return child


def literal(parent,text,*,map_pua=True):
    if text:
        node=add(parent,"w:t")
        node.text=INVALID.sub("\ufffd",translate_pua(text) if map_pua else text)
        if text!=text.strip():
            node.set(q("xml:space"),"preserve")
    return parent


def field(parent,instruction,cached):
    f=add(parent,"w:fldSimple",instr=instruction)
    literal(add(f,"w:r"),str(cached))


if __package__:
    from .font_metrics import fonts, win_span, text_em, resolve_face, advance, contextual_groups
else:
    from font_metrics import fonts, win_span, text_em, resolve_face, advance, contextual_groups


def list_geometry(pr, left, indent, distance, auto):
    marker = left + max(indent,0)
    first = marker + distance
    continuation = left + max(-indent,0) + (distance if auto else 0)
    ind = pr.find(q("w:ind"))
    if ind is None:
        ind=el("w:ind")
        following=next((v for v in pr if v.tag in (q("w:jc"),q("w:rPr"),q("w:sectPr"))),None)
        if following is None:pr.append(ind)
        else:following.addprevious(ind)
    ind.attrib.pop(q("w:firstLine"),None)
    ind.set(q("w:left"),str(round(20*continuation)))
    ind.set(q("w:hanging"),str(max(0,round(20*continuation)-round(20*marker))))
    tabs = pr.find(q("w:tabs"))
    if tabs is None:
        tabs=el("w:tabs")
        at=next((i for i,v in enumerate(pr) if v.tag in (q("w:autoSpaceDE"),q("w:spacing"),q("w:snapToGrid"),q("w:ind"))),len(pr))
        pr.insert(at,tabs)
    pos=round(20*first)
    for old in list(tabs):
        stop=int(old.get(q("w:pos")))
        if stop==pos:
            tabs.remove(old)
        elif round(20*marker)<stop<pos:
            # A nearer style or paragraph tab would capture the label's suffix first.
            old.set(q("w:val"),"clear")
            old.attrib.pop(q("w:leader"),None)
    add(tabs,"w:tab",val="left",pos=pos)
    tabs[:]=sorted(tabs,key=lambda v:int(v.get(q("w:pos"))))


AMOUNT = re.compile(r"\s*\(?\s*[+−-]?\s*[₩￦$€£¥]?\s*\d[\d,]*(?:\.\d+)?(?:\s*(?:%|원|천원|만원|억원))?\s*\)?\s*")


def line_runs(p):
    for child in p:
        if child.tag==q("w:r"):
            yield child
        elif child.tag==q("w:fldSimple"):
            yield from child.findall(q("w:r"))


def numeric_line(p):
    return bool(AMOUNT.fullmatch("".join(n.text or "" for r in line_runs(p) for n in r.findall(q("w:t")))))


PENDING={}


def fit_numeric_cell(p,ind,segments):
    """Keep a lone amount on one line without spreading it across its cell.

    Word's fit-text guarantees a single line, but it also stretches a short
    number to the full cell width, which prints as "2 2 1 , 0 0 0" and reads as
    separate tokens in the PDF text. Size the left and right padding so the area
    fit-text fills is the estimated width of the number itself.
    """
    cell=p.getparent()
    cp=cell.find(q("w:tcPr"))
    if cp is None or len(cell)!=2 or cp.find(q("w:textDirection")) is not None:
        return False
    span=cp.find(q("w:tcW"))
    align=p.find(q("w:pPr")+"/"+q("w:jc"))
    align=align.get(q("w:val")) if align is not None else "left"
    if span is None or span.get(q("w:type"),"dxa")!="dxa" or align=="distribute":
        return False
    margin=cp.find(q("w:tcMar"))
    row=cell.getparent()
    table=row.getparent() if row is not None else None
    pad={}
    for side in ("left","right"):
        node=margin.find(q("w:"+side)) if margin is not None else None
        if node is None and table is not None:
            node=table.find(q("w:tblPr")+"/"+q("w:tblCellMar")+"/"+q("w:"+side))
        pad[side]=int(node.get(q("w:w"),0)) if node is not None else 108
    lead,trail=pad["left"],pad["right"]
    if ind is not None:
        # Fold paragraph indents into the padding so the fitted area is exact.
        lead+=int(ind.get(q("w:left"),0))+int(ind.get(q("w:firstLine"),0))-int(ind.get(q("w:hanging"),0))
        trail+=int(ind.get(q("w:right"),0))
    lead,trail=max(0,lead),max(0,trail)
    least=min(lead,16),min(trail,16)
    cell_width=int(span.get(q("w:w")))
    most=cell_width-sum(least)
    slack=1.03
    text=sum(glyphs+gaps for _,_,_,glyphs,gaps in segments)/5
    if most<=0 or text<=0:
        return False
    if text*slack>most:
        factor=most/(text*slack)
        text=0.
        for rp,ratio,pct,glyphs,gaps in segments:
            if ratio is None:
                ratio=el("w:w")
                idx=next((i for i,c in enumerate(rp) if c.tag in (q("w:kern"),q("w:position"),q("w:sz"),q("w:shd"),q("w:fitText"))),len(rp))
                rp.insert(idx,ratio)
            scaled=min(pct,max(65,round(pct*factor)))
            ratio.set(q("w:val"),str(scaled))
            text+=(glyphs*scaled/pct+gaps)/5
    room=min(most,max(1,round(text*slack)))
    extra=cell_width-room-lead-trail
    if extra>=0:
        if align in ("right","end"):lead+=extra
        elif align=="center":lead+=extra//2;trail+=extra-extra//2
        else:trail+=extra
    else:
        give=lead-least[0],trail-least[1]
        cut=min(give[0],round(-extra*give[0]/max(1,sum(give))))
        cut=max(cut,-extra-give[1])
        lead-=cut;trail-=-extra-cut
    if margin is None:
        margin=el("w:tcMar")
        anchor=next((x for x in cp if x.tag in (q("w:textDirection"),q("w:tcFitText"),q("w:vAlign"),q("w:hideMark"))),None)
        if anchor is None:cp.append(margin)
        else:anchor.addprevious(margin)
    for side,value in (("left",lead),("right",trail)):
        node=margin.find(q("w:"+side))
        if node is None:
            node=el("w:"+side,type="dxa")
            if side=="left":
                top=margin.find(q("w:top"))
                if top is None:margin.insert(0,node)
                else:top.addnext(node)
            else:margin.append(node)
        node.set(q("w:w"),str(max(0,value)))
        node.set(q("w:type"),"dxa")
    if ind is not None:
        for key in ("left","right","firstLine"):ind.set(q("w:"+key),"0")
        ind.attrib.pop(q("w:hanging"),None)
    if cp.find(q("w:tcFitText")) is None:
        anchor=next((x for x in cp if x.tag in (q("w:vAlign"),q("w:hideMark"))),None)
        fit=el("w:tcFitText")
        if anchor is None:cp.append(fit)
        else:anchor.addprevious(fit)
    return True


def fit_line(p,width,props=None,runs=None):
    """Fit only a source-proven single line that exceeds the physical text area."""
    segments=[]
    total=0.
    numeric=numeric_line(p) and p.getparent() is not None and p.getparent().tag==q("w:tc")
    ind=None
    if numeric:
        ind=p.find(q("w:pPr")+"/"+q("w:ind"))
        if ind is not None:
            width-=5*sum(int(ind.get(q("w:"+k),0)) for k in ("left","right","firstLine"))
            width+=5*int(ind.get(q("w:hanging"),0))
    for r in line_runs(p) if runs is None else runs:
        value=r.find(q("w:t"))
        if value is None or not value.text:
            return
        rp=r.find(q("w:rPr"))
        if rp is None:
            return
        inherited=props(rp) if props else rp
        face=inherited.find(q("w:rFonts"))
        size=inherited.find(q("w:sz"))
        if face is None or size is None:
            return
        em=text_em(face.get(q("w:ascii"),""),(b:=inherited.find(q("w:b"))) is not None and b.get(q("w:val"))!="0",value.text)
        if em is None:
            return
        ratio=rp.find(q("w:w"))
        base_ratio=inherited.find(q("w:w"))
        pct=int(base_ratio.get(q("w:val"))) if base_ratio is not None else 100
        sp=rp.find(q("w:spacing"))
        glyphs=em*int(size.get(q("w:val")))*50*pct/100
        gaps=0
        if sp is None:sp=inherited.find(q("w:spacing"))
        if sp is not None:
            gaps=int(sp.get(q("w:val")))*5*len(value.text)
        total+=glyphs+gaps
        segments.append((rp,ratio,pct,glyphs,gaps))
    if width<=0 or total<=width*(.90 if numeric else .94):
        return
    if numeric and len(segments)==sum(1 for _ in line_runs(p)):
        cell=p.getparent()
        if len(cell)==2 and cell not in PENDING:
            # Paragraphs arrive one at a time, so the cell may still gain content.
            PENDING[cell]=(p,ind,segments,width,total)
            return
    squeeze(segments,width*(.88 if numeric else .92)/total,65 if numeric else 75)


def squeeze(segments,factor,floor):
    for rp,ratio,pct,_,_ in segments:
        if ratio is None:
            ratio=el("w:w")
            idx=next((i for i,c in enumerate(rp) if c.tag in (q("w:kern"),q("w:position"),q("w:sz"),q("w:shd"),q("w:fitText"))),len(rp))
            rp.insert(idx,ratio)
        ratio.set(q("w:val"),str(min(pct,max(floor,round(pct*factor)))))


def settle_numeric_cell(cell):
    """Fit a lone amount once its table cell is complete; table builders call this per cell."""
    plan=PENDING.pop(cell,None)
    if plan is None:
        return
    p,ind,segments,width,total=plan
    if len(cell)==2 and fit_numeric_cell(p,ind,segments):
        return
    squeeze(segments,width*.88/total,65)


def fit_literal_leader(p,width,payloads):
    """Keep the source's literal dots, tab count, and page text on a single stored line."""
    runs=p.findall(q("w:r"))
    split=next((i for i,r in enumerate(runs) if r.find(q("w:tab")) is not None),None)
    if split is None:return
    tail=runs[max(i for i,r in enumerate(runs) if r.find(q("w:tab")) is not None)+1:]
    if not re.fullmatch(r"\s*\.{5,}\s*\d+\s*","".join(v.text or "" for r in tail for v in r.findall(q("w:t")))):
        return
    pp=p.find(q("w:pPr"))
    tabs=pp.find(q("w:tabs"))
    if tabs is None or not payloads:return
    ind=pp.find(q("w:ind"))
    budget=width/5-int(ind.get(q("w:right"),0))
    target=round(budget*.565)
    fit_line(p,(budget-target)*5,runs=tail)
    fit_line(p,(target-50)*5,runs=runs[:split])
    used=0
    for r in runs[:split]:
        rp=r.find(q("w:rPr"));v=r.find(q("w:t"))
        if rp is None or v is None:continue
        face=rp.find(q("w:rFonts")).get(q("w:ascii"))
        ratio=rp.find(q("w:w"));space=rp.find(q("w:spacing"))
        size=int(rp.find(q("w:sz")).get(q("w:val")))
        used+=(text_em(face,rp.find(q("w:b")) is not None,v.text or "") or 0)*size*10*(int(ratio.get(q("w:val"))) if ratio is not None else 100)/100
        if space is not None:used+=len(v.text or "")*int(space.get(q("w:val")))
    start=min(target-30,max(0,round(used)+30))
    total=sum(payloads)
    if total<=0:return
    for old in list(tabs):tabs.remove(old)
    consumed=0
    for distance in payloads:
        consumed+=distance
        add(tabs,"w:tab",val="left",pos=round(start+(target-start)*consumed/total))


def rgb(c):
    return "%02X%02X%02X"%(c&255,(c>>8)&255,(c>>16)&255)


BORDERS=("nil","single","dashed","dotted","dotDash","dotDotDash","dashed","dotted","double",
         "thinThickSmallGap","thickThinSmallGap","thinThickThinSmallGap","wave","doubleWave",
         "threeDEmboss","threeDEngrave","outset","inset")
WIDTHS=(.1,.12,.15,.2,.25,.3,.4,.5,.6,.7,1,1.5,2,3,4,5)
UNDER=("single","dash","dotted","dotDash","dotDotDash","dashLong","dotted","double",
       "double","double","thick","wave","wavyDouble","thick","thick")
NUMFORMAT=("decimal","decimalEnclosedCircle","upperRoman","lowerRoman","upperLetter","lowerLetter",
           "upperLetter","lowerLetter","ganada","ganada","chosung","chosung","koreanCounting",
           "ideographTraditional","ideographEnclosedCircle","ideographZodiac","ideographZodiacTraditional")

def unicode_list_labels(root):
    for label in root.iter(q("w:lvlText")):
        raw=label.get(q("w:val"),"")
        mapped=translate_pua(raw)
        if raw==mapped:continue
        label.set(q("w:val"),mapped)
        props=label.getparent().find(q("w:rPr"))
        if props is None:props=add(label.getparent(),"w:rPr")
        fonts=props.find(q("w:rFonts"))
        if fonts is None:
            fonts=el("w:rFonts")
            props.insert(int(props.find(q("w:rStyle")) is not None),fonts)
        for slot in ("ascii","hAnsi","eastAsia","cs"):fonts.set(q("w:"+slot),"Segoe UI Symbol")


@lru_cache(maxsize=128)
def has_symbol(name,char):
    path=fonts().get(name.lower())
    if not path:
        return False
    if (0xe000<=ord(char)<=0xf8ff or ord(char)>=0xf0000) and "hnc" in (part.lower() for part in Path(path[0]).parts):
        return False
    from fontTools.ttLib import TTFont
    with TTFont(path[0],fontNumber=path[1],lazy=True) as font:
        return any(ord(char) in t.cmap for t in font["cmap"].tables)


@lru_cache(maxsize=65536)
def language(ch):
    n=ord(ch)
    if 0xac00<=n<=0xd7ff or 0x1100<=n<=0x11ff or 0x3130<=n<=0x318f:
        return 0
    if 0x3400<=n<=0x9fff or 0xf900<=n<=0xfaff or 0x20000<=n<=0x323af:
        return 2
    if 0x3040<=n<=0x30ff or 0x31f0<=n<=0x31ff or 0xff66<=n<=0xff9f:
        return 3
    if 0xe000<=n<=0xf8ff or n>=0xf0000:
        return 6
    if n<256 or "LATIN" in unicodedata.name(ch,""):
        return 1
    return 5 if unicodedata.category(ch)[0] in "SP" else 4


def border(tag,line,distance=None):
    kind,thick,color=line
    width=WIDTHS[min(thick,15)]*72*8/25.4
    # OOXML double uses two strokes and an equal gap; HWP specifies total width.
    size=max(4,min(96,round(width/3))) if kind==8 else max(2,min(96,round(width)))
    return el("w:"+tag,val=BORDERS[kind] if kind<len(BORDERS) else "single",
              sz=size,color=rgb(color),
              space=None if distance is None else max(0,min(31,round(distance/100))))


def shade(bf):
    if not bf or "image" in bf:
        return None
    bg=bf.get("background",0xffffffff)
    fg=bf.get("foreground",0xffffffff)
    key=bf.get("pattern",0xffffffff)
    patterns=("horzStripe","vertStripe","reverseDiagStripe","diagStripe","horzCross","diagCross")
    if bg>>24==0xff and "gradient" in bf:
        colors=bf["gradient"]["colors"]
        if colors:
            bg=colors[0]
    if bg>>24==0xff and key>=len(patterns):
        return None
    return el("w:shd",val=patterns[key] if key<len(patterns) else "clear",
              fill=rgb(bg) if bg>>24!=0xff else "auto",color=rgb(fg) if fg>>24!=0xff else "auto")


def set_borders(pr,bf,kind,dist=None,continuation=None):
    if not bf:
        return
    lines=bf["lines"]
    sides=(("top",2),("left",0),("bottom",3),("right",1))
    draw=any(line[0] for line in lines[:4]) or kind=="tcBorders"
    if draw:
        block=add(pr,"w:"+kind)
        for side,i in sides:
            line=lines[i]
            if continuation and ((side=="top" and continuation[0]) or (side=="bottom" and continuation[1])):
                line=(0,0,0)
            block.append(border(side,line,dist[i] if dist else None))
        if kind=="tcBorders" and lines[4][0]:
            if bf["backslash"]:
                block.append(border("tl2br",lines[4]))
            if bf["slash"]:
                block.append(border("tr2bl",lines[4]))
    s=shade(bf)
    if s is not None:
        pr.append(s)


class Format:
    def __init__(self,info,report):
        self.info=info
        self.report=report
        self.style_fonts={}
        self.font_style_ids={}
        self.run_cache={}
        self.para_cache={}

    def font(self,cs,lang):
        names=self.info.fonts[lang]
        idx=cs["face"][lang]
        name=names[idx] if idx<len(names) else ""
        primary=self.font(cs,0) if lang else None
        candidate=resolve_face(name,primary,lang)
        if name and name!=candidate:
            self.report["font_substitutions"][name]=candidate
        return candidate

    def rpr(self,idx,lang):
        key=idx,lang
        if key in self.run_cache:
            return deepcopy(self.run_cache[key])
        pr=el("w:rPr")
        if idx>=len(self.info.chars):
            return pr
        c=self.info.chars[idx]
        flags=c["prop"]
        name=self.font(c,lang)
        add(pr,"w:rFonts",ascii=name,hAnsi=name,eastAsia=name,cs=name,hint="eastAsia" if lang in (0,2,3) else "default")
        size=max(2,min(3276,round(c["size"]*(c["rel"][lang] or 100)/5000)))
        family=self.info.fonts[lang]
        heavy=c["face"][lang]<len(family) and "견고딕" in family[c["face"][lang]]
        for tag,active in (("b",flags&2 or heavy),("i",flags&1),("dstrike" if flags>>26&15==7 else "strike",
                            flags>>18&7 and flags>>26&15!=15),("outline",flags>>8&7),("shadow",flags>>11&3),
                           ("emboss",flags&8192),("imprint",flags&16384)):
            if active:
                add(pr,"w:"+tag)
        if c["color"]!=0xffffffff:
            add(pr,"w:color",val=rgb(c["color"]))
        if c["spacing"][lang]:
            add(pr,"w:spacing",val=round(size*10*c["spacing"][lang]*(.5 if lang==1 else 1)/100))
        if c["ratio"][lang] not in (0,100):
            add(pr,"w:w",val=min(600,c["ratio"][lang]))
        if flags & (1<<30):
            add(pr,"w:kern",val=2)
        if c["offset"][lang]:
            add(pr,"w:position",val=round(-size*c["offset"][lang]/100))
        add(pr,"w:sz",val=size)
        add(pr,"w:szCs",val=size)
        us=flags>>4&15
        if flags>>2&3 and us!=15:
            add(pr,"w:u",val=UNDER[us],color="auto" if c["underline"]==0xffffffff else rgb(c["underline"]))
        bf=self.bf(c["border"])
        if bf:
            line=next((line for line in bf["lines"][:4] if line[0]),None)
            if line:
                pr.append(border("bdr",line))
        shading=shade(bf)
        if c["shade"]!=0xffffffff:
            shading=el("w:shd",val="clear",fill=rgb(c["shade"]))
        if shading is not None:
            pr.append(shading)
        if flags & 0x18000:
            add(pr,"w:vertAlign",val="superscript" if flags&0x8000 else "subscript")
        emphasis=flags>>21&15
        if emphasis:
            add(pr,"w:em",val={1:"dot",2:"circle",3:"comma",4:"underDot",5:"underDot",6:"dot"}.get(emphasis,"dot"))
        self.run_cache[key]=pr
        return deepcopy(pr)

    def bf(self,index):
        return self.info.borders[index] if 0<index<len(self.info.borders) else None

    def font_style(self, cs, lang, props):
        # Word stores one resolved face for the whole run. Keep the original
        # seven-script mapping separately, including many-to-one substitutions.
        fonts = props.find(q("w:rFonts"))
        if fonts is None or cs >= len(self.info.chars):
            return None
        name = fonts.get(q("w:eastAsia"))
        if not name:
            return None
        indices = self.info.chars[cs]["face"]
        names = self.info.fonts[lang]
        if indices[lang] >= len(names) or not names[indices[lang]]:
            return None
        key = (tuple(indices), name)
        if key not in self.font_style_ids:
            slots = ("hangul", "latin", "hanja", "japanese", "other", "symbol", "user")
            originals = {slot: names[idx] for slot, names, idx in
                         zip(slots, self.info.fonts, indices) if idx < len(names) and names[idx]}
            style_id = f"H5Run{len(self.style_fonts)}"
            self.style_fonts[style_id] = (name, originals)
            self.font_style_ids[key] = style_id
        return self.font_style_ids[key]

    def text(self,p,value,cs):
        face=hwp5_pua_font(self.info,cs)
        for fragment,changed in pua_spans(value,face):
            for lang,chars in contextual_groups(fragment,language,1):
                r=add(p,"w:r")
                rp=self.rpr(cs,lang)
                if changed and legacy_symbol_font(face):
                    rf=rp.find(q("w:rFonts"))
                    if rf is not None:
                        for slot in ("ascii","hAnsi","eastAsia","cs"):
                            rf.set(q("w:"+slot),"Segoe UI Symbol")
                if not changed:
                    style_id = self.font_style(cs, lang, rp)
                    if style_id:
                        rp.insert(0, el("w:rStyle", val=style_id))
                r.append(rp)
                space=rp.find(q("w:spacing"))
                if space is not None and re.search(r"[\d,.]",chars):
                    space.set(q("w:val"),str(max(-8,int(space.get(q("w:val"))))))
                literal(r,chars,map_pua=False)

    def ppr(self,idx,cs,width,inside_cell=False):
        key=idx,cs,width,inside_cell
        if key in self.para_cache:
            return deepcopy(self.para_cache[key])
        pr=el("w:pPr")
        if idx>=len(self.info.paras):
            return pr
        s=self.info.paras[idx]
        prop=s["prop"]
        for tag,bit in (("keepNext",17),("keepLines",18),("pageBreakBefore",19),("widowControl",16)):
            add(pr,"w:"+tag,val=(prop>>bit)&1)
        set_borders(pr,self.bf(s["border"]),"pBdr",s["distances"])
        l,r,indent,before,after=s["margins"]
        if inside_cell and not s["heading"] and (l-min(indent,0))/2>width*.75:
            l=indent=0
        if s["tab"]<len(self.info.tabs):
            tab=self.info.tabs[s["tab"]]
            # TAB_DEF uses twice the physical HWPUNIT coordinate, like PARA_SHAPE margins.
            stops={round(pos/10):(("left","right","center","decimal")[min(kind,3)],
                       {1:"underscore",2:"hyphen",3:"dot",4:"middleDot",5:"middleDot",6:"hyphen",7:"dot"}.get(leader,"none"))
                       for pos,kind,leader,_ in tab["stops"]}
            if width:
                # A leader is relative to the column or cell's printable edge.
                right_edge = max(1, round(width/5 - r/10))
                stops = {(min(pos, right_edge) if kind == "right" and leader != "none" else pos): (kind, leader)
                         for pos, (kind, leader) in stops.items()}
            if tab["flags"]&1 and indent<0:
                stops.setdefault(round(-indent/10),("left","none"))
            if tab["flags"]&2 and width:
                stops.setdefault(max(1,round(width/5-r/10)),("right","none"))
            stops = {pos: value for pos, value in stops.items() if -31680 <= pos <= 31680}
            if stops:
                tabs=add(pr,"w:tabs")
                for pos,(kind,leader) in sorted(stops.items()):
                    add(tabs,"w:tab",pos=pos,val=kind,leader=leader)
        add(pr,"w:autoSpaceDE",val=int(bool(s["prop2"]&16)))
        add(pr,"w:autoSpaceDN",val=int(bool(s["prop2"]&32)))
        add(pr,"w:snapToGrid",val=0)
        t,v=s["line_type"],s["line"]
        hp=self.info.chars[cs]["size"] if cs<len(self.info.chars) else 1000
        # Convert HWP proportional leading to Word single-line units for the registered face.
        line= max(1,round(240*v/100 * (1/win_span(self.font(self.info.chars[cs],0)) if cs<len(self.info.chars) else 1))) if t==0 else max(1,round((v+(hp if t==2 else 0))/5))
        add(pr,"w:spacing",before=max(0,round(before/10)),after=max(0,round(after/10)),line=line,
            lineRule="auto" if t==0 else "exact" if t==1 else "atLeast")
        add(pr,"w:ind",left=round((l-min(indent,0))/10),right=round(r/10),
            hanging=round(-indent/10) if indent<0 else None,firstLine=round(indent/10) if indent>=0 else None)
        add(pr,"w:jc",val=("both","left","right","center","distribute","distribute","left","left")[s["align"]])
        pr.append(self.rpr(cs,0))
        self.para_cache[key]=pr
        return deepcopy(pr)


class Lists:
    def __init__(self,doc,fmt):
        self.root=doc.part.numbering_part.element
        self.fmt=fmt
        self.ids={}
        self.abstracts={}
        self.next_abs=1+max((int(e.get(q("w:abstractNumId"))) for e in self.root.findall(q("w:abstractNum"))),default=-1)
        self.next_num=1+max((int(e.get(q("w:numId"))) for e in self.root.findall(q("w:num"))),default=0)

    def instance(self,key,level=None,restart=None):
        n=self.next_num
        self.next_num+=1
        num=add(self.root,"w:num",numId=n)
        add(num,"w:abstractNumId",val=self.abstracts[key])
        if restart is not None:
            add(add(num,"w:lvlOverride",ilvl=level),"w:startOverride",val=restart)
        self.ids[key]=n
        return n

    def resolve(self,kind,idx,level,restart=None):
        # Word allows nine levels. An auxiliary list carries HWP depth 10 at ilvl 0.
        key=(kind,idx,level>=9)
        word_level=0 if level>=9 else level
        if key not in self.ids:
            info=self.fmt.info
            source=info.bullets if kind==3 else info.nums
            if not 0<idx<len(source):
                return None
            levels=[source[idx]]*10 if kind==3 else source[idx]
            aid=self.next_abs
            self.next_abs+=1
            self.abstracts[key]=aid
            a=el("w:abstractNum",abstractNumId=aid)
            first=self.root.find(q("w:num"))
            if first is None:
                self.root.append(a)
            else:
                first.addprevious(a)
            add(a,"w:multiLevelType",val="multilevel")
            for i,rec in enumerate(levels[9:10] if key[2] else levels[:9]):
                lv=add(a,"w:lvl",ilvl=i)
                add(lv,"w:start",val=rec.get("start",1))
                face=""
                fmt="bullet" if kind==3 else NUMFORMAT[min(rec["fmt"],len(NUMFORMAT)-1)]
                text=rec.get("glyph",rec.get("template",""))
                depth=9 if key[2] else i
                text=text.replace("^10","%1" if key[2] else "%9")
                text=re.sub(r"\^([1-9])",lambda m:"%"+m[1],text)
                path=".".join("%"+str(v+1) for v in range(i+1))
                text=text.replace("^n",path).replace("^N",path+".")
                if not text and kind!=3:
                    text="%"+str(i+1)
                cs=rec["cs"]
                if cs<len(info.chars):
                    face=self.fmt.font(info.chars[cs],0)
                mapped=translate_pua(text,hwp5_pua_font(info,cs))
                if mapped!=text and legacy_symbol_font(face):face="Segoe UI Symbol"
                text=mapped
                if any(0xe000<=ord(ch)<=0xf8ff or ord(ch)>=0xf0000 for ch in text):
                    def symbol(ch):
                        if not (0xe000<=ord(ch)<=0xf8ff or ord(ch)>=0xf0000) or face and has_symbol(face,ch):
                            return ch
                        mapped=PUA.get(ord(ch))
                        if not mapped:
                            self.fmt.report["issues"].append(dict(severity="warning",code="unmapped_bullet_glyph",
                                location=f"DocInfo/list{idx}",detail=f"U+{ord(ch):04X} rendered as a dot"))
                        return mapped or "•"
                    text="".join(symbol(ch) for ch in text)
                add(lv,"w:numFmt",val=fmt)
                add(lv,"w:suff",val="tab")
                add(lv,"w:lvlText",val=text)
                add(lv,"w:lvlJc",val=("left","center","right","left")[rec["prop"]&3])
                pp=add(lv,"w:pPr")
                h=max(80,round(rec["space"]/5) if rec["prop"]&16 else round(rec["space"]*2))
                add(pp,"w:ind",left=(depth+1)*h,hanging=h)
                rp=add(lv,"w:rPr")
                name=face if face and any(0xe000<=ord(ch)<=0xf8ff for ch in text) else ("맑은 고딕" if kind==3 else face or "바탕")
                if kind==3 and text and not all(has_symbol(name,ch) for ch in text):
                    name=next((f for f in ("Segoe UI Symbol","Arial","맑은 고딕") if all(has_symbol(f,ch) for ch in text)),name)
                if cs<len(info.chars):
                    styled=self.fmt.rpr(cs,0)
                    for child in list(styled):
                        if child.tag!=q("w:rFonts"):rp.append(child)
                rp.insert(0,el("w:rFonts",ascii=name,hAnsi=name,eastAsia=name,cs=name))
            self.instance(key)
        if restart is not None:
            self.instance(key,word_level,restart)
        return self.ids[key],word_level
