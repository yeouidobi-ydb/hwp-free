"""Map header resources to Word styles and multilevel lists."""
from copy import deepcopy
from functools import lru_cache
from pathlib import Path
import os
import re

if __package__:
    from .hwpx_xml import add, attr, children, elem, first, local, num, signed_num, q, twips, w
    from .pua_map import PUA, hwpx_pua_font, translate_pua
else:
    from hwpx_xml import add, attr, children, elem, first, local, num, signed_num, q, twips, w
    from pua_map import PUA, hwpx_pua_font, translate_pua

BORDER = {"NONE":"nil","SOLID":"single","CONTINUOUS":"single","DASH":"dashed","DOT":"dotted",
          "DASH_DOT":"dotDash","DASH_DOT_DOT":"dotDotDash","DOUBLE_SLIM":"double",
          "SLIM_THICK":"thinThickSmallGap","THICK_SLIM":"thickThinSmallGap","WAVE":"wave","DOUBLE_WAVE":"doubleWave"}
FORMAT = {"DIGIT":"decimal","LATIN_CAPITAL":"upperLetter","LATIN_SMALL":"lowerLetter",
          "ROMAN_CAPITAL":"upperRoman","ROMAN_SMALL":"lowerRoman","CIRCLED_DIGIT":"decimalEnclosedCircle",
          "HANGUL_SYLLABLE":"ganada","HANGUL_JAMO":"chosung","HANGUL_PHONETIC":"koreanCounting",
          "HANJA_DIGIT":"ideographTraditional",
          # Word's numbering enumeration has no circled Latin equivalent.
          "CIRCLED_LATIN_SMALL":"lowerLetter","CIRCLED_LATIN_CAPITAL":"upperLetter"}


def tab_stops(definition):
    for item in definition:
        if local(item) == "switch":
            # Prefer the branch with explicit physical units. A legacy fallback
            # stores the same position at twice its physical HWPUNIT value.
            branches = item.findall("{*}case")
            branch = next((case for case in branches
                           if any(value.endswith("/HwpUnitChar") for value in case.attrib.values())
                           and all(stop.get("unit") == "HWPUNIT" for stop in case.findall("{*}tabItem"))
                           and case.find("{*}tabItem") is not None), None)
            if branch is None:
                branch = first(item, "default")
            if branch is not None:
                yield from tab_stops(branch)
        elif local(item) == "tabItem":
            position = num(item, "pos")
            yield item, twips(position) if item.get("unit") == "HWPUNIT" else round(position / 10)


def clean_glyph(s,font=""):
    return translate_pua(s,font)


def color(s):
    return s[1:].upper() if re.fullmatch(r"#[0-9a-fA-F]{6}",s or "") else None


if __package__:
    from .font_metrics import resolve_face, advance, hwpx_line_span as win_span
    from .mac_word_fonts import available_families
    from .hwp5_ooxml import list_geometry
else:
    from font_metrics import resolve_face, advance, hwpx_line_span as win_span
    from mac_word_fonts import available_families
    from hwp5_ooxml import list_geometry


class Styles:
    def __init__(self,engine,head,*,fallback_line_metrics=False):
        self.e=engine
        self.fallback_line_metrics=fallback_line_metrics
        self.used_measured_line_metrics=False
        # Only new DOCX imports carry this producer marker. Preserve the
        # substitution policy of native forms and existing round-trip anchors.
        self.word_faces = available_families() if engine.version.get("application") == "hwp-free" else ()
        self.maps={kind:{el.get("id"):el for el in head.iterfind(".//{*}"+kind)}
                   for kind in ("borderFill","charPr","paraPr","numbering","bullet","tabPr","style")}
        self.faces={el.get("lang","").lower():{x.get("id"):x.get("face") for x in el}
                    for el in head.iterfind(".//{*}fontface")}
        self.nums={}
        self.numbering=engine.pkg.tree("word/numbering.xml")
        self.style_root=engine.pkg.tree("word/styles.xml")
        self.numbered_styles=set();self.plain_styles=set()
        self.r_cache={}
        self.p_cache={}
        for key,style in self.maps["style"].items():
            ischar=style.get("type")=="CHAR"
            st=w(self.style_root,"style",type="character" if ischar else "paragraph",styleId="HStyle"+key)
            w(st,"name",val="HWP "+style.get("name",key))
            if not ischar:
                w(st,"next",val="HStyle"+style.get("nextStyleIDRef",key))
                props,heading=self.para(style.get("paraPrIDRef"))
                if heading:self.numbered_styles.add(key)
                copy=deepcopy(props)
                shading=first(copy,"shd")
                if shading is not None:copy.remove(shading)
                st.append(copy)
            st.append(deepcopy(self.run(style.get("charPrIDRef"),"hangul")))

    def paragraph_style(self,key,numbered):
        sid="HStyle"+key
        if numbered or key not in self.numbered_styles:return sid
        derived=sid+"Plain"
        if derived not in self.plain_styles:
            variant=w(self.style_root,"style",type="paragraph",styleId=derived)
            w(variant,"name",val=self.maps["style"][key].get("name",sid)+" (본문)")
            w(variant,"basedOn",val=sid)
            w(w(w(variant,"pPr"),"numPr"),"numId",val=0)
            self.plain_styles.add(derived)
        return derived

    def face(self, refs, script):
        name=self.faces.get(script,{}).get(attr(refs,script),"맑은 고딕")
        primary=self.face(refs,"hangul") if script!="hangul" else None
        if name and name.casefold() in self.word_faces:
            return name
        substitute=resolve_face(name,primary,script)
        if name!=substitute:self.e.subst[name]=substitute
        return substitute

    def fill(self, parent, border):
        if border is None:return
        brush=border.find(".//{*}winBrush")
        fill=color(attr(brush,"faceColor"))
        grad=border.find(".//{*}gradBrush")
        if grad is not None:
            colors=[color(attr(n,"value",n.text or "")) for n in grad if local(n)=="color"]
            colors=[c for c in colors if c]
            if colors:fill=colors[0]
            self.e.notice("gradient_fill","Flat shading uses the first stop; cell backgrounds also carry a gradient shape")
        if border.find(".//{*}imgBrush") is not None:
            self.e.notice("image_fill","Word cell image fills use a background shape")
            return
        hatch={"HORIZONTAL":"thinHorzStripe","VERTICAL":"thinVertStripe","SLASH":"thinReverseDiagStripe",
               "BACK_SLASH":"thinDiagStripe","CROSS":"thinHorzCross","CROSS_DIAGONAL":"thinDiagCross"}.get(attr(brush,"hatchStyle"))
        if fill or hatch:w(parent,"shd",val=hatch or "clear",fill=fill or "auto",color=color(attr(brush,"hatchColor")) if hatch else None)

    def borders(self, parent, key, kind):
        b=self.maps["borderFill"].get(key)
        if b is None:return
        sides={"leftBorder":"left","rightBorder":"right","topBorder":"top","bottomBorder":"bottom"}
        if kind=="tcBorders":
            for label,side in (("slash","tr2bl"),("backSlash","tl2br")):
                if attr(first(b,label),"type","NONE")!="NONE":sides[label]=side
        frame=elem("w:"+kind)
        for src,dst in sorted(sides.items(),key=lambda x:["top","left","bottom","right","tl2br","tr2bl"].index(x[1])):
            node=first(b,src if src.endswith("Border") else "diagonal")
            if node is None or node.get("type","NONE")=="NONE":
                if kind in ("tblBorders","tcBorders") and src.endswith("Border"):w(frame,dst,val="nil")
                continue
            w(frame,dst,val=BORDER.get(node.get("type"),"single"),sz=max(2,min(96,round(float(node.get("width","0.1").split()[0])*72/25.4*8))),color=color(node.get("color")) or "auto")
        if len(frame):parent.append(frame)
        self.fill(parent,b)

    def run(self,key,script):
        cache=(key,script)
        if cache in self.r_cache:return self.r_cache[cache]
        s=self.maps["charPr"].get(key)
        props=elem("w:rPr")
        if s is None:return props
        refs=first(s,"fontRef")
        latin=self.face(refs,"latin");east=self.face(refs,script if script!="latin" else "hangul")
        w(props,"rFonts",ascii=latin if script=="latin" else east,hAnsi=latin if script=="latin" else east,eastAsia=east,cs=self.face(refs,"other"))
        if script=="latin":
            selected=latin
        else:
            selected=east
        fonts=first(props,"rFonts")
        for slot in ("ascii","eastAsia","hAnsi","cs"):fonts.set(q("w:"+slot),selected)
        source_name=self.faces.get(script,{}).get(attr(refs,script),"")
        for src,dst in (("bold","b"),("italic","i")):
            w(props,dst,val=int(first(s,src) is not None or src=="bold" and "견고딕" in source_name))
        strike=attr(first(s,"strikeout"),"shape","NONE")
        suppressed=(self.e.derivative and key=="10" and strike=="CONTINUOUS") or strike=="3D"
        w(props,"strike",val=int(strike!="NONE" and not suppressed))
        w(props,"color",val=color(s.get("textColor")) or "auto")
        height=num(s,"height",1000)
        space=num(first(s,"spacing"),script)
        ratio=num(first(s,"ratio"),script,100);rel=num(first(s,"relSz"),script,100)
        off=num(first(s,"offset"),script)
        if space:w(props,"spacing",val=round(height*space/500))
        if ratio!=100:w(props,"w",val=max(1,min(600,ratio)))
        if off:w(props,"position",val=round(height*off/5000))
        for label in ("sz","szCs"):w(props,label,val=max(2,min(1638,round(height*rel/5000))))
        u=first(s,"underline")
        # Word can resave a disabled, coloured underline as a colour-only
        # w:u. Omit the inactive colour so the run never acquires a line.
        line_color=color(attr(u,"color")) if attr(u,"type","NONE")!="NONE" or self.e.legacy_underline_color else None
        w(props,"u",val=({"DASH":"dash","DOT":"dotted","DOUBLE":"double","DOUBLE_SLIM":"double","WAVE":"wave","DASH_DOT":"dotDash","DASH_DOT_DOT":"dotDotDash"}.get(attr(u,"shape"),"single")
                         if attr(u,"type","NONE")!="NONE" else "none"),color=line_color)
        cs=self.maps["borderFill"].get(s.get("borderFillIDRef"))
        if cs is not None:
            side=next((ch for ch in cs if local(ch).endswith("Border") and attr(ch,"type","NONE")!="NONE"),None)
            if side is not None:w(props,"bdr",val=BORDER.get(side.get("type"),"single"),sz=max(2,round(float(side.get("width","0.1").split()[0])*22.68)),color=color(side.get("color")))
        bg=color(s.get("shadeColor"))
        if bg:w(props,"shd",val="clear",fill=bg)
        elif cs is not None:self.fill(props,cs)
        for src,val in (("supscript","superscript"),("subscript","subscript")):
            if first(s,src) is not None:w(props,"vertAlign",val=val)
        self.r_cache[cache]=props
        return props

    def number(self,kind,key,level):
        # Word has nine levels. Give source level ten its own sequence.
        bank=level//9
        cache=kind,key,bank
        if cache in self.nums:return self.nums[cache]
        an=100+len(self.nums);idx=an
        root=elem("w:abstractNum",**{"w:abstractNumId":an})
        firstnum=self.numbering.find(q("w:num"))
        if firstnum is None:self.numbering.append(root)
        else:firstnum.addprevious(root)
        w(root,"multiLevelType",val="multilevel")
        definition=self.maps["bullet" if kind=="BULLET" else "numbering"].get(key)
        heads={} if definition is None else {num(x,"level",1):x for x in definition.findall("{*}paraHead")}
        picture_id=None
        if kind=="BULLET" and definition is not None and definition.get("useImage")=="1":
            image=definition.find(".//{*}img")
            keyref=attr(image,"binaryItemIDRef")
            if keyref:
                if __package__:
                    from .hwpx_drawings import media
                else:
                    from hwpx_drawings import media
                rid=media(self.e,keyref,1200,1200,owner="word/numbering.xml")
                if rid:
                    picture_id=an
                    picture=elem("w:numPicBullet",**{"w:numPicBulletId":picture_id})
                    self.numbering.insert(0,picture)
                    shape=add(w(picture,"pict"),"v:shape",id=f"hBullet{an}",style="width:10pt;height:10pt")
                    add(shape,"v:imagedata",**{"r:id":rid})
        for i in range(9):
            j=i+1+bank*9
            h=heads.get(0) if kind=="BULLET" and 0 in heads else heads.get(j)
            lvl=w(root,"lvl",ilvl=i)
            w(lvl,"start",val=max(1,num(h,"start",1)))
            bullet=kind=="BULLET"
            # An absent level needs a fallback; an explicitly empty head suppresses the marker.
            hidden=not bullet and h is not None and not h.text
            label=attr(definition,"char","•") if bullet else (h.text or "") if h is not None else f"^{j}."
            translated=clean_glyph(label,hwpx_pua_font(self.maps["charPr"].get(attr(h,"charPrIDRef")),self.faces))
            glyph_translated=translated!=label
            label=re.sub(r"\^(\d+)",lambda m:"%"+str((int(m[1])-1)%9+1),translated)
            w(lvl,"numFmt",val="bullet" if bullet else "none" if hidden else FORMAT.get(attr(h,"numFormat"),"decimal"))
            w(lvl,"suff",val="nothing" if hidden else "tab");w(lvl,"lvlText",val=label)
            if picture_id is not None:w(lvl,"lvlPicBulletId",val=picture_id)
            w(lvl,"lvlJc",val=attr(h,"align","LEFT").lower() if attr(h,"align","LEFT") in ("CENTER","RIGHT","LEFT") else "left")
            props=w(lvl,"pPr");w(props,"ind",left=0)
            self.apply_head(props,h,label,0,0,None)
            char_key=attr(h,"charPrIDRef")
            if char_key in self.maps["charPr"]:
                lvl.append(deepcopy(self.run(char_key,"hangul")))
            else:
                rp=w(lvl,"rPr");w(rp,"rFonts",ascii="맑은 고딕",hAnsi="맑은 고딕",eastAsia="맑은 고딕",cs="맑은 고딕")
            if glyph_translated:
                rp=first(lvl,"rPr")
                fonts=first(rp,"rFonts")
                if fonts is None:fonts=w(rp,"rFonts")
                for slot in ("ascii","hAnsi","eastAsia","cs"):fonts.set(q("w:"+slot),"맑은 고딕")
        w(w(self.numbering,"num",numId=idx),"abstractNumId",val=an)
        self.nums[cache]=idx
        return idx

    def apply_head(self,props,head,label,left,indent,char_key):
        ref=attr(head,"charPrIDRef",char_key)
        if ref not in self.maps["charPr"]:ref=char_key
        char=self.maps["charPr"].get(ref)
        face=self.face(first(char,"fontRef"),"hangul") if char is not None else resolve_face("")
        size=num(char,"height",1000)/100
        gap=advance(label,face,size,num(head,"widthAdjust"),num(head,"textOffset",50),
                    attr(head,"textOffsetType","PERCENT")=="PERCENT",first(char,"bold") is not None)
        list_geometry(props,left,indent,gap,attr(head,"autoIndent","1")=="1")

    def calibrate(self,props,key,char_key,char_keys=(),style_key=None):
        spacing=first(props,"spacing")
        char=self.maps["charPr"].get(char_key)
        src=self.maps["paraPr"].get(key)
        ls=first(src,"lineSpacing")
        if (spacing is not None and attr(ls,"type")=="BETWEEN_LINES"
                and not (getattr(self.e,"legacy_layout",False) or getattr(self.e,"legacy_float_spacing",False))):
            # Word has no gap-between-lines rule. Approximate it with a
            # minimum line height based on the largest visible run; empty
            # paragraphs use their run or paragraph style character size.
            refs=list(char_keys)
            if not refs:
                style_char=attr(self.maps["style"].get(style_key),"charPrIDRef")
                refs=[char_key if char_key in self.maps["charPr"] else style_char]
            sizes=[num(self.maps["charPr"].get(ref),"height",1000)
                   for ref in refs if ref in self.maps["charPr"]]
            height=max(sizes,default=1000)
            spacing.set(q("w:line"),str(max(1,twips(num(ls,"value")+height))))
            self.e.layout_changed=True
            self.e.float_spacing_changed=True
            self.e.notice("between_lines_approximation", "BETWEEN_LINES is approximated by a minimum line height based on the largest text size.", "warning")
        if spacing is not None and spacing.get(q("w:lineRule"))=="auto" and char is not None:
            face=self.face(first(char,"fontRef"),"hangul")
            span=1.0 if self.fallback_line_metrics else win_span(face)
            self.used_measured_line_metrics |= span != 1.0
            spacing.set(q("w:line"),str(max(1,round(int(spacing.get(q("w:line")))/span*32/41.5))))
        h=first(src,"heading")
        kind=attr(h,"type")
        if kind not in ("BULLET","NUMBER","OUTLINE"):return
        source=self.maps["bullet" if kind=="BULLET" else "numbering"].get(attr(h,"idRef"))
        head=None if source is None else source.find("{*}paraHead[@level='%d']"%(num(h,"level")+1))
        if kind=="BULLET" and source is not None:head=first(source,"paraHead")
        label=attr(source,"char","•") if kind=="BULLET" else (head.text or "") if head is not None else "1."
        ind=first(props,"ind")
        hang=int(ind.get(q("w:hanging"),0))
        self.apply_head(props,head,label,(int(ind.get(q("w:left"),0))-hang)/20,
                        (int(ind.get(q("w:firstLine"),0))-hang)/20,char_key)

    def para(self,key):
        if key in self.p_cache:return self.p_cache[key]
        s=self.maps["paraPr"].get(key)
        props=elem("w:pPr"); heading=None
        if s is None:
            w(props,"autoSpaceDE",val="0")
            w(props,"autoSpaceDN",val="0")
            return props,heading
        ch={local(c):c for c in children(s)}
        for switch in s.findall("{*}switch"):
            for case in switch.findall("{*}case"):
                if any(v.endswith("/HwpUnitChar") for v in case.attrib.values()):
                    for override in case:
                        if local(override)=="margin":ch["margin"]=override
        b=ch.get("breakSetting")
        for a,t in (("keepWithNext","keepNext"),("keepLines","keepLines"),("pageBreakBefore","pageBreakBefore"),("widowOrphan","widowControl")):
            w(props,t,val=attr(b,a,"0"))
        h=ch.get("heading");kind=attr(h,"type","NONE")
        if kind in ("BULLET","NUMBER","OUTLINE"):
            ref=attr(h,"idRef");level=num(h,"level")
            definition=self.maps["bullet" if kind=="BULLET" else "numbering"].get(ref)
            head=None if definition is None else definition.find("{*}paraHead[@level='%d']"%(level+1))
            reason=("missing_bullet" if kind=="BULLET" and definition is None else
                    "empty_number_template" if kind!="BULLET" and head is None else None)
            heading=(kind,reason)
            n=w(props,"numPr");w(n,"ilvl",val=level%9);w(n,"numId",val=self.number(kind,ref,level))
        self.borders(props,attr(ch.get("border"),"borderFillIDRef"),"pBdr")
        tab=self.maps["tabPr"].get(s.get("tabPrIDRef"))
        if tab is not None:
            tabs=elem("w:tabs")
            for item, position in tab_stops(tab):
                if abs(position)>31680:continue
                w(tabs,"tab",val={"RIGHT":"right","1":"right","CENTER":"center","2":"center","DECIMAL":"decimal","3":"decimal"}.get(item.get("type"),"left"),
                  pos=position,leader={"DOT":"dot","DASH":"hyphen","SOLID":"underscore","1":"dot"}.get(item.get("leader"),"none"))
            if len(tabs):props.append(tabs)
        auto=ch.get("autoSpacing")
        w(props,"autoSpaceDE",val=attr(auto,"eAsianEng","0"))
        w(props,"autoSpaceDN",val=attr(auto,"eAsianNum","0"))
        margin=ch.get("margin"); ls=ch.get("lineSpacing")
        def val(name):return twips(signed_num(first(margin,name),"value"))
        line=num(ls,"value",100);typ=attr(ls,"type","PERCENT")
        w(props,"spacing",before=max(0,val("prev")),after=max(0,val("next")),line=max(1,round(line*2.4) if typ=="PERCENT" else twips(line)),
          lineRule={"PERCENT":"auto","FIXED":"exact"}.get(typ,"atLeast"))
        ind=val("intent")
        w(props,"ind",left=val("left")+max(0,-ind),right=val("right"),**({"hanging":-ind} if ind<0 else {"firstLine":ind}))
        align={"JUSTIFY":"both","DISTRIBUTE":"distribute","DISTRIBUTE_SPACE":"distribute","CENTER":"center","RIGHT":"right"}.get(attr(ch.get("align"),"horizontal"),"left")
        w(props,"jc",val=align)
        self.p_cache[key]=props,heading
        return props,heading

