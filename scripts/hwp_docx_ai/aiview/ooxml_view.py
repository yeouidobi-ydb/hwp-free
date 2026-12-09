"""Read the final-view OOXML while retaining stable IDs and source parts."""
from collections import defaultdict
from functools import lru_cache
from pathlib import Path
import os
from copy import deepcopy
import html
import posixpath
import re
from urllib.parse import unquote
from zipfile import ZipFile
from lxml import etree as E

BASE="http://schemas.openxmlformats.org/"
NS={"w":BASE+"wordprocessingml/2006/main","r":BASE+"officeDocument/2006/relationships",
    "c":BASE+"drawingml/2006/chart","a":BASE+"drawingml/2006/main",
    "m":BASE+"officeDocument/2006/math","mc":"http://schemas.openxmlformats.org/markup-compatibility/2006",
    "wp":BASE+"drawingml/2006/wordprocessingDrawing","v":"urn:schemas-microsoft-com:vml",
    "wps":"http://schemas.microsoft.com/office/word/2010/wordprocessingShape"}
def q(s):
    p,n=s.split(":");return "{"+NS[p]+"}"+n
def tag(e):
    return E.QName(e).localname if isinstance(e.tag,str) else ""
def attr(e,k="val",default=None):
    return e.get(q("w:"+k),default) if e is not None else default
def prop(e,s,default=None):
    return attr(e.find(s,NS),default=default) if e is not None else default
def ints(v,default=0):
    try:return int(v)
    except (TypeError, ValueError):return default
def attrs(ele):
    return {E.QName(k).localname:v for k,v in ele.attrib.items()} if ele is not None else {}
def on(e):
    return e is not None and attr(e,default="1") not in ("0","false","off","none")
def field(code):
    code=(code or "").strip();token={"kind":"field","code":code}
    if re.match(r"^HYPERLINK\b",code,re.I):
        match=re.match(r'^HYPERLINK\s+(?:"([^"]*)"|([^\s\\]+))',code,re.I)
        anchor=re.search(r'\\l\s+(?:"([^"]+)"|(\S+))',code,re.I)
        target=(match.group(1) or match.group(2)) if match else ""
        if anchor:target+="#"+(anchor.group(1) or anchor.group(2))
        if target:token["target"]=target
    return token
def roman(n):
    out=""
    for val,t in [(1000,"M"),(900,"CM"),(500,"D"),(400,"CD"),(100,"C"),(90,"XC"),(50,"L"),(40,"XL"),(10,"X"),(9,"IX"),(5,"V"),(4,"IV"),(1,"I")]:
        times,n=divmod(n,val);out+=t*times
    return out
def korean(n):
    if n==0:return "영"
    blocks=[]
    for larger in ["","만","억","조","경"]:
        n,part=divmod(n,10000)
        if part:
            s=""
            for i,c in enumerate(str(part)[::-1]):
                d=int(c)
                if d:s=("" if i and d==1 else "영일이삼사오육칠팔구"[d])+["","십","백","천"][i]+s
            blocks.insert(0,s+larger)
        if not n:break
    return "".join(blocks)
def number_text(n,fmt):
    if fmt=="none":return ""
    if fmt=="decimal":return str(n)
    if fmt=="decimalZero":return str(n).zfill(2)
    if n<=0:return str(n)
    if fmt in ("upperRoman","lowerRoman"):
        s=roman(n);return s.lower() if fmt=="lowerRoman" else s
    if fmt in ("upperLetter","lowerLetter","ganada","chosung"):
        chars={"upperLetter":"ABCDEFGHIJKLMNOPQRSTUVWXYZ","lowerLetter":"abcdefghijklmnopqrstuvwxyz",
               "ganada":"가나다라마바사아자차카타파하","chosung":"ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ"}[fmt]
        i,j=divmod(n-1,len(chars))
        return chars[j] if fmt in ("ganada","chosung") else chars[j]*(i+1)
    if fmt=="decimalEnclosedCircle" and 1<=n<=20:return chr(0x2460+n-1)
    if fmt=="decimalEnclosedParen" and n<=20:return chr(0x2474+n-1)
    if fmt=="ideographEnclosedCircle" and n<=10:return chr(0x3220+n-1)
    if fmt in ("decimalEnclosedCircle","decimalEnclosedParen","ideographEnclosedCircle"):return str(n)
    if fmt=="koreanDigital":return "".join("영일이삼사오육칠팔구"[int(c)] for c in str(n))
    if fmt=="koreanCounting":return korean(n)
    return None

class Numbering:
    def __init__(self, styles, numbers):
        self.styles={attr(e,"styleId"):e for e in styles.findall("w:style",NS)} if styles is not None else {}
        self.default=next((k for k,e in self.styles.items() if attr(e,"type")=="paragraph" and attr(e,"default")=="1"),None)
        self.a={attr(e,"abstractNumId"):e for e in numbers.findall("w:abstractNum",NS)} if numbers is not None else {}
        self.n={attr(e,"numId"):e for e in numbers.findall("w:num",NS)} if numbers is not None else {}
        self.seq=defaultdict(dict)
    def chain(self, style):
        seen=set()
        while style in self.styles and style not in seen:
            seen.add(style);s=self.styles[style];yield s;style=prop(s,"w:basedOn")
    def level(self, num,l,seen=()):
        key=(num,l)
        if key in seen or num not in self.n:return {}
        n=self.n[num];a=self.a.get(prop(n,"w:abstractNumId"))
        if a is None:return {}
        link=prop(a,"w:numStyleLink")
        result={}
        if link:
            linked=next((prop(s,"w:pPr/w:numPr/w:numId") for s in self.chain(link) if prop(s,"w:pPr/w:numPr/w:numId")),None)
            result.update(self.level(linked,l,seen+(key,)))
        override=n.find(f"w:lvlOverride[@w:ilvl='{l}']",NS)
        es=[a.find(f"w:lvl[@w:ilvl='{l}']",NS)]
        if override is not None:es.append(override.find("w:lvl",NS))
        for e in es:
            if e is not None:
                for v in e:
                    if tag(v)=="rPr":
                        f=v.find("w:rFonts",NS);result["font"]=attr(f,"ascii",attr(f,"hAnsi"))
                    else:result[tag(v)]=attr(v,default="1")
        start=prop(override,"w:startOverride")
        if start is not None:result["start"]=start
        return result
    def label(self,p):
        style=prop(p,"w:pPr/w:pStyle",self.default)
        roots=[p,*self.chain(style)]
        def get(key):
            return next((v for r in roots if (v:=prop(r,"w:pPr/w:numPr/w:"+key)) is not None),None)
        num=get("numId")
        if not num or num=="0":return None
        lv=get("ilvl")
        if lv is None:
            lv=next((k for k in range(9) if self.level(num,k).get("pStyle")==style),0)
        lv=ints(lv);cfg=self.level(num,lv)
        if not cfg:return {"numId":num,"level":lv,"resolved":False}
        counts=self.seq[num]
        for k in list(counts):
            reset=ints(self.level(num,k).get("lvlRestart"),k)
            if k>lv and reset and lv+1<=reset: del counts[k]
        counts[lv]=counts.get(lv,ints(cfg.get("start"),0)-1)+1
        missing=[]
        def subst(m):
            i=int(m.group(1))-1;c=self.level(num,i);fmt="decimal" if cfg.get("isLgl") not in (None,"0","false") else c.get("numFmt","decimal")
            s=number_text(counts.get(i,ints(c.get("start"),0)),fmt)
            if s is None:missing.append(fmt)
            return s if s is not None else m.group()
        label=re.sub(r"%([1-9])",subst,cfg.get("lvlText",""))
        return {"numId":num,"level":lv,"value":counts[lv],"fmt":cfg.get("numFmt"),"xml_label":label,
                "font":cfg.get("font"),"suffix":cfg.get("suff","tab"),"resolved":not missing}

def math_text(e):
    k=tag(e)
    children=[v for v in e if not tag(v).endswith("Pr")]
    def sub(name):
        x=e.find("m:"+name,NS);return math_text(x) if x is not None else ""
    if k=="t":return e.text or ""
    if k=="f":return "("+sub("num")+")/("+sub("den")+")"
    if k in ("sSup","sSub","sSubSup","sPre"):
        return sub("e")+("_{"+sub("sub")+"}" if sub("sub") else "")+("^{"+sub("sup")+"}" if sub("sup") else "")
    if k=="rad":return ("root["+sub("deg")+"]" if sub("deg") else "sqrt")+"("+sub("e")+")"
    if k in ("nary","d","acc","bar","groupChr"):
        pr=e.find("m:"+k+"Pr",NS)
        def sym(name,default):
            el=pr.find("m:"+name,NS) if pr is not None else None
            return el.get(q("m:val"),default) if el is not None else default
        if k=="nary":return sym("chr","∫")+("_{"+sub("sub")+"}" if sub("sub") else "")+("^{"+sub("sup")+"}" if sub("sup") else "")+" "+sub("e")
        if k=="d":return sym("begChr","(")+sym("sepChr","|").join(math_text(c) for c in children)+sym("endChr",")")
        return sym("chr",k)+"("+sub("e")+")"
    if k=="m":return "["+"; ".join(math_text(c) for c in children)+"]"
    if k=="mr":return ", ".join(math_text(c) for c in children)
    if k in ("limLow","limUpp"):return sub("e")+("_{"+sub("lim")+"}" if k=="limLow" else "^{"+sub("lim")+"}")
    return "".join(math_text(c) for c in children)

@lru_cache(maxsize=1)
def mathml_transform():
    for root in (os.environ.get("ProgramFiles"),os.environ.get("ProgramFiles(x86)")):
        if root:
            path=Path(root)/"Microsoft Office/root/Office16/OMML2MML.XSL"
            if path.is_file():
                return E.XSLT(E.parse(str(path)),access_control=E.XSLTAccessControl.DENY_ALL)
    return None

class Reader:
    def __init__(self,z):
        self.z=z;self.names=set(z.namelist());self.cache={};self.rels={};self.issues=[];self.count=0
        self.features=defaultdict(int);self.states={};self.sections=[];self.references={}
        rootrels=self.relationships("")
        self.main=next(v["target"] for v in rootrels.values() if v["type"].endswith("/officeDocument"))
        self.styles=self.related(self.main,"styles");self.numbers=self.related(self.main,"numbering")
    def xml(self,part):
        if part not in self.names:return None
        if part not in self.cache:
            root=E.fromstring(self.z.read(part),parser=E.XMLParser(resolve_entities=False,no_network=True))
            # Normalize equivalent Strict OOXML namespaces for iteration; preserve the original ZIP.
            for el in root.iter():
                if not isinstance(el.tag,str):continue
                def trans(k):
                    if "http://purl.oclc.org/ooxml/" not in k:return k
                    for a,b in [("wordprocessingml/main",NS["w"]),("officeDocument/relationships",NS["r"]),("officeDocument/math",NS["m"]),("drawingml/chart",NS["c"]),("drawingml/main",NS["a"]),("drawingml/wordprocessingDrawing",NS["wp"])]:
                        k=k.replace("http://purl.oclc.org/ooxml/"+a,b)
                    return k
                el.tag=trans(el.tag)
                for k,v in list(el.attrib.items()):
                    if trans(k)!=k:del el.attrib[k];el.set(trans(k),v)
            for ac in reversed(list(root.iter(q("mc:AlternateContent")))):
                def applicable(choice):
                    namespaces=[choice.nsmap.get(s,"") for s in choice.get("Requires","").split()]
                    return all(uri.startswith(("http://schemas.microsoft.com/office/","http://schemas.openxmlformats.org/"))
                               for uri in namespaces)
                choice=next((e for e in ac.findall("mc:Choice",NS) if applicable(e)),None)
                if choice is None:choice=ac.find("mc:Fallback",NS)
                parent=ac.getparent();idx=parent.index(ac)
                if choice is not None:
                    for kid in list(choice):parent.insert(idx,kid);idx+=1
                parent.remove(ac);self.features["alternate_content"]+=1
            self.cache[part]=root
        return self.cache[part]
    def relationships(self,part):
        if part in self.rels:return self.rels[part]
        base,name=posixpath.split(part); relpart=posixpath.join(base,"_rels",name+".rels")
        root=self.xml(relpart);result={}
        if root is not None:
            for r in root:
                external=r.get("TargetMode")=="External";target=r.get("Target","")
                if not external:
                    target=unquote(target)
                    target=target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base,target))
                result[r.get("Id")]={"target":target,"external":external,"type":r.get("Type","")}
        self.rels[part]=result
        return result
    def related(self,part,kind):
        target=next((v["target"] for v in self.relationships(part).values() if v["type"].endswith("/"+kind) and not v["external"]),None)
        return self.xml(target)
    def rel(self,part,e):
        return self.relationships(part).get(e.get(q("r:id")) or e.get(q("r:embed")) or e.get(q("r:link")),{})
    def item(self,kind,part,**values):
        self.count+=1; self.features[kind]+=1
        return {"id":f"b{self.count:06}","kind":kind,"part":part,**values}
    def chart(self,part,e):
        link=self.rel(part,e);path=link.get("target")
        root=self.xml(path) if not link.get("external") else None
        if root is None:
            self.issues.append({"missing_chart":link});return self.item("chart",part,target=path,title="",series=[])
        title=root.find("c:chart/c:title",NS)
        title="".join(title.xpath(".//a:t/text()|.//c:v/text()",namespaces=NS)) if title is not None else ""
        series=[]
        for ser in root.findall(".//c:plotArea/*/c:ser",NS):
            channels={}
            for k in ["tx","cat","val","xVal","yVal","bubbleSize"]:
                el=ser.find("c:"+k,NS)
                if el is None:continue
                points=[{"idx":ints(pt.get("idx")),"v":pt.findtext("c:v",default="",namespaces=NS)} for pt in el.findall(".//c:pt",NS)]
                value=el.findtext("c:v",default=None,namespaces=NS)
                if value is not None:points=[{"idx":0,"v":value}]
                ch={"points":points,"formula":el.findtext(".//c:f",namespaces=NS),
                    "format":el.findtext(".//c:formatCode",namespaces=NS)}
                count=el.find(".//c:ptCount",NS)
                ch["declared_count"]=int(count.get("val")) if count is not None else None
                ch["cache_present"]=any(tag(v).endswith(("Cache","Lit")) for v in el.iter())
                levels=el.findall(".//c:lvl",NS)
                if levels:
                    ch["levels"]=[[{"idx":ints(pt.get("idx")),"v":pt.findtext("c:v",namespaces=NS)} for pt in lvl.findall("c:pt",NS)] for lvl in levels]
                if not ch["cache_present"] and not points and ch["formula"]:self.issues.append({"uncached_chart_channel":[path,k,ch["formula"]]})
                channels[k]=ch
            label_formats=[attrs(f) for f in ser.findall(".//c:dLbls//c:numFmt",NS)]
            series.append({"type":tag(ser.getparent()),"channels":channels,"data_label_formats":label_formats})
        result=self.item("chart",part,target=path,title=title,series=series,
                         linked_data=list(self.relationships(path).values()))
        from .chart_workbook import compare
        compare(self.z,result)
        for s in series:
            for key,channel in s["channels"].items():
                diffs=channel.get("xlsx_check",{}).get("differences",[])
                if diffs:self.issues.append({"chart_cache_workbook_difference":[path,key,len(diffs)]})
        return result
    def paragraph(self,p,part,story):
        state=self.states.setdefault(story,{"number":Numbering(self.styles,self.numbers),"fields":[]})
        label=state["number"].label(p)
        b=self.item("paragraph",part,style=prop(p,"w:pPr/w:pStyle"),tokens=[])
        if p.find("w:pPr/w:sectPr",NS) is not None:b["ends_section"]=True
        for el in p.xpath("./w:r/w:drawing/wp:anchor|./w:r/w:drawing/wp:inline",namespaces=NS):
            geom={"mode":tag(el),"attributes":attrs(el),"extent":attrs(el.find("wp:extent",NS)),
                  "description":attrs(el.find("wp:docPr",NS))}
            for ax in ("positionH","positionV"):
                pos=el.find("wp:"+ax,NS)
                if pos is not None:geom[ax]={"relative_to":pos.get("relativeFrom"),"value":"".join(pos.itertext())}
            b.setdefault("drawing_geometry",[]).append(geom)
        if label:b["number"]=label
        tokens=b["tokens"]; fields=state["fields"]
        def walk(e):
            k=tag(e)
            if e.tag in {q("w:del"),q("w:moveFrom")}:
                self.features["excluded_"+k]+=1;return
            if e.tag==q("w:r"):
                if on(e.find("w:rPr/w:vanish",NS)):
                    self.features["hidden_runs"]+=1;return
            if e.tag==q("w:fldChar"):
                op=attr(e,"fldCharType")
                if op=="begin":fields.append({"display":False,"code":""})
                elif op=="separate" and fields:
                    fields[-1]["display"]=True
                    if all(f["display"] for f in fields):tokens.append(field(fields[-1]["code"]))
                elif op=="end" and fields:fields.pop()
                return
            if e.tag==q("w:instrText"):
                if fields:fields[-1]["code"]+=e.text or ""
                return
            if e.tag in (q("w:pPr"),q("w:rPr")):return
            visible=all(f["display"] for f in fields)
            if e.tag==q("w:fldSimple") and visible:tokens.append(field(attr(e,"instr")))
            if e.tag==q("w:hyperlink") and visible:tokens.append({"kind":"hyperlink","target":self.rel(part,e).get("target") or attr(e,"anchor")})
            if e.tag==q("w:txbxContent"):
                if visible:
                    tx=self.item("textbox",part)
                    tx["blocks"]=self.blocks(e,part,tx["id"]);tokens.append(tx)
                return
            if e.tag in (q("m:oMath"),q("m:oMathPara")):
                if visible:
                    eq=self.item("equation",part,text=math_text(e),omml=E.tostring(e,encoding="unicode",with_tail=False))
                    transform=mathml_transform()
                    if transform is not None:
                        try:eq["mathml"]=str(transform(e))
                        except E.XSLTApplyError as err:self.issues.append({"mathml_conversion":[eq["id"],str(err)]})
                    tokens.append(eq)
                return
            if e.tag==q("c:chart"):
                if visible:tokens.append(self.chart(part,e))
                return
            if e.tag in (q("a:blip"),q("v:imagedata")) or (e.tag==q("v:fill") and e.get(q("r:id"))):
                if visible:tokens.append(self.item("image",part,relationship=self.rel(part,e)))
                return
            if e.tag==q("w:sym"):
                if visible:tokens.append({"kind":"symbol","text":chr(int(attr(e,"char","0"),16)),"font":attr(e,"font")})
                return
            if k in ("footnoteReference","endnoteReference","commentReference","commentRangeStart","commentRangeEnd") and e.tag==q("w:"+k):
                if visible:tokens.append({"kind":k,"ref":attr(e,"id")})
                return
            t=None
            if e.tag==q("w:t"):t=e.text or ""
            elif e.tag==q("w:tab"):t="\t"
            elif e.tag in (q("w:br"),q("w:cr")):
                t="\n"
                if visible and attr(e,"type") in ("page","column"):b.setdefault("breaks",[]).append(attr(e,"type"))
            elif e.tag==q("w:noBreakHyphen"):t="\u2011"
            elif e.tag==q("w:softHyphen"):t="\u00ad"
            if t is not None:
                if visible:
                    if tokens and tokens[-1]["kind"]=="text":tokens[-1]["text"]+=t
                    else:tokens.append({"kind":"text","text":t})
                return
            if e.tag==q("w:ins"):self.features["included_insertions"]+=1
            for child in e:walk(child)
        for child in p:walk(child)
        b["text"]="".join(t.get("text","") for t in tokens if t["kind"] in ("text","symbol","equation"))
        return b
    def table(self,t,part,story):
        cols=[attr(c,"w") for c in t.findall("w:tblGrid/w:gridCol",NS)]
        b=self.item("table",part,grid=cols,rows=[]);active={}
        for ri,row in enumerate(self.children(t,{"tr"})):
            before=ints(prop(row,"w:trPr/w:gridBefore"));after=ints(prop(row,"w:trPr/w:gridAfter"))
            rr={"gridBefore":before,"gridAfter":after,"header":on(row.find("w:trPr/w:tblHeader",NS)),"cells":[]}
            c=before;next_active={}
            for tc in self.children(row,{"tc"}):
                pr=tc.find("w:tcPr",NS);span=ints(prop(pr,"w:gridSpan"),1)
                vm=pr.find("w:vMerge",NS) if pr is not None else None
                v=attr(vm,default="continue") if vm is not None else None
                key=(c,span)
                if v=="continue" and key in active:
                    owner=active[key];owner["rowspan"]+=1;next_active[key]=owner
                    if any(tc.xpath("./w:p//w:t/text()",namespaces=NS)):
                        self.issues.append({"continuation_contains_text":[b["id"],ri,c]})
                else:
                    if v=="continue": self.issues.append({"orphan_vMerge":[b["id"],ri,c]})
                    borders=pr.find("w:tcBorders",NS) if pr is not None else None
                    cell={"col":c,"rowspan":1,"colspan":span,"blocks":self.blocks(tc,part,story)}
                    if borders is not None:cell["borders"]={tag(e):attrs(e) for e in borders}
                    if pr is not None and pr.find("w:shd",NS) is not None:cell["shading"]=attrs(pr.find("w:shd",NS))
                    rr["cells"].append(cell)
                    if v:next_active[key]=cell
                c+=span
            if cols and c+after!=len(cols):self.issues.append({"grid_width":[b["id"],ri,len(cols),c+after]})
            b["rows"].append(rr);active=next_active
        return b
    def children(self,root,keep):
        for e in root:
            k=tag(e)
            if k in keep and e.tag==q("w:"+k):yield e
            elif k in ("sdt","sdtContent","customXml","ins","moveTo","smartTag"):
                yield from self.children(e,keep)
    def blocks(self,node,part,story):
        out=[]
        for el in self.children(node,{"p","tbl","altChunk"}):
            if tag(el)=="p":out.append(self.paragraph(el,part,story))
            elif tag(el)=="tbl":out.append(self.table(el,part,story))
            else:self.issues.append({"altChunk":self.rel(part,el)})
        return out
    def read(self):
        body=self.xml(self.main).find("w:body",NS);blocks=self.blocks(body,self.main,"body")
        inherited={}
        for i,s in enumerate(body.iter(q("w:sectPr")),1):
            for el in s:
                if tag(el) in ("headerReference","footerReference"):inherited[(tag(el),attr(el,"type"))]=self.rel(self.main,el).get("target")
            self.sections.append({"section":i,"different_first":on(s.find("w:titlePg",NS)),
                                 "columns":attrs(s.find("w:cols",NS)),"page_numbering":attrs(s.find("w:pgNumType",NS)),
                                 "effective_references":{f"{k[0]}/{k[1]}":v for k,v in inherited.items()}})
        for rel in self.relationships(self.main).values():
            kind=rel["type"].rsplit("/",1)[-1]
            if kind not in ("header","footer","footnotes","endnotes","comments") or rel["external"]:continue
            path=rel["target"];root=self.xml(path)
            if root is None:continue
            if kind in ("header","footer"):
                self.references[path]={"kind":kind,"blocks":self.blocks(root,path,path)}
            else:
                self.references[path]={"kind":kind,"entries":[{"ref":attr(e,"id"),"properties":attrs(e),
                      "blocks":self.blocks(e,path,path+"#"+str(attr(e,"id")))} for e in root if attr(e,"id") is not None]}
        settings=self.related(self.main,"settings")
        for prefix in ("word/charts/chartEx","word/diagrams/","word/activeX/"):
            hits=[p for p in self.names if p.startswith(prefix) and p.endswith(".xml")]
            if hits:self.issues.append({"supplemental_parts_requiring_visual_review":hits})
        return {"body":blocks,"sections":self.sections,"stories":self.references,
                "even_odd_headers":on(settings.find("w:evenAndOddHeaders",NS)) if settings is not None else False,
                "features":dict(self.features),"issues":self.issues}

