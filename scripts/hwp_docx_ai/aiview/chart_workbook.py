"""Check chart cache against the lexical values stored in its embedded XLSX."""
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import PurePosixPath
import posixpath
import re
from zipfile import ZipFile
from lxml import etree as E

def colnum(name):
    n=0
    for c in name:n=n*26+ord(c)-64
    return n
def colname(n):
    s=""
    while n:n,k=divmod(n-1,26);s=chr(65+k)+s
    return s

def sheets(buf):
    wb={}
    with ZipFile(BytesIO(buf)) as z:
        def xml(part):return E.fromstring(z.read(part), E.XMLParser(resolve_entities=False,no_network=True))
        w=xml("xl/workbook.xml");r=xml("xl/_rels/workbook.xml.rels")
        rels={a.get("Id"):a.get("Target") for a in r if a.get("TargetMode")!="External"}
        shared=[]
        if "xl/sharedStrings.xml" in z.namelist():shared=["".join(v.itertext()) for v in xml("xl/sharedStrings.xml")]
        for e in w.findall(".//{*}sheet"):
            rid=next((v for k,v in e.attrib.items() if k.endswith("}id")),None)
            target=rels.get(rid)
            if not target:continue
            path=target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/"+target)
            if path not in z.namelist():continue
            cells={}
            for c in xml(path).findall(".//{*}sheetData/{*}row/{*}c"):
                val=c.findtext("{*}v")
                if c.get("t")=="inlineStr":val="".join(t.text or "" for t in c.findall(".//{*}t"))
                elif c.get("t")=="s" and val is not None:val=shared[int(val)]
                if val is not None and val!="":cells[c.get("r")]=val
            wb[e.get("name")]=cells
    return wb

def unpack(wb, formula):
    if not formula or "!" not in formula:return None
    sheet,ref=formula.rsplit("!",1);sheet=sheet.strip("'").replace("''","'")
    m=re.fullmatch(r"\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?",ref)
    if sheet not in wb or not m:return None
    a,b,c,d=m.groups();c=c or a;d=int(d or b);b=int(b);a,c=colnum(a),colnum(c)
    if (c-a+1)*(d-b+1)>1_048_576 or c<a or d<b:return None
    return [wb[sheet].get(colname(j)+str(i)) for i in range(b,d+1) for j in range(a,c+1)]

def compare(z,chart):
    path=next((r["target"] for r in chart.get("linked_data",[]) if not r["external"] and r["target"].lower().endswith(".xlsx")),None)
    if not path or path not in z.NameToInfo:return
    wb=sheets(z.read(path))
    for series in chart["series"]:
        for key,ch in series["channels"].items():
            cells=unpack(wb,ch["formula"])
            if cells is None:continue
            cache={p["idx"]:p["v"] for p in ch["points"]}
            check={"range_cells":len(cells),"populated_cells":sum(v is not None for v in cells),
                   "cached_points":len(cache),"differences":[],"different_numeric_spellings":0}
            for i in sorted(set(range(len(cells))) | set(cache)):
                a=cache.get(i);b=cells[i] if 0<=i<len(cells) else None
                if a==b:continue
                if a is not None and b is not None and key in ("val","xVal","yVal","bubbleSize"):
                    try:
                        va,vb=Decimal(a),Decimal(b)
                        if abs(va-vb)<=max(abs(va),abs(vb))*Decimal("1e-14"):
                            check["different_numeric_spellings"]+=1;continue
                    except InvalidOperation:pass
                check["differences"].append({"idx":i,"cache":a,"xlsx":b})
            ch["xlsx_check"]=check

