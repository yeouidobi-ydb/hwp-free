"""Readable Markdown from the addressable structure and physical PDF page transcript."""
from collections import defaultdict
from html import escape

def esc(s):return escape(str(s) if s is not None else "", quote=True)

def _chart_cells(channel):
    # A category index can occur once per level. Preserve the cached rows in
    # source order without inventing values for gaps in a parent level.
    if not channel.get("levels"):
        return {p["idx"]: esc(p["v"]) for p in channel["points"]}
    cells = defaultdict(list)
    for level, points in enumerate(channel["levels"]):
        for point in points:
            cells[point["idx"]].append(f'lvl[{level}] ' + esc(point["v"]))
    return {idx: "<br>".join(labels) for idx, labels in cells.items()}


def chart(c):
    out=["<strong>"+esc(c["title"] or c["target"])+"</strong>"]
    for s in c["series"]:
        ch=s["channels"]
        name=" / ".join(p["v"] for p in ch.get("tx",{}).get("points",[]))
        keys=[k for k in ("cat","xVal","val","yVal","bubbleSize") if k in ch]
        maps={k:_chart_cells(ch[k]) for k in keys}
        ids=sorted({i for k in keys for i in maps[k]})
        out.append("<table><caption>"+esc(name)+"</caption><thead><tr><th>idx</th>"+ "".join("<th>"+esc(k)+"</th>" for k in keys)+"</tr></thead><tbody>")
        for i in ids:out.append("<tr><td>"+str(i)+"</td>"+"".join("<td>"+maps[k].get(i, "")+"</td>" for k in keys)+"</tr>")
        out.append("</tbody></table>")
        out.append(" ".join(esc(k+" "+str(ch[k]["format"])) for k in keys if ch[k].get("format")))
    return "\n".join(out)

def block(b):
    kind=b["kind"]
    if kind=="chart":return chart(b)
    if kind=="textbox":return "<aside>"+"\n".join(map(block,b["blocks"]))+"</aside>"
    if kind=="table":
        out=['<table id="'+b["id"]+'">']
        for row in b["rows"]:
            out.append("<tr>")
            if row["gridBefore"]:out.append('<td colspan="'+str(row["gridBefore"])+'" data-grid-gap="before"></td>')
            for cell in row["cells"]:
                visible=cell.get("borders",{})
                diag=[k for k in ("tl2br","tr2bl") if k in visible and visible[k].get("val") not in ("nil","none")]
                color=cell.get("shading",{}).get("fill","")
                style=' style="background-color:#'+color+'"' if len(color)==6 and all(c in "0123456789abcdefABCDEF" for c in color) else ""
                td="th" if row["header"] else "td"
                spans="".join(f' {k}="{cell[k]}"' for k in ("rowspan","colspan") if cell[k]>1)
                content="<br/>".join(block(x) for x in cell["blocks"])
                out.append("<"+td+spans+style+">"+("[대각선 "+", ".join(diag)+"] " if diag else "")+content+"</"+td+">")
            if row["gridAfter"]:out.append('<td colspan="'+str(row["gridAfter"])+'" data-grid-gap="after"></td>')
            out.append("</tr>")
        return "\n".join(out+["</table>"])
    if kind!="paragraph":return ""
    n=b.get("number",{});s=esc(n.get("label",n.get("xml_label","")))
    if s:s+=" "
    for t in b["tokens"]:
        k=t["kind"]
        if k in ("text","symbol"):s+=esc(t["text"]).replace("\n","<br/>")
        elif k=="equation":s+="<code>"+esc(t["text"])+"</code>"
        elif k in ("textbox","chart"):s+="\n"+block(t)+"\n"
        elif k=="image":s+="[그림 "+esc(t["relationship"].get("target",""))+"]"
        elif k in ("footnoteReference","endnoteReference","commentReference"):s+="<sup>["+k+" "+esc(t["ref"])+"]</sup>"
        elif k=="hyperlink":s+="<small>["+esc(t["target"])+"]</small> "
        elif k=="field" and t.get("target"):s+="<small>["+esc(t["target"])+"]</small> "
    return s

def markdown(doc,pages):
    bypage=defaultdict(list);continuations=defaultdict(list)
    for b in doc["body"]:
        loc=b.get("pages",[])
        bypage[loc[0] if loc else None].append(b)
        for p in loc[1:]:continuations[p].append(b["id"])
    out=["# "+esc(doc["source"]["name"]),
         esc(doc["renderer"])+"에서 출력한 페이지는 PNG에서 확인합니다. 표와 차트 원시 수치는 첫 페이지에 한 번 수록하며, 여러 페이지에 걸친 블록은 같은 ID로 연결합니다. PDF 텍스트는 인쇄된 레이블과 머리말·꼬리말의 보조 대조 자료입니다."]
    for p in pages:
        i=p["page"];out.extend([f'<!-- Page {i} ({p["png"]}) -->',f'## Page {i}',f'[페이지 이미지]({p["png"]})'])
        if continuations[i]:out.append("앞 페이지에서 이어지는 블록 "+", ".join(continuations[i]))
        for b in bypage[i]:
            s=block(b)
            if s.strip():out.append('<!-- '+b["id"]+' -->\n'+s)
        transcript="\n".join("".join(t["text"] for t in l["spans"]) for l in p["pdf_lines"])
        out.append("<details><summary>이 페이지의 PDF 텍스트</summary><pre>"+esc(transcript)+"</pre></details>")
    unresolved=[block(b) for b in bypage[None] if block(b).strip()]
    if unresolved:out.extend(["## 페이지 위치 미확정",*unresolved])
    if doc["stories"]:out.append("## 머리말·꼬리말·주석 원본")
    for part,story in doc["stories"].items():
        out.append("### "+part)
        for b in story.get("blocks",[]):out.append(block(b))
        for el in story.get("entries",[]):
            if el["properties"].get("type") in ("separator","continuationSeparator"):continue
            out.append("ID "+esc(el["ref"])+" "+" ".join(block(b) for b in el["blocks"]))
    return "\n\n".join(out)+"\n"

