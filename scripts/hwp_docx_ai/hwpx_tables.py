"""Exact column-edge constraints, merged owner cells and vertical continuations."""
from collections import defaultdict, deque
from copy import deepcopy
import numpy as np

if __package__:
    from .hwpx_xml import attr, add, elem, first, local, num, signed_num, q, twips, w
    from .hwpx_xml import align_table_border, separate_table, single_page_form
    from .hwp5_ooxml import settle_numeric_cell
    from .table_pagination import banner_spacer_rows, form_banner_rows, keep_row_with_next, short_vmerge_rows
else:
    from hwpx_xml import attr, add, elem, first, local, num, signed_num, q, twips, w
    from hwpx_xml import align_table_border, separate_table, single_page_form
    from hwp5_ooxml import settle_numeric_cell
    from table_pagination import banner_spacer_rows, form_banner_rows, keep_row_with_next, short_vmerge_rows


def solve_widths(n, constraints, target):
    if n < 1 or n > 1024:
        raise ValueError(f"Invalid column count {n}")
    edges=defaultdict(list)
    bounds=set(constraints)
    for start,end,width in bounds:
        edges[start].append((end,width))
        edges[end].append((start,-width))
    pos={0:0};todo=deque([0])
    while todo:
        a=todo.popleft()
        for b,d in edges[a]:
            if b not in pos:
                pos[b]=pos[a]+d
                todo.append(b)
    if len(pos)==n+1 and all(pos[b]-pos[a]==d for a,b,d in bounds):
        widths=np.diff([pos[i] for i in range(n+1)])
        if (widths>=0).all():return widths,0
    a=np.zeros((len(constraints),n));b=np.zeros(len(constraints))
    for i,(lo,hi,size) in enumerate(constraints):
        a[i,lo:hi]=1
        b[i]=size
    # Among indistinguishable columns use equal widths. Thin ridge only selects
    # the null-space component, without altering determined edge differences.
    prior=np.full(n,target/n)
    x=prior+np.linalg.lstsq(a,b-a@prior,rcond=None)[0]
    if (x<0).any():
        x=np.maximum(0,x)
        ata=a.T@a;atb=a.T@b;step=1/max(np.linalg.norm(ata,2),1)
        for _ in range(2000):
            nxt=np.maximum(0,x-step*(ata@x-atb))
            if np.max(abs(nxt-x))<1e-6:break
            x=nxt
    return x,float(max(abs(a@x-b), default=0))


def margins(parent, name, source):
    if source is None:return
    group=w(parent,name)
    for side in ("top","left","bottom","right"):
        w(group,side,w=max(0,twips(signed_num(source,side))),type="dxa")


def background(engine, source, target, width):
    """Word has flat cell shading. Anchor image/gradient fills behind cell contents."""
    border=engine.styles.maps["borderFill"].get(source.get("borderFillIDRef"))
    if border is None:return
    brush=border.find(".//{*}imgBrush")
    gradient=border.find(".//{*}gradBrush")
    if gradient is None:gradient=border.find(".//{*}gradation")
    if brush is None and gradient is None:return
    height=max(1,num(first(source,"cellSz"),"height"))
    p=first(target,"p")
    if p is None:p=w(target,"p")
    run=elem("w:r")
    p.insert(1 if first(p,"pPr") is not None else 0,run)
    engine.drawing_id+=1
    style=(f"position:absolute;width:{width/100:.3f}pt;height:{height/100:.3f}pt;"
           "margin-left:0;margin-top:0;z-index:-251658240;mso-position-horizontal-relative:text;"
           "mso-position-vertical-relative:text")
    frame=add(w(run,"pict"),"v:rect",id=f"HCellBackground{engine.drawing_id}",style=style,stroked="f",**{"o:allowincell":"t"})
    if brush is not None:
        image=brush.find(".//{*}img")
        if __package__:
            from .hwpx_drawings import media
        else:
            from hwpx_drawings import media
        rid=media(engine,attr(image,"binaryItemIDRef"),width,height)
        if rid:add(frame,"v:fill",type="tile" if "TILE" in attr(brush,"mode") else "frame",**{"r:id":rid})
    else:
        colors=[a.get("value") or a.get("color") or a.text for a in gradient if a.tag.rsplit("}",1)[-1]=="color"]
        colors=[c for c in colors if c and c.startswith("#")]
        if colors:
            frame.set("fillcolor",colors[0])
            stops=";".join(f"{i/max(1,len(colors)-1):.6f} {c}" for i,c in enumerate(colors))
            add(frame,"v:fill",type="gradient" if attr(gradient,"type","LINEAR")=="LINEAR" else "gradientRadial",
                angle=num(gradient,"angle"),color2=colors[-1],colors=stops)

def table(engine, source, parent, story, depth, host_props=None):
    engine.stats["tables"]+=1
    engine.stats["nested_tables"]+=int(depth>0)
    rows=source.findall("{*}tr")
    count=num(source,"colCnt")
    row_count=num(source,"rowCnt",len(rows))
    slots=[{} for _ in range(row_count)]
    constraints=[]
    for ri,row in enumerate(rows):
        for cell in row.findall("{*}tc"):
            addr=first(cell,"cellAddr");span=first(cell,"cellSpan")
            r=num(addr,"rowAddr",ri);c=num(addr,"colAddr")
            rs=max(1,num(span,"rowSpan",1));cs=max(1,num(span,"colSpan",1))
            if not 0<=r<r+rs<=row_count or not 0<=c<c+cs<=count:
                raise ValueError(f"Invalid cell address {r},{c} extent {rs},{cs}")
            width=num(first(cell,"cellSz"),"width")
            if 0 < width < 2**31:
                constraints.append((c,c+cs,width))
            else:
                engine.notice("invalid_cell_width",f"Row {r}, column {c} stores {width}; solve from other cells")
            engine.stats["logical_cells"]+=1
            engine.stats["merged_Regions"]+=int(rs*cs>1)
            for j in range(r,r+rs):
                if c in slots[j]:raise ValueError(f"Overlapping cell {j},{c}")
                slots[j][c]=(cell,cs,rs,j!=r)
    target=num(first(source,"sz"),"width")
    widths,resid=solve_widths(count,constraints,target)
    scale=1
    if depth:
        parent_width=parent.find("{*}tcPr/{*}tcW")
        parent_margins=parent.find("{*}tcPr/{*}tcMar")
        if parent_margins is None:
            outer=next((ancestor for ancestor in parent.iterancestors() if ancestor.tag==q("w:tbl")),None)
            if outer is not None:parent_margins=outer.find("{*}tblPr/{*}tblCellMar")
        available=engine.available
        if parent_width is not None:
            available=max(1,5*(int(parent_width.get(q("w:w")))-sum(int(side.get(q("w:w"))) for side in
                            (parent_margins if parent_margins is not None else ()) if side.tag in (q("w:left"),q("w:right")))))
        max_row=max((sum(num(first(cell,"cellSz"),"width") if 0<num(first(cell,"cellSz"),"width")<2**31
                         else sum(widths[c:c+cs]) for c,(cell,cs,rs,cont) in row.items()) for row in slots),default=0)
        scale=min(1,available/max(1,sum(widths),max_row))
        widths=widths*scale
    elif sum(widths)>engine.available:
        # Full-width tables sometimes include the cell borders in their cached
        # grid. Reserve at most the printable width before adding indentation.
        scale=max(1,engine.available)/sum(widths)
        widths=widths*scale
    if resid>1:engine.notice("inconsistent_table_widths",f"Source cell constraints disagree; maximum residual {resid:.2f} HWPUNIT")
    grid=np.diff(np.rint(np.r_[0,np.cumsum(widths)]/5).astype(int))
    t=w(parent,"tbl");pr=w(t,"tblPr")
    w(pr,"tblW",w=int(sum(grid)),type="dxa")
    pos=first(source,"pos")
    align=attr(pos,"horzAlign").lower()
    inline=attr(pos,"treatAsChar")=="1"
    if inline and host_props is not None:
        align=attr(first(host_props,"jc"),q("w:val"),"left")
        outer=first(source,"outMargin")
        if (not depth and align=="right" and num(outer,"left")==num(outer,"right")
                and abs(sum(widths)+2*num(outer,"right")-engine.available)<5):
            align="center"
    align=align if align in ("center","right") else "left"
    w(pr,"jc",val=align)
    spacing=num(source,"cellSpacing")
    if spacing:w(pr,"tblCellSpacing",type="dxa",w=twips(spacing))
    indent=signed_num(pos,"horzOffset")
    if inline:
        host_ind=first(host_props,"ind")
        indent=5*(num(host_ind,q("w:left"))+num(host_ind,q("w:firstLine"))-num(host_ind,q("w:hanging"))) if align=="left" else 0
    limit=available-round(max(sum(widths),max_row*scale)) if depth else engine.available-round(sum(widths))
    indent=min(max(0,indent),max(0,limit))
    if indent:
        available_twips=twips(available if depth else engine.available)
        w(pr,"tblInd",type="dxa",w=min(twips(indent),max(0,available_twips-int(sum(grid)))))
    engine.styles.borders(pr,source.get("borderFillIDRef"),"tblBorders")
    w(pr,"tblLayout",type="fixed");margins(pr,"tblCellMar",first(source,"inMargin"))
    g=w(t,"tblGrid")
    for width in grid:w(g,"gridCol",w=int(width))
    row_heights=[max((num(first(src,"cellSz"),"height") for src,cs,rs,cont in row.values() if rs==1),default=0) for row in slots]
    nested_rows=[any(src.find(".//{*}tbl") is not None for src,_,_,_ in row.values()) for row in slots]
    pagination_heights=[max((num(first(src,"cellSz"),"height")/rs for src,_,rs,_ in row.values()),default=0) for row in slots]
    spans=[(ri,rs,num(first(src,"cellSz"),"height")) for ri,row in enumerate(slots)
           for src,_,rs,cont in row.values() if not cont]
    merge_keep=short_vmerge_rows(spans,pagination_heights,nested_rows,engine.text_height)
    banner_cells=[]
    for ri,row in enumerate(slots):
        for c,(src,cs,rs,cont) in row.items():
            if cont:continue
            paras=src.findall("{*}subList/{*}p")
            text="\n".join("".join("\n" if n.tag.rsplit("}",1)[-1]=="lineBreak" else n.text or ""
                                     for n in p.iter() if n.tag.rsplit("}",1)[-1] in ("t","lineBreak")) for p in paras)
            lines=len(src.findall("{*}subList/{*}p/{*}linesegarray/{*}lineseg"))
            banner_cells.append(dict(row=ri,col=c,cs=cs,rs=rs,h=num(first(src,"cellSz"),"height"),
                                     w=num(first(src,"cellSz"),"width"),text=text,lines=lines,nested=nested_rows[ri]))
    banner_keep=form_banner_rows(banner_cells,count,row_count,engine.text_height)
    spacer_rows=[]
    eligible_banners={ri for ri in banner_keep if ri+2<row_count}
    inspected_rows={ri+offset for ri in eligible_banners for offset in (1,2)}
    for ri,row in enumerate(slots if eligible_banners else ()):
        meta=[]
        for col,(src,cs,rs,cont) in (row.items() if ri in inspected_rows else ()):
            paras=src.findall("{*}subList/{*}p")
            def safe_para(p):
                if p.get("pageBreak","0")!="0" or p.get("columnBreak","0")!="0":return False
                if not hasattr(engine.styles,"para"):return False
                style=engine.styles.maps.get("style",{}).get(p.get("styleIDRef"))
                for key in (p.get("paraPrIDRef"),attr(style,"paraPrIDRef")):
                    props,heading=engine.styles.para(key)
                    br=first(props,"pageBreakBefore")
                    if heading or br is not None and attr(br,q("w:val"),"1") not in ("0","false","off"):return False
                return True
            safe=not cont and all(safe_para(p) for p in paras)
            allowed={"tc","subList","p","run","t","linesegarray","lineseg","cellAddr","cellSpan","cellSz","cellMargin"}
            empty=safe and all(local(n) in allowed for n in src.iter()) and all(not (n.text or "") for n in src.iter() if local(n)=="t")
            text="".join(n.text or "" for n in src.iter() if local(n)=="t")
            meta.append(dict(col=col,cs=cs,rs=rs,h=num(first(src,"cellSz"),"height"),empty=empty,safe=safe,text=text))
        spacer_rows.append(meta)
    spacer_keep=banner_spacer_rows(eligible_banners,spacer_rows,count,engine.text_height)
    box_header_end=0
    if depth==0 and row_count>=2:
        for ri,h in enumerate(row_heights):
            if h>=.40*engine.text_height or (row_count<=3 and .55*engine.text_height<=sum(row_heights)<=1.05*engine.text_height and h==max(row_heights)):
                box_header_end=ri
                break
            if h>.15*engine.text_height:break
    header_open=True
    for ri,cells in enumerate(slots):
        tr=w(t,"tr");rp=w(tr,"trPr")
        is_header=any(attr(x[0],"header")=="1" for x in cells.values())
        header_open=header_open and is_header
        if source.get("repeatHeader")=="1" and header_open:w(rp,"tblHeader")

        heights=[num(first(src,"cellSz"),"height") for src,cs,rs,cont in cells.values() if rs==1]
        def content_height(cell):
            lines=cell.findall("{*}subList/{*}p/{*}linesegarray/{*}lineseg")
            return sum(max(0,num(line,"vertsize")+num(line,"spacing")) for line in lines)
        tall=max([0,*heights,*(content_height(src) for src,_,_,_ in cells.values())])>.60*engine.text_height
        nested=any(src.find(".//{*}tbl") is not None for src,_,_,_ in cells.values())
        if source.get("pageBreak")!="CELL" and not nested and not tall:w(rp,"cantSplit")
        if heights and max(heights)>0:
            height=max(heights)
            if depth==0 and attr(pos,"treatAsChar")=="0" and height>.72*engine.text_height and any(content_height(src) for src,_,_,_ in cells.values()):
                height=round(.72*engine.text_height)
            w(rp,"trHeight",val=min(31680,twips(height)),hRule="atLeast")
        keys=sorted(cells)
        cursor=keys[0] if keys else count
        if cursor:w(rp,"gridBefore",val=cursor)
        for c in keys:
            cell,cs,rs,cont=cells[c]
            if c<cursor:raise ValueError("Overlapping cell span")
            if c>cursor:
                gap=w(tr,"tc")
                w(w(gap,"tcPr"),"gridSpan",val=c-cursor);w(gap,"p")
                engine.notice("unaddressed_cell_gap",f"Empty span at row {ri} column {cursor}")
            cursor=c+cs
            tc=w(tr,"tc");cp=w(tc,"tcPr")
            cw=int(sum(grid[c:c+cs]))
            local_width=num(first(cell,"cellSz"),"width")
            if depth and resid>1 and 0<local_width<2**31:
                cw=round(local_width*scale/5)
            w(cp,"tcW",w=cw,type="dxa")
            if cs>1:w(cp,"gridSpan",val=cs)
            if rs>1:w(cp,"vMerge",val="continue" if cont else "restart")
            engine.styles.borders(cp,cell.get("borderFillIDRef"),"tcBorders")
            sub=first(cell,"subList")
            direction=attr(sub,"textDirection")
            derived_margin=engine.derivative and cell.get("hasMargin")=="0" and direction=="VERTICAL"
            if cell.get("hasMargin")=="1" or derived_margin:margins(cp,"tcMar",first(cell,"cellMargin"))
            if direction.startswith("VERTICAL") and not derived_margin:w(cp,"textDirection",val="tbRl")
            if derived_margin and not cont:engine.stats["corrected_cell_directions"]+=1
            w(cp,"vAlign",val={"CENTER":"center","BOTTOM":"bottom"}.get(attr(sub,"vertAlign"),"top"))
            if sub is not None and not cont:
                # Picture anchors use the source layout margin. A derivative's
                # vertical-text correction affects Word's tcMar only; nested
                # tables obtain that actual tcMar from their parent above.
                margin=first(cell,"cellMargin") if cell.get("hasMargin")=="1" else first(source,"inMargin")
                prev=engine.available
                outer_left=engine.cell_left
                occupied=round(sum(widths))
                # Page-positioned pictures keep the source cell origin when a
                # table indent is reduced to keep the Word grid printable.
                picture_indent=indent if depth or inline else min(prev,max(0,signed_num(pos,"horzOffset")))
                offset={"center":(prev-occupied)//2,"right":prev-occupied}.get(align,picture_indent)
                engine.cell_left=outer_left+max(0,offset)+round(sum(widths[:c]))+signed_num(margin,"left")
                engine.available=max(1,round(sum(widths[c:c+cs]))-signed_num(margin,"left")-signed_num(margin,"right"))
                try:engine.blocks(sub,tc,story,depth+1)
                finally:engine.available,engine.cell_left=prev,outer_left
                settle_numeric_cell(tc)
            if tc[-1].tag!=q("w:p"):w(tc,"p")
            if not cont:background(engine,cell,tc,max(1,round(sum(widths[c:c+cs]))))
        if cursor<count:w(rp,"gridAfter",val=count-cursor)
        if (ri<box_header_end or header_open and source.get("repeatHeader")=="1" and ri+1<row_count
                or ri in merge_keep or ri in banner_keep or ri in spacer_keep):
            keep_row_with_next(tr)
    if inline and not depth and align=="right":
        align_table_border(t,"right")
    separate_table(t)
    ratio=num(first(source,"sz"),"height")/max(1,engine.text_height)
    if depth==0 and parent is engine.body and .76<=ratio<=1.08 and single_page_form(t,ratio):
        # Compacted only once the following source content is known to start
        # after a page or section break (Engine.blocks).
        engine.form_candidates.append((t,ratio>=.95 and row_count>=25))
    return t

