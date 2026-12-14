"""Exact column-edge constraints, merged owner cells and vertical continuations."""
from collections import defaultdict, deque
from copy import deepcopy
import numpy as np

if __package__:
    from .hwpx_xml import attr, add, elem, first, local, num, signed_num, q, twips, w
    from .hwpx_xml import align_table_border, separate_table, single_page_form
    from .hwp5_ooxml import settle_numeric_cell
    from .hwpx_native_sum import amount_cells
    from .table_pagination import banner_spacer_rows, form_banner_rows, keep_row_with_next, short_vmerge_rows
else:
    from hwpx_xml import attr, add, elem, first, local, num, signed_num, q, twips, w
    from hwpx_xml import align_table_border, separate_table, single_page_form
    from hwp5_ooxml import settle_numeric_cell
    from hwpx_native_sum import amount_cells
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

def _position_form(source, table, text_height):
    """Keep a leading floating form below its inline title without reordering XML."""
    run = source.getparent()
    if run is None or local(run) != "run" or table.getprevious() is not None:
        return
    host = run.getparent()
    title = source.getnext()
    if (host is None or local(host) != "p" or host.findall("{*}run") != [run]
            or title is None or local(title) != "tbl" or run.findall("{*}tbl") != [source, title]
            or any(local(n) not in ("secPr", "ctrl", "tbl", "t") or
                   (local(n) == "t" and ("".join(n.itertext()).strip() or len(n))) for n in run)
            or any(first(t, "caption") is not None for t in (source, title))):
        return
    pos = first(source, "pos")
    x, y = signed_num(pos, "horzOffset"), signed_num(pos, "vertOffset")
    height = num(first(source, "sz"), "height")
    title_height = num(first(title, "sz"), "height")
    if (attr(pos, "treatAsChar") != "0" or attr(pos, "vertRelTo") != "PARA"
            or attr(pos, "horzRelTo") != "COLUMN" or attr(pos, "vertAlign") != "TOP"
            or attr(pos, "horzAlign") != "LEFT" or attr(source, "textWrap") != "TOP_AND_BOTTOM"
            or attr(first(title, "pos"), "treatAsChar") != "1" or num(title, "rowCnt") != 1
            or not 0 < title_height <= y or height + y > text_height):
        return
    # Limit this to a single form with no following content to pull onto its page.
    tail = host.getnext()
    if tail is not None and (local(tail) != "p" or tail.getnext() is not None
                             or any(len(r) for r in tail.findall("{*}run"))):
        return

    def line_height(p):
        line = first(first(p, "linesegarray"), "lineseg")
        return max(0, num(line, "vertsize") + num(line, "spacing"))

    # Word can grow minimum row heights for cell end marks. Leave one host
    # line for that growth plus the trailing paragraph, using HWP layout units.
    budget = text_height - y - line_height(host) - line_height(tail)
    if budget <= 0:
        return
    props = first(table, "tblPr")
    # The floating x position replaces inline indentation. Word drops both
    # redundant indentation and explicit default text distances when saving.
    indent = first(props, "tblInd")
    if indent is not None:
        props.remove(indent)
    anchor = w(props, "tblpPr", vertAnchor="text", tblpX=twips(x), tblpY=twips(y))
    props.insert(0, anchor)
    if height > budget:
        for row in table.findall(q("w:tr")):
            minimum = first(first(row, "trPr"), "trHeight")
            if attr(minimum, q("w:hRule")) == "atLeast":
                value = num(minimum, q("w:val"))
                minimum.set(q("w:val"), str(max(1, round(value * budget / height))))


def _position_float(engine, source, table, depth, parent):
    """Map explicitly positioned, single-page floating tables when representable."""
    pos = first(source, "pos")
    if attr(pos, "treatAsChar") != "0" or first(first(table, "tblPr"), "tblpPr") is not None:
        return
    x, y = signed_num(pos, "horzOffset"), signed_num(pos, "vertOffset")
    # Top-and-bottom zero-offset tables commonly express pagination, not a float.
    # Square wrapping with an explicit anchor and offsets expresses placement.
    if not x and not y and (attr(source, "textWrap") != "SQUARE" or
                            any(pos.get(key) is None for key in
                                ("horzRelTo", "vertRelTo", "horzOffset", "vertOffset"))):
        return
    if getattr(engine, "legacy_layout", False) or getattr(engine, "legacy_float_spacing", False):
        return
    hrel = {"PAPER": "page", "PAGE": "margin", "COLUMN": "text", "PARA": "text"}
    vrel = {"PAPER": "page", "PAGE": "margin", "PARA": "text"}
    ha = {"LEFT": "left", "CENTER": "center", "RIGHT": "right"}
    va = {"TOP": "top", "CENTER": "center", "BOTTOM": "bottom"}
    hr, vr = attr(pos, "horzRelTo"), attr(pos, "vertRelTo")
    halign, valign = attr(pos, "horzAlign"), attr(pos, "vertAlign")
    height = num(first(source, "sz"), "height")
    outer = first(source, "outMargin")
    margins = {side: signed_num(outer, side) for side in ("left", "right", "top", "bottom")}
    supported = (depth == 0 and parent is engine.body and hr in hrel and vr in vrel and halign in ha and valign in va
                 and (not x or halign == "LEFT") and (not y or valign == "TOP")
                 and attr(source, "textWrap") == "SQUARE"
                 and attr(source, "textFlow", "BOTH_SIDES") == "BOTH_SIDES"
                 and attr(pos, "flowWithText", "1") == "1"
                 and attr(pos, "allowOverlap", "0") in ("0", "1")
                 and height > 0 and height + max(0, y) <= engine.text_height
                 and all(value >= 0 for value in margins.values()))
    if not supported:
        engine.notice("unsupported_floating_table_placement",
                      "Floating table placement cannot be represented safely; retained inline layout", "warning")
        return
    if hr == "PARA":
        engine.notice("floating_table_paragraph_anchor_approximated",
                      "Word table positioning uses the text area for a paragraph-relative horizontal anchor", "warning")
    props = first(table, "tblPr")
    indent = first(props, "tblInd")
    if indent is not None:
        props.remove(indent)
    args = {"horzAnchor": hrel[hr], "vertAnchor": vrel[vr]}
    args["tblpX" if x else "tblpXSpec"] = twips(x) if x else ha[halign]
    args["tblpY" if y else "tblpYSpec"] = twips(y) if y else va[valign]
    for side, name in (("left", "leftFromText"), ("right", "rightFromText"),
                       ("top", "topFromText"), ("bottom", "bottomFromText")):
        args[name] = twips(margins[side])
    anchor = w(props, "tblpPr", **args)
    props.insert(0, anchor)
    overlap = w(props, "tblOverlap", val="overlap" if attr(pos, "allowOverlap") == "1" else "never")
    props.insert(1, overlap)
    engine.layout_changed = True
    engine.float_spacing_changed = True


def _word_full_width_grid(source, host_props, slots, width, available):
    """Word can align the outer cells' text edges with the body margins.

    Preserve the grid only when the entire excess is accounted for by
    Word's default 108-twip padding on both edges of every row.
    """
    padding = 108 * 5
    if (not slots or twips(width) != twips(available) + 2 * twips(padding)
            or width != num(first(source, "sz"), "width") or num(source, "cellSpacing")):
        return False
    pos = first(source, "pos")
    outer = first(source, "outMargin")
    flowing = (attr(pos, "treatAsChar") == "0" and attr(pos, "flowWithText") == "1"
               and attr(pos, "vertRelTo") == "PARA" and attr(pos, "horzRelTo") == "COLUMN"
               and attr(source, "textWrap") == "TOP_AND_BOTTOM" and not num(pos, "vertOffset")
               and attr(pos, "allowOverlap") == "0" and attr(source, "pageBreak") == "CELL")
    if ((attr(pos, "treatAsChar") != "1" and not flowing) or attr(pos, "horzAlign").lower() != "left"
            or num(pos, "horzOffset") or num(outer, "left") or num(outer, "right")):
        return False
    if host_props is not None:
        ind = first(host_props, "ind")
        offset = num(ind, q("w:left")) + num(ind, q("w:firstLine")) - num(ind, q("w:hanging"))
        if (attr(first(host_props, "jc"), q("w:val"), "left") in ("center", "right")
                or offset or num(ind, q("w:right"))):
            return False
    for row in slots:
        if not row:
            return False
        for col, side in ((min(row), "left"), (max(row), "right")):
            cell = row[col][0]
            margin = first(cell, "cellMargin") if cell.get("hasMargin") == "1" else first(source, "inMargin")
            if num(margin, side) != padding:
                return False
    return True


def _compact_merged_rows(table):
    """Keep empty merge continuations from inflating short form rows.

    The importer supplies a 12 pt minimum for rows without a source height.
    Word includes the last paragraph gap and the empty continuation's
    default line box. Only adjust the generated, uniform-height grid.
    """
    rows = table.findall(q("w:tr"))
    if (len(rows) < 10 or table.find(".//" + q("w:vMerge")) is None
            or any(table.find(".//" + q("w:" + name)) is not None
                   for name in ("tbl", "drawing", "pict", "textDirection"))):
        return False
    for row in rows:
        height = row.find(q("w:trPr") + "/" + q("w:trHeight"))
        if (attr(height, q("w:hRule")) != "atLeast" or num(height, q("w:val")) != 240):
            return False
    changed = False
    for tc in table.iter(q("w:tc")):
        pr = tc.find(q("w:tcPr"))
        ps = tc.findall(q("w:p"))
        if pr is None or not ps:
            continue
        last = ps[-1]
        merge = first(pr, "vMerge")
        if not len(last) and attr(merge, q("w:val")) == "continue":
            w(pr, "hideMark")
            w(w(last, "pPr"), "spacing", after=0, line=20, lineRule="exact")
        else:
            spacing = last.find(q("w:pPr") + "/" + q("w:spacing"))
            if spacing is not None and attr(spacing, q("w:lineRule")) == "auto":
                spacing.set(q("w:after"), "0")
            elif (attr(merge, q("w:val")) != "continue"
                  or any(n.tag != q("w:pPr") for n in last)):
                continue
        margins = first(pr, "tcMar")
        for name in ("top", "bottom"):
            edge = first(margins, name)
            if attr(edge, q("w:type")) == "dxa" and num(edge, q("w:w")) == 28:
                # Reserve 0.4 pt of the default 1.4 pt vertical inset. Never
                # impose an exact height on text or on the row itself.
                edge.set(q("w:w"), "8")
        changed = True
    return changed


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
    elif sum(widths)>engine.available and (resid or not _word_full_width_grid(
            source,host_props,slots,sum(widths),engine.available)):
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
    amounts = set() if engine.legacy_form_pagination else amount_cells(source)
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
            if ri<len(rows) and rows[ri] in engine.source_minima:
                engine.word_minima.add(tr)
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
            # Interior edges of one vertical merge are not visible, but
            # Word allocates space for a repeated double bottom border.
            if (rs > 1 and ri + 1 < len(slots) and c in slots[ri+1]
                    and slots[ri+1][c][0] is cell and not getattr(engine, "legacy_layout", False)):
                edge=first(first(cp,"tcBorders"),"bottom")
                if attr(edge,q("w:val"))=="double" and num(edge,q("w:sz"))>=8:
                    edge.set(q("w:val"),"single")
                    edge.set(q("w:sz"),"3")
                    engine.layout_changed=True
            sub=first(cell,"subList")
            direction=attr(sub,"textDirection")
            derived_margin=engine.derivative and cell.get("hasMargin")=="0" and direction=="VERTICAL"
            if cell.get("hasMargin")=="1" or derived_margin:margins(cp,"tcMar",first(cell,"cellMargin"))
            if direction.startswith("VERTICAL") and not derived_margin:w(cp,"textDirection",val="tbRl")
            if derived_margin and not cont:engine.stats["corrected_cell_directions"]+=1
            # A fixed column of at most one inch can wrap the last digit in Word.
            if cell in amounts and 0 < cw <= 1440 and not direction.startswith("VERTICAL"):
                w(cp,"tcFitText")
                engine.form_pagination_changed = True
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
    if (inline and not depth and engine.version.get("application") == "hwp-free"
            and not getattr(engine, "legacy_merged_spacing", False)
            and _compact_merged_rows(t)):
        engine.merged_spacing_changed = True
    separate_table(t)
    ratio=num(first(source,"sz"),"height")/max(1,engine.text_height)
    if depth==0 and parent is engine.body and .76<=ratio<=1.08 and single_page_form(t,ratio):
        if not engine.legacy_form_position:
            _position_form(source, t, engine.text_height)
        # Compacted only once the following source content is known to start
        # after a page or section break (Engine.blocks).
        engine.form_candidates.append((t,ratio>=.95 and row_count>=25))
    _position_float(engine, source, t, depth, parent)
    return t



def _attachment_table(p):
    """A dedicated line containing one inline table, with no surrounding text."""
    if p is None or local(p) != 'p':
        return None
    nodes = [n for run in p.findall('{*}run') for n in run
             if local(n) != 't' or len(n) or n.text]
    if len(nodes) != 1 or local(nodes[0]) != 'tbl':
        return None
    source = nodes[0]
    lines = p.findall('{*}linesegarray/{*}lineseg')
    if len(lines) != 1 or attr(first(source, 'pos'), 'treatAsChar') != '1':
        return None
    return source, lines[0]


def fit_attachment_page(p, table, page):
    """Use saved one-page geometry for isolated attachment frames."""
    pair = _attachment_table(p)
    if not pair or page <= 0 or p.get('pageBreak') == '1':
        return False
    src, line = pair
    y, size = num(line, 'vertpos', -1), num(line, 'vertsize')
    if y < 0 or not .9*page <= num(first(src, 'sz'), 'height') <= size <= page-y:
        return False
    after = p.getnext()
    if after is not None and after.get('pageBreak') != '1':
        return False
    if y == 0:
        return _fit_picture_row(src, table, page)
    # Word otherwise spends a full extra line on the empty page-break host
    # before a title table. At EOF it also synthesizes a full end paragraph.
    title = p.getprevious()
    header = _attachment_table(title)
    if not header or title.get('pageBreak') != '1':
        return False
    source_title, title_line = header
    if (num(title_line, 'vertpos', -1) != 0 or not 0 < num(title_line, 'vertsize') <= y
            or num(source_title, 'rowCnt') != 1 or num(src, 'rowCnt') != 1 or num(src, 'colCnt') != 1):
        return False
    gap = table.getprevious()
    if gap is None or gap.tag != q('w:p') or len(gap) != 1 or first(gap, 'pPr') is None:
        return False
    word_title = gap.getprevious()
    if word_title is None or word_title.tag != q('w:tbl'):
        return False
    host = word_title.getprevious()
    if host is None or host.tag != q('w:p') or len(host) != 1:
        return False
    props = first(host, 'pPr')
    spacing = first(props, 'spacing')
    if (spacing is None or first(props, 'numPr') is not None or first(props, 'sectPr') is not None
            or attr(first(props, 'pageBreakBefore'), q('w:val')) != '1'):
        return False
    spacing.attrib.update({q('w:line'): '1', q('w:lineRule'): 'exact',
                           q('w:before'): '0', q('w:after'): '0'})
    if after is None:
        end = elem('w:p')
        w(w(end, 'pPr'), 'spacing', before=0, after=0, line=1, lineRule='exact')
        table.addnext(end)
    return True


def _fit_picture_row(source, table, page):
    # A wide floating image in a full-width final cell can push the preceding
    # rows out of place when Word wraps it outside the cell. The source's
    # picture-only line already contributes to the saved minimum row height.
    rows = source.findall('{*}tr')
    if len(rows) < 2 or len(rows[-1].findall('{*}tc')) != 1:
        return False
    cell = first(rows[-1], 'tc')
    full = num(first(cell, 'cellSz'), 'height')
    width = num(first(cell, 'cellSz'), 'width')
    if not (.75*page < full < page and width > 0 and
            num(first(cell, 'cellSpan'), 'colSpan') == num(source, 'colCnt')):
        return False
    paras = cell.findall('{*}subList/{*}p')
    if len(paras) < 2 or any(t.text for t in paras[0].iter('{*}t')):
        return False
    pics = paras[0].findall('{*}run/{*}pic')
    if len(pics) != 1 or pics[0].get('textWrap') != 'SQUARE':
        return False
    pos, size = first(pics[0], 'pos'), first(pics[0], 'sz')
    if (attr(pos, 'flowWithText') != '1' or attr(pos, 'treatAsChar') != '0'
            or attr(pos, 'horzRelTo') != 'PARA' or attr(pos, 'vertRelTo') != 'PARA'
            or not .98*width <= num(size, 'width') <= width):
        return False
    lines = [p.find('{*}linesegarray/{*}lineseg') for p in paras]
    reserve = num(lines[0], 'vertsize')
    if (not 0 < reserve <= .02*page or num(lines[0], 'vertpos', -1) != 0
            or num(lines[1], 'vertpos', -1) != num(size, 'height')
            or any(x is None or num(x, 'vertpos') + num(x, 'vertsize') > full-reserve for x in lines)):
        return False
    row = table.findall(q('w:tr'))[-1]
    anchors = list(row.iter(q('wp:anchor')))
    height = first(first(row, 'trPr'), 'trHeight')
    if (len(anchors) != 1 or anchors[0].get('layoutInCell') != '0'
            or attr(height, q('w:hRule')) != 'atLeast' or num(height, q('w:val')) != twips(full)):
        return False
    anchors[0].set('layoutInCell', '1')
    height.set(q('w:val'), str(twips(full-reserve)))
    return True
