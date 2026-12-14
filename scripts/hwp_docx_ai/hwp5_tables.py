"""Emit a fixed Word grid directly from the HWP cell addresses and spans."""
import itertools

if __package__:
    from .hwp5_records import bstr,read,u16,u32,solve_widths,paragraph_tokens,flow_offset
    from .hwpx_xml import align_table_border, separate_table, single_page_form
    from .hwp5_ooxml import add,q,set_borders,settle_numeric_cell,win_span
    from .hwp5_shapes import cell_background
    from .table_pagination import form_banner_rows,keep_row_with_next,short_vmerge_rows
else:
    from hwp5_records import bstr,read,u16,u32,solve_widths,paragraph_tokens,flow_offset
    from hwpx_xml import align_table_border, separate_table, single_page_form
    from hwp5_ooxml import add,q,set_borders,settle_numeric_cell,win_span
    from hwp5_shapes import cell_background
    from table_pagination import form_banner_rows,keep_row_with_next,short_vmerge_rows


def first_row_height(node):
    """Height of a table control's first row, the row Word binds a keep-with-next paragraph to."""
    source=next((c for c in node.children if c.tag==0x4d),None)
    if source is None:
        return 0
    cells=[read("4H2I",header.data,8) for header,_ in list_groups(node) if header.index>source.index]
    first=[c[5] for c in cells if c[1]==0 and c[3]==1] or [c[5] for c in cells if c[1]==0]
    return max(first,default=0)


def list_groups(node):
    groups=[]
    active=None
    for child in node.children:
        if child.tag==0x48:
            active=(child,[])
            groups.append(active)
        elif child.tag==0x42 and active:
            active[1].append(child)
        elif child.tag==0x4d:
            active=None
    return groups


def name_field(data,pos):
    if data[pos:pos+10]==bytes.fromhex("1b020100000000400100"):
        return bstr(data,pos+10)[0]
    return ""


def has_content(engine, paras):
    for p in paras:
        idx=u16(p.data,8)
        if idx<len(engine.info.paras) and engine.info.paras[idx]["heading"]:
            return True
        if any(k!="text" or v for k,v,_ in paragraph_tokens(p)):
            return True
    return False


def protect_cell_ascent(engine,p,node):
    spacing=p.find(q("w:pPr")+"/"+q("w:spacing"))
    if spacing is None or spacing.get(q("w:lineRule"))!="auto":return
    cs=next((u32(n.data,4) for n in node.children if n.tag==0x44 and len(n.data)>=8),0)
    if cs<len(engine.info.chars):
        span=win_span(engine.fmt.font(engine.info.chars[cs],0))
        minimum=round(240*1.09*(32/41.5)/span)
        spacing.set(q("w:line"),str(max(minimum,int(spacing.get(q("w:line"))))))


def floating_position(engine, parent, node, depth, available, paired=False, title_bottom=0):
    """Project explicit, small top-level HWP object positions into Word tables."""
    data=node.data
    if len(data)<36:
        return None
    flags=u32(data,4)
    if flags & 1:
        return None
    vrel=(flags>>3)&3
    hrel=(flags>>8)&3
    va=(flags>>5)&7
    ha=(flags>>10)&7
    wrap=(flags>>21)&7
    width,height=read("2I",data,16)
    y,x=read("2i",data,8)
    # A zero control word is ambiguous; do not invent a floating anchor.
    if not flags:
        if x or y:
            engine.issue("warning","floating_table_unsupported",node,
                         "Position offsets exist but control flags are missing")
        return None
    # Word floats wrap at their sides. Reserve the whole line for top-and-
    # bottom objects except for confirmed, horizontally separated peers.
    if not paired and flow_offset(node) is not None:
        if y:
            engine.issue("warning","top_bottom_table_flow",node,
                         "Top-and-bottom table placed in document flow; only positive paragraph offsets can add space")
        return None
    if (depth or parent is not engine.body or not width or not height or height>=engine.page_text_height or
            width>available or vrel>2 or hrel>3 or va>4 or ha>4 or wrap>3):
        engine.issue("warning","floating_table_unsupported",node,
                     "Table positioning could not safely be represented as a floating Word table")
        return None
    if title_bottom and vrel==2 and not va:
        if y<title_bottom:
            engine.issue("warning","floating_table_below_title",node,
                         "Floating table moved below its same-paragraph heading to avoid overlap")
        y=max(0,y-title_bottom)
    left,right,top,bottom=read("4H",data,28)
    attrs=dict(vertAnchor={0:"page",1:"margin",2:"text"}[vrel],
               horzAnchor={0:"page",1:"margin",2:"text",3:"text"}[hrel],
               leftFromText=round(left/5),rightFromText=round(right/5),
               topFromText=round(top/5),bottomFromText=round(bottom/5))
    if ha:
        attrs["tblpXSpec"]={1:"center",2:"right",3:"inside",4:"outside"}[ha]
        if x: engine.issue("warning","floating_table_alignment_offset",node,"Horizontal alignment and offset cannot both be represented")
    else: attrs["tblpX"]=round(x/5)
    if va:
        attrs["tblpYSpec"]={1:"center",2:"bottom",3:"inside",4:"outside"}[va]
        if y: engine.issue("warning","floating_table_alignment_offset",node,"Vertical alignment and offset cannot both be represented")
    else: attrs["tblpY"]=round(y/5)
    engine.issue("warning","floating_table_wrap_approximation",node,
                 f"HWP wrap mode {wrap} is approximated by Word floating-table text wrapping")
    if hrel==3:
        engine.issue("warning","floating_table_anchor_approximation",node,"Paragraph horizontal anchor is approximated by the text anchor")
    return attrs


def table(engine, parent, node, part, available, depth, host_align=0, inline_indent=0, *,
          paired=False, title_bottom=0, keep_title=False):
    source=next((c for c in node.children if c.tag==0x4d),None)
    if source is None:
        engine.issue("error","missing_table_record",node,"Table control has no TABLE record")
        return
    d=source.data
    prop,rows,cols,spacing=read("I3H",d)
    default_margins=read("4H",d,10)
    bf=u16(d,18+2*rows)
    at=20+2*rows
    zones=[read("5H",d,at+2+10*i) for i in range(u16(d,at))] if len(d)>=at+2 else []
    captions=[]
    cells=[]
    for header,paras in list_groups(node):
        raw=header.data
        if header.index<source.index:
            captions.append((u32(raw,8)&3,paras))
            continue
        col,row,cs,rs,w,h=read("4H2I",raw,8)
        flags=u32(raw,4)
        if not cs or not rs or row+rs>rows or col+cs>cols:
            raise ValueError(f"Invalid HWP cell bounds at {header.index}")
        cell_bf=u16(raw,32)
        zone=next((z[-1] for z in reversed(zones) if z[0]<=col<=z[2] and z[1]<=row<=z[3]),bf)
        cells.append(dict(row=row,col=col,cs=cs,rs=rs,w=w,h=h,flags=flags,paras=paras,
                          name=name_field(raw,39) if raw[38:39]==b"\xff" else "",
                          content=has_content(engine,paras),mar=read("4H",raw,24) if flags&65536 else default_margins,bf=cell_bf or zone))
    if not rows or not cols or rows*cols>2000000:
        raise ValueError("Invalid HWP table dimensions")
    widths,residual=solve_widths(cells,cols)
    # A single-page application form may end in a full-width signature block.
    # Its source cell height includes glyph height and padding. Registered fonts
    # reserve additional ascender/descender space in Word even on a single line.
    signed_form=(depth==0 and rows>=3 and .85*engine.page_text_height<=u32(node.data,20)<=engine.page_text_height
                 and any(c["row"]==rows-1 and c["cs"]==cols and len(c["paras"])>1 for c in cells))
    stats=engine.stats
    stats["max_width_residual_hwpunit"]=max(stats["max_width_residual_hwpunit"],residual)
    if residual>1:
        engine.issue("warning","inconsistent_table_widths",node,f"Maximum cell residual {residual} HWPUNIT")
    stats["tables"]+=1
    stats["nested_tables"]+=int(depth>0)
    stats["logical_cells"]+=len(cells)
    stats["merged_Regions"]+=sum(c["cs"]>1 or c["rs"]>1 for c in cells)
    for side,paras in captions:
        if side!=3:
            engine.paras(parent,paras,part,available,depth)
    tbl=add(parent,"w:tbl")
    pr=add(tbl,"w:tblPr")
    total=sum(widths)
    if depth and parent.tag==q("w:tc"):
        cp=parent.find(q("w:tcPr"))
        declared=cp.find(q("w:tcW"))
        margins=cp.find(q("w:tcMar"))
        if declared is not None and margins is not None:
            available=max(1,5*(int(declared.get(q("w:w")))-sum(int(side.get(q("w:w"))) for side in margins
                               if side.tag in (q("w:left"),q("w:right")))))
    # Row-local cell constraints can disagree with the least-squares grid.
    # Fit the widest actual row as well as the grid to the parent's content box.
    row_widths=[0]*rows
    if residual>1:
        for c in cells:
            for ri in range(c["row"],c["row"]+c["rs"]):
                row_widths[ri]+=c["w"] or sum(widths[c["col"]:c["col"]+c["cs"]])
    widest=max(total,*row_widths)
    scale=min(1,available/max(1,widest))
    # Round cumulative boundaries once. Merged widths and tblGrid then agree in twips.
    boundaries=[round(x*scale/5) for x in itertools.accumulate(widths,initial=0)]
    flags=u32(node.data,4)
    position=floating_position(engine,parent,node,depth,available,paired,title_bottom)
    if position is not None:
        add(pr,"w:tblpPr",**position)
        overlap=bool(flags & (1<<14)) and not (flags & (1<<13) and (flags>>3)&3==2)
        add(pr,"w:tblOverlap",val="overlap" if overlap else "never")
    add(pr,"w:tblW",type="dxa",w=boundaries[-1])
    align=(flags>>10)&7 if not flags&1 else {3:1,2:2}.get(host_align,0)
    if not depth and widest>=available:
        # In Word's legacy table layout a left/right aligned grid hangs by
        # the outer cell padding. Center a full-column grid on its borders.
        align=1
    add(pr,"w:jc",val={1:"center",2:"right"}.get(align,"left"))
    if spacing:
        add(pr,"w:tblCellSpacing",w=round(spacing/5),type="dxa")
    x=inline_indent if flags&1 else read("i",node.data,12)[0]
    if not depth and inline_indent and flags&1 and align==0:
        x+=u16(node.data,28)  # Space outside the inline control on its left.
    if position is None and x and align==0:
        indent=min(max(0,round(x/5)),max(0,round(available/5)-round(widest*scale/5)))
        if indent:add(pr,"w:tblInd",w=indent,type="dxa")
    set_borders(pr,engine.fmt.bf(bf),"tblBorders")
    add(pr,"w:tblLayout",type="fixed")
    grid=add(tbl,"w:tblGrid")
    for lo,hi in zip(boundaries,boundaries[1:]):
        add(grid,"w:gridCol",w=max(1,hi-lo))
    starts=[{} for _ in range(rows)]
    for c in cells:
        for ri in range(c["row"],c["row"]+c["rs"]):
            starts[ri][c["col"]]=c
    head_end=0
    for c in sorted(cells,key=lambda item:item["row"]):
        if c["row"]<=head_end and c["flags"]&0x40000:
            head_end=max(head_end,c["row"]+c["rs"])
    row_heights=[max((c["h"] for c in row.values() if c["rs"]==1),default=0) for row in starts]
    nested_rows=[any(n.tag==0x47 and n.id=="tbl " for c in row.values() for p in c["paras"] for n in p.walk()) for row in starts]
    pagination_heights=[max((c["h"]/c["rs"] for c in row.values()),default=0) for row in starts]
    merge_keep=short_vmerge_rows([(c["row"],c["rs"],c["h"]) for c in cells],
                                pagination_heights,nested_rows,engine.page_text_height)
    banner_cells=[]
    for c in cells:
        text="\n".join("".join(v if k=="text" else "\n" if k=="break" else ""
                                 for k,v,_ in paragraph_tokens(p)) for p in c["paras"])
        lines=sum(len(n.data)//36 for p in c["paras"] for n in p.children if n.tag==0x45)
        banner_cells.append(dict(c,text=text,lines=lines,nested=nested_rows[c["row"]]))
    banner_keep=form_banner_rows(banner_cells,cols,rows,engine.page_text_height)
    box_header_end=0
    if depth==0 and rows>=2:
        for ri,h in enumerate(row_heights):
            if h>=.40*engine.page_text_height or (rows<=3 and .55*engine.page_text_height<=sum(row_heights)<=1.05*engine.page_text_height and h==max(row_heights)):
                box_header_end=ri
                break
            if h>.15*engine.page_text_height:break
    # HWP includes vertical padding in its saved row height. Word adds cell
    # padding to a minimum row box. Reclaim it when a form or its notes need
    # most of one page, without imposing a fixed height on the content.
    if depth==0 and not signed_form and rows>=3:
        engine.padded_tables.append((tbl,u32(node.data,20)>.75*engine.page_text_height))
    for ri,starts_in_row in enumerate(starts):
        tr=add(tbl,"w:tr")
        trpr=add(tr,"w:trPr")
        if prop&3 in (0,1) and not any(c["h"]>engine.page_text_height*.60 or any(n.id=="tbl " for p in c["paras"] for n in p.children if n.tag==0x47) for c in starts_in_row.values()):
            add(trpr,"w:cantSplit")
        # Full-page floating forms can have a deliberately tall centred row. A tall
        # inline row must paginate its paragraphs naturally as the surrounding text flows,
        # unless it is a blank/prompt-only user fill-in box whose open space is the field.
        def fill_in_box(c):
            # Attachment prompt boxes can reserve almost a complete page
            # (over 90% of the printable height). The sparse-content checks below still exclude
            # normal flowing paragraphs; the printable page is the height cap.
            if c["rs"]!=1 or c["h"]>engine.page_text_height:
                return False
            if any(n.tag==0x47 and n.id=="tbl " for p in c["paras"] for n in p.children):
                return False
            segs=[read("6i",g.data,pos) for p in c["paras"] for g in p.children if g.tag==0x45
                  for pos in range(0,len(g.data)-35,36)]
            occupied=sum(g[2]+max(0,g[5]) for g in segs)
            return len(segs)<=4 and occupied<=min(7200,.35*c["h"])
        ceiling=engine.page_text_height if (not flags&1 and u32(node.data,20)<=engine.page_text_height) or all(fill_in_box(c) for c in starts_in_row.values() if c["rs"]==1) else 14400
        height=max((c["h"] for c in starts_in_row.values() if c["rs"]==1 and c["h"]<=ceiling),default=0)
        if position is None and depth==0 and not flags&1 and height>.72*engine.page_text_height and any(c["content"] for c in starts_in_row.values()):
            # Word lays this source-positioned frame in the text flow, including its title and border rows.
            height=round(.72*engine.page_text_height)
            if tbl not in engine.flow_frames:engine.flow_frames.append(tbl)
        if height:
            exact=not any(c["content"] for c in starts_in_row.values())
            add(trpr,"w:trHeight",val=round(height/5),hRule="exact" if exact else "atLeast")
        elif any(c["content"] for c in starts_in_row.values()):
            # Merged-only rows and oversized inline source minima can flow naturally.
            add(trpr,"w:trHeight",val=1,hRule="atLeast")
        if prop&4 and ri<head_end:
            add(trpr,"w:tblHeader")
        ci=0
        while ci<cols:
            c=starts_in_row.get(ci)
            tc=add(tr,"w:tc")
            tcp=add(tc,"w:tcPr")
            if not c:
                add(tcp,"w:tcW",w=boundaries[ci+1]-boundaries[ci],type="dxa")
                add(tc,"w:p")
                ci+=1
                continue
            end=ci+c["cs"]
            # Preserve exceptional row-local widths as tcW, retaining the original
            # gridSpan/vMerge topology even when a single global grid is impossible.
            cw=round(c["w"]*scale/5) if residual>1 and c["w"] else boundaries[end]-boundaries[ci]
            add(tcp,"w:tcW",w=cw,type="dxa")
            if c["cs"]>1:
                add(tcp,"w:gridSpan",val=c["cs"])
            cont=ri!=c["row"]
            if c["rs"]>1:
                add(tcp,"w:vMerge",val="continue" if cont else "restart")
            set_borders(tcp,engine.fmt.bf(c["bf"]),"tcBorders",
                        continuation=(cont,ri<c["row"]+c["rs"]-1) if c["rs"]>1 else None)
            mar=add(tcp,"w:tcMar")
            for side,k in (("top",2),("left",0),("bottom",3),("right",1)):
                padding=c["mar"][k]
                if signed_form and ri<rows-1 and k>=2 and padding:
                    sizes=[u32(ch.data,4) for p in c["paras"] for ch in p.children if ch.tag==0x44 and len(ch.data)>=8]
                    inflation=max((engine.info.chars[idx]["size"]*(win_span(engine.fmt.font(engine.info.chars[idx],0))-1)
                                   for idx in sizes if idx<len(engine.info.chars)),default=0)
                    padding=max(0,padding-round(max(0,inflation)/2))
                add(mar,"w:"+side,w=round(padding/5),type="dxa")
            if c["flags"]&7:
                add(tcp,"w:textDirection",val="tbRl" if c["flags"]&7==1 else "btLr")
            add(tcp,"w:vAlign",val=("top","center","bottom","top")[(c["flags"]>>5)&3])
            if not cont:
                old_col=engine.cell_column
                engine.cell_column=ci
                prior_fit=engine.form_line_fit
                if depth==0 and rows==cols==1 and .8*engine.page_text_height<c["h"]<=engine.page_text_height:
                    engine.form_line_fit=any(n.id=="tbl " for p in c["paras"] for n in p.children)
                try:
                    engine.paras(tc,c["paras"],part,max(1,5*cw-sum(c["mar"][:2])),depth+1)
                finally:
                    engine.cell_column=old_col
                    engine.form_line_fit=prior_fit
                settle_numeric_cell(tc)
                # HWP's stored single-line cell height is glyph height + padding:
                # the last baseline has no following interline gap. Word includes
                # that gap by default. Amortize the source's trailing gap over
                # the final paragraph's lines, maintaining proportional spacing.
                if c["paras"] and tc[-1].tag==q("w:p"):
                    last=c["paras"][-1]
                    seg=next((n.data for n in last.children if n.tag==0x45),b"")
                    if seg and len(seg)%36==0 and not any(n.tag==0x47 and n.id in ("tbl ","gso ") for n in last.children):
                        vpos,box=read("2i",seg,len(seg)-32)
                        origin=read("i",seg,4)[0]
                        leading=read("i",seg,len(seg)-16)[0]
                        extent=vpos-origin+box
                        sp=tc[-1].find(".//"+q("w:spacing"))
                        inner_height=c["h"]-sum(c["mar"][2:])
                        if (sp is not None and len(seg)==36 and len(c["paras"])==1 and inner_height>0
                                and sp.get(q("w:lineRule"))=="exact" and int(sp.get(q("w:line")))*5>inner_height):
                            glyph=read("i",seg,12)[0]
                            if glyph>0:
                                sp.set(q("w:line"),str(max(1,round(glyph/5))))
                                sp.set(q("w:lineRule"),"atLeast")
                        if sp is not None and sp.get(q("w:lineRule"))=="auto" and extent>0 and leading>0:
                            line=int(sp.get(q("w:line")))
                            sp.set(q("w:line"),str(max(1,round(line*extent/(extent+leading)))))
                        if (sp is not None and sp.get(q("w:lineRule"))=="auto" and extent>0
                                and inner_height<extent*.9):
                            # The stored source height omits visible lines. Preserve some
                            # ascender clearance when Word constructs the growing cell.
                            protect_cell_ascent(engine,tc[-1],last)
                if len(c["paras"])>1 and len(tc)>1 and tc[1].tag==q("w:p"):
                    # The first line of an undersized multiparagraph cell is also
                    # clipped at its upper edge when its recorded baseline is half an em.
                    arrays=[next((n.data for n in p.children if n.tag==0x45),b"") for p in c["paras"]]
                    first_seg=arrays[0]
                    if len(first_seg)>=36 and abs(read("i",first_seg,16)[0]*2-read("i",first_seg,12)[0])<=5:
                        occupied=sum(read("i",a,len(a)-32)[0]+read("i",a,len(a)-28)[0]-read("i",a,4)[0]
                                     for a in arrays if a and len(a)%36==0)
                        if c["h"]-sum(c["mar"][2:])<.9*occupied:
                            protect_cell_ascent(engine,tc[1],c["paras"][0])
            if tc[-1].tag!=q("w:p"):
                p=add(tc,"w:p")
                if len(tc)>2 or cont:
                    add(add(p,"w:pPr"),"w:spacing",before=0,after=0,line=20,lineRule="exact")
            if not cont and c["name"]:
                engine.bookmark(next(tc.iter(q("w:p"))),c["name"])
            fill=engine.fmt.bf(c["bf"])
            if not cont and fill and "image" in fill:
                cell_background(engine,next(tc.iter(q("w:p"))),part,fill,c,node)
            ci=end
        if ri<box_header_end or prop&4 and ri<head_end and head_end<rows or ri in merge_keep or ri in banner_keep:
            keep_row_with_next(tr)
    if not depth and (align==2 or align==0 and inline_indent):
        align_table_border(tbl,"right" if align==2 else "left")
    # Narrowing a photo grid can move just its images onto the preceding
    # page. Keep a compact image row and its full-width caption together.
    if not depth and scale<1 and rows==2 and sum(row_heights)<engine.page_text_height*.6:
        photos=tbl.find(q("w:tr"))
        label=starts[1].get(0)
        if (label and label["cs"]==cols and label["rs"]==1 and label["content"]
                and row_heights[1]<engine.page_text_height*.08
                and all(tc.find(".//"+q("w:drawing")) is not None
                        and not "".join(tc.itertext(q("w:t"))).strip() for tc in photos.findall(q("w:tc")))):
            keep_row_with_next(photos)
    if keep_title and rows==1:
        keep_row_with_next(tbl.find(q("w:tr")))
    separate_table(tbl)
    ratio=u32(node.data,20)/max(1,engine.page_text_height)
    if depth==0 and parent is engine.body and .76<=ratio<=1.08 and single_page_form(tbl,ratio):
        # Compacted only once the following source content is known to start
        # after a page or section break (Engine.paras).
        engine.form_candidates.append((tbl,ratio>=.95 and rows>=25))
    # Compare source cached fields with the numeric cells Word SUM refers to.
    for row in range(rows):
        for col,cell in starts[row].items():
            if row!=cell["row"]:continue
            for p in cell["paras"]:
                for kind,ctrl,_ in paragraph_tokens(p):
                    if kind not in ("ctrl","unanchored") or ctrl.id!="%fmu":continue
                    command=bstr(ctrl.data,9)[0].upper()
                    if "SUM(ABOVE)" not in command:continue
                    def number(c):
                        if c is None:return None
                        value="".join(v for p in c["paras"] for k,v,_ in paragraph_tokens(p) if k=="text").strip().replace(",","")
                        return int(value) if value.lstrip("-").isdigit() else None
                    values=[]
                    for previous in reversed(starts[:row]):
                        n=number(previous.get(col))
                        if n is not None:values.append(n)
                    cached=number(cell)
                    if values and cached is not None and cached!=sum(values):
                        engine.issue("info","formula_cache_delta",ctrl,f"r{row}c{col} cached {cached:,}, sum {sum(values):,}")
    for side,paras in captions:
        if side==3:
            engine.paras(parent,paras,part,available,depth)
