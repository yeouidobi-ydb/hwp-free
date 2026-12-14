"""Serialize DOCX tables with explicit, validated rectangular grid ownership."""
from copy import deepcopy
from xml.etree import ElementTree as ET

if __package__:
    from .docx_source import repair_nonpositive_grid
    from .hwpx_package import qn
    from .hwpx_write_styles import child, val, integer, w
else:
    from docx_source import repair_nonpositive_grid
    from hwpx_package import qn
    from hwpx_write_styles import child, val, integer, w

def sub(parent, tag, **attrs):
    return ET.SubElement(parent, qn("hp",tag), {k:str(v) for k,v in attrs.items()})

def _content(blocks):
    for block in blocks:
        if block.get("kind") == "tbl": return True
        for run in block.get("runs", []):
            for item in run.get("items", []):
                if item.get("kind") != "text" or item.get("text", ""): return True
    return False

def _margin(pr, element, defaults=None):
    mar = child(pr, element)
    base = defaults or {"left":0,"right":0,"top":0,"bottom":0}
    result = dict(base)
    for side in ("left", "right", "top", "bottom"):
        e = child(mar,side)
        if e is None and side in ("left","right"): e = child(mar, "start" if side == "left" else "end")
        if e is not None and val(e,"type","dxa") == "dxa": result[side] = max(0,integer(val(e,"w"))*5)
    return result

def _effective_borders(table_borders, cell_borders, owner, rows, cols):
    """Apply table outer/inside defaults, then the cell's explicit edges."""
    result = ET.Element(w("tcBorders"))
    r, c = owner["row"], owner["col"]
    outside = {"top": r == 0, "bottom": r + owner["rowspan"] == rows,
               "left": c == 0, "right": c + owner["colspan"] == cols}
    for side in ("left", "right", "top", "bottom"):
        source = child(cell_borders, side)
        if side == "bottom" and owner.get("fragments"):
            last = child(owner["fragments"][-1].get("tcPr"), "tcBorders")
            bottom = child(last, "bottom")
            if bottom is not None: source = bottom
        if source is None:
            source = child(table_borders, side if outside[side] else
                           ("insideV" if side in ("left", "right") else "insideH"))
        if source is not None:
            clone = deepcopy(source); clone.tag = w(side); result.append(clone)
    for side in ("tr2bl", "tl2br"):
        source = child(cell_borders, side)
        if source is not None: result.append(deepcopy(source))
    return result if len(result) else None

def _edge_signature(edge):
    typ = val(edge, default="none")
    if typ in ("none", "nil"): return None
    return (typ, val(edge,"sz","4"), val(edge,"color","auto"), val(edge,"space","0"))

def _checked_borders(table, widths, origins, diagnostics=None):
    rows = table["rows"]; table_pr = table.get("tblPr")
    table_borders = child(table_pr, "tblBorders"); table_shade = child(table_pr, "shd")
    approximations = {}
    def approximate(feature, row, col, **detail):
        # Limit diagnostic size even for very large tables while retaining a
        # count and the location of the first discrepancy for each kind.
        if feature not in approximations:
            approximations[feature] = {"kind": "degraded_table_appearance", "feature": feature,
                                       "part": table.get("part"), "row": row, "column": col,
                                       "count": 0, **detail}
        approximations[feature]["count"] += 1
    slots = [[None] * len(widths) for _ in rows]
    for entries in origins:
        for owner in entries:
            cp = owner["cell"].get("tcPr"); cb = child(cp,"tcBorders")
            shade = child(cp,"shd")
            if shade is None: shade = table_shade
            shade_key = val(shade,"fill","auto"), val(shade,default="clear")
            for fragment_index, fragment in enumerate(owner["fragments"][1:], 1):
                fp = fragment.get("tcPr"); fs = child(fp,"shd"); fb = child(fp,"tcBorders")
                if fs is not None and (val(fs,"fill","auto"),val(fs,default="clear")) != shade_key:
                    approximate("merged_cell_shading", owner["row"] + fragment_index, owner["col"],
                                resolution="first fragment shading retained")
                if child(fb,"tr2bl") is not None or child(fb,"tl2br") is not None:
                    raise ValueError("diagonal on merged continuation cannot be represented")
                for side in ("left", "right"):
                    edge = child(fb,side)
                    if edge is not None:
                        initial = child(cb,side)
                        if initial is None:
                            outside = owner["col"] == 0 if side == "left" else owner["col"] + owner["colspan"] == len(widths)
                            initial = child(table_borders, side if outside else "insideV")
                        if _edge_signature(edge) != _edge_signature(initial):
                            approximate("merged_cell_border", owner["row"] + fragment_index, owner["col"],
                                        side=side, resolution="first fragment border retained")
            owner["borders"] = _effective_borders(table_borders, cb, owner, len(rows), len(widths))
            owner["shade"] = shade
            for r in range(owner["row"], owner["row"]+owner["rowspan"]):
                for c in range(owner["col"], owner["col"]+owner["colspan"]): slots[r][c] = owner
    for r in range(len(rows)):
        for c in range(len(widths)):
            current = slots[r][c]
            for dr, dc, a, b in ((0,1,"right","left"),(1,0,"bottom","top")):
                rr,cc=r+dr,c+dc
                if rr >= len(rows) or cc >= len(widths): continue
                adjacent = slots[rr][cc]
                if current is adjacent: continue
                if _edge_signature(child(current["borders"],a)) != _edge_signature(child(adjacent["borders"],b)):
                    approximate("adjacent_cell_borders", r, c, side=a,
                                resolution="both cell borders retained; rendered edge may vary")
    if diagnostics is not None:
        diagnostics.extend(approximations.values())

def _grid(table, diagnostics=None):
    rows = table.get("rows", [])
    grid = list(table.get("grid", []))
    if not rows: raise ValueError("table has no rows")
    widths = [integer(x) for x in grid]
    widths = repair_nonpositive_grid(widths, table.get("part"), diagnostics)
    if not widths:
        # Solve fixed-width constraints only when every boundary is determined.
        maximum = max((integer(val(child(row.get("trPr"),"gridBefore"))) +
                       sum(max(1, integer(val(child(c.get("tcPr"),"gridSpan")), 1)) for c in row.get("cells",[])) +
                       integer(val(child(row.get("trPr"),"gridAfter"))) for row in rows), default=0)
        maximum = max(maximum, len(widths))
        if len(rows) * maximum > 1_000_000:
            raise ValueError("table grid too large")
        edges = [[] for _ in range(maximum+1)]
        def constraint(a,b,size):
            if size > 0 and 0 <= a < b <= maximum:
                edges[a].append((b,size)); edges[b].append((a,-size))
        for col,width in enumerate(widths): constraint(col,col+1,width)
        for row in rows:
            col = integer(val(child(row.get("trPr"),"gridBefore")))
            for cell in row.get("cells",[]):
                cp=cell.get("tcPr"); span=max(1,integer(val(child(cp,"gridSpan")),1))
                width=child(cp,"tcW")
                if val(width,"type","dxa") == "dxa": constraint(col,col+span,integer(val(width,"w")))
                col += span
        positions={0:0}; pending=[0]
        while pending:
            start=pending.pop()
            for end, delta in edges[start]:
                expected=positions[start]+delta
                if end in positions and positions[end] != expected: raise ValueError("inconsistent table width constraints")
                if end not in positions: positions[end]=expected; pending.append(end)
        if maximum == 0 or len(positions) != maximum+1: raise ValueError("table grid is missing or underdetermined")
        widths=[positions[i+1]-positions[i] for i in range(maximum)]
    if any(x<=0 for x in widths): raise ValueError("table grid widths must be positive")
    count=len(widths)
    if len(rows)*count > 1_000_000: raise ValueError("table grid too large")
    occupancy = [[None]*count for _ in rows]
    origins = [[] for _ in rows]
    active = {}; omitted = 0
    for ri,row in enumerate(rows):
        col=integer(val(child(row.get("trPr"),"gridBefore")))
        if col < 0 or col > count: raise ValueError("invalid gridBefore")
        def filler(start, span):
            nonlocal omitted
            if not span: return
            # HWPX requires every grid slot to be occupied. A declared Word
            # omission has no source content; represent it by one empty cell.
            cp = ET.Element(w("tcPr")); borders = ET.SubElement(cp, w("tcBorders"))
            for side in ("left", "right", "top", "bottom"):
                ET.SubElement(borders, w(side), {w("val"): "nil"})
            cell = {"tcPr": cp, "blocks": []}
            owner = {"row":ri, "col":start, "colspan":span, "rowspan":1,
                     "cell":cell, "fragments":[cell]}
            origins[ri].append(owner)
            for j in range(start, start + span): occupancy[ri][j] = owner
            omitted += 1
        filler(0, col)
        current = {}
        for cell in row.get("cells",[]):
            cp = cell.get("tcPr"); span = integer(val(child(cp,"gridSpan")),1)
            if span < 1 or col+span>count: raise ValueError("invalid table cell span")
            vm = child(cp,"vMerge"); merge = val(vm,default="continue") if vm is not None else None
            if merge not in (None,"restart","continue"): raise ValueError("invalid vertical merge")
            if merge == "continue":
                owner = active.get((col,span))
                if owner is None: raise ValueError("orphan or mismatched vertical merge")
                if _content(cell.get("blocks",[])): raise ValueError("vertical merge continuation contains content")
                owner["rowspan"] += 1; owner["fragments"].append(cell); current[(col,span)] = owner
            else:
                owner = {"row":ri,"col":col,"colspan":span,"rowspan":1,"cell":cell,"fragments":[cell]}
                origins[ri].append(owner)
                if merge == "restart": current[(col,span)] = owner
            for j in range(col,col+span):
                if occupancy[ri][j] is not None: raise ValueError("overlapping table cells")
                occupancy[ri][j]=owner
            col += span
        after = integer(val(child(row.get("trPr"),"gridAfter")))
        if after < 0 or col+after != count:
            raise ValueError("uncovered table grid slots are not supported")
        filler(col, after)
        if any(x is None for x in occupancy[ri]):
            raise ValueError("uncovered table grid slots are not supported")
        active=current
    if omitted and diagnostics is not None:
        diagnostics.append({"kind":"degraded_table_geometry", "feature":"omitted_grid_slots",
                            "part":table.get("part"), "count":omitted,
                            "resolution":"declared omitted slots represented by empty cells"})
    return widths, origins

# ---------------------------------------------------------------- Stage F2 (table properties)
# Each mapping below is the inverse of the forward reader (hwpx_tables.table).
# With the Word property absent, every attribute keeps its former literal, so
# tables without these properties serialize byte for byte as before.

# Word `cantSplit` on every row. The forward reader writes cantSplit for any
# pageBreak other than "CELL" (hwpx_tables.py:233), so "NONE" (the value chosen
# for this writer) and "TABLE" both read back the same.
CANT_SPLIT_PAGE_BREAK = "NONE"
_OFF = ("0", "false", "off")
_VERTICAL = {"tbRl": "VERTICAL", "tbRlV": "VERTICAL", "tbLrV": "VERTICAL"}
_TABLE_ALIGN = {"center": "CENTER", "right": "RIGHT", "end": "RIGHT"}


def _on(element):
    return element is not None and val(element, default="1") not in _OFF


def _diagnose(pool, entry):
    diagnostics = getattr(pool, "diagnostics", None)
    if diagnostics is not None and entry not in diagnostics:
        diagnostics.append(entry)


def table_page_break(table, pool=None):
    """hp:tbl pageBreak for Word's per-row cantSplit: one value for the whole table."""
    rows = table.get("rows", [])
    flags = [_on(child(row.get("trPr"), "cantSplit")) for row in rows]
    if flags and all(flags):
        return CANT_SPLIT_PAGE_BREAK
    if any(flags) and pool is not None:
        _diagnose(pool, {"kind": "degraded_word_feature", "feature": "row_cant_split", "part": table.get("part"),
                         "rows": sum(flags), "of": len(flags),
                         "resolution": "HWPX keeps one page-break setting per table; rows may split"})
    return "CELL"


def cell_text_direction(tcPr, pool=None, part=None):
    """subList textDirection for Word's cell textDirection (forward: VERTICAL -> tbRl)."""
    value = val(child(tcPr, "textDirection"))
    if value in _VERTICAL:
        return _VERTICAL[value]
    if value not in (None, "lrTb", "tb", "lrTbV") and pool is not None:
        _diagnose(pool, {"kind": "degraded_word_feature", "feature": "cell_text_direction", "part": part,
                         "source_direction": value, "resolution": "HORIZONTAL"})
    return "HORIZONTAL"


def table_position(table):
    """(horzAlign, horzOffset) of the table for Word's tblPr jc and tblInd."""
    pr = table.get("tblPr")
    align = _TABLE_ALIGN.get(val(child(pr, "jc"), default="left"), "LEFT")
    offset = 0
    indent = child(pr, "tblInd")
    if align == "LEFT" and indent is not None and val(indent, "type", "dxa") == "dxa":
        offset = max(0, integer(val(indent, "w"))) * 5
    return align, offset


def floating_table_position(table, pool):
    """Translate Word floating table positioning from twips to HWP units."""
    pr = table.get("tblPr")
    source = child(pr, "tblpPr")
    if source is None:
        return None
    # Word treats an empty positioning element and this zero-position
    # combination as inline. Explicit alignment specifications remain active.
    if not source.attrib:
        return None
    x_value, y_value = val(source, "tblpX"), val(source, "tblpY")
    if (x_value is not None and y_value is not None and
            x_value.strip() in ("0", "+0", "-0") and y_value.strip() in ("0", "+0", "-0") and
            val(source, "horzAnchor", "text") == "text" and
            val(source, "vertAnchor", "margin") != "text" and
            val(source, "tblpXSpec") is None and val(source, "tblpYSpec") is None):
        return None
    def warn(feature, detail):
        _diagnose(pool, {"kind": "degraded_word_feature", "feature": feature,
                         "part": table.get("part"), "detail": detail})
    def anchor(name, mapping, default):
        value = val(source, name, default)
        if value not in mapping:
            warn("floating_table_anchor", "%s=%s is approximated as %s" % (name, value, default))
        return mapping.get(value, mapping[default])
    def coordinate(name):
        value = val(source, name)
        if value is None:
            return 0
        try:
            result = int(value) * 5
            # Keep converted values within the signed 32-bit HWPUNIT range.
            if not -(2 ** 31) <= result <= 2 ** 31 - 1:
                raise ValueError("position outside HWPUNIT range")
            return result
        except (ValueError, OverflowError):
            warn("floating_table_position", "%s has an invalid or out-of-range value; using zero" % name)
            return 0
    def alignment(spec, offset, mapping, default):
        value = val(source, spec)
        if value is None:
            return default, coordinate(offset)
        if value not in mapping:
            warn("floating_table_alignment", "%s=%s is approximated" % (spec, value))
            return default, 0
        # OOXML gives a relative alignment precedence over the absolute offset.
        return mapping[value], 0
    ha, x = alignment("tblpXSpec", "tblpX", {"left":"LEFT", "center":"CENTER", "right":"RIGHT"}, "LEFT")
    va, y = alignment("tblpYSpec", "tblpY", {"top":"TOP", "center":"CENTER", "bottom":"BOTTOM"}, "TOP")
    margins = {}
    for side, name in (("left", "leftFromText"), ("right", "rightFromText"),
                       ("top", "topFromText"), ("bottom", "bottomFromText")):
        value = coordinate(name)
        if value < 0:
            warn("floating_table_distance", "%s is negative; using zero" % name)
        margins[side] = max(0, value)
    overlap = val(child(pr, "tblOverlap"), default="overlap")
    if overlap not in ("overlap", "never"):
        warn("floating_table_overlap", "tblOverlap=%s is approximated as overlap" % overlap)
    pos = dict(treatAsChar=0, affectLSpacing=0, flowWithText=1,
               allowOverlap=int(overlap != "never"), holdAnchorAndSO=0,
               vertRelTo=anchor("vertAnchor", {"text":"PARA", "margin":"PAGE", "page":"PAPER"}, "margin"),
               horzRelTo=anchor("horzAnchor", {"text":"COLUMN", "margin":"PAGE", "page":"PAPER"}, "text"),
               vertAlign=va, horzAlign=ha, vertOffset=y, horzOffset=x)
    return pos, margins


def table_cell_spacing(table):
    spacing = child(table.get("tblPr"), "tblCellSpacing")
    if spacing is None or val(spacing, "type", "dxa") != "dxa":
        return 0
    return max(0, integer(val(spacing, "w"))) * 5


def host_paragraph_properties(table):
    """A w:pPr for the paragraph holding an inline table, or None.

    The table is written with treatAsChar=1; for such a table the forward reader
    takes the alignment and indent from the host paragraph (hwpx_tables.py:149-163),
    not from hp:pos. The writer that creates the host hp:p passes this to
    `pool.para_id` (or passes the hp:p as `write_table(..., host=)`).
    """
    align, offset = table_position(table)
    if align == "LEFT" and not offset:
        return None
    ppr = ET.Element(w("pPr"))
    ET.SubElement(ppr, w("jc"), {w("val"): {"CENTER": "center", "RIGHT": "right"}.get(align, "left")})
    if offset:
        ET.SubElement(ppr, w("ind"), {w("left"): str(offset // 5)})
    return ppr


def write_table(run_element, table, pool, write_blocks, host=None):
    widths, origins = _grid(table, pool.diagnostics)
    _checked_borders(table, widths, origins, pool.diagnostics)
    rows = table["rows"]; pr=table.get("tblPr")
    heights=[]
    for row in rows:
        height=child(row.get("trPr"),"trHeight")
        heights.append(max(1,integer(val(height), 240))*5)
    table_border=pool.border_id(child(pr,"tblBorders"),child(pr,"shd"))
    repeat = any(child(row.get("trPr"),"tblHeader") is not None and val(child(row.get("trPr"),"tblHeader"),default="1") not in ("0","false","off") for row in rows)
    horz_align, horz_offset = table_position(table)
    floating = floating_table_position(table, pool)
    if host is not None and floating is None:
        host_pr = host_paragraph_properties(table)
        if host_pr is not None:
            host.set("paraPrIDRef", str(pool.para_id(host_pr)))
    tbl=sub(run_element,"tbl",id=0,zOrder=0,numberingType="TABLE",textWrap="SQUARE" if floating else "TOP_AND_BOTTOM",textFlow="BOTH_SIDES",lock=0,dropcapstyle="None",pageBreak=table_page_break(table, pool),repeatHeader=int(repeat),rowCnt=len(rows),colCnt=len(widths),cellSpacing=table_cell_spacing(table),borderFillIDRef=table_border,noAdjust=0)
    sub(tbl,"sz",width=sum(widths)*5,widthRelTo="ABSOLUTE",height=sum(heights),heightRelTo="ABSOLUTE",protect=0)
    pos, margins = floating if floating else (dict(treatAsChar=1,affectLSpacing=0,flowWithText=1,allowOverlap=0,holdAnchorAndSO=0,vertRelTo="PARA",horzRelTo="COLUMN",vertAlign="TOP",horzAlign=horz_align,vertOffset=0,horzOffset=horz_offset), dict(left=0,right=0,top=0,bottom=0))
    sub(tbl,"pos",**pos)
    sub(tbl,"outMargin",**margins)
    table_margin=_margin(pr,"tblCellMar")
    sub(tbl,"inMargin",**table_margin)
    for ri,row in enumerate(rows):
        tr=sub(tbl,"tr")
        hr=child(row.get("trPr"),"tblHeader"); is_header=hr is not None and val(hr,default="1") not in ("0","false","off")
        row_exception = row.get("tblPrEx")
        row_margin = _margin(row_exception, "tblCellMar", table_margin)
        for owner in origins[ri]:
            cell=owner["cell"]; cp=cell.get("tcPr"); margins=_margin(cp,"tcMar",row_margin)
            bord=pool.border_id(owner["borders"], owner["shade"])
            tc=sub(tr,"tc",name="",header=int(is_header),hasMargin=int(child(cp,"tcMar") is not None or child(row_exception,"tblCellMar") is not None),protect=0,editable=0,dirty=0,borderFillIDRef=bord)
            va=val(child(cp,"vAlign"),default="top")
            content=sub(tc,"subList",id="",textDirection=cell_text_direction(cp, pool, table.get("part")),lineWrap="BREAK",vertAlign={"center":"CENTER","bottom":"BOTTOM"}.get(va,"TOP"),linkListIDRef=0,linkListNextIDRef=0,textWidth=0,textHeight=0,hasTextRef=0,hasNumRef=0)
            write_blocks(content,cell.get("blocks", []))
            if not list(content):
                p=sub(content,"p",id=0,paraPrIDRef=pool.para_id(None),styleIDRef=pool.style_id(None),pageBreak=0,columnBreak=0,merged=0)
                r=sub(p,"run",charPrIDRef=pool.char_id(None)); sub(r,"t")
            sub(tc,"cellAddr",colAddr=owner["col"],rowAddr=ri)
            sub(tc,"cellSpan",colSpan=owner["colspan"],rowSpan=owner["rowspan"])
            sub(tc,"cellSz",width=sum(widths[owner["col"]:owner["col"]+owner["colspan"]])*5,height=sum(heights[ri:ri+owner["rowspan"]]))
            sub(tc,"cellMargin",**margins)
    return tbl
