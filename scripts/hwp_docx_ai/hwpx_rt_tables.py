"""Stage F2 helpers for fill-back: table structure and table properties.

Standalone. The integration pass (F-I) calls these from the planner and the
apply step; nothing here changes `hwpx_align.py`, `hwpx_roundtrip.py` or
`hwpx_rt_apply.py`.

* `plan_regrid()` / `apply_regrid()`: Word added, deleted, merged or split
  columns, or changed column widths, in a table without vertical merges.
  The template `hp:tbl` gets Word's column grid; existing cells keep their
  borders, margins and paragraphs.
* `plan_delete_table()` / `apply_delete_table()`: a whole table deleted in Word.
* `table_property_ops()` / `apply_table_property_ops()`: cell and row settings
  (vertical alignment, cell margins, header rows, row splitting, vertical
  text, shading and borders) mapped back to HWPX.
* `classify_property_changes()`: separates Word's re-save noise (defaults
  written out, RTF border-width quantization) from real setting changes.
* `table_gate()`: independent check of a re-converted output table against
  the edited Word table (cell occupancy, column widths, cell settings).
* `verify_table_widths()`: package check, row width sums against `hp:sz`.

Pure Python and lxml. Template trees are lxml; Word trees may be lxml or
ElementTree. Width units: Word in twips, HWPX in HWPUNIT (twips x 5).
"""
from __future__ import annotations

import copy
import re
from collections import Counter
from collections.abc import Mapping
from dataclasses import dataclass, field
from xml.etree import ElementTree as StdET

from lxml import etree as LET

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
HS = "http://www.hancom.co.kr/hwpml/2011/section"

# Same tolerance as the planner's edge comparison (hwpx_align.GRID_TOLERANCE).
GRID_TOLERANCE = 30          # twips
WIDTH_TOLERANCE = GRID_TOLERANCE * 5   # HWPUNIT
# Hancom-saved tables: row sums differ from hp:sz by up to 1.83% (1,020 tables
# checked during development); verify_table_widths warns only beyond this share.
WIDTH_RATIO_TOLERANCE = 0.02
ANCHOR_PREFIX = "Db"

TABLE_REGRID_UNSUPPORTED = "TABLE_REGRID_UNSUPPORTED"
TABLE_REGRID_AMBIGUOUS = "TABLE_REGRID_AMBIGUOUS"
TABLE_WIDTH_EXCEEDS_TEXT_AREA = "TABLE_WIDTH_EXCEEDS_TEXT_AREA"
TABLE_DELETE_UNSUPPORTED = "TABLE_DELETE_UNSUPPORTED"
PARAGRAPH_KEPT_EMPTY = "PARAGRAPH_KEPT_EMPTY"
TABLE_NOT_CONSERVED = "TABLE_NOT_CONSERVED"

REGRID_KINDS = ("add_col", "del_col", "merge_h", "split_h", "width_only", "unchanged")


def w(name):
    return "{%s}%s" % (W, name)


def h(name):
    return "{%s}%s" % (HP, name)


def _local(tag):
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _int(value, default=0):
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def _wval(el, name="val", default=None):
    if el is None:
        return default
    value = el.get(w(name))
    return default if value is None else value


def _on(el):
    return el is not None and _wval(el, default="1") not in ("0", "false", "off")


def _to_std(element):
    if element is None:
        return None
    if isinstance(element, StdET.Element):
        return element
    return StdET.fromstring(LET.tostring(element))


def _own(node, tag):
    """Descendants with this tag that are not inside a nested w:tbl."""
    for item in node:
        if not isinstance(item.tag, str):
            continue
        if item.tag == tag:
            yield item
        if item.tag != w("tbl"):
            yield from _own(item, tag)


class _Refuse(Exception):
    def __init__(self, reason, detail=""):
        super().__init__(detail)
        self.reason, self.detail = reason, detail


@dataclass(frozen=True)
class Refusal:
    reason: str
    detail: str = ""
    ok = False


@dataclass
class RegridPlan:
    """Result of `plan_regrid`.

    `rows[r]` lists the output cells of template row r, left to right. Each is
    a dict: `col`, `span` (current grid), `sources` (template hp:tc moved here;
    more than one for a merge, none for a new cell), `baseline` (baseline w:tc
    of the sources, or of the prototype for a new cell), `current` (current
    w:tc), and for a new cell `prototype` (template hp:tc to clone) and
    `texts` (its paragraphs' text). `widths` are HWPUNIT per output column.
    """
    kind: str
    table: object
    widths: list
    rows: list
    removed: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    ok = True


# --------------------------------------------------------------------------- Word side

@dataclass
class _WCell:
    node: object
    start: int
    span: int
    vmerge: object
    anchors: frozenset


def _word_grid(tbl):
    grid = tbl.find(w("tblGrid"))
    return [_int(col.get(w("w"))) for col in grid.findall(w("gridCol"))] if grid is not None else []


def _word_rows(tbl, prefix=ANCHOR_PREFIX):
    rows = []
    for tr in tbl.findall(w("tr")):
        pr = tr.find(w("trPr"))
        before = _int(_wval(pr.find(w("gridBefore")) if pr is not None else None), 0)
        after = _int(_wval(pr.find(w("gridAfter")) if pr is not None else None), 0)
        col = before
        cells = []
        for tc in tr.findall(w("tc")):
            cp = tc.find(w("tcPr"))
            span = max(1, _int(_wval(cp.find(w("gridSpan")) if cp is not None else None), 1))
            merge = cp.find(w("vMerge")) if cp is not None else None
            vmerge = None if merge is None else (_wval(merge) or "continue")
            names = frozenset(m.get(w("name"), "") for m in _own(tc, w("bookmarkStart"))
                              if m.get(w("name"), "").startswith(prefix))
            if not names:
                # A cell holding only a nested table is known by that table's anchors.
                names = frozenset(m.get(w("name"), "") for m in tc.iter(w("bookmarkStart"))
                                  if m.get(w("name"), "").startswith(prefix))
            cells.append(_WCell(tc, col, span, vmerge, names))
            col += span
        rows.append({"node": tr, "cells": cells, "before": before, "after": after, "end": col + after})
    return rows


_TEXT_PARTS = {"pPr", "r", "rPr", "t", "tab", "br", "cr", "bookmarkStart", "bookmarkEnd", "proofErr",
               "lastRenderedPageBreak", "noBreakHyphen", "softHyphen", "permStart", "permEnd"}


def _word_cell_texts(tc):
    """Plain text of each paragraph of a Word cell (tabs and line breaks kept), or None."""
    texts = []
    for item in tc:
        if not isinstance(item.tag, str):
            continue
        name = _local(item.tag)
        if name in ("tcPr", "bookmarkStart", "bookmarkEnd", "proofErr", "permStart", "permEnd"):
            continue
        if name != "p":
            return None
        value = []
        if not _collect_text(item, value):
            return None
        texts.append("".join(value))
    return texts


def _collect_text(node, out):
    for el in node:
        if not isinstance(el.tag, str):
            continue
        name = _local(el.tag)
        if name in ("pPr", "rPr"):
            continue
        if name not in _TEXT_PARTS:
            return False
        if name == "t":
            out.append(el.text or "")
        elif name == "tab":
            out.append("\t")
        elif name in ("br", "cr"):
            if _wval(el, "type", "textWrapping") != "textWrapping":
                return False
            out.append("\n")
        elif name == "noBreakHyphen":
            out.append("-")
        elif name == "r" and not _collect_text(el, out):
            return False
    return True


# --------------------------------------------------------------------------- template side

def _template_rows(tbl):
    rows = []
    for ri, tr in enumerate(tbl.findall(h("tr"))):
        cells = []
        for tc in tr.findall(h("tc")):
            addr, span, size = tc.find(h("cellAddr")), tc.find(h("cellSpan")), tc.find(h("cellSz"))
            if addr is None or span is None or size is None:
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "template cell without address, span or size")
            values = [addr.get("colAddr", ""), addr.get("rowAddr", ""), span.get("colSpan", "1"),
                      span.get("rowSpan", "1"), size.get("width", ""), size.get("height", "")]
            if not all(v.isdigit() for v in values):
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "template cell geometry is not numeric")
            col, row, cs, rs, width, height = (int(v) for v in values)
            if rs != 1:
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "table has vertically merged cells")
            if row != ri or cs < 1:
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "template cell address does not match its row")
            cells.append({"tc": tc, "col": col, "span": cs, "width": width, "height": height})
        cells.sort(key=lambda c: c["col"])
        rows.append(cells)
    return rows


def _template_boundaries(rows, count):
    """HWPUNIT position of each column boundary 0..count (None where no cell edge defines it)."""
    pos = [None] * (count + 1)
    pos[0] = 0
    for cells in rows:
        x = 0
        for cell in cells:
            if pos[cell["col"]] is None:
                pos[cell["col"]] = x
            x += cell["width"]
            if cell["col"] + cell["span"] <= count and pos[cell["col"] + cell["span"]] is None:
                pos[cell["col"] + cell["span"]] = x
    return pos


def _safe_text_paragraph(node):
    if __package__:
        from .hwpx_align import _safe_text_paragraph as safe
    else:
        from hwpx_align import _safe_text_paragraph as safe
    return safe(node)


def _cell_has_content(tc):
    sub = tc.find(h("subList"))
    if sub is None:
        return False
    for el in sub.iter():
        if not isinstance(el.tag, str):
            continue
        name = _local(el.tag)
        if name == "t":
            if el.text or len(el) or any((x.tail or "") for x in el):
                return True
        elif name not in ("subList", "p", "run", "linesegarray", "lineseg"):
            return True
    return False


# --------------------------------------------------------------------------- regrid plan

def plan_regrid(template_tbl, baseline_w_tbl, current_w_tbl, anchor_cells=None, *, text_width=None,
                anchor_prefix=ANCHOR_PREFIX):
    """Plan Word's column edit of one table; RegridPlan or Refusal.

    `anchor_cells` maps an anchor bookmark name to (row, cell index) in the
    current Word table; by default it is read from the current table's own
    bookmarks. Baseline anchors are read from the baseline table. Every
    baseline cell must correspond to one current cell by its anchors, or by
    position between anchored cells. `text_width` (HWPUNIT, see
    `section_text_width`) enables the TABLE_WIDTH_EXCEEDS_TEXT_AREA warning.

    Supported: rowSpan 1 everywhere, the same number of rows, no gridBefore/
    gridAfter, and one kind of edit per table (add/split, delete or merge;
    width changes may accompany any of them).
    """
    try:
        return _plan_regrid(template_tbl, baseline_w_tbl, current_w_tbl, anchor_cells, text_width, anchor_prefix)
    except _Refuse as refusal:
        return Refusal(refusal.reason, refusal.detail)


def _plan_regrid(st, bt, ct, anchor_cells, text_width, prefix):
    trows = _template_rows(st)
    bgrid, cgrid = _word_grid(bt), _word_grid(ct)
    brows, crows = _word_rows(bt, prefix), _word_rows(ct, prefix)
    if not bgrid or not cgrid or any(x <= 0 for x in bgrid + cgrid):
        raise _Refuse(TABLE_REGRID_UNSUPPORTED, "table grid is missing or not positive")
    if not (len(trows) == len(brows) == len(crows)) or not trows:
        raise _Refuse(TABLE_REGRID_UNSUPPORTED, "row count changed or differs from the template")
    count = _int(st.get("colCnt"), -1)
    if count != len(bgrid):
        raise _Refuse(TABLE_REGRID_UNSUPPORTED, "template colCnt does not match the prepared grid")
    for label, rows, grid in (("baseline", brows, bgrid), ("current", crows, cgrid)):
        for ri, row in enumerate(rows):
            if row["before"] or row["after"]:
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "%s row %d leaves grid columns uncovered" % (label, ri))
            if row["end"] != len(grid):
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "%s row %d does not cover the grid" % (label, ri))
            if any(c.vmerge is not None for c in row["cells"]):
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "table has vertically merged cells")
    for ri, (tcells, brow) in enumerate(zip(trows, brows)):
        if [(c["col"], c["span"]) for c in tcells] != [(c.start, c.span) for c in brow["cells"]]:
            raise _Refuse(TABLE_REGRID_UNSUPPORTED, "template row %d does not match the prepared row" % ri)

    where = {}
    if anchor_cells is not None:
        for name, (r, j) in anchor_cells.items():
            where[name] = (int(r), int(j))
    else:
        for r, row in enumerate(crows):
            for j, cell in enumerate(row["cells"]):
                for name in cell.anchors:
                    if name in where and where[name] != (r, j):
                        raise _Refuse(TABLE_REGRID_AMBIGUOUS, "anchor %s appears in two cells" % name)
                    where[name] = (r, j)

    targets = [_match_row(ri, brow["cells"], crow["cells"], where) for ri, (brow, crow) in enumerate(zip(brows, crows))]

    # Column correspondence (baseline column -> current column) from one-to-one cell pairs.
    bmap = {}
    conflict = set()
    for ri, (brow, crow, target) in enumerate(zip(brows, crows, targets)):
        hits = Counter(t for t in target if t is not None)
        for i, j in enumerate(target):
            if j is None or hits[j] != 1:
                continue
            b, c = brow["cells"][i], crow["cells"][j]
            for x, y in ((b.start, c.start), (b.start + b.span, c.start + c.span)):
                if bmap.get(x, y) != y:
                    conflict.add(x)
                bmap[x] = y
    for x in conflict:
        bmap.pop(x, None)
    cmap = {}
    for m in range(len(bgrid)):
        k = bmap.get(m)
        if k is not None and bmap.get(m + 1) == k + 1:
            cmap[k] = m
    tpos = _template_boundaries(trows, count)
    tsum = sum(c["width"] for c in trows[0]) if trows[0] else 0
    ratio = tsum / (5.0 * sum(bgrid)) if sum(bgrid) else 1.0
    if abs(ratio - 1) <= 0.01:
        ratio = 1.0
    widths = []
    changed = False
    for k, cw in enumerate(cgrid):
        m = cmap.get(k)
        if m is not None and abs(cw - bgrid[m]) <= GRID_TOLERANCE and tpos[m] is not None and tpos[m + 1] is not None:
            widths.append(tpos[m + 1] - tpos[m])
        else:
            widths.append(max(1, round(cw * 5 * ratio)))
            changed = True

    rows_out, removed = [], []
    new_rows, merged, deleted = [], False, False
    for ri, (tcells, brow, crow, target) in enumerate(zip(trows, brows, crows, targets)):
        out = []
        for j, cell in enumerate(crow["cells"]):
            src = [i for i, t in enumerate(target) if t == j]
            out.append({"col": cell.start, "span": cell.span, "sources": [tcells[i]["tc"] for i in src],
                        "baseline": [brow["cells"][i].node for i in src], "current": cell.node})
        gone = [i for i, t in enumerate(target) if t is None]
        for i in gone:
            removed.append(tcells[i]["tc"])
            b = brow["cells"][i]
            covering = any(c.start <= b.start and b.start + b.span <= c.start + c.span and c.span > 1
                           for c in crow["cells"])
            if len(cgrid) == len(bgrid) and covering:
                merged = True
            else:
                deleted = True
        if any(len(o["sources"]) > 1 for o in out):
            merged = True
        fresh = [k for k, o in enumerate(out) if not o["sources"]]
        new_rows.append(len(fresh))
        for k in fresh:
            o = out[k]
            left = next((out[x] for x in range(k - 1, -1, -1) if out[x]["sources"]), None)
            right = next((out[x] for x in range(k + 1, len(out)) if out[x]["sources"]), None)
            if left is not None:
                proto, base = left["sources"][-1], left["baseline"][-1]
            elif right is not None:
                proto, base = right["sources"][0], right["baseline"][0]
            else:
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "row %d has no original cell to copy" % ri)
            texts = _word_cell_texts(o["current"])
            if texts is None:
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "new cell in row %d holds more than plain text" % ri)
            sub = proto.find(h("subList"))
            if sub is None or not any(_safe_text_paragraph(p) for p in sub.findall(h("p"))):
                raise _Refuse(TABLE_REGRID_UNSUPPORTED, "the cell to copy in row %d has no plain paragraph" % ri)
            o.update(prototype=proto, baseline=[base], texts=texts or [""])
        rows_out.append(out)

    kinds = {k for k, on in (("new", any(new_rows)), ("merge", merged), ("delete", deleted)) if on}
    if len(kinds) > 1:
        raise _Refuse(TABLE_REGRID_UNSUPPORTED, "several kinds of cell edits in one table: " + ", ".join(sorted(kinds)))
    if "new" in kinds:
        grew = sum(cgrid) - sum(bgrid) > GRID_TOLERANCE
        same = len(set(new_rows)) == 1 and len(cgrid) == len(bgrid) + new_rows[0]
        kind = "add_col" if same and grew else "split_h"
    elif "merge" in kinds:
        kind = "merge_h"
    elif "delete" in kinds:
        kind = "del_col"
    elif changed or len(cgrid) != len(bgrid) or any(
            [(o["col"], o["span"]) for o in out] != [(c["col"], c["span"]) for c in tcells]
            for out, tcells in zip(rows_out, trows)):
        kind = "width_only"
    else:
        kind = "unchanged"
    zones = st.find(h("cellzoneList"))
    if kind not in ("unchanged", "width_only") and zones is not None and len(zones):
        # hp:cellzone entries address column ranges (zone borders/fills); they are not remapped.
        raise _Refuse(TABLE_REGRID_UNSUPPORTED, "table has cell zones that address columns")
    plan = RegridPlan(kind, st, widths, rows_out, removed)
    total = sum(widths)
    if text_width is not None and total > text_width + WIDTH_TOLERANCE:
        plan.warnings.append({"reason": TABLE_WIDTH_EXCEEDS_TEXT_AREA, "width": total, "text_width": int(text_width),
                              "resolution": "Word's widths kept; the table is wider than the text area"})
    return plan


def _match_row(ri, bcells, ccells, where):
    """Current cell index for each baseline cell of a row (None: removed)."""
    n, m = len(bcells), len(ccells)
    target = [None] * n
    vanished = set()   # every anchor of the cell is gone: the cell was deleted
    for i, b in enumerate(bcells):
        hits = {where[a] for a in b.anchors if a in where}
        if b.anchors and not hits:
            vanished.add(i)
        if any(r != ri for r, _ in hits):
            raise _Refuse(TABLE_REGRID_AMBIGUOUS, "row %d: text of cell %d moved to another row" % (ri, i))
        cols = {j for _, j in hits}
        if len(cols) > 1:
            raise _Refuse(TABLE_REGRID_AMBIGUOUS, "row %d: text of cell %d is spread over %d cells" % (ri, i, len(cols)))
        if cols:
            j = cols.pop()
            if not 0 <= j < m:
                raise _Refuse(TABLE_REGRID_AMBIGUOUS, "row %d: anchor cell index out of range" % ri)
            target[i] = j
    matched = [i for i in range(n) if target[i] is not None]
    order = [target[i] for i in matched]
    if order != sorted(order):
        raise _Refuse(TABLE_REGRID_AMBIGUOUS, "row %d: cells changed order" % ri)
    for a, b in zip(matched, matched[1:]):
        if target[a] == target[b] and b != a + 1:
            raise _Refuse(TABLE_REGRID_AMBIGUOUS, "row %d: non-adjacent cells joined" % ri)
    bounds = [(-1, -1)] + [(i, target[i]) for i in matched] + [(n, m)]
    for (i0, j0), (i1, j1) in zip(bounds, bounds[1:]):
        bgap = [i for i in range(i0 + 1, i1) if i not in vanished]
        cgap = list(range(j0 + 1, j1))
        if not bgap:
            continue
        if len(bgap) == len(cgap):
            for i, j in zip(bgap, cgap):
                target[i] = j
        elif cgap:
            raise _Refuse(TABLE_REGRID_AMBIGUOUS, "row %d: cells without anchors cannot be matched" % ri)
    return target


# --------------------------------------------------------------------------- regrid apply

def _write_plain(paragraph, text):
    """Rewrite a plain-text paragraph as one run in its first run's style."""
    runs = paragraph.findall(h("run"))
    if not runs:
        return False
    for run in runs[1:]:
        paragraph.remove(run)
    first = runs[0]
    for item in list(first):
        first.remove(item)
    t = LET.SubElement(first, h("t"))
    pieces = re.split(r"([\t\n])", text)
    t.text = pieces[0] or None
    for k in range(1, len(pieces), 2):
        mark = LET.SubElement(t, h("tab") if pieces[k] == "\t" else h("lineBreak"))
        mark.tail = pieces[k + 1] or None
    return True


def _prepare_clone(p):
    for lines in p.findall(h("linesegarray")):
        p.remove(lines)
    for attr in ("pageBreak", "columnBreak"):
        if p.get(attr) not in (None, "0"):
            p.set(attr, "0")


def _strip_layout(tc):
    sub = tc.find(h("subList"))
    for p in (sub.findall(h("p")) if sub is not None else ()):
        for lines in p.findall(h("linesegarray")):
            p.remove(lines)


def apply_regrid(template_tbl, plan, resources=None, *, write_text=None):
    """Apply a RegridPlan to its template hp:tbl (in place). Returns statistics.

    `write_text(paragraph, text) -> bool` writes a new cell's text into a
    cloned paragraph (default: one run in the paragraph's first run style).
    `resources` with `next_paragraph_id()` gives new paragraphs fresh ids.
    """
    if not isinstance(plan, RegridPlan) or plan.table is not template_tbl:
        raise ValueError("plan does not belong to this table")
    writer = write_text or _write_plain
    stats = {"cells_added": 0, "cells_removed": len(plan.removed), "cells_merged": 0, "cells_resized": 0}
    widths = plan.widths
    for ri, (tr, cells) in enumerate(zip(template_tbl.findall(h("tr")), plan.rows)):
        built = []
        for cell in cells:
            if not cell["sources"]:
                tc = copy.deepcopy(cell["prototype"])
                sub = tc.find(h("subList"))
                proto = next(p for p in sub.findall(h("p")) if _safe_text_paragraph(p))
                for p in sub.findall(h("p")):
                    sub.remove(p)
                for text in cell["texts"]:
                    p = copy.deepcopy(proto)
                    _prepare_clone(p)
                    if not writer(p, text):
                        raise ValueError("new cell text could not be written")
                    if resources is not None and hasattr(resources, "next_paragraph_id"):
                        p.set("id", str(resources.next_paragraph_id()))
                    sub.append(p)
                stats["cells_added"] += 1
            else:
                tc = cell["sources"][0]
                if len(cell["sources"]) > 1:
                    _merge_cells(tc, cell["sources"])
                    stats["cells_merged"] += len(cell["sources"]) - 1
            width = sum(widths[cell["col"]:cell["col"] + cell["span"]])
            size = tc.find(h("cellSz"))
            if size.get("width") != str(width):
                size.set("width", str(width))
                _strip_layout(tc)
                stats["cells_resized"] += 1
            tc.find(h("cellAddr")).set("colAddr", str(cell["col"]))
            tc.find(h("cellAddr")).set("rowAddr", str(ri))
            tc.find(h("cellSpan")).set("colSpan", str(cell["span"]))
            built.append(tc)
        for tc in tr.findall(h("tc")):
            tr.remove(tc)
        for tc in built:
            tr.append(tc)
    template_tbl.set("colCnt", str(len(widths)))
    size = template_tbl.find(h("sz"))
    if size is not None:
        size.set("width", str(sum(widths)))
    return stats


def _merge_cells(origin, sources):
    """Word's merge: the paragraphs of the non-empty cells, in order, in the first cell."""
    chosen = [tc for tc in sources if _cell_has_content(tc)]
    if not chosen or chosen == [origin]:
        return
    sub = origin.find(h("subList"))
    moved = [p for tc in chosen for p in tc.find(h("subList")).findall(h("p"))]
    for p in sub.findall(h("p")):
        sub.remove(p)
    for p in moved:
        sub.append(p)
    _strip_layout(origin)


# --------------------------------------------------------------------------- table deletion

def _empty_text(el):
    return el.tag == h("t") and not el.text and not len(el)


def plan_delete_table(host_p, tbl):
    """Op deleting a whole template table, or Refusal.

    The table and a run holding only it are removed. The host paragraph is
    removed when nothing is left in it, except a section's first paragraph
    (hp:secPr and its page controls) or the only paragraph of its container:
    those stay, emptied, with a PARAGRAPH_KEPT_EMPTY warning.
    """
    run = tbl.getparent()
    if run is None or run.tag != h("run") or run.getparent() is not host_p:
        return Refusal(TABLE_DELETE_UNSUPPORTED, "the table is not directly in a run of the paragraph")
    if __package__:
        from .hwpx_align import _section_head
    else:
        from hwpx_align import _section_head
    head = _section_head(host_p)
    head_items = {id(x) for x in head[1]} if head else set()
    remove_run = all(x is tbl or _empty_text(x) for x in run if isinstance(x.tag, str))
    left = []
    for item in host_p:
        if not isinstance(item.tag, str) or item.tag == h("linesegarray"):
            continue
        if item.tag != h("run"):
            left.append(item)
        elif not (item is run and remove_run):
            left.extend(x for x in item if isinstance(x.tag, str) and x is not tbl)
    if not all(_empty_text(x) or id(x) in head_items for x in left):
        action = "keep"
    else:
        container = host_p.getparent()
        only = container is None or sum(1 for x in container if x.tag == h("p")) <= 1
        action = "keep_empty" if head or only else "delete"
    return {"op": "delete_table", "table": tbl, "run": run, "paragraph": host_p,
            "remove_run": remove_run, "paragraph_action": action}


def apply_delete_table(op):
    """Apply a delete_table op. Returns warnings (PARAGRAPH_KEPT_EMPTY)."""
    tbl, run, para = op["table"], op["run"], op["paragraph"]
    warnings = []
    if op["remove_run"]:
        char = run.get("charPrIDRef")
        para.remove(run)
    else:
        run.remove(tbl)
        char = None
    action = op["paragraph_action"]
    if action == "delete":
        parent = para.getparent()
        parent.remove(para)
        return warnings
    for lines in para.findall(h("linesegarray")):
        para.remove(lines)
    if not para.findall(h("run")):
        holder = LET.SubElement(para, h("run"))
        if char is not None:
            holder.set("charPrIDRef", char)
        LET.SubElement(holder, h("t"))
    if action == "keep_empty":
        warnings.append({"reason": PARAGRAPH_KEPT_EMPTY, "paragraph": para.get("id"),
                         "detail": "the paragraph that held the table stays (section start or only paragraph)"})
    return warnings


# --------------------------------------------------------------------------- property normalization

def _attrs(el, skip=()):
    return tuple(sorted((_local(k), v) for k, v in el.attrib.items() if _local(k) not in skip))


def _canon(el, skip=()):
    if el is None:
        return None
    return (_local(el.tag), _attrs(el, skip), tuple(_canon(c, skip) for c in el if isinstance(c.tag, str)))


def _quantized(sz):
    """Border width after an RTF round trip: eighths of a point -> whole twips -> eighths."""
    return ((sz * 5) // 2 * 2) // 5


def _border(edge):
    if edge is None:
        return None
    kind = _wval(edge, default="none")
    if kind in ("none", "nil"):
        return ("none",)
    return (kind, _int(_wval(edge, "sz"), 4), (_wval(edge, "color", "auto") or "auto").upper(),
            _int(_wval(edge, "space"), 0))


_SIDES = {"start": "left", "end": "right"}


def _borders(group):
    if group is None:
        return {}
    out = {}
    for edge in group:
        if isinstance(edge.tag, str):
            out[_SIDES.get(_local(edge.tag), _local(edge.tag))] = _border(edge)
    return {k: v for k, v in out.items() if v is not None}


def _same_borders(a, b):
    """Equal, or equal after Word's RTF border-width quantization."""
    if a == b:
        return True
    if set(a) != set(b):
        return False
    for side in a:
        x, y = a[side], b[side]
        if x == y:
            continue
        if len(x) != len(y) or len(x) == 1 or x[0] != y[0] or x[2] != y[2] or x[3] != y[3]:
            return False
        if y[1] != _quantized(x[1]) and x[1] != _quantized(y[1]):
            return False
    return True


def _shade(el):
    if el is None:
        return None
    pattern = _wval(el, default="clear")
    fill = (_wval(el, "fill", "auto") or "auto").upper()
    color = (_wval(el, "color", "auto") or "auto").upper()
    if pattern in ("clear", "nil") and fill == "AUTO":
        return None
    return (pattern, fill, color)


def _margins(group):
    if group is None:
        return {}
    out = {}
    for side in group:
        if isinstance(side.tag, str) and _wval(side, "type", "dxa") == "dxa":
            out[_SIDES.get(_local(side.tag), _local(side.tag))] = _int(_wval(side, "w"))
    return out


_DIRECTION = {"tbRl": "VERTICAL", "tbRlV": "VERTICAL", "tbLrV": "VERTICAL", "lrTb": "HORIZONTAL",
              "lrTbV": "HORIZONTAL", "tb": "HORIZONTAL"}
_VALIGN = {"top": "TOP", "center": "CENTER", "bottom": "BOTTOM", "both": "CENTER"}
# Geometry (compared as edges and spans) and Word bookkeeping.
_CELL_IGNORED = {"tcW", "gridSpan", "vMerge", "hMerge", "cnfStyle"}
_ROW_IGNORED = {"gridBefore", "gridAfter", "wBefore", "wAfter", "cnfStyle", "trHeight"}
_TABLE_IGNORED = {"tblW", "tblLook", "tblCaption", "tblDescription"}


def _cell_props(pr):
    """{kind: comparable value} of a w:tcPr; kinds without a value are left out."""
    out = {}
    if pr is None:
        return out
    for el in pr:
        if not isinstance(el.tag, str):
            continue
        name = _local(el.tag)
        if name in _CELL_IGNORED:
            continue
        if name == "vAlign":
            out[name] = _VALIGN.get(_wval(el, default="top"), _wval(el))
        elif name == "textDirection":
            out[name] = _DIRECTION.get(_wval(el, default="lrTb"), _wval(el))
        elif name == "tcMar":
            out[name] = _margins(el)
        elif name == "tcBorders":
            out[name] = _borders(el)
        elif name == "shd":
            out[name] = _shade(el)
        else:
            out[name] = _canon(el)
    defaults = {"vAlign": "TOP", "textDirection": "HORIZONTAL", "tcMar": {}, "tcBorders": {}, "shd": None}
    return {k: v for k, v in out.items() if defaults.get(k, object()) != v}


def _row_props(pr, table_jc):
    out = {}
    if pr is None:
        return out
    for el in pr:
        if not isinstance(el.tag, str):
            continue
        name = _local(el.tag)
        if name in _ROW_IGNORED:
            continue
        if name in ("cantSplit", "tblHeader", "hidden"):
            if _on(el):
                out[name] = True
        elif name == "jc":
            value = _wval(el, default="left")
            if value not in ("left", "start") and value != table_jc:
                out[name] = value
        else:
            out[name] = _canon(el)
    return out


def _row_height(pr):
    el = pr.find(w("trHeight")) if pr is not None else None
    if el is None:
        return None
    return (_int(_wval(el)), _wval(el, "hRule", "atLeast"))


def _table_props(pr):
    out = {}
    if pr is None:
        return out
    for el in pr:
        if not isinstance(el.tag, str):
            continue
        name = _local(el.tag)
        if name in _TABLE_IGNORED:
            continue
        if name == "jc":
            value = _wval(el, default="left")
            if value not in ("left", "start"):
                out[name] = value
        elif name == "tblInd":
            if _int(_wval(el, "w")):
                out[name] = (_int(_wval(el, "w")), _wval(el, "type", "dxa"))
        elif name == "tblBorders":
            out[name] = _borders(el)
        elif name == "tblCellMar":
            value = {k: v for k, v in _margins(el).items() if v}
            if value:
                out[name] = value
        elif name == "shd":
            if _shade(el) is not None:
                out[name] = _shade(el)
        elif name == "tblLayout":
            if _wval(el, "type", "autofit") != "autofit":
                out[name] = _wval(el, "type")
        else:
            out[name] = _canon(el)
    return out


def _same(kind, a, b):
    if kind in ("tcBorders", "tblBorders"):
        return _same_borders(a or {}, b or {})
    return a == b


def _diff(a, b):
    return sorted(k for k in set(a) | set(b) if not _same(k, a.get(k), b.get(k)))


def _raw(pr, skip):
    if pr is None:
        return {}
    return {_local(el.tag): _canon(el) for el in pr if isinstance(el.tag, str) and _local(el.tag) not in skip}


def classify_property_changes(bt, ct):
    """Count changed table settings of two Word tables of the same shape.

    Returns {'noise': Counter, 'real': Counter} keyed by 'tblPr:x', 'trPr:x'
    and 'tcPr:x'. Noise: the raw XML differs but the setting is the same
    (Word writing defaults out, bare vMerge, RTF border-width quantization,
    a row alignment equal to the table's). Rows and cells pair by position.
    """
    noise, real = Counter(), Counter()

    def count(scope, raw_a, raw_b, norm_a, norm_b, extra=None):
        changed_raw = {k for k in set(raw_a) | set(raw_b) if raw_a.get(k) != raw_b.get(k)}
        changed = set(_diff(norm_a, norm_b))
        for k in changed_raw | changed:
            (real if k in changed else noise)["%s:%s" % (scope, k)] += 1
        for k in extra or ():
            real["%s:%s" % (scope, k)] += 1

    bpr, cpr = bt.find(w("tblPr")), ct.find(w("tblPr"))
    count("tblPr", _raw(bpr, {"tblW"}), _raw(cpr, {"tblW"}), _table_props(bpr), _table_props(cpr))
    bjc = _table_props(bpr).get("jc", "left")
    cjc = _table_props(cpr).get("jc", "left")
    for brow, crow in zip(bt.findall(w("tr")), ct.findall(w("tr"))):
        bp, cp = brow.find(w("trPr")), crow.find(w("trPr"))
        extra = []
        if _row_height(bp) != _row_height(cp):
            a, b = _row_height(bp), _row_height(cp)
            if a is None or b is None or a[0] != b[0]:
                extra.append("trHeight")
            else:
                noise["trPr:trHeight"] += 1
        count("trPr", _raw(bp, {"gridBefore", "gridAfter", "trHeight"}), _raw(cp, {"gridBefore", "gridAfter", "trHeight"}),
              _row_props(bp, bjc), _row_props(cp, cjc), extra)
        for bc, cc in zip(brow.findall(w("tc")), crow.findall(w("tc"))):
            bcp, ccp = bc.find(w("tcPr")), cc.find(w("tcPr"))
            rb, rc = _raw(bcp, {"tcW", "gridSpan"}), _raw(ccp, {"tcW", "gridSpan"})
            vb = bcp.find(w("vMerge")) if bcp is not None else None
            vc = ccp.find(w("vMerge")) if ccp is not None else None
            mb = None if vb is None else (_wval(vb) or "continue")
            mc = None if vc is None else (_wval(vc) or "continue")
            if mb != mc:
                real["tcPr:vMerge"] += 1
                rb.pop("vMerge", None); rc.pop("vMerge", None)
            count("tcPr", rb, rc, _cell_props(bcp), _cell_props(ccp))
    return {"noise": noise, "real": real}


# --------------------------------------------------------------------------- property ops

def _cell_pairs(bt, ct, plan):
    """[(row, cell index in the output row, baseline w:tc, current w:tc)]."""
    if plan is not None:
        return [(ri, k, cell["baseline"][0], cell["current"])
                for ri, cells in enumerate(plan.rows) for k, cell in enumerate(cells) if cell["baseline"]]
    brows, crows = bt.findall(w("tr")), ct.findall(w("tr"))
    if len(brows) != len(crows):
        return None
    pairs = []
    for ri, (a, b) in enumerate(zip(brows, crows)):
        acells, bcells = a.findall(w("tc")), b.findall(w("tc"))
        if len(acells) != len(bcells):
            return None
        pairs.extend((ri, k, x, y) for k, (x, y) in enumerate(zip(acells, bcells)))
    return pairs


def table_property_ops(bt_w_tbl, ct_w_tbl, template_tbl, pool=None, *, plan=None):
    """(ops, unmapped_kinds) for Word's changes to cell, row and table settings.

    Cells pair by position, or through `plan` (a RegridPlan) after a column
    edit. Ops address cells by (row, cell index) so they apply after
    `apply_regrid`. Mapped: vAlign, tcMar, tblHeader, cantSplit (all rows or
    none), textDirection (vertical or horizontal), shd/tcBorders (a new
    borderFill through `pool.border_id`). Everything else that really changed
    is listed in `unmapped_kinds` ('tcPr:noWrap', 'cantSplit:mixed', ...) for
    the caller to report; Word's re-save noise is not listed.
    """
    ops, unmapped = [], []
    pairs = _cell_pairs(bt_w_tbl, ct_w_tbl, plan)
    if pairs is None:
        return [], ["table:structure"]
    bpr, cpr = bt_w_tbl.find(w("tblPr")), ct_w_tbl.find(w("tblPr"))
    for kind in _diff(_table_props(bpr), _table_props(cpr)):
        unmapped.append("tblPr:" + kind)
    table_borders = cpr.find(w("tblBorders")) if cpr is not None else None
    ccount = len(_word_grid(ct_w_tbl))
    crow_nodes = ct_w_tbl.findall(w("tr"))
    for ri, k, bc, cc in pairs:
        a, b = _cell_props(bc.find(w("tcPr"))), _cell_props(cc.find(w("tcPr")))
        for kind in _diff(a, b):
            if kind == "vAlign":
                value = b.get(kind, "TOP")
                if value not in ("TOP", "CENTER", "BOTTOM"):
                    unmapped.append("tcPr:vAlign"); continue
                ops.append(_cell_op(template_tbl, ri, k, "vAlign", value))
            elif kind == "textDirection":
                value = b.get(kind, "HORIZONTAL")
                if value not in ("VERTICAL", "HORIZONTAL"):
                    unmapped.append("tcPr:textDirection"); continue
                ops.append(_cell_op(template_tbl, ri, k, "textDirection", value))
            elif kind == "tcMar":
                ops.append(_cell_op(template_tbl, ri, k, "cellMargin", {s: v * 5 for s, v in b.get(kind, {}).items()}))
            elif kind in ("shd", "tcBorders"):
                if any(op["kind"] == "borderFill" and op["row"] == ri and op["cell"] == k for op in ops):
                    continue
                ops.append(_cell_op(template_tbl, ri, k, "borderFill",
                                    _effective(cc, table_borders, ri, crow_nodes, ccount), pool=pool))
            else:
                unmapped.append("tcPr:" + kind)
    brows, crows = bt_w_tbl.findall(w("tr")), crow_nodes
    if len(brows) == len(crows):
        bjc = _table_props(bpr).get("jc", "left")
        cjc = _table_props(cpr).get("jc", "left")
        header_changed = False
        for ri, (x, y) in enumerate(zip(brows, crows)):
            a, b = _row_props(x.find(w("trPr")), bjc), _row_props(y.find(w("trPr")), cjc)
            for kind in _diff(a, b):
                if kind == "tblHeader":
                    header_changed = True
                    ops.append({"op": "table_prop", "table": template_tbl, "target": "row", "row": ri,
                                "kind": "header", "value": bool(b.get(kind))})
                elif kind != "cantSplit":
                    unmapped.append("trPr:" + kind)
            ha, hb = _row_height(x.find(w("trPr"))), _row_height(y.find(w("trPr")))
            if (ha is None) != (hb is None) or (ha and hb and ha[0] != hb[0]):
                unmapped.append("trPr:trHeight")
        if header_changed:
            repeat = any(_on(r.find(w("trPr")).find(w("tblHeader"))) for r in crows if r.find(w("trPr")) is not None)
            ops.append({"op": "table_prop", "table": template_tbl, "target": "table", "kind": "repeatHeader",
                        "value": "1" if repeat else "0"})
        before = [_on(r.find(w("trPr")).find(w("cantSplit"))) if r.find(w("trPr")) is not None else False for r in brows]
        after = [_on(r.find(w("trPr")).find(w("cantSplit"))) if r.find(w("trPr")) is not None else False for r in crows]
        if before != after:
            if all(after):
                if __package__:
                    from .hwpx_write_tables import CANT_SPLIT_PAGE_BREAK as value
                else:
                    from hwpx_write_tables import CANT_SPLIT_PAGE_BREAK as value
            elif not any(after):
                value = "CELL"
            else:
                value = None
                unmapped.append("cantSplit:mixed")
            if value is not None:
                ops.append({"op": "table_prop", "table": template_tbl, "target": "table", "kind": "pageBreak",
                            "value": value})
    return ops, sorted(set(unmapped), key=unmapped.index)


def _cell_op(table, row, cell, kind, value, pool=None):
    op = {"op": "table_prop", "table": table, "target": "cell", "row": row, "cell": cell, "kind": kind, "value": value}
    if pool is not None:
        op["pool"] = pool
    return op


def _effective(tc, table_borders, ri, rows, count):
    """(borders, shading) of a current cell, as Mode A resolves them (StdET elements)."""
    if __package__:
        from .hwpx_write_tables import _effective_borders
    else:
        from hwpx_write_tables import _effective_borders
    cp = _to_std(tc.find(w("tcPr")))
    col = 0
    row = rows[ri]
    for x in row.findall(w("tc")):
        if x is tc:
            break
        xp = x.find(w("tcPr"))
        col += max(1, _int(_wval(xp.find(w("gridSpan")) if xp is not None else None), 1))
    pr = cp if cp is not None else StdET.Element(w("tcPr"))
    span = max(1, _int(_wval(pr.find(w("gridSpan"))), 1))
    owner = {"row": ri, "col": col, "rowspan": 1, "colspan": span, "fragments": [{"tcPr": pr}]}
    borders = _effective_borders(_to_std(table_borders), pr.find(w("tcBorders")), owner, len(rows), count)
    return {"borders": borders, "shading": pr.find(w("shd"))}


def _cell_at(table, row, cell):
    rows = table.findall(h("tr"))
    tcs = rows[row].findall(h("tc"))
    return tcs[cell]


def apply_table_property_ops(ops, pool=None):
    """Apply table_prop ops (after apply_regrid when both apply). Returns the number applied."""
    done = 0
    for op in ops:
        if op.get("op") != "table_prop":
            continue
        table, kind, value = op["table"], op["kind"], op["value"]
        if op["target"] == "table":
            table.set(kind, value)
            done += 1
            continue
        if op["target"] == "row":
            for tc in table.findall(h("tr"))[op["row"]].findall(h("tc")):
                tc.set("header", "1" if value else "0")
            done += 1
            continue
        tc = _cell_at(table, op["row"], op["cell"])
        sub = tc.find(h("subList"))
        if kind == "vAlign":
            sub.set("vertAlign", value)
        elif kind == "textDirection":
            sub.set("textDirection", value)
            _strip_layout(tc)
        elif kind == "cellMargin":
            margin = tc.find(h("cellMargin"))
            if not value:
                tc.set("hasMargin", "0")
            else:
                # Sides Word does not list take the table margins (as Mode A's _margin does),
                # not values the cell kept while hasMargin was 0.
                if margin is None:
                    margin = LET.SubElement(tc, h("cellMargin"))
                inner = table.find(h("inMargin"))
                for side in ("left", "right", "top", "bottom"):
                    margin.set(side, inner.get(side, "0") if inner is not None else "0")
                for side, amount in value.items():
                    if side in ("left", "right", "top", "bottom"):
                        margin.set(side, str(amount))
                tc.set("hasMargin", "1")
                _strip_layout(tc)
        elif kind == "borderFill":
            resolver = op.get("pool") or pool
            if resolver is None:
                raise ValueError("a borderFill op needs a pool with border_id()")
            tc.set("borderFillIDRef", str(resolver.border_id(value["borders"], value["shading"])))
        else:
            raise ValueError("unknown table property op: %s" % kind)
        done += 1
    return done


# --------------------------------------------------------------------------- gate

def _occupancy(tbl):
    out = []
    for row in _word_rows(tbl, prefix="\0"):
        out.append([(c.start, c.span, c.vmerge) for c in row["cells"]] + ([("before", row["before"])] if row["before"] else [])
                   + ([("after", row["after"])] if row["after"] else []))
    return out


def table_gate(output_w_tbl, current_w_tbl, *, available=None):
    """Issues where the re-converted output table differs from the edited Word table.

    Compares the cell occupancy grid, the column count, the column widths
    (GRID_TOLERANCE; a table the reader narrowed to the text area is
    compared in proportion; with `available` (twips) only when its width is
    that text width), the cell settings vAlign, textDirection, tcMar and
    shading fill, header rows, and row splitting (none in Word: none in the
    output; all rows in Word: at least one row in the output, since the
    reader leaves tall and nested rows splittable). Borders are not compared.
    Empty list: conserved.
    """
    issues = []

    def issue(feature, **detail):
        issues.append({"reason": TABLE_NOT_CONSERVED, "feature": feature, **detail})
    og, cg = _word_grid(output_w_tbl), _word_grid(current_w_tbl)
    if len(og) != len(cg):
        issue("column_count", expected=len(cg), found=len(og))
        return issues
    oo, co = _occupancy(output_w_tbl), _occupancy(current_w_tbl)
    if oo != co:
        row = next((r for r, (a, b) in enumerate(zip(oo, co)) if a != b), min(len(oo), len(co)))
        issue("occupancy", row=row)
        return issues
    so, sc = sum(og), sum(cg)
    scale = so / sc if sc and sc - so > GRID_TOLERANCE else 1.0
    if scale != 1.0 and available is not None and abs(so - available) > GRID_TOLERANCE:
        issue("table_width", expected=sc, found=so)
        scale = 1.0
    for k, (a, b) in enumerate(zip(og, cg)):
        if abs(a - b * scale) > GRID_TOLERANCE:
            issue("column_width", col=k, expected=round(b * scale), found=a)
    for ri, (orow, crow) in enumerate(zip(output_w_tbl.findall(w("tr")), current_w_tbl.findall(w("tr")))):
        oh = _on(orow.find(w("trPr")).find(w("tblHeader"))) if orow.find(w("trPr")) is not None else False
        ch = _on(crow.find(w("trPr")).find(w("tblHeader"))) if crow.find(w("trPr")) is not None else False
        if oh != ch:
            issue("header_row", row=ri, expected=ch, found=oh)
        for k, (oc, cc) in enumerate(zip(orow.findall(w("tc")), crow.findall(w("tc")))):
            a, b = _cell_props(oc.find(w("tcPr"))), _cell_props(cc.find(w("tcPr")))
            for kind in ("vAlign", "textDirection"):
                if a.get(kind) != b.get(kind):
                    issue(kind, row=ri, col=k, expected=b.get(kind), found=a.get(kind))
            if "tcMar" in b and any(abs(a.get("tcMar", {}).get(s, 0) - v) > 1 for s, v in b["tcMar"].items()):
                issue("tcMar", row=ri, col=k, expected=b["tcMar"], found=a.get("tcMar"))
            fa, fb = (a.get("shd") or (None, None))[1], (b.get("shd") or (None, None))[1]
            if fa != fb:
                issue("shading", row=ri, col=k, expected=fb, found=fa)
    cur = [_on(r.find(w("trPr")).find(w("cantSplit"))) if r.find(w("trPr")) is not None else False
           for r in current_w_tbl.findall(w("tr"))]
    out = [_on(r.find(w("trPr")).find(w("cantSplit"))) if r.find(w("trPr")) is not None else False
           for r in output_w_tbl.findall(w("tr"))]
    if not any(cur) and any(out):
        issue("cant_split", expected=False, found=True)
    elif cur and all(cur) and not any(out):
        issue("cant_split", expected=True, found=False)
    return issues


# --------------------------------------------------------------------------- package check

_SECTION = re.compile(r"Contents/section\d+\.xml$", re.I)


def verify_table_widths(zipfile_or_trees, trees=None, *, tolerance=None):
    """Warnings for tables whose rows' cell widths do not add up to the table width.

    Accepts `(zipfile, trees)` (the verify_hwpx registration contract) or
    `(trees)`; `trees` maps part names to parsed roots. Each row's width is
    the sum of the cellSz widths of the cells that occupy it (a cell spanning
    rows counts in every row it covers). Default tolerance: the larger of
    WIDTH_TOLERANCE and WIDTH_RATIO_TOLERANCE of the table width.
    """
    if trees is None:
        trees = zipfile_or_trees
    messages = []
    for name in sorted(trees):
        root = trees[name]
        if root is None or not (_SECTION.search(name) or root.tag == "{%s}sec" % HS):
            continue
        for index, tbl in enumerate(root.iter(h("tbl"))):
            size = tbl.find(h("sz"))
            width = _int(size.get("width") if size is not None else None, -1)
            rows = tbl.findall(h("tr"))
            count = _int(tbl.get("rowCnt"), len(rows))
            if width <= 0 or count <= 0:
                continue
            sums = [0] * count
            for tr in rows:
                for tc in tr.findall(h("tc")):
                    addr, span, sz = tc.find(h("cellAddr")), tc.find(h("cellSpan")), tc.find(h("cellSz"))
                    r = _int(addr.get("rowAddr") if addr is not None else None, -1)
                    rs = max(1, _int(span.get("rowSpan") if span is not None else None, 1))
                    cw = _int(sz.get("width") if sz is not None else None, 0)
                    for x in range(max(0, r), min(count, r + rs)):
                        sums[x] += cw
            limit = max(WIDTH_TOLERANCE, width * WIDTH_RATIO_TOLERANCE) if tolerance is None else tolerance
            for r, total in enumerate(sums):
                if abs(total - width) > limit:
                    messages.append("%s: table %d row %d cell widths add up to %d, table width %d"
                                    % (name, index, r, total, width))
                    break
    return messages


def section_text_width(section_root):
    """Text area width (HWPUNIT) of the first hp:secPr in a section, or None."""
    sec = section_root.find(".//" + h("secPr")) if section_root.tag != h("secPr") else section_root
    page = sec.find(h("pagePr")) if sec is not None else None
    if page is None:
        return None
    width, height = _int(page.get("width")), _int(page.get("height"))
    if page.get("landscape") == "NARROWLY" and width < height:
        width = height
    margin = page.find(h("margin"))
    left = _int(margin.get("left")) + _int(margin.get("gutter")) if margin is not None else 0
    right = _int(margin.get("right")) if margin is not None else 0
    return width - left - right
