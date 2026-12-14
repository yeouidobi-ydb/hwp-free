"""Reserve room for Word layout in dense, bounded HWPX form pages."""
if __package__:
    from .hwpx_xml import first, num, q, attr
else:
    from hwpx_xml import first, num, q, attr


def _scale(node, names, factor):
    if node is None:
        return
    for name in names:
        key = q("w:" + name)
        value = num(node, key)
        if value:
            node.set(key, str(round(value * factor)))


def _old_margins(engine, source):
    # Some writers store doubled offsets in unbranched margin records.
    # Require repeated direct evidence from the first line inside a cell.
    matches = 0
    for p in source.findall(".//{*}tc/{*}subList/{*}p[1]"):
        style = engine.styles.maps["paraPr"].get(p.get("paraPrIDRef"))
        if first(style, "switch") is not None:
            return False
        gap = num(first(first(style, "margin"), "prev"), "value")
        if gap > 0:
            line = first(first(p, "linesegarray"), "lineseg")
            if gap != 2 * num(line, "vertpos"):
                return False
            matches += 1
    return matches >= 3


def _legacy_grid(table):
    for pr in table.iter(q("w:pPr")):
        _scale(first(pr, "ind"), ("left", "right", "firstLine", "hanging"), .5)
        _scale(first(pr, "spacing"), ("before", "after"), .5)


def _fit(blocks, engine):
    tables = [b for b in blocks if b.tag == q("w:tbl")]
    if not tables or any(t.find(".//" + q("w:tbl")) is not None for t in tables):
        return
    # Don't resize images, positioned forms or sections with unsupported geometry.
    if any(any(b.find(".//"+q("w:"+n)) is not None for n in
               ("drawing", "pict", "tblpPr", "textDirection", "sectPr")) for b in blocks):
        return
    for b in blocks:
        for pr in b.iter(q("w:pPr")):
            spacing = first(pr, "spacing")
            if attr(spacing, q("w:lineRule")) == "auto":
                old = num(spacing, q("w:line"))
                if old > 185:
                    spacing.set(q("w:line"), str(max(185, round(old * .90))))
        if b.tag != q("w:tbl"):
            continue
        for row in b.findall(q("w:tr")):
            if row in engine.word_minima or not "".join(row.itertext(q("w:t"))).strip():
                continue
            minimum = first(first(row, "trPr"), "trHeight")
            if attr(minimum, q("w:hRule")) == "atLeast":
                old = num(minimum, q("w:val"))
                # HWP stores the outside height. Word retains the cell insets
                # in addition to its minimum and expands automatically for text.
                if old > 240:
                    # Tall rows frequently contain a short placeholder with
                    # intentional space for handwriting or an image. Keep the
                    # outside height less only the typical inset allowance.
                    target = old - 80 if old > 1200 else round(old * .76)
                    minimum.set(q("w:val"), str(max(240, target)))
    engine.layout_changed = True


def fit_pages(engine):
    records = engine.page_records
    if engine.legacy_layout or len(engine.src.sections) != 1 or engine.stats["multi_column_switches"]:
        return
    height = engine.text_height
    if height <= 0:
        return
    # Only adjust a page whose boundaries are recorded, with a table and
    # almost no spare body height. Preserve all forced page starts.
    bounded = any(p.get("pageBreak") == "1" for p, _ in records)
    blocks = []
    previous = -1
    valid = True
    for p, emitted in records:
        lines = p.findall("{*}linesegarray/{*}lineseg")
        start = num(lines[0], "vertpos") if lines else -1
        if blocks and (p.get("pageBreak") == "1" or start == 0 and previous > 0):
            if bounded and valid and .95 * height <= previous <= height:
                _fit(blocks, engine)
            blocks = []
            valid = True
            previous = -1
        if not lines or start < 0 or (not blocks and start != 0):
            valid = False
        blocks.extend(emitted)
        if lines:
            previous = num(lines[-1], "vertpos") + num(lines[-1], "vertsize")
        for source, table in zip(p.findall("{*}run/{*}tbl"), [b for b in emitted if b.tag == q("w:tbl")]):
            if (num(first(source, "sz"), "height") >= .76 * height
                    and _old_margins(engine, source)):
                _legacy_grid(table)
                engine.layout_changed = True
    if bounded and valid and .95 * height <= previous <= height:
        _fit(blocks, engine)
