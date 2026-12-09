"""Small, bounded row groups shared by the HWP5 and HWPX table writers."""

if __package__:
    from .hwpx_xml import elem, q
else:
    from hwpx_xml import elem, q


def short_vmerge_rows(spans, row_heights, nested_rows, page_height):
    """Rows that must bind to their successor, excluding each merge's last row.

    Spans are (first row, row count, source height). Use both the merged cell's
    height and the row minima so a short label beside tall content cannot bind
    an oversized block. A nested table anywhere in the group disqualifies it.
    """
    keep = set()
    if page_height <= 0:
        return keep
    for start, count, height in spans:
        end = start + count
        if not 2 <= count <= 5 or not 0 <= start < end <= len(row_heights):
            continue
        total = max(height, sum(row_heights[start:end]))
        if 0 < total <= .45 * page_height and not any(nested_rows[start:end]):
            keep.update(range(start, end - 1))
    return keep


def form_section_banner(text, lines, height, colspan, columns, rowspan, row, rows, page_height):
    """A short full-width title must stay with the next row of the same table."""
    return (rows > 1 and row < rows - 1 and rowspan == 1 and colspan == columns
            and 0 < height <= .08 * page_height and lines <= 1
            and "\n" not in text.strip() and 0 < len(text.strip()) <= 40)


def form_banner_rows(cells, columns, rows, page_height):
    """Full-width titles, optionally beside a narrow confirmation-label cell.

    A title banner can sit beside a narrow confirmation-label cell. Treat that row as a banner only when
    the title occupies at least 85% of its width and the remaining short cell
    explicitly labels confirmation. Ordinary title/value rows do not qualify.
    """
    by_row = {}
    for cell in cells:
        by_row.setdefault(cell["row"], []).append(cell)
    keep = set()
    for row, group in by_row.items():
        title = next((c for c in group if c["col"] == 0), None)
        if title is None or any(c["nested"] for c in group):
            continue
        colspan = title["cs"]
        if colspan != columns and len(group) == 2:
            label = next(c for c in group if c is not title)
            text = "".join(label["text"].split()).casefold()
            if (label["col"] == colspan and label["col"] + label["cs"] == columns
                    and label["rs"] == 1 and 0 < label["h"] <= .08 * page_height
                    and label["lines"] <= 2 and 0 < len(text) <= 16
                    and any(word in text for word in ("확인", "체크", "check", "confirm"))
                    and title["w"] > 0 and label["w"] > 0
                    and title["w"] >= .85 * (title["w"] + label["w"])):
                colspan = columns
        if form_section_banner(title["text"], title["lines"], title["h"], colspan, columns,
                               title["rs"], row, rows, page_height):
            keep.add(row)
    return keep


def banner_spacer_rows(banner_keep, rows, columns, page_height):
    """Extend only a banner's short, structurally empty spacer to real content.

    Each row is a list of source cell metadata. Incomplete grids, vertical
    merges, semantic controls, explicit breaks and tall content are excluded.
    """
    keep = set()
    for banner in banner_keep:
        index = banner + 1
        if index + 1 >= len(rows):
            continue
        spacer, content = rows[index], rows[index + 1]
        ordered = sorted(spacer, key=lambda c: c["col"])
        cursor = 0
        valid = bool(ordered)
        for cell in ordered:
            if cell["col"] != cursor or cell["rs"] != 1 or not cell["empty"]:
                valid = False
                break
            cursor += cell["cs"]
        if (valid and cursor == columns and all(0 < c["h"] <= 500 for c in ordered)
                and content and all(c["safe"] and c["rs"] == 1 for c in content)
                and any(c["text"].strip() for c in content)
                and 0 < max(c["h"] for c in content) + max(c["h"] for c in ordered) <= .45 * page_height):
            keep.add(index)
    return keep


def keep_row_with_next(row):
    """Bind every cell paragraph, including empty vertical continuations.

    Insert keepNext after pStyle in CT_PPr order, and override an explicit false
    value rather than adding duplicate properties.
    """
    for cell in row.findall(q("w:tc")):
        for paragraph in cell.findall(q("w:p")):
            props = paragraph.find(q("w:pPr"))
            if props is None:
                props = elem("w:pPr")
                paragraph.insert(0, props)
            keep = props.find(q("w:keepNext"))
            if keep is None:
                keep = elem("w:keepNext")
                props.insert(int(props.find(q("w:pStyle")) is not None), keep)
            keep.set(q("w:val"), "1")
