"""Identify source blank lines over a full-width pair of floating tables."""
from itertools import islice

if __package__:
    from . import hwp5_records as hw
else:
    import hwp5_records as hw


def _position(node):
    segs = [n.data for n in node.children if n.tag == 0x45]
    if len(segs) != 1 or len(segs[0]) != 36:
        return None
    return hw.read('i', segs[0], 4)[0]


def _peer(control, width, page_height):
    data = control.data
    if len(data) < 36:
        return None
    flags = hw.u32(data, 4)
    vert, va, horiz, ha, wrap = ((flags >> 3) & 3, (flags >> 5) & 7,
                                  (flags >> 8) & 3, (flags >> 10) & 7,
                                  (flags >> 21) & 7)
    y, x = hw.read('2i', data, 8)
    w, h = hw.read('2I', data, 16)
    if (flags & 1 or vert != 2 or va or horiz not in (2, 3) or ha
            or wrap not in (0, 3) or x < 0 or y < 0 or not w or not h
            or w > width or x + w > width or h >= page_height):
        return None
    return x, y, w, h


def overlapped_blank_runs(nodes, shapes, width, page_height, start=0):
    """Return the enclosed empty paragraph indices for one table-only host.

    No output paragraphs are removed. The caller must check the two tables
    were actually emitted floating before shrinking the source blank lines.
    """
    if width <= 0 or page_height <= 0 or start < 0 or start >= len(nodes):
        return ()
    host = nodes[start]
    host_y = _position(host)
    if host_y is None or host_y < 0 or len(host.data) < 12 or host.data[11]:
        return ()
    tokens = list(hw.paragraph_tokens(host))
    if not tokens or any(k != 'ctrl' or v.id != 'tbl ' for k, v, _ in tokens):
        return ()
    peers = [_peer(v, width, page_height) for _, v, _ in tokens]
    peers = [p for p in peers if p is not None]
    if len(peers) != 2:
        return ()
    left, right = sorted(peers)
    lx, ly, lw, lh = left
    rx, ry, rw, rh = right
    if lx > width * .05 or rx < lx + lw or rx - (lx + lw) > width * .10 or rx + rw < width * .90:
        return ()
    low = host_y + max(ly, ry)
    high = host_y + min(ly + lh, ry + rh)
    bottom = host_y + max(ly + lh, ry + rh)
    if low >= high or bottom > page_height:
        return ()
    blank_indices = []
    previous = host_y
    next_node = None
    for node in islice(nodes, start + 1, None):
        next_node = node
        if len(node.data) < 12 or node.data[11] or list(hw.paragraph_tokens(node)):
            break
        idx = hw.u16(node.data, 8)
        if idx >= len(shapes):
            break
        ps = shapes[idx]
        if ps.get('heading') or any(ps.get('margins', (0,) * 5)) or ps.get('prop', 0) & ((1 << 17) | (1 << 18) | (1 << 19)):
            break
        y = _position(node)
        if y is None or y <= previous or y < low or y >= high:
            break
        blank_indices.append(node.index)
        previous = y
        next_node = None
    if len(blank_indices) < 2 or next_node is None:
        return ()
    next_y = _position(next_node)
    if next_y is None or next_y <= previous or next_node.data[11]:
        return ()
    following = list(hw.paragraph_tokens(next_node))
    if not following or any(k != 'ctrl' or v.id != 'tbl ' for k,v,_ in following):
        return ()
    tables = [v for _, v, _ in following]
    offset = hw.flow_offset(tables[0])
    if (offset is None or sum(hw.flow_offset(v) is not None for v in tables) != 1
            or next_y + max(0, offset) < bottom - 100
            or hw.u32(tables[0].data,20) > page_height * .08
            or not any(c.tag == 0x4d and len(c.data) >= 8 and hw.u16(c.data,4) == 1
                       and hw.u16(c.data,6) == 1 for c in tables[0].children)):
        return ()
    return tuple(blank_indices)
