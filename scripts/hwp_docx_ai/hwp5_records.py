"""Little-endian HWP 5 records. Offsets follow Hancom rev. 1.3."""
from __future__ import annotations

import bisect
import io
import re
import struct
import zlib
from collections import Counter, defaultdict, deque
from dataclasses import dataclass, field
from itertools import accumulate

import numpy as np
import olefile


def read(fmt, data, offset=0):
    return struct.unpack_from("<" + fmt, data, offset)


def u16(data, offset):
    return read("H", data, offset)[0]


def u32(data, offset):
    return read("I", data, offset)[0]


def bstr(data, offset):
    start = offset + 2
    end = start + u16(data, offset) * 2
    if end > len(data):
        raise ValueError("Truncated HWP UTF-16 string")
    return data[start:end].decode("utf-16le", "replace"), end


def fourcc(data):
    return data[:4][::-1].decode("latin1")


@dataclass(slots=True)
class Node:
    tag: int
    level: int
    data: bytes
    index: int
    children: list = field(default_factory=list)

    @property
    def id(self):
        return fourcc(self.data)

    def walk(self):
        yield self
        for child in self.children:
            yield from child.walk()


def records(data):
    offset = 0
    while offset < len(data):
        header = u32(data, offset)
        size = header >> 20
        offset += 4
        if size == 4095:
            size = u32(data, offset)
            offset += 4
        if offset + size > len(data):
            raise ValueError(f"Truncated HWP record at byte {offset}")
        yield header & 1023, (header >> 10) & 1023, data[offset:offset + size]
        offset += size


def tree(data):
    root = Node(-1, -1, b"", -1)
    stack = [root]
    index = 0
    for tag, level, payload in records(data):
        while stack[-1].level >= level:
            stack.pop()
        node = Node(tag, level, payload, index)
        stack[-1].children.append(node)
        stack.append(node)
        index += (8 if u32(data,index) >> 20 == 4095 else 4) + len(payload)
    return root


def paragraphs(node):
    out = []
    for n in node.children:
        if n.tag == 0x5d:
            break
        if n.tag == 0x42:
            out.append(n)
    return out


def memo_groups(root):
    """Collect trailing HWP 0x5D MEMO_LIST paragraphs keyed by memo index."""
    groups = {}
    for parent in root.walk():
        if not any(c.tag == 0x5d for c in parent.children):
            continue
        active = None
        for child in parent.children:
            if child.tag == 0x5d and len(child.data) >= 4:
                active = u32(child.data, 0)
                groups.setdefault(active, [])
            elif child.tag == 0x42 and active is not None:
                groups[active].append(child)
    return groups


def form_control_text(node):
    """Extract printable CheckBox / RadioButton symbol and caption from a 0x47 'form' control."""
    obj = next((c for c in node.children if c.tag == 0x5b and len(c.data) > 12), None)
    if obj is None:
        return ""
    kind = obj.id
    props = obj.data[12:].decode("utf-16le", "replace")
    if "Printable:bool:0" in props:
        return ""
    val_match = re.search(r"Value:int:(-?\d+)", props)
    checked = bool(val_match and int(val_match[1]) != 0)
    caption = ""
    cap_match = re.search(r"Caption:wstring:(\d+):", props)
    if cap_match:
        length = int(cap_match[1])
        start = cap_match.end()
        caption = props[start:start + length].strip()
    if kind == "+cbt":
        mark = "☑" if checked else "☐"
        return mark + (" " + caption if caption else "")
    if kind == "+rbt":
        mark = "◉" if checked else "○"
        return mark + (" " + caption if caption else "")
    return caption


def paragraph_mark_shape(node):
    """Return the character shape covering the stored paragraph terminator."""
    raw = next((c.data for c in node.children if c.tag == 0x43), b"")
    shapes = next((c.data for c in node.children if c.tag == 0x44), b"")
    if len(raw) < 2 or len(raw) % 2 or raw[-2:] != b"\r\0" or len(shapes) % 8:
        return None
    position = len(raw) // 2 - 1
    applicable = [(pos, cs) for pos, cs in struct.iter_unpack("<II", shapes) if pos <= position]
    return max(applicable, key=lambda pair: pair[0])[1] if applicable else None


def paragraph_tokens(node):
    """Match embedded control markers by FourCC; character offsets count UTF-16 units."""
    raw = b""
    shapes = [(0, 0)]
    controls = defaultdict(deque)
    for child in node.children:
        if child.tag == 0x43:
            raw = child.data
        elif child.tag == 0x44:
            shapes = list(struct.iter_unpack("<II", child.data)) or shapes
        elif child.tag == 0x47:
            controls[child.id].append(child)
    positions = [i for i, _ in shapes]
    i = 0
    units = len(raw) // 2
    while i < units:
        j = max(0, bisect.bisect_right(positions, i) - 1)
        cs = shapes[j][1]
        code = u16(raw, i * 2)
        if code >= 32:
            end = min(positions[j + 1] if j + 1 < len(shapes) else units, units)
            k = i + 1
            while k < end and u16(raw, k * 2) >= 32:
                k += 1
            yield "text", raw[2*i:2*k].decode("utf-16le", "replace"), cs
            i = k
        elif code in (1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23):
            key = fourcc(raw[2*i+2:2*i+6])
            if controls[key]:
                yield "ctrl", controls[key].popleft(), cs
            i += 8
        elif code in (4, 5, 6, 7, 8, 9, 19, 20):
            if code == 9:
                yield "tab", u32(raw,2*i+2), cs
            if code == 4:
                yield "field_end", None, cs
            i += 8
        else:
            if code in (10, 24, 30, 31):
                yield ("break", None, cs) if code == 10 else ("text", {24:"-",30:"\u00a0",31:" "}[code], cs)
            i += 1
    for remaining in controls.values():
        for child in remaining:
            yield "unanchored", child, shapes[-1][1]


def fill_blocks(d, pos, mask):
    result = {"mask":mask}
    if mask & 1:
        bg, fg, pattern = read("III", d, pos)
        result.update(background=bg, foreground=fg, pattern=pattern)
        pos += 12
    if mask & 4:
        kind, angle, x, y, step, n = read("B5I", d, pos)
        pos += 21
        if n > (len(d) - pos) // 4:
            raise ValueError("Truncated gradient stops")
        positions = read(f"{n}i", d, pos) if n > 2 else ()
        pos += len(positions) * 4
        colors = read(f"{n}I", d, pos)
        pos += n * 4
        result["gradient"] = dict(type=kind, angle=angle, x=x, y=y, step=step, positions=positions, colors=colors)
    if mask & 2:
        result["image"] = read("BbbBH", d, pos)
        pos += 6
    if len(d) >= pos + 4:
        size = u32(d, pos)
        pos += 4
        if size > len(d) - pos:
            raise ValueError("Truncated border fill extra data")
        result["extra"] = d[pos:pos+size]
        pos += size
    result["tail"] = d[pos:]
    return result


def border_fill(d):
    prop = u16(d, 0)
    return dict(prop=prop, slash=(prop >> 2)&7, backslash=(prop >> 5)&7, center=bool(prop & 8192),
                lines=[read("BBI", d, i) for i in (2,8,14,20,26)], **fill_blocks(d, 36, u32(d, 32)))


def char_shape(d):
    return dict(face=read("7H",d), ratio=read("7B",d,14), spacing=read("7b",d,21),
                rel=read("7B",d,28), offset=read("7b",d,35), size=read("i",d,42)[0],
                prop=u32(d,46), color=u32(d,52), underline=u32(d,56), shade=u32(d,60),
                shadow=u32(d,64), shadow_offset=read("2b",d,50),
                border=u16(d,68) if len(d)>=70 else 0, strike=u32(d,70) if len(d)>=74 else 0)


def para_shape(d):
    prop = u32(d,0)
    ls = read("i",d,24)[0]
    level = u32(d,54) if len(d)>=58 else 99
    return dict(prop=prop, prop2=u32(d,42) if len(d)>=46 else 0, align=(prop >> 2)&7, heading=(prop >> 23)&3, level=level if level<10 else (prop>>25)&7,
                margins=read("5i",d,4), tab=u16(d,28), num=u16(d,30), border=u16(d,32),
                distances=read("4h",d,34), line_type=u32(d,46)&31 if len(d)>=54 else prop&3,
                line=u32(d,50) if len(d)>=54 else ls)


def head(d, i):
    prop, width, space, cs = read("IhhI",d,i)
    return dict(prop=prop, fmt=(prop>>5)&31, width=width, space=space, cs=cs)


def numbering(d):
    levels, i = [], 0
    def level():
        nonlocal i
        lvl = head(d,i)
        lvl["template"], i = bstr(d,i+12)
        levels.append(lvl)
    for _ in range(7):
        level()
    start = u16(d,i)
    i += 2
    starts = [start]*7
    if i+28 <= len(d):
        starts = list(read("7I",d,i))
        i += 28
    if i+42 <= len(d):
        for _ in range(3):
            level()
        starts += list(read("3I",d,i)) if i+12 <= len(d) else [start]*3
    for lvl, start_at in zip(levels, starts):
        lvl["start"] = start_at or start or 1
    return levels


def bullet(d):
    return dict(**head(d,0), glyph=chr(u16(d,12)), image_flag=u32(d,14) if len(d)>=18 else 0,
                image=read("bbBH",d,18) if len(d)>=23 else None, check=chr(u16(d,23)) if len(d)>=25 else "")


def style(d):
    name, pos = bstr(d,0)
    english, pos = bstr(d,pos)
    kind, nxt, lang, para, char = read("BBhHH",d,pos)
    return dict(name=name,en=english,kind=kind&7,next=nxt,lang=lang,para=para,char=char)


class DocInfo:
    def __init__(self, data):
        raw = defaultdict(list)
        for tag, _, payload in records(data):
            raw[tag].append(payload)
        props = read("7H",raw[16][0])
        self.properties = dict(zip(("sections","page","footnote","endnote","picture","table","equation"),props))
        self.ids = [x[0] for x in struct.iter_unpack("<i",raw[17][0])]
        names = [bstr(d,1)[0] for d in raw[19]]
        edges = list(accumulate(self.ids[1:8], initial=0))
        self.fonts = [names[a:b] for a,b in zip(edges,edges[1:])]
        self.bin_data = {}
        for idx, d in enumerate(raw[18],1):
            flags = u16(d,0)
            typ = flags & 15
            entry = dict(type=typ, flags=flags, compression=(flags>>4)&3)
            if typ in (1,2):
                entry.update(id=u16(d,2),ext=bstr(d,4)[0] if typ==1 else "ole")
            elif typ==0:
                entry["absolute"], i = bstr(d,2)
                entry["relative"] = bstr(d,i)[0]
            self.bin_data[idx] = entry
        self.borders = [None]+[border_fill(d) for d in raw[20]]
        self.chars = [char_shape(d) for d in raw[21]]
        self.tabs = [dict(flags=u32(d,0),stops=[read("iBBH",d,8+8*i) for i in range(u32(d,4))]) for d in raw[22]]
        self.nums = [None]+[numbering(d) for d in raw[23]]
        self.bullets = [None]+[bullet(d) for d in raw[24]]
        self.paras = [para_shape(d) for d in raw[25]]
        self.styles = [style(d) for d in raw[26]]


if __package__:
    from .resource_guard import checkpoint
else:
    from resource_guard import checkpoint


class HwpFile:
    def __init__(self, path):
        self.ole = olefile.OleFileIO(str(path))
        try:
            header = self.ole.openstream("FileHeader").read()
            if not header.startswith(b"HWP Document File"):
                raise ValueError("Invalid HWP 5 file signature")
            self.version = ".".join(map(str,header[32:36][::-1]))
            flags = u32(header,36)
            self.flags = flags
            if flags & (2 | 4 | 16 | 256 | 1024):
                raise ValueError("Encrypted or distribution-protected HWP")
            self.compressed = bool(flags & 1)
            self.paths = {"/".join(p).lower(): p for p in self.ole.listdir()}
            self.sections = sorted((p for p in self.paths if re.fullmatch(r"bodytext/section\d+",p)),
                                   key=lambda p:int(p[16:]))
            if not self.sections:
                raise ValueError("HWP has no BodyText sections")
            self.info = DocInfo(self.stream("docinfo"))
        except BaseException:
            self.ole.close()
            raise

    def stream(self, name, compressed=None):
        checkpoint()
        raw = self.ole.openstream(self.paths[name]).read()
        if compressed if compressed is not None else self.compressed:
            return zlib.decompress(raw, -15)
        return raw

    def binary(self, idx):
        entry = self.info.bin_data.get(idx, {})
        if "id" not in entry:
            return None, ""
        name = "bindata/bin%04x" % entry["id"]
        key = name + "." + entry["ext"].lower()
        if key not in self.paths:
            key = next((k for k in self.paths if k==name or k.startswith(name+".")),None)
        if key is None:
            return None, entry["ext"]
        mode = entry["compression"]
        return self.stream(key, self.compressed if mode==0 else mode==1), entry["ext"].lower()


def solve_widths(cells, count):
    """Solve edge[end] - edge[start] = source width; verify all simultaneous constraints."""
    frequency = Counter((c["col"],c["col"]+c["cs"],c["w"]) for c in cells if c["w"]>0)
    constraints = sorted(frequency)
    # HWP permits row-specific cell widths. Identify conflicting cycles before
    # least squares so a single atypical full-width row cannot deform all other rows.
    parents=list(range(count+1))
    delta=[0]*(count+1)
    def find(i):
        if parents[i]!=i:
            root,dist=find(parents[i])
            delta[i]+=dist
            parents[i]=root
        return parents[i],delta[i]
    consistent=[]
    for a,b,w in sorted(constraints,key=lambda x:(-frequency[x],x[1]-x[0],x)):
        ra,da=find(a)
        rb,db=find(b)
        if ra!=rb:
            parents[rb]=ra
            delta[rb]=w+da-db
        elif abs(db-da-w)>1:
            continue
        consistent.append((a,b,w))
    graph = defaultdict(list)
    for lo, hi, w in consistent:
        graph[lo].append((hi,w))
        graph[hi].append((lo,-w))
    edge = {0:0}
    queue = deque([0])
    while queue:
        i = queue.popleft()
        for j, delta in graph[i]:
            if j not in edge:
                edge[j] = edge[i]+delta
                queue.append(j)
    if len(edge)==count+1:
        widths = np.diff([edge[i] for i in range(count+1)])
        if np.all(widths>0):
            residual=max((abs(edge[b]-edge[a]-w) for a,b,w in constraints),default=0)
            if 1<residual<=5:
                # Integer difference constraints bound rounding discrepancies on both sides.
                for tolerance in range(1,residual):
                    edges=[(i+1,i,-1) for i in range(count)]
                    for a,b,w in constraints:
                        edges.extend(((a,b,w+tolerance),(b,a,-w+tolerance)))
                    x=[0]*(count+1)
                    for _ in range(count+1):
                        changed=False
                        for a,b,limit in edges:
                            if x[b]>x[a]+limit:
                                x[b]=x[a]+limit
                                changed=True
                        if not changed:
                            return np.diff(x).tolist(),tolerance
            return widths.tolist(),residual
    A = np.zeros((len(consistent),count))
    b = np.array([w for _,_,w in consistent],dtype=float)
    for row,(lo,hi,_) in enumerate(consistent):
        A[row,lo:hi] = 1
    widths = np.linalg.lstsq(A,b,rcond=None)[0]
    if np.any(widths<1):
        # Convex box-constrained least squares via cyclic coordinate minimization.
        widths = np.maximum(widths,1.)
        error = b-A@widths
        for _ in range(10000):
            change = 0.
            for j, col in enumerate(A.T):
                delta = max(1-widths[j], float(col @ error)/max(1.,float(col@col)))
                widths[j] += delta
                error -= col*delta
                change = max(change,abs(delta))
            if change < 1e-7:
                break
    edges = np.rint(np.cumsum(np.r_[0.,widths])).astype(int)
    residual = max((abs(int(edges[z]-edges[a])-w) for a,z,w in constraints),default=0)
    return np.diff(edges).tolist(), residual
def flow_offset(control):
    """Top-and-bottom table offset in the paragraph's own coordinates."""
    if len(control.data) >= 24:
        flags = u32(control.data, 4)
        if not flags & 1 and (flags >> 21) & 7 == 1 and (flags >> 3) & 3 == 2 and not (flags >> 5) & 7:
            y, x = read("2i", control.data, 8)
            hrel, align = (flags >> 8) & 3, (flags >> 10) & 7
            # A flow table cannot retain a paper/page origin, mirrored
            # alignment or negative indent. Keep ordinary zero-offset flow.
            if not (x or y or align) or (hrel >= 2 and align <= 2 and x >= 0):
                return y
    return None


def layout_tokens(node, numbered, *, body=False):
    """A floating object belongs to its completed host, up to the next inline block or section."""
    tokens=list(paragraph_tokens(node))
    if not numbered and not any(k=="text" and v.strip() for k,v,_ in tokens):
        # A paragraph-relative box may be stored before its inline heading.
        # Only compare offsets in the same coordinate space, never crossing
        # text, fields, other objects, unanchored controls or story boundaries.
        if body and len(tokens)>1 and all(
                k=="ctrl" and v.id=="tbl " and len(v.data)>=24 and (u32(v.data,4)&1 or flow_offset(v) is not None)
                for k,v,_ in tokens):
            inline_height=sum(u32(v.data,20) for _,v,_ in tokens if u32(v.data,4)&1)
            if all(u32(v.data,4)&1 or flow_offset(v)>=inline_height for _,v,_ in tokens):
                tokens.sort(key=lambda token: max(0,flow_offset(token[1]) or 0))
        yield from tokens
        return
    pending=[]
    for token in tokens:
        kind, value, _=token
        if kind in ("ctrl","unanchored"):
            if value.id in ("tbl ","gso ") and not u32(value.data,4)&1:
                pending.append(token)
                continue
            if value.id in ("tbl ","gso ","nwno","pgnp"):
                yield from pending
                pending.clear()
        yield token
    yield from pending


