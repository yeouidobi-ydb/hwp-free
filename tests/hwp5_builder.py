"""Programmatic minimal HWP 5 compound files for tests (no binary fixtures)."""
import struct

SECTOR = 512
ENDOFCHAIN = 0xFFFFFFFE
FREESECT = 0xFFFFFFFF
NOSTREAM = 0xFFFFFFFF
MINIMUM_STREAM = 4096


def record(tag, payload, level=0):
    size = len(payload)
    if size >= 4095:
        return struct.pack("<II", tag | level << 10 | 4095 << 20, size) + payload
    return struct.pack("<I", tag | level << 10 | size << 20) + payload


def pad_stream(data):
    """Pad with an unknown record so the stream avoids the mini-stream path."""
    missing = MINIMUM_STREAM + 64 - len(data)
    if missing <= 0:
        return data
    return data + record(0x3FF, b"\0" * (missing - 4))


def _entry(name, kind, left=NOSTREAM, right=NOSTREAM, child=NOSTREAM, start=ENDOFCHAIN, size=0):
    raw = name.encode("utf-16le")
    raw = raw + b"\0" * (64 - len(raw))
    return (raw + struct.pack("<HBB", len(name) * 2 + 2 if name else 0, kind, 1)
            + struct.pack("<III", left, right, child) + b"\0" * 16 + struct.pack("<I", 0)
            + b"\0" * 16 + struct.pack("<IQ", start, size))


def compound_file(streams):
    """streams: {'FileHeader': bytes, 'DocInfo': bytes, 'BodyText/Section0': bytes}."""
    names = ["FileHeader", "DocInfo", "Section0"]
    payloads = [streams["FileHeader"], streams["DocInfo"], streams["BodyText/Section0"]]
    assert all(len(p) >= MINIMUM_STREAM for p in payloads)
    sectors, starts, fat = [], [], []
    def allocate(data):
        count = -(-len(data) // SECTOR)
        first = len(fat)
        starts.append(first)
        for i in range(count):
            fat.append(first + i + 1 if i < count - 1 else ENDOFCHAIN)
        sectors.append(data + b"\0" * (count * SECTOR - len(data)))
    # sector 0 = FAT, sectors 1-2 = directory (5 entries); streams follow
    fat.extend([0xFFFFFFFD, 2, ENDOFCHAIN])
    for data in payloads:
        allocate(data)
    assert len(fat) <= SECTOR // 4
    fat_sector = struct.pack("<128I", *(fat + [FREESECT] * (128 - len(fat))))
    directory = b"".join([
        _entry("Root Entry", 5, child=1),
        _entry("FileHeader", 2, right=2, start=starts[0], size=len(payloads[0])),
        _entry("DocInfo", 2, right=3, start=starts[1], size=len(payloads[1])),
        _entry("BodyText", 1, child=4),
        _entry("Section0", 2, start=starts[2], size=len(payloads[2])),
    ])
    directory += b"\0" * (2 * SECTOR - len(directory))
    header = (b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1" + b"\0" * 16
              + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + b"\0" * 6
              + struct.pack("<IIIIIIIII", 0, 1, 1, 0, MINIMUM_STREAM, ENDOFCHAIN, 0, ENDOFCHAIN, 0)
              + struct.pack("<109I", 0, *([FREESECT] * 108)))
    assert len(header) == SECTOR
    return header + fat_sector + directory + b"".join(sectors)


def file_header(flags=0):
    data = b"HWP Document File".ljust(32, b"\0") + bytes([0, 0, 5, 5]) + struct.pack("<I", flags)
    return data.ljust(MINIMUM_STREAM + 64, b"\0")


def bstr(text):
    return struct.pack("<H", len(text)) + text.encode("utf-16le")


def doc_info(bullets, para_shapes, bullet_glyph=0x2022):
    """para_shapes: list of (heading, num_reference). Returns uncompressed DocInfo bytes."""
    out = [record(0x10, struct.pack("<7H", 1, 1, 1, 1, 1, 1, 1) + b"\0" * 12)]
    ids = [0] + [1] * 7 + [1, 1, 0, 0, len(bullets) and 0 or 0, len(para_shapes), 1]
    ids[11:13] = [0, len(bullets)]
    out.append(record(0x11, struct.pack(f"<{len(ids)}i", *ids)))
    for _ in range(7):
        out.append(record(0x13, b"\0" + bstr("Test Font")))
    border = struct.pack("<H", 0) + struct.pack("<BBI", 1, 0, 0) * 5
    out.append(record(0x14, border.ljust(36, b"\0") + struct.pack("<I", 0)))
    char = (struct.pack("<7H", *[0] * 7) + bytes([100] * 7) + struct.pack("<7b", *[0] * 7)
            + bytes([100] * 7) + struct.pack("<7b", *[0] * 7) + struct.pack("<i", 1000)
            + struct.pack("<I", 0) + struct.pack("<2b", 0, 0)[:0])
    char = char.ljust(46, b"\0") + struct.pack("<I", 0) + b"\0\0" + b"\0" * 0
    char = char[:50].ljust(50, b"\0") + b"\0\0" + struct.pack("<IIII", 0, 0xFFFFFF, 0xFFFFFFFF, 0) + b"\0" * 16
    out.append(record(0x15, char.ljust(74, b"\0")))
    for glyph in bullets:
        data = struct.pack("<IhhI", 0, 0, 0, 0) + struct.pack("<H", glyph) + b"\0" * 12
        out.append(record(0x18, data))
    for heading, reference in para_shapes:
        data = bytearray(58)
        struct.pack_into("<I", data, 0, heading << 23)
        struct.pack_into("<H", data, 30, reference)
        struct.pack_into("<i", data, 24, 160)
        struct.pack_into("<I", data, 46, 0)
        struct.pack_into("<I", data, 50, 160)
        struct.pack_into("<I", data, 54, 0)
        out.append(record(0x19, bytes(data)))
    out.append(record(0x1A, bstr("Body") + bstr("Body") + struct.pack("<BBhHH", 0, 0, 1042, 0, 0)))
    return pad_stream(b"".join(out))


def paragraph(text, shape, y=0):
    chars = text + "\r"
    header = struct.pack("<IIHBBHHHI", len(chars), 0, shape, 0, 0, 1, 0, 1, 0)
    body = record(0x42, header)
    body += record(0x43, chars.encode("utf-16le"), 1)
    body += record(0x44, struct.pack("<II", 0, 0), 1)
    body += record(0x45, struct.pack("<9i", 0, y, 1000, 1000, 850, 600, 0, 40000, 0), 1)
    return body


def hwp5_file(path, paragraphs, bullets=(0x2022,), para_shapes=((0, 0), (3, 1), (3, 0))):
    """paragraphs: list of (text, para shape index)."""
    body = b"".join(paragraph(text, shape, 1600 * i) for i, (text, shape) in enumerate(paragraphs))
    streams = {"FileHeader": file_header(), "DocInfo": doc_info(list(bullets), list(para_shapes)),
               "BodyText/Section0": pad_stream(body)}
    with open(path, "wb") as handle:
        handle.write(compound_file(streams))
