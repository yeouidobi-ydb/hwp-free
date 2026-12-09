"""Extract static OLE presentations. Embedded applications are never launched."""
import io
import math
import struct
from functools import reduce
from operator import xor

import olefile
from PIL import Image, ImageDraw


def placeable(data, width):
    if data.startswith(bytes.fromhex("d7cdc69a")):
        return data
    x = y = 0
    start = struct.unpack_from("<H",data,2)[0]*2
    extent = None
    while start+6 <= len(data):
        words, func = struct.unpack_from("<IH",data,start)
        if words < 3 or start+2*words > len(data):
            break
        if func in (0x20b,0x20c) and words >= 5:
            v,u = struct.unpack_from("<hh",data,start+6)
            if func==0x20b:
                x,y = u,v
            elif u and v:
                extent = (u,v)
                break
        start += 2*words
    if extent is None:
        raise ValueError("WMF presentation has no window extent")
    u,v = extent
    left,right = sorted((x,x+u))
    top,bottom = sorted((y,y+v))
    inch = max(1,min(65535,round(abs(u)*7200/max(1,width))))
    payload = struct.pack("<IH4hHI",0x9ac6cdd7,0,left,top,right,bottom,inch,0)
    return payload+struct.pack("<H",reduce(xor,struct.unpack("<10H",payload)))+data


def image_stream(data, ext, width=7200):
    kind = ext.lower().strip(".")
    if kind in ("png","jpg","jpeg","bmp","gif","tif","tiff"):
        return io.BytesIO(data)
    if kind=="wmf":
        data = placeable(data,width)
    with Image.open(io.BytesIO(data)) as img:
        if kind in ("wmf","emf"):
            # Render at target size, including EMFs whose native pixel extent is tiny.
            x,y=img.size
            max_side = 6000
            target = min(max_side, max(32,width*300/7200), max_side*x/max(1,y))
            dpi = img.info.get("dpi",72)
            dx,dy = dpi if isinstance(dpi,tuple) else (dpi,dpi)
            img.load(dpi=(dx*target/max(1,x),dy*target/max(1,x)))
        out = io.BytesIO()
        img.convert("RGBA").save(out,format="PNG")
        out.seek(0)
        return out


def presentation_bytes(raw):
    """Identify a presentation at its structured payload start, never embedded executables."""
    for off in (0,4):
        if raw[off:off+4]==b"\x01\0\0\0" and raw[off+40:off+44]==b" EMF":
            size=struct.unpack_from("<I",raw,off+48)[0]
            if 88<=size<=len(raw)-off:
                return raw[off:off+size],"emf"
    # ClipboardFormat, target device (its size includes the size word), aspect,
    # lindex, advf, reserved, width, height, size, followed by presentation data.
    payload = raw
    if raw[:4]==b"\xff"*4 and len(raw)>=40:
        td = struct.unpack_from("<I",raw,8)[0]
        pos = 8+td+24
        if td<4 or pos+4>len(raw):
            return None
        size=struct.unpack_from("<I",raw,pos)[0]
        if size>len(raw)-pos-4:
            return None
        payload=raw[pos+4:pos+4+size]
    if payload.startswith(b"\x89PNG\r\n\x1a\n"):
        return payload,"png"
    if payload[40:44]==b" EMF":
        return payload,"emf"
    for off in (0,8,16):
        if payload[off:off+4] in (b"\x01\x00\x09\x00",b"\x02\x00\x09\x00",bytes.fromhex("d7cdc69a")):
            return payload[off:],"wmf"
    if payload.startswith(b"BM"):
        return payload,"bmp"
    if len(payload)>=40 and int.from_bytes(payload[:4],"little") in (40,52,56,108,124):
        with Image.open(io.BytesIO(payload)) as dib:
            out=io.BytesIO()
            dib.save(out,"PNG")
            return out.getvalue(),"png"
    return None


def extract_preview(data,width):
    if data is None:
        raise ValueError("OLE object has no storage")
    magic=olefile.MAGIC
    off=0 if data.startswith(magic) else 4 if data[4:12]==magic else -1
    if off<0:
        raise ValueError("OLE object has no compound presentation storage")
    failures=[]
    with olefile.OleFileIO(io.BytesIO(data[off:])) as container:
        paths=[p for p in container.listdir() if p[-1].lower()=="contents" or p[-1].lstrip("\x02").lower().startswith("olepres")]
        for path in sorted(paths,key=lambda p:p[-1].lower()!="contents"):
            try:
                result=presentation_bytes(container.openstream(path).read())
                if result:
                    blob,kind=result
                    return image_stream(blob,kind,width),"/".join(path),kind
            except (OSError,ValueError,SyntaxError,struct.error) as exc:
                failures.append(str(exc))
    # The storage is valid but older producers can omit the static presentation.
    # Use an identifiable, deterministic frame; the application itself stays closed.
    image=Image.new("RGB",(360,90),"white")
    draw=ImageDraw.Draw(image)
    draw.rectangle((0,0,359,89),outline="#737373",width=2)
    draw.text((180,45),"OLE preview unavailable",anchor="mm",fill="#444444",font_size=20)
    out=io.BytesIO()
    image.save(out,format="PNG")
    out.seek(0)
    return out,"; ".join(failures) or "No OlePres/CONTENTS preview","placeholder"
