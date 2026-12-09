"""Read an inert OLE presentation without activating its embedded object."""
import io
import struct
import olefile
from PIL import Image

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
                    return blob,kind
            except (OSError,ValueError,SyntaxError,struct.error) as exc:
                failures.append(str(exc))
    raise ValueError("No readable OLE presentation. "+" ".join(failures))
