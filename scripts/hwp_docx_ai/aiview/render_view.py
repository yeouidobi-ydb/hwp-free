"""Rasterize the actual PDF and retain PDF text geometry in point coordinates."""
from pathlib import Path
from collections import Counter
import hashlib
import math
import time
import pymupdf
from PIL import Image, ImageDraw


def render(path, out, dpi):
    begin = time.perf_counter()
    (out / "pages").mkdir(exist_ok=True)
    pages = []
    with pymupdf.open(path) as pdf:
        cols = min(len(pdf), 6)
        width, height = 150, 218
        grid = Image.new("RGB", (cols * width, math.ceil(len(pdf) / cols) * height), "#dedede")
        draw = ImageDraw.Draw(grid)
        for i, page in enumerate(pdf):
            name = f"pages/page_{i + 1:03}.png"
            pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
            pix.save(out / name)
            thumb = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            thumb.thumbnail((width-8, height-22))
            xy = (i % cols * width, i // cols * height)
            grid.paste(thumb, (xy[0]+4, xy[1]+4)); draw.text((xy[0]+5, xy[1]+height-16), str(i+1), fill="black")
            lines = []
            # Flags omit binary images; keep explicit span font, size, color and line bbox.
            for block in page.get_text("dict", flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES)["blocks"]:
                for line in block.get("lines", []):
                    spans = [{"text": s["text"], "font": s["font"], "pt": round(s["size"],3),
                              "color": s["color"], "bbox": [round(x, 2) for x in s["bbox"]]}
                             for s in line["spans"]]
                    lines.append({"bbox":[round(x,2) for x in line["bbox"]], "spans":spans})
            pages.append({"page":i+1, "png":name, "size_pt": list(page.rect)[2:], "pixels":[pix.width,pix.height],
                          "png_sha256":hashlib.sha256((out/name).read_bytes()).hexdigest(),
                          "pdf_lines":lines, "raster_images":len(page.get_image_info()),
                          "vector_paths":len(page.get_drawings())})
        grid.save(out / "overview_grid.png", optimize=False)
    return pages, round(time.perf_counter()-begin, 3)

