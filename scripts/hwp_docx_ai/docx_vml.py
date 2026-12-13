"""Rasterize the simple VML drawings emitted by the HWP 5.x converter."""
from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal
from io import BytesIO
import math
import re
import warnings

from PIL import Image, ImageColor, ImageDraw

if __package__:
    from .resource_guard import checkpoint
else:
    from resource_guard import checkpoint


V = "urn:schemas-microsoft-com:vml"
_OFFICE = "{urn:schemas-microsoft-com:office:office}"
_WORD_INLINE = {
    "mso-width-percent": "0", "mso-height-percent": "0",
    "mso-left-percent": "-10001", "mso-top-percent": "-10001",
    "mso-position-horizontal": "absolute", "mso-position-horizontal-relative": "char",
    "mso-position-vertical": "absolute", "mso-position-vertical-relative": "line",
}
DRAWING_TAGS = {f"{{{V}}}{name}" for name in ("group", "shape", "line", "rect", "oval")}
_IMAGE = f"{{{V}}}imagedata"
_IMAGE_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_TEXTBOX = f"{{{V}}}textbox"
_NUMBER = r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)"
_UNITS = {"pt": 12700, "px": 9525, "in": 914400, "cm": 360000, "mm": 36000, "pc": 152400}
_MAX_DIMENSION = (2 ** 31 - 1) / 100  # HWPX signed display size in centipoints.
_MAX_WORK_PIXELS = 8_000_000
_MAX_SOURCE_PIXELS = 16_000_000


class UnsupportedVML(ValueError):
    """The drawing exceeds the subset or render limits of this fallback."""


def vml_style(node):
    return {key.strip().lower(): value.strip() for key, _, value in
            (declaration.partition(":") for declaration in node.get("style", "").split(";")) if key.strip()}


def vml_size(value):
    match = re.fullmatch(fr"\s*({_NUMBER})\s*(pt|px|in|cm|mm|pc)\s*", value or "", re.I)
    if not match or len(match[1]) > 64:
        return None
    emu = int(Decimal(match[1]) * _UNITS[match[2].lower()])
    return emu if abs(emu) < 127 * (2 ** 31) else None


def _numbers(value):
    if len(value) > 16384:
        raise UnsupportedVML("coordinate list exceeds render limits")
    parts = re.split(r"[,\s]+", value.strip())
    if any(len(part) > 32 or not re.fullmatch(_NUMBER, part) for part in parts):
        raise UnsupportedVML("unsupported coordinate")
    result = [float(part) for part in parts]
    if any(abs(number) > 1e8 for number in result):
        raise UnsupportedVML("coordinate exceeds render limits")
    return result


def _pair(value, *, physical=False):
    points = _points(value, physical=physical)
    if len(points) != 1:
        raise UnsupportedVML("expected a single coordinate pair")
    return points[0]


def _number(value):
    numbers = _numbers(value)
    if len(numbers) != 1:
        raise UnsupportedVML("expected a single coordinate")
    return numbers[0]


def _points(value, *, physical=False):
    if physical:
        if len(value) > 256:
            raise UnsupportedVML("line endpoint exceeds render limits")
        lengths = re.split(r"[,\s]+", value.strip())
        coordinates = [0 if length == "0" else vml_size(length) for length in lengths]
        if None in coordinates:
            raise UnsupportedVML("unsupported line endpoint")
        numbers = [coordinate / 12700 for coordinate in coordinates]
    else:
        numbers = _numbers(value)
    if len(numbers) % 2:
        raise UnsupportedVML("incomplete coordinate pair")
    return list(zip(numbers[::2], numbers[1::2]))


@dataclass(frozen=True)
class _Plane:
    left: float
    top: float
    scale_x: float
    scale_y: float

    def point(self, x, y):
        xx, yy = self.left + x * self.scale_x, self.top + y * self.scale_y
        if not (abs(xx) <= _MAX_DIMENSION and abs(yy) <= _MAX_DIMENSION):
            raise UnsupportedVML("transformed coordinate exceeds render limits")
        return xx, yy


def _plane(node, box):
    ox, oy = _pair(node.get("coordorigin", "0,0"))
    cw, ch = _pair(node.get("coordsize", "1000,1000"))
    if min(cw, ch) <= 0:
        raise UnsupportedVML("invalid coordinate plane")
    left, top, right, bottom = box
    sx, sy = (right - left) / cw, (bottom - top) / ch
    return _Plane(left - ox * sx, top - oy * sy, sx, sy)


def _bounds(points):
    xs, ys = zip(*points)
    return min(xs), min(ys), max(xs), max(ys)


def _box(style, parent):
    if parent is None:
        width, height = (vml_size(style.get(key)) for key in ("width", "height"))
        if not width or not height or min(width, height) < 0:
            raise UnsupportedVML("missing physical width or height")
        return 0, 0, width / 12700, height / 12700
    left, top, width, height = (_number(style.get(key, "0")) for key in ("left", "top", "width", "height"))
    if min(width, height) <= 0:
        raise UnsupportedVML("invalid group child dimensions")
    return (*parent.point(left, top), *parent.point(left + width, top + height))


def _cubic(start, points):
    for index in range(1, 33):
        t = index / 32
        a = 1 - t
        weights = a ** 3, 3 * a * a * t, 3 * a * t * t, t ** 3
        yield tuple(sum(w * v for w, v in zip(weights, axis)) for axis in zip(start, *points))


def _paths(value, plane):
    if len(value) > 16384:
        raise UnsupportedVML("path exceeds render limits")
    # The supported commands are single letters. VML allows adjacent close and
    # end commands, so "xe" is equivalent to "x e".
    chunks = re.split(r"([A-Za-z])", value.strip())
    if len(chunks) < 3 or chunks[0] or len(chunks) > 1025:
        raise UnsupportedVML("invalid path commands")
    result, current, closed, ended = [], [], False, False
    point_count = 0
    for command, payload in zip(chunks[1::2], chunks[2::2]):
        checkpoint()
        # Word writes e.g. m,l21812,e for m0,0l21812,0e. Only explicit
        # comma slots can omit zero. Missing pairs still fail below.
        if command in ("m", "l") and "," in payload:
            payload = ",".join(part if part.strip() else "0" for part in payload.split(","))
        points = [plane.point(*point) for point in _points(payload)] if payload.strip() else []
        point_count += (len(points) // 3) * 32 if command == "c" else len(points)
        if point_count > 4096:
            raise UnsupportedVML("expanded path exceeds render limits")
        if command == "m" and len(points) == 1 and not ended:
            if current:
                result.append((current, closed))
            current, closed = points, False
        elif command == "l" and current and points and not closed and not ended:
            current.extend(points)
        elif command == "c" and current and points and len(points) % 3 == 0 and not closed and not ended:
            for i in range(0, len(points), 3):
                current.extend(_cubic(current[-1], points[i:i + 3]))
        elif command == "x" and current and not points and not closed and not ended:
            closed = True
        elif command == "e" and current and not points and not ended:
            ended = True
        else:
            raise UnsupportedVML(f"unsupported path command {command[:16]}")
    if not ended:
        raise UnsupportedVML("unterminated path")
    result.append((current, closed))
    if any(len(points) < 2 for points, _ in result):
        raise UnsupportedVML("path has fewer than two points")
    return result


def _on(node, attribute, default=True):
    value = node.get(attribute)
    if value is None:
        return default
    if value.lower() in ("t", "true", "1"):
        return True
    if value.lower() in ("f", "false", "0"):
        return False
    raise UnsupportedVML(f"invalid {attribute} flag")


def _color(value):
    if not re.fullmatch(r"#[0-9a-fA-F]{3}(?:[0-9a-fA-F]{3})?|[a-zA-Z]{1,24}", value):
        raise UnsupportedVML("unsupported paint color")
    try:
        return ImageColor.getrgb(value)
    except ValueError as exc:
        raise UnsupportedVML("unsupported paint color") from exc


@dataclass(frozen=True)
class _Mark:
    kind: str
    bounds: tuple
    paths: list
    fill: tuple | None
    stroke: tuple | None
    weight: float
    image: object | None


def _shape(node, parent, read_image):
    kind = node.tag.rsplit("}", 1)[-1]
    if len(node.get("style", "")) > 4096:
        raise UnsupportedVML("drawing style exceeds render limits")
    style = vml_style(node)
    placement = {"width", "height"} if parent is None else {"width", "height", "position", "left", "top"}
    attributes = {"id", "style", "coordsize", "coordorigin"}
    children = {_TEXTBOX, _IMAGE}
    if kind == "shape" and parent is None and node.get("path"):
        # Word adds default placement, an internal shape ID and connection
        # points when resaving inline paths. None of these paints the shape.
        placement.update(key for key, value in _WORD_INLINE.items() if style.get(key) == value)
        attributes.add(_OFFICE + "spid")
        if node.get("alt") == "":
            attributes.add("alt")
        path_metadata = node.findall(f"{{{V}}}path")
        if len(path_metadata) == 1:
            meta = path_metadata[0]
            if (not len(meta) and not (meta.text or "").strip()
                    and meta.get(_OFFICE + "connecttype") == "custom"
                    and set(meta.attrib) == {_OFFICE + key for key in ("connecttype", "connectlocs", "connectangles")}):
                children.add(meta.tag)
    if style.keys() - placement or style.get("position", "absolute") != "absolute":
        raise UnsupportedVML("unsupported positioning or transform")
    if kind == "group":
        if node.attrib.keys() - attributes or not len(node):
            raise UnsupportedVML("unsupported group properties")
        box = _box(style, parent)
        return box, _plane(node, box)
    if node.attrib.keys() - (attributes | {"path", "from", "to", "fillcolor", "filled", "strokecolor", "stroked", "strokeweight"}):
        raise UnsupportedVML("unsupported drawing properties")
    if any(child.tag not in children for child in node):
        raise UnsupportedVML("unsupported drawing effect or child")
    images = node.findall(_IMAGE)
    if images and (len(images) != 1 or kind != "rect" or parent is None):
        raise UnsupportedVML("unsupported drawing image placement")
    if images:
        crop = ("cropleft", "cropright", "croptop", "cropbottom")
        if images[0].attrib.keys() - {*crop, _IMAGE_REL}:
            raise UnsupportedVML("unsupported group image effect or link")
        if any(images[0].get(key) not in (None, "", "0", "0f", "0%") for key in crop):
            raise UnsupportedVML("cropped group image")
    paths = []
    if kind == "line":
        start, end = (_pair(node.get(key, ""), physical=parent is None) for key in ("from", "to"))
        if parent is not None:
            start, end = parent.point(*start), parent.point(*end)
        paths = [([start, end], False)]
        box = _bounds([start, end])
    else:
        box = _box(style, parent)
    if kind == "shape":
        paths = _paths(node.get("path", ""), _plane(node, box))
    stroke = _color(node.get("strokecolor", "black")) if _on(node, "stroked") else None
    fill = _color(node.get("fillcolor", "white")) if kind != "line" and _on(node, "filled") else None
    if fill and len(paths) > 1:
        raise UnsupportedVML("filled compound path")
    weight = vml_size(node.get("strokeweight", "1pt")) if stroke else 0
    if weight is None or weight < 0:
        raise UnsupportedVML("invalid stroke weight")
    bounds = _bounds([point for points, _ in paths for point in points]) if paths else box
    image = read_image(images[0]) if images else None
    return box, _Mark(kind, bounds, paths, fill, stroke, weight / 12700, image)


def _collect(node, parent, read_image, marks, depth=0):
    checkpoint()
    if node.tag not in DRAWING_TAGS or depth > 16 or len(marks) >= 256:
        raise UnsupportedVML("unsupported group child or oversized group")
    box, result = _shape(node, parent, read_image)
    if isinstance(result, _Plane):
        for child in node:
            _collect(child, result, read_image, marks, depth + 1)
    else:
        marks.append(result)
    return box


def _paint(canvas, mark, pixel, scale):
    left, top, right, bottom = mark.bounds
    x1, y1 = pixel(left, top)
    x2, y2 = pixel(right, bottom)
    stroke_width = max(1, round(scale * mark.weight))
    if mark.image is not None:
        with warnings.catch_warnings():
            warnings.simplefilter("error", Image.DecompressionBombWarning)
            source = Image.open(BytesIO(mark.image), formats=["PNG", "JPEG", "BMP", "GIF", "TIFF", "WEBP"])
        with source:
            if source.width * source.height > _MAX_SOURCE_PIXELS or getattr(source, "n_frames", 1) != 1:
                raise UnsupportedVML("oversized or animated group image")
            with source.convert("RGBA") as rgba:
                with rgba.resize((max(1, x2 - x1), max(1, y2 - y1)), Image.Resampling.LANCZOS) as resized:
                    canvas.alpha_composite(resized, (x1, y1))
    draw = ImageDraw.Draw(canvas)
    if mark.paths:
        for path, closed in mark.paths:
            points = [pixel(*point) for point in path]
            if mark.fill is not None:
                draw.polygon(points, fill=mark.fill)
            if mark.stroke is not None:
                if closed:
                    points.append(points[0])
                draw.line(points, fill=mark.stroke, width=stroke_width, joint="curve")
    else:
        primitive = draw.ellipse if mark.kind == "oval" else draw.rectangle
        if mark.fill is not None and mark.image is None:
            primitive((x1, y1, x2, y2), fill=mark.fill)
        if mark.stroke is not None:
            # Pillow places shape outlines inside the supplied bounds.
            inset = stroke_width // 2
            primitive((x1 - inset, y1 - inset, x2 + inset, y2 + inset), outline=mark.stroke, width=stroke_width)


def render_vml(node, read_image):
    """Return a transparent PNG and its display size for an inline VML drawing.

    Reserve the original group viewport and expand it when drawing coordinates
    extend outside it. The conversion keeps those strokes visible and leaves
    textbox contents for the DOCX reader to recover independently.
    """
    marks = []
    nominal = _collect(node, None, read_image, marks)
    left, top, right, bottom = nominal
    for mark in marks:
        if mark.fill is None and mark.stroke is None and mark.image is None:
            continue
        x1, y1, x2, y2 = mark.bounds
        pad = mark.weight / 2
        left, top = min(left, x1 - pad), min(top, y1 - pad)
        right, bottom = max(right, x2 + pad), max(bottom, y2 + pad)
    width, height = right - left, bottom - top
    if not (0 < width <= _MAX_DIMENSION and 0 < height <= _MAX_DIMENSION):
        raise UnsupportedVML("drawing dimensions exceed render limits")
    # Leave an extra working pixel on each side for inclusive drawing endpoints.
    scale = min(6, 8189 / max(width, height), math.sqrt((_MAX_WORK_PIXELS - 49152) / (width * height)))
    work_width, work_height = scale * width, scale * height
    work_size = math.ceil(work_width) + 2, math.ceil(work_height) + 2

    def pixel(x, y):
        # Pixel indices address cells centered at index + 0.5. Rounding the
        # coordinate upward can push a subpixel stroke outside its viewport.
        return math.floor((x - left) * scale) + 1, math.floor((y - top) * scale) + 1
    try:
        with Image.new("RGBA", work_size) as canvas:
            for mark in marks:
                checkpoint()
                _paint(canvas, mark, pixel, scale)
            if not canvas.getbbox():
                raise UnsupportedVML("drawing has no visible geometry")
            size = math.ceil(work_width / 2), math.ceil(work_height / 2)
            # Resample the viewport with the extra pixels available to the
            # filter. Including them in the PNG would shrink the visible art
            # inside its physical display bounds, especially a thin line.
            viewport = (1, 1, 1 + max(1, work_width), 1 + max(1, work_height))
            with canvas.resize(size, Image.Resampling.LANCZOS, box=viewport) as raster, BytesIO() as output:
                raster.save(output, format="PNG")
                return (output.getvalue(), max(127, round(width * 12700)), max(127, round(height * 12700)),
                        nominal != (left, top, right, bottom))
    except (OSError, SyntaxError, Image.DecompressionBombError, Image.DecompressionBombWarning) as exc:
        raise UnsupportedVML("unreadable group image") from exc
