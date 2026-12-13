"""Construct a standalone HWPX from the resolved DOCX intermediate form.

The destination is only exposed after a fresh strict package verification.
"""
from __future__ import annotations

import io
import os
from pathlib import Path
import xml.etree.ElementTree as ET

if __package__:
    from .docx_source import read_docx, image_orientation
    from .filesystem import same_path
    from .hwpx_package import HWPXPackage, minimal_section, publish_hwpx, qn
    from .hwpx_write_styles import StylePool, paragraph_run
    from .hwpx_write_tables import write_table
    from .verify_hwpx import verify_hwpx
else:
    from docx_source import read_docx, image_orientation
    from filesystem import same_path
    from hwpx_package import HWPXPackage, minimal_section, publish_hwpx, qn
    from hwpx_write_styles import StylePool, paragraph_run
    from hwpx_write_tables import write_table
    from verify_hwpx import verify_hwpx

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _w(name):
    return "{%s}%s" % (W, name)


def _child(parent, prefix, name, **attrs):
    return ET.SubElement(parent, qn(prefix, name), {k: str(v) for k, v in attrs.items()})


# docx_source rich_objects item kinds, written by _Writer._rich_item.
_RICH_KINDS = ('link_start', 'link_end', 'memo_start', 'memo_end', 'textbox', 'chart')


def _std_copy(element):
    """An ElementTree copy of an lxml element (hwpx_rt_formatting builds lxml)."""
    from lxml import etree as LET
    return ET.fromstring(LET.tostring(element, encoding='utf-8'))


def _attr(element, name, default=None):
    if element is None:
        return default
    return element.get(_w(name), element.get(name, default))


def _int(element, name, default=0):
    value = _attr(element, name)
    return int(value) if value is not None else default


def _round_div(value, divisor):
    value = int(value)
    return (abs(value) + divisor // 2) // divisor * (-1 if value < 0 else 1)


def _wp(name):
    return '{%s}%s' % (WP, name)


def _anchor_position(anchor, axis, extent_change=0, *, oriented=False):
    positions = anchor.findall(_wp('position' + axis))
    if not positions or (oriented and len(positions) != 1):
        raise ValueError('Missing or ambiguous floating image position' + axis)
    node = positions[0]
    relatives = {'page': 'PAPER', 'margin': 'PAGE'}
    relatives.update({'column': 'COLUMN'} if axis == 'H' else {'paragraph': 'PARA'})
    relative = node.get('relativeFrom')
    if relative not in relatives:
        raise ValueError('Unsupported floating image position%s relativeFrom=%s' % (axis, relative))
    offsets, aligns = node.findall(_wp('posOffset')), node.findall(_wp('align'))
    if len(offsets) + len(aligns) != 1 or len(node) != 1:
        raise ValueError('Floating image position%s must have one offset or alignment' % axis)
    if oriented and (relative not in ('page', 'margin') or not offsets):
        raise ValueError('Rotated or flipped floating pictures require page or margin offsets')
    if offsets:
        try:
            # Word positions the unrotated frame. HWPX positions the rendered box.
            offset = _round_div(2 * int(offsets[0].text) + extent_change, 254)
        except (TypeError, ValueError) as exc:
            raise ValueError('Invalid floating image position%s offset' % axis) from exc
        if not -(2**31) <= offset < 2**31:
            raise ValueError('Floating image position%s offset out of range' % axis)
        align = 'LEFT' if axis == 'H' else 'TOP'
    else:
        value = (aligns[0].text or '').strip()
        valid = ('left', 'center', 'right', 'inside', 'outside') if axis == 'H' else ('top', 'center', 'bottom', 'inside', 'outside')
        if value not in valid:
            raise ValueError('Unsupported floating image position%s alignment=%s' % (axis, value))
        align, offset = value.upper(), 0
    return relatives[relative], align, offset


def _anchor_layout(anchor, in_table, *, picture=None):
    if anchor is None or anchor.tag != _wp('anchor'):
        raise ValueError('Floating image has no anchor metadata')
    allowed = {_wp(name) for name in ('simplePos', 'positionH', 'positionV', 'extent', 'effectExtent',
               'wrapNone', 'wrapSquare', 'wrapTopAndBottom', 'wrapTight', 'wrapThrough', 'docPr', 'cNvGraphicFramePr')}
    allowed.add('{%s}graphic' % A)
    for node in anchor:
        if node.tag not in allowed:
            raise ValueError('Unsupported floating image anchor element: %s' % node.tag)
    def flag(name, default):
        value = anchor.get(name, default).lower()
        if value not in ('0', '1', 'false', 'true', 'off', 'on'):
            raise ValueError('Invalid floating image %s=%s' % (name, value))
        return int(value in ('1', 'true', 'on'))
    if flag('simplePos', '0'):
        raise ValueError('Floating image simplePos coordinates are not supported')
    if flag('hidden', '0'):
        raise ValueError('Hidden floating images are not supported')
    if in_table and not flag('layoutInCell', '1'):
        raise ValueError('Floating images outside their containing table cell are not supported')
    effects = anchor.find(_wp('effectExtent'))
    if effects is not None and any(int(effects.get(side, '0')) for side in ('l', 't', 'r', 'b')):
        raise ValueError('Floating image effect extents are not supported')
    crop = anchor.find('.//{%s}srcRect' % A)
    if crop is not None and any(v not in ('0', '0%', '') for v in crop.attrib.values()):
        raise ValueError('Cropped floating images are not supported')
    oriented = [transform for transform in anchor.findall('.//{%s}xfrm' % A)
                if any(image_orientation(transform))]
    extent_change = 0
    wraps = [child for child in anchor if child.tag in {_wp(x) for x in ('wrapNone', 'wrapSquare', 'wrapTopAndBottom', 'wrapTight', 'wrapThrough')}]
    if len(wraps) != 1:
        raise ValueError('Floating image must have exactly one wrap mode')
    wrap = wraps[0]
    mode = wrap.tag.rsplit('}', 1)[-1]
    behind = flag('behindDoc', '0')
    if oriented:
        settings = picture.get('picture_settings') if picture is not None else None
        if len(oriented) != 1 or settings is None or settings[0] % 90:
            raise ValueError('Floating picture orientation requires an explicit right-angle rotation or flip')
        if in_table or mode != 'wrapNone':
            raise ValueError('Rotated or flipped floating pictures require an anchor outside tables without text wrapping')
        transform = oriented[0]
        offset, extent = (transform.find('{%s}%s' % (A, name)) for name in ('off', 'ext'))
        width, height = picture['width'], picture['height']
        if (len(transform) != 2 or offset is None or any(int(offset.attrib[key]) for key in ('x', 'y'))
                or extent is None or tuple(int(extent.attrib[key]) for key in ('cx', 'cy')) != (width, height)):
            raise ValueError('Floating picture transform does not match its frame')
        if settings[0] % 180:
            extent_change = width - height
    hrel, halign, hoffset = _anchor_position(anchor, 'H', extent_change, oriented=bool(oriented))
    vrel, valign, voffset = _anchor_position(anchor, 'V', -extent_change, oriented=bool(oriented))
    if mode == 'wrapNone':
        text_wrap = 'BEHIND_TEXT' if behind else 'IN_FRONT_OF_TEXT'
        text_flow = 'BOTH_SIDES'
    elif mode in ('wrapSquare', 'wrapTopAndBottom'):
        if behind:
            raise ValueError('Floating image cannot combine behindDoc with text wrapping')
        text_wrap = 'SQUARE' if mode == 'wrapSquare' else 'TOP_AND_BOTTOM'
        flow = wrap.get('wrapText', 'bothSides')
        choices = {'bothSides': 'BOTH_SIDES', 'left': 'LEFT_ONLY', 'right': 'RIGHT_ONLY', 'largest': 'LARGEST_ONLY'}
        if flow not in choices:
            raise ValueError('Unsupported floating image wrapText=%s' % flow)
        text_flow = choices[flow]
    else:
        raise ValueError('Floating image wrap mode %s is not supported' % mode)
    try:
        zorder = int(anchor.get('relativeHeight', '0'))
        margins = {}
        for side, suffix in (('left', 'L'), ('right', 'R'), ('top', 'T'), ('bottom', 'B')):
            value = int(wrap.get('dist' + suffix, anchor.get('dist' + suffix, '0')))
            if value < 0:
                raise ValueError('negative distance')
            margins[side] = _round_div(value, 127)
    except (TypeError, ValueError) as exc:
        raise ValueError('Invalid floating image z-order or wrap distance') from exc
    if not 0 <= zorder <= 0xffffffff or any(value > 0x7fffffff for value in margins.values()):
        raise ValueError('Floating image z-order or wrap distance out of range')
    pos = dict(treatAsChar=0, affectLSpacing=0, flowWithText=1, allowOverlap=flag('allowOverlap', '1'),
               holdAnchorAndSO=0, vertRelTo=vrel, horzRelTo=hrel, vertAlign=valign, horzAlign=halign,
               vertOffset=voffset, horzOffset=hoffset)
    return dict(zOrder=zorder, lock=flag('locked', '0'), textWrap=text_wrap, textFlow=text_flow), pos, margins


class _Writer:
    def __init__(self, document):
        self.doc = document
        self.pool = StylePool(document)
        self.package = HWPXPackage()
        self.image_ids = {}
        self.warnings = document.setdefault('diagnostics', [])
        self.paragraph_id = 0
        self.picture_id = 0
        self.table_depth = 0
        # Stage F4 objects (docx_source rich_objects): one field id counter for
        # hyperlinks and memos, and the fieldEnd controls still open.
        self.field_id = 0
        self.open_links = []
        self.open_memos = {}
        self.memo_number = 0
        self.memo_fields = {}

    def _header_clearance(self, section):
        """Estimate occupied twips for inline header frames that Word auto-expands."""
        needed = 0
        mapping = section.get('headers') or {}
        types = ('default', 'even') if section.get('even_and_odd_headers') else ('default',)
        for typ in types:
            blocks = self.doc.get('stories', {}).get(mapping.get(typ), [])
            if not any(item.get('header_frame_height') for block in blocks
                       for run in block.get('runs', []) for item in run.get('items', [])):
                continue
            total = 0
            for block in blocks:
                if block.get('kind') != 'p':
                    continue
                props = block.get('pPr')
                spacing = props.find(_w('spacing')) if props is not None else None
                # Count blank lines and budget 20% for inline baseline leading.
                height, lines = 200, 1
                for run in block.get('runs', []):
                    rpr = run.get('rPr')
                    if rpr is not None:
                        height = max(height, 10 * _int(rpr.find(_w('sz')), 'val', 20))
                    for item in run.get('items', []):
                        if item.get('kind') == 'br':
                            lines += 1
                        if not item.get('anchored'):
                            emu = max(item.get('header_frame_height', 0), item.get('height', 0))
                            height = max(height, _round_div(emu, 635))
                line = _int(spacing, 'line', 240)
                extent = (height * max(line, 240) // 240 if _attr(spacing, 'lineRule', 'auto') == 'auto'
                          else max(height, line))
                total += lines * (extent * 6 // 5) + _int(spacing, 'before') + _int(spacing, 'after')
            needed = max(needed, total)
        return needed

    def _section_properties(self, section):
        skeleton = ET.fromstring(minimal_section())
        run = skeleton.find('./' + qn('hp', 'p') + '/' + qn('hp', 'run'))
        sec = run.find(qn('hp', 'secPr'))
        ctrl = run.find(qn('hp', 'ctrl'))
        source = section.get('sectPr')
        if source is not None:
            section_type = source.find(_w('type'))
            if _attr(section_type, 'val') == 'continuous':
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'continuous_section',
                                      'detail': 'The section is emitted as a separate HWPX section; pagination may differ.'})
            size = source.find(_w('pgSz'))
            page = sec.find(qn('hp', 'pagePr'))
            if size is not None:
                width = _int(size, 'w', 11906) * 5
                height = _int(size, 'h', 16838) * 5
                landscape = _attr(size, 'orient') == 'landscape'
                # The forward reader swaps portrait dimensions in NARROWLY mode.
                if landscape and width > height:
                    width, height = height, width
                page.set('width', str(width)); page.set('height', str(height))
                page.set('landscape', 'NARROWLY' if landscape else 'WIDELY')
            margins = source.find(_w('pgMar'))
            if margins is not None:
                top = _int(margins, 'top', 1440)
                bottom = _int(margins, 'bottom', 1440)
                header = _int(margins, 'header', 720)
                footer = _int(margins, 'footer', 720)
                if min(top, bottom, header, footer, top-header, bottom-footer) < 0:
                    raise ValueError('Unsupported negative or overlapping page margins')
                clearance = self._header_clearance(section)
                if clearance > top - header:
                    page_height = int(page.get('width' if page.get('landscape') == 'NARROWLY' else 'height'))
                    if 5 * (header + clearance + bottom) >= page_height:
                        raise ValueError('Inline header frames leave no usable page body')
                    top = header + clearance
                    self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'header_clearance',
                                          'detail': 'Increased body top margin to fit inline header frames.'})
                margin = page.find(qn('hp', 'margin'))
                for key, value in {'top': header, 'header': top-header,
                                   'bottom': footer, 'footer': bottom-footer,
                                   'left': _int(margins, 'left', 1440),
                                   'right': _int(margins, 'right', 1440),
                                   'gutter': _int(margins, 'gutter', 0)}.items():
                    margin.set(key, str(value * 5))
            num = source.find(_w('pgNumType'))
            if num is not None and _attr(num, 'start') is not None:
                sec.find(qn('hp', 'startNum')).set('page', str(_int(num, 'start')))
            cols = source.find(_w('cols'))
            if cols is not None:
                colpr = ctrl.find(qn('hp', 'colPr'))
                individual = cols.findall(_w('col'))
                count = _int(cols, 'num', len(individual) or 1)
                if count < 1:
                    raise ValueError('Invalid section column count')
                equal = _attr(cols, 'equalWidth', '1') not in ('0', 'false', 'off')
                colpr.set('colCount', str(count)); colpr.set('sameSz', '1' if equal else '0')
                colpr.set('sameGap', str(_int(cols, 'space', 0) * 5))
                for col in individual:
                    _child(colpr, 'hp', 'colSz', width=_int(col, 'w') * 5, gap=_int(col, 'space') * 5)
                if not equal and len(individual) != count:
                    raise ValueError('Unequal section columns require explicit widths')
            title = source.find(_w('titlePg'))
            if title is not None and str(_attr(title, 'val', '1')).lower() not in ('0', 'false', 'off', 'no'):
                visibility = sec.find(qn('hp', 'visibility'))
                for name in ('header', 'footer'):
                    mapping = section.get(name + 's') or {}
                    part = mapping.get('first')
                    blocks = self.doc.get('stories', {}).get(part, []) if part else []
                    if part and part not in self.doc.get('stories', {}):
                        raise ValueError('Missing %s story: %s' % (name, part))
                    # HWPX can hide a first-page story, but has no general
                    # first-page-only header/footer story control.
                    if any(b.get('kind') != 'p' or any(r.get('items') for r in b.get('runs', [])) for b in blocks):
                        # A shared first/default story is representable only if
                        # every regular page parity shows that same story.
                        if part != mapping.get('default') or (section.get('even_and_odd_headers') and part != mapping.get('even')):
                            self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'distinct_first_page_' + name,
                                                  'part': part, 'detail': 'Regular page story is used on the first page.'})
                    else:
                        visibility.set('hideFirst' + name.capitalize(), '1')
        return sec, ctrl

    def _story(self, control, blocks):
        sub = _child(control, 'hp', 'subList', id='', textDirection='HORIZONTAL',
                     lineWrap='BREAK', vertAlign='TOP', linkListIDRef=0, linkListNextIDRef=0,
                     textWidth=0, textHeight=0, hasTextRef=0, hasNumRef=0)
        self.write_blocks(sub, blocks)
        if not len(sub):
            self.write_blocks(sub, [{'kind': 'p', 'pPr': None, 'runs': []}])

    def _headers(self, run, section):
        for name in ('header', 'footer'):
            mapping = section.get(name + 's') or {}
            if set(mapping) - {'default', 'even', 'first'}:
                raise ValueError('Unsupported %s story type' % name)
            even = section.get('even_and_odd_headers', False)
            # Explicit empty stories prevent previous-section inheritance in
            # readers when the DOCX effective story is absent.
            for typ, apply in ([('default', 'ODD_PAGE'), ('even', 'EVEN_PAGE')] if even else [('default', 'BOTH')]):
                part = mapping.get(typ)
                if part and part not in self.doc.get('stories', {}):
                    raise ValueError('Missing %s story: %s' % (name, part))
                ctrl = _child(run, 'hp', 'ctrl')
                story = _child(ctrl, 'hp', name, id='', applyPageType=apply)
                self._story(story, self.doc['stories'][part] if part else [])

    def _image(self, run, item):
        part = item.get('part')
        anchor_layout = None
        if item.get('anchored'):
            try:
                anchor_layout = _anchor_layout(item.get('anchor_element'), self.table_depth > 0, picture=item)
            except (ValueError, TypeError, KeyError) as exc:
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'floating_image_layout',
                                      'part': part, 'detail': str(exc), 'fallback': 'inline'})
        if part not in self.doc.get('media', {}):
            raise ValueError('Image resource is missing: %s' % part)
        if part not in self.image_ids:
            data = self.doc['media'][part]
            if data.startswith(b'\x89PNG\r\n\x1a\n'):
                ext, mime = 'png', 'image/png'
            elif data.startswith(b'\xff\xd8\xff'):
                ext, mime = 'jpg', 'image/jpeg'
            else:
                from PIL import Image
                # Pillow's WMF plugin recognizes both WMF and EMF. Rasterization
                # is platform dependent, so an unavailable decoder is a skip for
                # vector images, not a failure of the whole document.
                vector = (Path(part).suffix.lower() in ('.emf', '.wmf') or
                          data.startswith(b'\xd7\xcd\xc6\x9a') or
                          data.startswith((b'\x01\x00\x09\x00', b'\x02\x00\x09\x00')) or
                          (len(data) >= 44 and data[40:44] == b' EMF'))
                try:
                    with Image.open(io.BytesIO(data), formats=['GIF', 'BMP', 'TIFF', 'WEBP', 'WMF']) as image:
                        image.load()
                        frames = getattr(image, 'n_frames', 1)
                        if frames > 1:
                            self.warnings.append({'kind': 'degraded_image_animation', 'part': part,
                                                  'frames': frames, 'used_frame': 0})
                        # Palette transparency and other Pillow modes need an
                        # explicit conversion before PNG serialization.
                        with image.convert('RGBA') as rgba:
                            out = io.BytesIO()
                            rgba.save(out, format='PNG')
                            data = out.getvalue()
                    ext, mime = 'png', 'image/png'
                except (OSError, ValueError, SyntaxError) as exc:
                    if not vector:
                        raise ValueError('Unsupported or unreadable image format: %s' % part) from exc
                    self.image_ids[part] = None
                    self.warnings.append({'kind': 'unsupported_image_format_skipped',
                                          'part': part, 'reason': str(exc)})
                    return
            imgid = 'image%d' % (len(self.image_ids) + 1)
            self.package.register_bindata(imgid, imgid + '.' + ext, mime, data)
            self.image_ids[part] = imgid
        if self.image_ids[part] is None:
            return
        width = _round_div(item.get('width', 0), 127)
        height = _round_div(item.get('height', 0), 127)
        if width <= 0 or height <= 0:
            raise ValueError('Image has invalid display dimensions: %s' % part)
        if anchor_layout is not None:
            layout, pos, margins = anchor_layout
        else:
            layout = dict(zOrder=0, textWrap='TOP_AND_BOTTOM', textFlow='BOTH_SIDES', lock=0)
            pos = dict(treatAsChar=1, affectLSpacing=0, flowWithText=1, allowOverlap=0,
                       holdAnchorAndSO=0, vertRelTo='PARA', horzRelTo='PARA', vertAlign='TOP', horzAlign='LEFT', vertOffset=0, horzOffset=0)
            margins = dict(left=0, right=0, top=0, bottom=0)
        self.picture_id += 1
        pic = _child(run, 'hp', 'pic', id=self.picture_id, numberingType='PICTURE', **layout,
                     dropcapstyle='None', href='', groupLevel=0, instid=self.picture_id, reverse=0)
        _child(pic, 'hp', 'offset', x=0, y=0)
        for name in ('orgSz', 'curSz'):
            _child(pic, 'hp', name, width=width, height=height)
        angle, horizontal, vertical, crop = item.get('picture_settings', (0, 0, 0, (0, 0, 0, 0)))
        _child(pic, 'hp', 'flip', horizontal=horizontal, vertical=vertical)
        _child(pic, 'hp', 'rotationInfo', angle=angle, centerX=width//2, centerY=height//2, rotateimage=1)
        rendering = _child(pic, 'hp', 'renderingInfo')
        for name in ('transMatrix', 'scaMatrix', 'rotMatrix'):
            _child(rendering, 'hc', name, e1=1, e2=0, e3=0, e4=0, e5=1, e6=0)
        rect = _child(pic, 'hp', 'imgRect')
        for index, (x, y) in enumerate(((0, 0), (width, 0), (width, height), (0, height))):
            _child(rect, 'hc', 'pt%d' % index, x=x, y=y)
        _child(pic, 'hp', 'imgClip', left=0, right=width, top=0, bottom=height)
        _child(pic, 'hp', 'inMargin', left=0, right=0, top=0, bottom=0)
        _child(pic, 'hp', 'imgDim', dimwidth=width, dimheight=height)
        if any(crop):
            if __package__:
                from .hwpx_rt_objects import apply_picture_crop, crop_rounding
            else:
                from hwpx_rt_objects import apply_picture_crop, crop_rounding
            projected = apply_picture_crop(pic, crop, width, height)
            if projected != crop:
                self.warnings.append({'code': 'PICTURE_CROP_ROUNDED', 'unit': '0.001%',
                                      'items': [crop_rounding(self.picture_id, crop, projected)],
                                      'message': 'Crop edges were rounded to integer HWPX coordinates.'})
        if angle or horizontal or vertical or any(crop):
            self.warnings.append({'code': 'PICTURE_EDITS_DISPLAY_UNVERIFIED', 'picture': self.picture_id,
                                  'message': 'Picture settings were written. Display in Hancom Office has not been verified.'})
        _child(pic, 'hc', 'img', binaryItemIDRef=self.image_ids[part], bright=0, contrast=0, effect='REAL_PIC', alpha=0)
        _child(pic, 'hp', 'effects')
        _child(pic, 'hp', 'sz', width=width, widthRelTo='ABSOLUTE', height=height, heightRelTo='ABSOLUTE', protect=0)
        _child(pic, 'hp', 'pos', **pos)
        _child(pic, 'hp', 'outMargin', **margins)
        if angle or horizontal or vertical:
            if __package__:
                from .picture_matrix import set_geometry
            else:
                from picture_matrix import set_geometry
            set_geometry(pic, (width, height), angle, horizontal, vertical)

    def _items(self, run, items):
        text = None
        def ensure_text():
            nonlocal text
            if text is None:
                text = _child(run, 'hp', 't')
            return text
        def append_text(value):
            target = ensure_text()
            if len(target):
                last = target[-1]
                last.tail = (last.tail or '') + value
            else:
                target.text = (target.text or '') + value
        for item in items:
            kind = item.get('kind')
            if kind == 'text':
                append_text(item.get('text', ''))
            elif kind == 'tab':
                _child(ensure_text(), 'hp', 'tab')
            elif kind == 'br':
                if item.get('value', 'textWrapping') not in ('textWrapping', None):
                    raise ValueError('Unsupported break type: %s' % item.get('value'))
                _child(ensure_text(), 'hp', 'lineBreak')
            elif kind in ('page', 'numpages'):
                text = None
                ctrl = _child(run, 'hp', 'ctrl')
                _child(ctrl, 'hp', 'autoNum', numType='PAGE' if kind == 'page' else 'TOTAL_PAGE')
            elif kind == 'equation':
                if __package__:
                    from .hwpx_editable_math import write_equation
                else:
                    from hwpx_editable_math import write_equation
                text = None
                self.picture_id += 1
                write_equation(run, item, self.picture_id)
            elif kind == 'image':
                text = None
                self._image(run, item)
            elif kind in ('footnote', 'endnote'):
                text = None
                note_id = str(item.get('id'))
                notes = self.doc.get(kind + 's', {})
                if note_id not in notes:
                    raise ValueError('Missing %s %s' % (kind, note_id))
                ctrl = _child(run, 'hp', 'ctrl')
                note = _child(ctrl, 'hp', 'footNote' if kind == 'footnote' else 'endNote', number=note_id)
                self._story(note, notes[note_id])
            elif kind in _RICH_KINDS:
                text = None
                self._rich_item(run, item)
            else:
                raise ValueError('Unsupported DOCX run item: %s' % kind)

    def _rich_item(self, run, item):
        """Stage F4 items (links, memos, text boxes, charts); failures become diagnostics."""
        kind = item.get('kind')
        if kind == 'link_start':
            try:
                if __package__:
                    from .hwpx_rt_formatting import build_hyperlink_runs
                else:
                    from hwpx_rt_formatting import build_hyperlink_runs
                self.field_id += 1
                begin, _, end = build_hyperlink_runs(item.get('url'), 'link', run.get('charPrIDRef', '0'),
                                                     field_id=self.field_id)
            except (ImportError, ValueError) as exc:
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'hyperlink',
                                      'url': item.get('url'), 'detail': str(exc), 'fallback': 'text'})
                self.open_links.append(None)
                return
            run.append(_std_copy(begin[0]))
            self.open_links.append(_std_copy(end[0]))
        elif kind == 'link_end':
            end = self.open_links.pop() if self.open_links else None
            if end is not None:
                run.append(end)
        elif kind == 'memo_start':
            ident = str(item.get('id'))
            comment = (self.doc.get('comments') or {}).get(ident)
            if comment is None or ident in self.open_memos:
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'comment', 'id': ident,
                                      'detail': 'comment body is missing or repeated'})
                return
            if __package__:
                from .hwpx_rt_notes import memo_author, memo_ctrls
            else:
                from hwpx_rt_notes import memo_author, memo_ctrls
            self.field_id += 1
            self.memo_number += 1
            try:
                begin, end = memo_ctrls(self, self.field_id, self.memo_number, comment.get('author'),
                                        comment.get('blocks'), comment.get('date'))
            except (ValueError, KeyError, TypeError) as exc:
                self.memo_number -= 1
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'comment', 'id': ident,
                                      'detail': str(exc)})
                return
            run.append(begin)
            self.open_memos[ident] = end
            self.memo_fields[ident] = self.field_id
            if comment.get('done'):
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'comment_done_state',
                                      'reason': 'MEMO_DONE_STATE_NOT_APPLIED', 'id': ident})
            author = comment.get('author') or ''
            if author != memo_author(author):
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'comment_author',
                                      'detail': 'Author adjusted for HWPX memo command', 'id': ident})
            if comment.get('initials'):
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'comment_initials',
                                      'detail': 'Word comment initials cannot be written', 'id': ident})
        elif kind == 'memo_end':
            end = self.open_memos.pop(str(item.get('id')), None)
            if end is not None:
                run.append(end)
        elif kind == 'textbox':
            if __package__:
                from .hwpx_rt_shapes import textbox_rect, textbox_text_items
            else:
                from hwpx_rt_shapes import textbox_rect, textbox_text_items
            self.picture_id += 1
            try:
                run.append(textbox_rect(self, item, self.picture_id))
            except (ValueError, TypeError) as exc:
                self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'textbox',
                                      'detail': str(exc), 'textbox_text_preserved': True})
                self._items(run, textbox_text_items(item.get('blocks')))
        elif kind == 'chart':
            if __package__:
                from .hwpx_rt_charts import register_chart
            else:
                from hwpx_rt_charts import register_chart
            from lxml import etree as LET
            try:
                register_chart(self, run, item)
            except (ValueError, KeyError, LET.XMLSyntaxError) as exc:
                self.warnings.append({'kind': 'unsupported_word_object_skipped', 'feature': 'chart',
                                      'part': item.get('part'), 'detail': str(exc)})

    def _paragraph(self, parent, block, first=False, section=None):
        ppr = block.get('pPr')
        rpr = paragraph_run(block)
        before = ppr.find(_w('pageBreakBefore')) if ppr is not None else None
        page_break = before is not None and str(_attr(before, 'val', '1')).lower() not in ('0', 'false', 'off', 'no')
        def new_paragraph(page=0, column=0):
            para = _child(parent, 'hp', 'p', id=self.paragraph_id,
                          paraPrIDRef=self.pool.para_id(ppr, rpr, calibrated=True),
                          styleIDRef=self.pool.style_id(ppr, rpr, calibrated=True),
                          pageBreak=int(page), columnBreak=int(column), merged=0)
            self.paragraph_id += 1
            return para
        para = new_paragraph(page=page_break)
        runs = block.get('runs') or []
        if first:
            initial = _child(para, 'hp', 'run', charPrIDRef=self.pool.char_id(None))
            sec, ctrl = self._section_properties(section)
            initial.append(sec); initial.append(ctrl)
            self._headers(initial, section)
        for r in runs:
            pending = []
            def flush():
                if pending:
                    run = _child(para, 'hp', 'run', charPrIDRef=self.pool.char_id(r.get('rPr')))
                    self._items(run, pending)
                    pending.clear()
            for item in r.get('items', []):
                typ = item.get('value') if item.get('kind') == 'br' else None
                if typ in ('page', 'column'):
                    flush()
                    if not len(para):
                        empty_run = _child(para, 'hp', 'run', charPrIDRef=self.pool.char_id(None))
                        _child(empty_run, 'hp', 't')
                    para = new_paragraph(page=typ == 'page', column=typ == 'column')
                else:
                    pending.append(item)
            flush()
        if not len(para):
            run = _child(para, 'hp', 'run', charPrIDRef=self.pool.char_id(None))
            _child(run, 'hp', 't')
        return para

    def _flow_body_table(self, section, block, table):
        # An inline table is an indivisible character in Hancom, even with
        # pageBreak=CELL. Row minima can be tiny despite pages of cell
        # content, so never infer whether a table fits from them.
        page = section.find('./{*}p/{*}run/{*}secPr/{*}pagePr')
        margin = page.find(qn('hp', 'margin'))
        axis = 'width' if page.get('landscape') == 'NARROWLY' else 'height'
        body = int(page.get(axis)) - sum(int(margin.get(k, '0')) for k in
                                        ('top', 'bottom', 'header', 'footer'))
        height = int(table.find(qn('hp', 'sz')).get('height'))
        split = len(block['rows']) > 1 and table.get('pageBreak') == 'CELL'
        if split:
            table.find(qn('hp', 'pos')).set('treatAsChar', '0')
        if height <= body:
            return
        # Never silently shrink exact row heights or override cantSplit.
        # A row spanning more than a page cannot fit between cell boundaries.
        oversized = [i for i, row in enumerate(block['rows'])
                     if row.get('trPr') is not None and
                     _int(row['trPr'].find(_w('trHeight')), 'val', 240) * 5 > body]
        if not split or oversized:
            self.warnings.append({'kind': 'degraded_table_geometry', 'feature': 'table_overflow',
                                  'part': block.get('part'), 'height': height, 'body_height': body,
                                  'oversized_rows': oversized,
                                  'detail': 'Table may extend beyond the printable area.'})

    def write_blocks(self, parent, blocks):
        for block in blocks:
            if block.get('kind') == 'p':
                self._paragraph(parent, block)
            elif block.get('kind') == 'tbl':
                para = _child(parent, 'hp', 'p', id=self.paragraph_id, paraPrIDRef=self.pool.para_id(None),
                              styleIDRef=self.pool.style_id(None), pageBreak=0, columnBreak=0, merged=0)
                self.paragraph_id += 1
                run = _child(para, 'hp', 'run', charPrIDRef=self.pool.char_id(None))
                self.table_depth += 1
                try:
                    # The host paragraph carries an inline table's alignment and indent (F2).
                    table = write_table(run, block, self.pool, self.write_blocks, host=para)
                    if parent.tag == qn('hs', 'sec'):
                        self._flow_body_table(parent, block, table)
                finally:
                    self.table_depth -= 1
            else:
                raise ValueError('Unsupported DOCX block: %s' % block.get('kind'))

    def build(self):
        sections = self.doc.get('sections') or [{'blocks': [], 'sectPr': None, 'headers': {}, 'footers': {}}]
        for index, section in enumerate(sections):
            root = ET.Element(qn('hs', 'sec'))
            blocks = list(section.get('blocks') or [])
            if blocks and blocks[0].get('kind') == 'p':
                self._paragraph(root, blocks.pop(0), first=True, section=section)
            else:
                self._paragraph(root, {'kind': 'p', 'pPr': None, 'runs': []}, first=True, section=section)
            self.write_blocks(root, blocks)
            self.package.register_section(root, index=0 if index == 0 else None)
        if self.open_links or self.open_memos:
            self.warnings.append({'kind': 'degraded_word_feature', 'feature': 'unclosed_field_range',
                                  'links': len([x for x in self.open_links if x is not None]),
                                  'comments': sorted(self.open_memos)})
        return self.package.to_bytes(header=self.pool.header(len(sections)), application="hwp-free")


def docx_to_hwpx(input_path, output_path, *, overwrite=False, keep_docx_fonts=False, target_font=None, match_source_font=None,
                 recalculate_sum=False, editable_equations=False, preserve_comment_threads=False, apply_picture_edits=False,
                 preserve_linked_textboxes=False):
    """Build, strictly verify and atomically publish a standalone HWPX.

    Errors are returned in a JSON-serializable result; failed publication never
    modifies an existing destination. Concurrent no-overwrite is enforced by
    the package publisher, not by the preliminary existence check.
    """
    result = {'ok': False, 'published': False, 'input': os.fspath(input_path),
              'output': os.fspath(output_path), 'warnings': []}
    try:
        source, target = Path(input_path), Path(output_path)
        if same_path(source, target):
            raise ValueError('Input and output must be different files')
        if target.exists() and not overwrite:
            raise FileExistsError('Output already exists: %s' % target)
        if keep_docx_fonts and target_font:
            raise ValueError("--keep-docx-fonts and --target-font are mutually exclusive")
        if target_font is not None and not target_font.strip():
            raise ValueError("target font must not be empty")
        if __package__:
            from .source_fonts import read_profile
        else:
            from source_fonts import read_profile
        document = read_docx(source, annotations=True, inline_charts=True, recalculate_sum=recalculate_sum,
                             editable_equations=editable_equations, apply_picture_edits=apply_picture_edits)
        remembered_font, styles = read_profile(document.get("customXml", {}))
        selected_font = target_font.strip() if target_font else (remembered_font if match_source_font and not keep_docx_fonts else None)
        document["target_font"] = selected_font
        selective = match_source_font is None and not keep_docx_fonts and not target_font
        if selective and remembered_font:
            document["source_styles"] = styles
            if not styles:
                document["diagnostics"].append({"kind": "source_font_mapping_missing",
                                                "resolution": "Word fonts retained without a style baseline."})
        writer = _Writer(document)
        data = writer.build()
        if recalculate_sum:
            if __package__:
                from .word_sum_bindings import embed as embed_sums
            else:
                from word_sum_bindings import embed as embed_sums
            data = embed_sums(data, document, writer.warnings)
        if preserve_comment_threads:
            if __package__:
                from .comment_threads import embed
            else:
                from comment_threads import embed
            data = embed(data, source, writer.memo_fields, writer.warnings)
        if preserve_linked_textboxes:
            if __package__:
                from .linked_textboxes import embed_boxes
            else:
                from linked_textboxes import embed_boxes
            data = embed_boxes(data, source, writer.warnings)
        result['warnings'] = writer.warnings
        result['source_font_restored'] = {'font': selected_font, 'source_font': remembered_font, 'character_styles': writer.pool.source_font_restored,
                                          'mode': 'uniform' if selected_font else 'selective' if document.get('source_styles') else 'word',
                                          'changed_styles': writer.pool.changed_fonts}
        verification = {}
        def strict_verify(path):
            nonlocal verification
            skipped = [w['part'] for w in writer.warnings if w.get('kind') == 'unsupported_image_format_skipped']
            verification = verify_hwpx(path, source_docx=source, allow_legacy_fixtures=False,
                                       skipped_image_parts=skipped, recalculate_sum=recalculate_sum,
                                       editable_equations=editable_equations, apply_picture_edits=apply_picture_edits,
                                       preserve_linked_textboxes=preserve_linked_textboxes)
            return verification
        publish_hwpx(data, target, verify=strict_verify, overwrite=overwrite, protected=(source,))
        result.update(ok=True, published=True, verification=verification)
    except Exception as exc:
        result.update(error={'type': type(exc).__name__, 'message': str(exc)})
        if 'verification' in locals() and verification:
            result['verification'] = verification
    return result
