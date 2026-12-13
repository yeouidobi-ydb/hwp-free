"""Opt-in DOCX round trip for a bounded pair of linked Word text boxes.

The HWPX still holds visible text in reading order.  Keep only numerical
placement data, never source XML, a second copy of the text or relationships.
"""
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
import json
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET

if __package__:
    from .docx_source import _Reader
    from .hwpx_xml import add, elem, q, w, xml
    from .resource_guard import current_budget, guarded_conversion
else:
    from docx_source import _Reader
    from hwpx_xml import add, elem, q, w, xml
    from resource_guard import current_budget, guarded_conversion

SIDE = 'META-INF/hwp-free-linked-textboxes-v1.json'
SECTION = 'Contents/section0.xml'
MANIFEST = 'META-INF/container.xml'
MARK = b'<!--hwp-free-linked-textboxes-v1:'
HP = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
LIMIT = 4096


def _check(condition):
    if not condition:
        raise ValueError('unsupported or changed linked text boxes')


def _single(node, tag):
    child, = node.findall(q(tag))
    return child


def _text(p):
    """A plain paragraph with optional run and paragraph formatting."""
    parts = []
    for run in p:
        if run.tag == q('w:pPr'):
            continue
        _check(run.tag == q('w:r'))
        for t in run:
            if t.tag == q('w:rPr'):
                continue
            _check(t.tag == q('w:t') and not len(t))
            parts.append(t.text or '')
    return ''.join(parts)


def _box(drawing, first):
    anchor = _single(drawing, 'wp:anchor')
    _check(len(drawing) == 1 and anchor.find(q('wp:wrapNone')) is not None)
    _check(not any(a.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}')
                   for node in anchor.iter() for a in node.attrib))
    extent = _single(anchor, 'wp:extent')
    h, v = (_single(anchor, 'wp:position' + axis) for axis in ('H', 'V'))
    _check(h.get('relativeFrom') == 'column' and v.get('relativeFrom') == 'paragraph')
    geom = [int(_single(d, 'wp:posOffset').text) for d in (h, v)]
    geom.extend(int(extent.get(side)) for side in ('cx', 'cy'))
    graphic = _single(_single(anchor, 'a:graphic'), 'a:graphicData')
    _check(graphic.get('uri') == WPS and len(graphic) == 1)
    shape = _single(graphic, 'wps:wsp')
    props = _single(shape, 'wps:spPr')
    _check(_single(props, 'a:prstGeom').get('prst') == 'rect')
    xf = props.find(q('a:xfrm'))
    _check(xf is None or not xf.attrib)
    _check(_single(shape, 'wps:cNvSpPr').get('txBox') in ('1', 'true'))
    _check([c.tag for c in shape] == [q('wps:cNvSpPr'), q('wps:spPr'),
                                       q('wps:txbx' if first else 'wps:linkedTxbx'), q('wps:bodyPr')])
    box = shape[2]
    if first:
        body = _single(box, 'w:txbxContent')
        _check(len(box) == len(body) == 1)
        text = _text(_single(body, 'w:p'))
        _check(text.strip())
    else:
        _check(not len(box) and box.get('seq') == '1')
        text = ''
    return int(box.get('id')), geom, text


def _validate(info, text):
    _check(type(info) is dict and info.keys() == {'paragraph', 'story', 'offsets', 'geometry'})
    _check(type(info['paragraph']) is int and info['paragraph'] >= 0)
    _check(type(info['story']) is int and 0 < info['story'] <= 65535)
    offsets = info['offsets']
    _check(type(offsets) is list and all(type(n) is int for n in offsets))
    start, end, second = offsets
    _check(0 <= start < end <= second <= len(text) and text[start:end].strip())
    boxes = info['geometry']
    _check(type(boxes) is list and len(boxes) == 2)
    for b in boxes:
        _check(type(b) is list and all(type(n) is int for n in b))
        x, y, cx, cy = b
        _check(max(abs(x), abs(y)) <= 20000000 and 0 < min(cx, cy) <= max(cx, cy) <= 20000000)


@guarded_conversion
def _inspect(path):
    with ZipFile(path) as z:
        budget = current_budget()
        budget.zip_directory(z)
        budget.xml_parts(z)
        reader = _Reader(z)
        doc = reader.xml(reader.by_type('', 'officeDocument'))
        return word_layout(doc)


def word_layout(doc):
    """Extract and validate both anchor positions and the story from Word."""
    if doc.find('.//' + q('wps:linkedTxbx')) is None:
        return None
    _check(len(list(doc.iter(q('wps:wsp')))) == 2)
    body = _single(doc, 'w:body')
    _check(all(c.tag in (q('w:p'), q('w:sectPr')) for c in body))
    index, = [i for i, p in enumerate(body) if p.find('.//' + q('wps:linkedTxbx')) is not None]
    parts, offsets, geometry, ids = [], [], [], []
    position = 0
    for run in body[index]:
        if run.tag == q('w:pPr'):
            continue
        _check(run.tag == q('w:r'))
        for n in run:
            if n.tag == q('w:rPr'):
                continue
            if n.tag == q('w:drawing'):
                ident, geom, text = _box(n, not ids)
                ids.append(ident)
                geometry.append(geom)
                offsets.append(position)
                if len(ids) == 1:
                    offsets.append(position + len(text))
            else:
                _check(n.tag == q('w:t') and not len(n))
                text = n.text or ''
            parts.append(text)
            position += len(text)
    _check(len(ids) == 2 and ids[0] == ids[1])
    info = dict(paragraph=index, story=ids[0], offsets=offsets, geometry=geometry)
    text = ''.join(parts)
    _validate(info, text)
    return info, text


def _bound_text(z, index):
    paragraphs = xml(z.read(SECTION)).findall(HP + 'p')
    p = paragraphs[index]
    return ''.join(t.text or '' for t in p.findall(HP + 'run/' + HP + 't'))


def _marker(z, payload):
    # Detect a stale placement map, not a signature of authorship.
    manifest = z.read(MANIFEST).split(MARK, 1)[0]
    binding = (sha256(manifest).digest() + sha256(z.read('Contents/content.hpf')).digest()
               + sha256(z.read(SECTION)).digest())
    return MARK + sha256(binding + payload).hexdigest().encode() + b'-->'


def embed_boxes(data, path, warnings):
    try:
        result = _inspect(path)
        if result is None:
            return data
        info, text = result
        payload = json.dumps(info, separators=(',', ':')).encode()
        dest = BytesIO()
        with ZipFile(BytesIO(data)) as z, ZipFile(dest, 'w') as out:
            _check(_bound_text(z, info['paragraph']) == text)
            for entry in z.infolist():
                content = z.read(entry)
                if entry.filename == MANIFEST:
                    content += _marker(z, payload)
                out.writestr(entry, content)
            out.writestr(SIDE, payload, compress_type=ZIP_DEFLATED)
    except (ValueError, TypeError, KeyError, IndexError, OverflowError, ET.XMLSyntaxError):
        warnings.append(dict(kind='linked_textbox', code='LINKED_TEXTBOXES_UNSUPPORTED',
                             detail='Cannot bind this Word text box chain to an unchanged plain paragraph.'))
        return data
    warnings.append(dict(kind='linked_textbox', code='LINKED_TEXTBOXES_EMBEDDED',
                         detail='Word linkage and placement stored for re-export only. HWPX contains ordinary text.'))
    return dest.getvalue()


def _drawing(ident, story, geometry, content=None):
    x, y, cx, cy = geometry
    run = elem('w:r')
    anchor = add(w(run, 'drawing'), 'wp:anchor', distT=0, distB=0, distL=0, distR=0,
                 simplePos=0, relativeHeight=ident, behindDoc=0, locked=0, layoutInCell=1, allowOverlap=1)
    add(anchor, 'wp:simplePos', x=0, y=0)
    for axis, base, value in [('H', 'column', x), ('V', 'paragraph', y)]:
        pos = add(anchor, 'wp:position' + axis, relativeFrom=base)
        add(pos, 'wp:posOffset').text = str(value)
    add(anchor, 'wp:extent', cx=cx, cy=cy)
    add(anchor, 'wp:wrapNone')
    add(anchor, 'wp:docPr', id=ident, name='Linked box ' + str(ident))
    add(anchor, 'wp:cNvGraphicFramePr')
    shape = add(add(add(anchor, 'a:graphic'), 'a:graphicData', uri=WPS), 'wps:wsp')
    add(shape, 'wps:cNvSpPr', txBox=1)
    props = add(shape, 'wps:spPr')
    xf = add(props, 'a:xfrm')
    add(xf, 'a:off', x=0, y=0)
    add(xf, 'a:ext', cx=cx, cy=cy)
    add(add(props, 'a:prstGeom', prst='rect'), 'a:avLst')
    add(props, 'a:noFill')
    if content is not None:
        inner = w(add(shape, 'wps:txbx', id=story), 'txbxContent')
        w(inner, 'p').extend(content)
    else:
        add(shape, 'wps:linkedTxbx', id=story, seq=1)
    add(shape, 'wps:bodyPr')
    return run


def _slice(p, start, end):
    runs = []
    offset = 0
    for run in p.findall(q('w:r')):
        for node in run.findall(q('w:t')):
            value = node.text or ''
            part = value[max(0, start - offset):max(0, end - offset)]
            if part:
                copy = elem('w:r')
                props = run.find(q('w:rPr'))
                if props is not None:
                    copy.append(deepcopy(props))
                add(copy, 'w:t', **{'xml:space': 'preserve'}).text = part
                runs.append(copy)
            offset += len(value)
    return runs


def _read_layout(z, sections):
    if MANIFEST not in z.namelist() and SIDE not in z.namelist():
        return None
    manifest = z.read(MANIFEST)
    if SIDE not in z.namelist() and MARK not in manifest:
        return None
    _check(sections == [SECTION] and z.namelist().count(SIDE) == 1 and z.getinfo(SIDE).file_size <= LIMIT)
    payload = z.read(SIDE)
    _check(manifest.count(MARK) == 1 and manifest.endswith(_marker(z, payload)))
    info = json.loads(payload)
    _check(type(info) is dict and type(info['paragraph']) is int and info['paragraph'] >= 0)
    text = _bound_text(z, info['paragraph'])
    _validate(info, text)
    return info, text


def matches_source(z, sections, source, *, required=False):
    """Check the binding and compare its placement to the independent Word original."""
    layout = _read_layout(z, sections)
    if layout is None and not required:
        return True
    try:
        expected = _inspect(source)
    except (ValueError, TypeError, KeyError, IndexError, OverflowError, ET.XMLSyntaxError):
        # Unsupported source chains are intentionally exported as plain text.
        return layout is None
    return layout == expected


def restore_boxes(engine):
    try:
        layout = _read_layout(engine.src.z, engine.src.sections)
        if layout is None:
            return
        info, text = layout
        body = engine.body
        _check(body.find('.//' + q('wps:wsp')) is None)
        p = body[info['paragraph']]
        _check(p.tag == q('w:p') and _text(p) == text)
        start, end, next_box = info['offsets']
        a, b = info['geometry']
        replacement = deepcopy(p)
        for run in replacement.findall(q('w:r')):
            replacement.remove(run)
        replacement.extend(_slice(p, 0, start))
        replacement.append(_drawing(engine.drawing_id + 1, info['story'], a, _slice(p, start, end)))
        replacement.extend(_slice(p, end, next_box))
        replacement.append(_drawing(engine.drawing_id + 2, info['story'], b))
        replacement.extend(_slice(p, next_box, len(text)))
        _check(''.join(replacement.itertext(q('w:t'))) == text)
    except (ValueError, TypeError, KeyError, IndexError, OverflowError, RecursionError, ET.XMLSyntaxError):
        engine.notice('LINKED_TEXTBOXES_IGNORED', 'Text box placement or text no longer matches. Kept ordinary text.', 'warning')
        return
    body.replace(p, replacement)
    engine.drawing_id += 2
    engine.stats['shapes_or_textboxes'] += 2
    engine.stats['draw_texts'] += 1
    engine.notice('LINKED_TEXTBOXES_RESTORED', 'Restored Word text box linkage. Verify appearance and text flow in Word.')
    return info, text
