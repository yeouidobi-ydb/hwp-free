"""Affine geometry for HWPX pictures rotated by whole degrees.

Word stores an unrotated rectangle. Hancom prints using the affine
matrix and scales the result to hp:sz. Keep hp:curSz in source axes.
"""
from math import cos, radians, sin


IDENTITY = (1, 0, 0, 0, 1, 0)


def geometry(width, height, angle, flip_h, flip_v):
    angle %= 360
    if angle % 90:
        rotation = radians(angle)
        cosine, sine = cos(rotation), sin(rotation)
    else:
        cosine, sine = ((1, 0), (0, 1), (-1, 0), (0, -1))[angle // 90]
    x, y = (-1 if flip_h else 1), (-1 if flip_v else 1)
    a, b, c, d = cosine * x, -sine * y, sine * x, cosine * y
    # Translate the transformed upper-left bounding corner to the origin.
    tx = max(0, -a * width) + max(0, -b * height)
    ty = max(0, -c * width) + max(0, -d * height)
    bounds = (round(abs(a) * width + abs(b) * height),
              round(abs(c) * width + abs(d) * height))
    return bounds, (a, b, tx, c, d, ty)


def _matrix(node):
    return tuple(float(node.attrib['e%d' % i]) for i in range(1, 7))


def _size(node):
    return int(node.attrib['width']), int(node.attrib['height'])


def source_extent(pic):
    """Recognize only complete, unscaled transforms in the writer's layout."""
    try:
        def child(name):
            return pic.find('{*}' + name)
        inline = child('pos').get('treatAsChar')
        if inline not in ('0', '1'):
            return None
        size = _size(child('curSz'))
        if min(size) <= 0 or size != _size(child('orgSz')):
            return None
        matrices = list(child('renderingInfo'))
        if ([el.tag.split('}')[-1] for el in matrices] != ['transMatrix', 'scaMatrix', 'rotMatrix']
                or any(_matrix(el) != IDENTITY for el in matrices[:2])):
            return None
        actual = _size(child('sz')), _matrix(matrices[2])
        if inline == '1' and actual == (size, IDENTITY):
            # Older inline pictures store orientation only in the metadata.
            return size
        angle = int(child('rotationInfo').attrib['angle'])
        flip = child('flip')
        if actual == geometry(*size, angle, int(flip.attrib['horizontal']), int(flip.attrib['vertical'])):
            return size
    except (KeyError, ValueError, AttributeError, TypeError, OverflowError):
        return None
    return None


def set_geometry(pic, size, angle, horizontal, vertical):
    (width, height), matrix = geometry(*size, angle, horizontal, vertical)
    sz = pic.find('{*}sz')
    sz.set('width', str(width))
    sz.set('height', str(height))
    node = pic.find('{*}renderingInfo/{*}rotMatrix')
    for i, value in enumerate(matrix, 1):
        node.set('e%d' % i, str(value))
