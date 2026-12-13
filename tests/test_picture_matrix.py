"""HWPX image transforms must encode the rendered geometry as well as metadata."""
from decimal import Decimal
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_rt_picture_edits import cli, edit, prepare, state


HP = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
HC = '{http://www.hancom.co.kr/hwpml/2011/core}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
DOCUMENT = 'word/document.xml'
SECTION = 'Contents/section0.xml'
MATRIX = HP + 'renderingInfo/' + HC + 'rotMatrix'
COEFFICIENTS = tuple(f'e{index}' for index in range(1, 7))
IDENTITY = dict(zip(COEFFICIENTS, ('1', '0', '0', '0', '1', '0')))


def rewrite_part(source, target, part, edit):
    with ZipFile(source) as initial, ZipFile(target, 'w') as updated:
        for entry in initial.infolist():
            data = initial.read(entry)
            if entry.filename == part:
                root = ET.fromstring(data)
                edit(root)
                data = ET.tostring(root, encoding='UTF-8', xml_declaration=True)
            updated.writestr(entry, data)


def transformed_word(tmp_path, degrees, flip):
    _, prepared = prepare(tmp_path)
    edited = tmp_path / 'edited.docx'

    def edit(root):
        _, transformed = root.iter(WP + 'inline')
        attrs = transformed.find('.//' + A + 'xfrm').attrib
        if degrees:
            attrs['rot'] = str(degrees * 60000)
        if flip:
            attrs['flipH'] = '1'

    rewrite_part(prepared, edited, DOCUMENT, edit)
    return edited


@pytest.mark.parametrize(('degrees', 'flip', 'size', 'matrix', 'overhang'), [
    (30, False, (8035, 6718), (0.8660254038, -0.5, 1800, 0.5, 0.8660254038, 0), (53047, 197974)),
    (45, True, (7637, 7637), (-0.7071067812, -0.7071067812, 7636.753237,
                              -0.7071067812, 0.7071067812, 5091.168825), (27734, 256334)),
    (90, False, (3600, 7200), (0, -1, 3600, 1, 0, 0), (0, 228600)),
    (270, False, (3600, 7200), (0, 1, 0, -1, 0, 7200), (0, 228600)),
    (315, False, (7637, 7637), (0.7071067812, 0.7071067812, 0, -0.7071067812,
                                0.7071067812, 5091.168825), (27734, 256334)),
    (0, True, (7200, 3600), (-1, 0, 7200, 0, 1, 0), None),
])
def test_picture_matrix_and_box_preserve_word_extent(tmp_path, degrees, flip, size, matrix, overhang):
    edited = transformed_word(tmp_path, degrees, flip)
    hwpx, back = tmp_path / 'rendered.hwpx', tmp_path / 'back.docx'
    report = cli('docx-to-hwpx', edited, '--apply-picture-edits', '-o', hwpx)
    assert report['verification']['ok']
    with ZipFile(hwpx) as z:
        _, picture = ET.fromstring(z.read(SECTION)).iter(HP + 'pic')
    original_size = picture.find(HP + 'curSz')
    rendered_size = picture.find(HP + 'sz')
    assert (int(original_size.get('width')), int(original_size.get('height'))) == (7200, 3600)
    assert (int(rendered_size.get('width')), int(rendered_size.get('height'))) == size
    rendered_matrix = picture.find(MATRIX)
    assert tuple(float(rendered_matrix.get(k)) for k in COEFFICIENTS) == pytest.approx(matrix, rel=1e-9, abs=1e-9)

    cli('convert', hwpx, '-o', back)
    with ZipFile(back) as z:
        _, inline = ET.fromstring(z.read(DOCUMENT)).iter(WP + 'inline')
    assert inline.find(WP + 'extent').attrib == {'cx': '914400', 'cy': '457200'}
    effect = inline.find(WP + 'effectExtent')
    if overhang is None:
        assert effect is None
    else:
        x, y = map(str, overhang)
        assert effect.attrib == dict(l=x, t=y, r=x, b=y)
    transform = inline.find('.//' + A + 'xfrm')
    assert int(transform.get('rot', '0')) == degrees * 60000
    assert (transform.get('flipH') in ('1', 'true')) == flip


@pytest.mark.parametrize(('degrees', 'tag', 'attrs'), [
    (90, MATRIX, IDENTITY),
    (30, MATRIX, IDENTITY),
    (45, MATRIX, {'e6': '0.1'}),
    (315, MATRIX, {'e1': 'NaN'}),
    (315, HP + 'renderingInfo/' + HC + 'scaMatrix', {'e5': '2'}),
    (30, HP + 'renderingInfo/' + HC + 'transMatrix', {'e3': '1'}),
    (30, HP + 'sz', {'width': '8036'}),
    (30, HP + 'orgSz', {'width': '7199'}),
])
def test_verify_rejects_changed_rotated_picture_geometry(tmp_path, degrees, tag, attrs):
    edited = transformed_word(tmp_path, degrees, False)
    hwpx, changed = tmp_path / 'rendered.hwpx', tmp_path / 'altered.hwpx'
    cli('docx-to-hwpx', edited, '--apply-picture-edits', '-o', hwpx)
    flags = ('--source-docx', edited, '--apply-picture-edits')
    assert cli('verify-hwpx', hwpx, *flags)['checks']['source_docx_semantics']

    def tamper(root):
        _, rotated = root.iter(HP + 'pic')
        rotated.find(tag).attrib.update(attrs)

    rewrite_part(hwpx, changed, SECTION, tamper)
    report = cli('verify-hwpx', changed, *flags, ok=False)
    assert report['checks']['source_docx_semantics'] is False


def test_original_preserving_roundtrip_updates_and_resets_oblique_crop_and_flips(tmp_path):
    base, prepared = prepare(tmp_path)
    edited, rotated, back, reset, restored = (tmp_path / name for name in
                                               ('edited.docx', 'rotated.hwpx', 'back.docx', 'reset.docx', 'restored.hwpx'))
    edit(prepared, edited, angle='18900000')
    report = cli('roundtrip', edited, '--template', base, '--apply-picture-edits', '-o', rotated)
    assert not report['unapplied']
    cli('verify-hwpx', rotated, '--source-docx', edited, '--apply-picture-edits')
    original_media, original_pics = state(base)
    media, pics = state(rotated)
    assert media == original_media
    assert ET.tostring(pics[0]) == ET.tostring(original_pics[0])
    assert Decimal(pics[1].find(MATRIX).get('e1')) < 0
    assert Decimal(pics[1].find(MATRIX).get('e4')) > 0

    cli('convert', rotated, '--roundtrip-anchors', '-o', back)
    with ZipFile(back) as z:
        _, inline = ET.fromstring(z.read(DOCUMENT)).iter(WP + 'inline')
    assert inline.find(WP + 'extent').attrib == {'cx': '914400', 'cy': '457200'}
    transform = inline.find('.//' + A + 'xfrm')
    assert transform.get('rot') == '18900000'
    assert transform.get('flipH') == transform.get('flipV') == '1'
    assert inline.find('.//' + A + 'srcRect').get('l') == '25000'
    edit(back, reset, reset=True)
    cli('roundtrip', reset, '--template', rotated, '--apply-picture-edits', '-o', restored)
    restored_media, restored_pics = state(restored)
    assert restored_media == original_media
    assert ET.tostring(restored_pics[1]) == ET.tostring(original_pics[1])


def test_pre_matrix_oblique_picture_can_still_be_edited(tmp_path):
    edited = transformed_word(tmp_path, 30, False)
    names = ('new.hwpx', 'legacy.hwpx', 'prepared.docx', 'apply.docx', 'updated.hwpx')
    generated, legacy, prepared, changed, updated = (tmp_path / name for name in names)
    cli('docx-to-hwpx', edited, '--apply-picture-edits', '-o', generated)

    def restore_legacy_encoding(root):
        _, rotated = root.iter(HP + 'pic')
        rotated.find(MATRIX).attrib.update(IDENTITY)
        rotated.find(HP + 'sz').attrib.update(rotated.find(HP + 'curSz').attrib)

    rewrite_part(generated, legacy, SECTION, restore_legacy_encoding)
    cli('convert', legacy, '--roundtrip-anchors', '-o', prepared)
    edit(prepared, changed, angle='2700000')
    report = cli('roundtrip', changed, '--template', legacy, '--apply-picture-edits', '-o', updated)
    assert not report['unapplied']
    cli('verify-hwpx', updated, '--source-docx', changed, '--apply-picture-edits')


@pytest.mark.parametrize(('degrees', 'label', 'left', 'hanging'), [
    (45, 'none', '404', None), (45, 'prior_line', '404', '404'), (45, 'same_line', '0', None),
    (60, 'prior_line', '312', '312'), (90, 'prior_line', '0', None), (315, 'prior_line', '44', '44'),
])
def test_word_table_lines_reserve_left_overhang_for_standalone_pictures(tmp_path, degrees, label, left, hanging):
    edited = transformed_word(tmp_path, degrees, False)
    names = ('source.docx', 'source.hwpx', 'prepared.docx', 'output.hwpx')
    source, hwpx, prepared, output = (tmp_path / name for name in names)

    def change_label(root):
        _, picture = root.iter(WP + 'inline')
        drawing_run = next(picture.iterancestors(W + 'r'))
        label_run = drawing_run.getprevious()
        if label == 'none':
            label_run.getparent().remove(label_run)
        elif label == 'prior_line':
            ET.SubElement(label_run, W + 'br')

    rewrite_part(edited, source, DOCUMENT, change_label)
    cli('docx-to-hwpx', source, '--apply-picture-edits', '-o', hwpx)
    cli('convert', hwpx, '--roundtrip-anchors', '-o', prepared)
    with ZipFile(prepared) as z:
        _, inline = ET.fromstring(z.read(DOCUMENT)).iter(WP + 'inline')
    paragraph = next(inline.iterancestors(W + 'p'))
    indent = paragraph.find(W + 'pPr/' + W + 'ind')
    assert indent.get(W + 'left') == left
    assert indent.get(W + 'hanging') == hanging
    cli('roundtrip', prepared, '--template', hwpx, '-o', output)
    assert output.read_bytes() == hwpx.read_bytes()

    if degrees == 45 and label == 'prior_line':
        from hwp_docx_ai.converter_hwpx import Engine
        from hwp_docx_ai.hwpx_roundtrip import _hash, embed_anchors
        from hwp_docx_ai.hwpx_xml import Source
        from hwp_docx_ai.source_fonts import add_to_package

        older, restored = tmp_path / 'pre-cell-padding.docx', tmp_path / 'legacy-output.hwpx'
        with ZipFile(hwpx) as z:
            engine = Engine(Source(z), True, True, legacy_inline_cell_padding=True)
            engine.convert()
            add_to_package(engine)
            embed_anchors(engine, _hash(hwpx.read_bytes()))
            engine.pkg.save(older)
        cli('roundtrip', older, '--template', hwpx, '-o', restored)
        assert restored.read_bytes() == hwpx.read_bytes()
