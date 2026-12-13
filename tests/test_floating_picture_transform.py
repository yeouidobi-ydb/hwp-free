"""Keep the displayed center of a fixed Word picture through conversion."""
from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Emu
from lxml import etree as ET
from PIL import Image
import pytest

from test_picture_matrix import A, DOCUMENT, HP, SECTION, WP, rewrite_part
from test_rt_picture_edits import cli


def make_word(path, angle=90, *, flip=False, wrap='wrapNone', crop=False, table=False, align=False):
    stream = BytesIO()
    Image.new('RGB', (26, 13), 'green').save(stream, 'PNG')
    stream.seek(0)
    doc = Document()
    paragraph = doc.add_table(1, 1).cell(0, 0).paragraphs[0] if table else doc.add_paragraph('Picture anchor')
    frame = paragraph.add_run().add_picture(stream, width=Emu(914400), height=Emu(457200))._inline
    frame.tag = WP + 'anchor'
    frame.attrib.update({'simplePos': '0', 'relativeHeight': '12', 'behindDoc': '0', 'locked': '0',
                         'layoutInCell': '1', 'allowOverlap': '1'})
    simple = OxmlElement('wp:simplePos')
    simple.attrib.update({'x': '0', 'y': '0'})
    frame.insert(0, simple)
    for index, (axis, origin, offset) in enumerate((('H', 'margin', '-127000'), ('V', 'page', '508000')), 1):
        position = OxmlElement('wp:position' + axis)
        position.set('relativeFrom', origin)
        if align and axis == 'H':
            coordinate = OxmlElement('wp:align')
            coordinate.text = 'center'
        else:
            coordinate = OxmlElement('wp:posOffset')
            coordinate.text = offset
        position.append(coordinate)
        frame.insert(index, position)
    mode = OxmlElement('wp:' + wrap)
    if wrap == 'wrapSquare':
        mode.set('wrapText', 'bothSides')
    frame.find(WP + 'docPr').addprevious(mode)
    transform = frame.find('.//' + A + 'xfrm')
    if angle:
        transform.set('rot', str(int(angle * 60000)))
    if flip:
        transform.set('flipH', '1')
    if crop:
        fill = frame.find('.//{*}blipFill')
        rect = OxmlElement('a:srcRect')
        rect.set('l', '25000')
        fill.insert(1, rect)
    doc.save(path)


def image_xml(path, part, tag):
    with ZipFile(path) as zip_file:
        return next(ET.fromstring(zip_file.read(part)).iter(tag))


@pytest.mark.parametrize(('angle', 'flip', 'position', 'box'), [
    (90, False, ('800', '2200'), ('3600', '7200')),
    (270, True, ('800', '2200'), ('3600', '7200')),
    (180, False, ('-1000', '4000'), ('7200', '3600')),
    (0, True, ('-1000', '4000'), ('7200', '3600')),
])
def test_fixed_floating_picture_preserves_center_and_word_offsets(tmp_path, angle, flip, position, box):
    source, native, back = (tmp_path / name for name in ('source.docx', 'native.hwpx', 'back.docx'))
    make_word(source, angle, flip=flip)
    report = cli('docx-to-hwpx', source, '--apply-picture-edits', '-o', native)
    assert report['verification']['checks']['source_docx_semantics']
    assert not any(warning.get('feature') == 'floating_image_layout' for warning in report['warnings'])
    pic = image_xml(native, SECTION, HP + 'pic')
    pos, sz = pic.find(HP + 'pos'), pic.find(HP + 'sz')
    assert pos.get('treatAsChar') == '0'
    assert (pos.get('horzRelTo'), pos.get('vertRelTo')) == ('PAGE', 'PAPER')
    assert (pos.get('horzOffset'), pos.get('vertOffset')) == position
    assert (sz.get('width'), sz.get('height')) == box
    assert (pic.get('textWrap'), pic.get('zOrder')) == ('IN_FRONT_OF_TEXT', '12')

    cli('convert', native, '--roundtrip-anchors', '-o', back)
    frame = image_xml(back, DOCUMENT, WP + 'anchor')
    assert frame.find(WP + 'extent').attrib == {'cx': '914400', 'cy': '457200'}
    for axis, origin, offset in (('H', 'margin', '-127000'), ('V', 'page', '508000')):
        node = frame.find(WP + 'position' + axis)
        assert node.get('relativeFrom') == origin
        assert node.findtext(WP + 'posOffset') == offset
    transform = frame.find('.//' + A + 'xfrm')
    assert int(transform.get('rot', '0')) == angle * 60000
    assert (transform.get('flipH') == '1') == flip
    restored = tmp_path / 'restored.hwpx'
    assert cli('roundtrip', back, '--template', native, '-o', restored)['unapplied'] == []
    assert restored.read_bytes() == native.read_bytes()


@pytest.mark.parametrize('shape', [
    {'wrap': 'wrapSquare'}, {'crop': True}, {'table': True}, {'align': True}, {'angle': 45},
])
def test_unsupported_floating_transform_reports_inline_fallback(tmp_path, shape):
    source, native = (tmp_path / name for name in ('source.docx', 'native.hwpx'))
    make_word(source, **shape)
    report = cli('docx-to-hwpx', source, '--apply-picture-edits', '-o', native)
    assert any(w.get('feature') == 'floating_image_layout' and w.get('fallback') == 'inline'
               for w in report['warnings'])
    pic = image_xml(native, SECTION, HP + 'pic')
    assert pic.find(HP + 'pos').get('treatAsChar') == '1'


def test_floating_picture_orientation_stays_opt_in(tmp_path):
    source, native = (tmp_path / name for name in ('source.docx', 'native.hwpx'))
    make_word(source)
    report = cli('docx-to-hwpx', source, '-o', native)
    assert any(w.get('reason') == 'IMAGE_TRANSFORM_NOT_APPLIED' for w in report['warnings'])
    pic = image_xml(native, SECTION, HP + 'pic')
    assert pic.find(HP + 'rotationInfo').get('angle') == '0'


def test_half_unit_center_rounding_is_stable(tmp_path):
    base, source, native, back, restored = (tmp_path / name for name in
        ('base.docx', 'source.docx', 'native.hwpx', 'back.docx', 'reimported.hwpx'))
    make_word(base)

    def odd_width(root):
        frame = next(root.iter(WP + 'anchor'))
        for extent in (frame.find(WP + 'extent'), frame.find('.//' + A + 'xfrm/' + A + 'ext')):
            extent.set('cx', '914527')
        for axis in 'HV':
            frame.find(WP + 'position' + axis + '/' + WP + 'posOffset').text = '0'

    rewrite_part(base, source, DOCUMENT, odd_width)
    cli('docx-to-hwpx', source, '--apply-picture-edits', '-o', native)
    original = image_xml(native, SECTION, HP + 'pic').find(HP + 'pos')
    assert (original.get('horzOffset'), original.get('vertOffset')) == ('1801', '-1801')
    cli('convert', native, '-o', back)
    frame = image_xml(back, DOCUMENT, WP + 'anchor')
    for axis in 'HV':
        emu = int(frame.findtext(WP + 'position' + axis + '/' + WP + 'posOffset'))
        assert abs(emu) <= 64
    cli('docx-to-hwpx', back, '--apply-picture-edits', '-o', restored)
    assert image_xml(restored, SECTION, HP + 'pic').find(HP + 'pos').attrib == original.attrib


def test_existing_native_rotation_edit_cannot_invalidate_its_anchor(tmp_path):
    source, native, back, edited, output = (tmp_path / name for name in
        ('source.docx', 'native.hwpx', 'back.docx', 'edited.docx', 'restored.hwpx'))
    make_word(source)
    cli('docx-to-hwpx', source, '--apply-picture-edits', '-o', native)
    cli('convert', native, '--roundtrip-anchors', '-o', back)

    def rotate(root):
        next(root.iter(A + 'xfrm')).set('rot', '10800000')

    rewrite_part(back, edited, DOCUMENT, rotate)
    report = cli('roundtrip', edited, '--template', native, '--apply-picture-edits', '-o', output, ok=False)
    assert 'PICTURE_TRANSFORM_NOT_APPLIED' in [item['reason'] for item in report['unapplied']]
    assert not output.exists()


@pytest.mark.parametrize(('attribute', 'value'), [('horzOffset', '801'), ('treatAsChar', '1')])
def test_source_verifier_rejects_changed_floating_position(tmp_path, attribute, value):
    source, native, altered = (tmp_path / name for name in ('source.docx', 'native.hwpx', 'altered.hwpx'))
    make_word(source)
    cli('docx-to-hwpx', source, '--apply-picture-edits', '-o', native)

    def move(root):
        next(root.iter(HP + 'pic')).find(HP + 'pos').set(attribute, value)

    rewrite_part(native, altered, SECTION, move)
    report = cli('verify-hwpx', altered, '--source-docx', source, '--apply-picture-edits', ok=False)
    assert not report['checks']['source_docx_semantics']
    assert 'floating picture position or layout differs' in str(report['issues'])
