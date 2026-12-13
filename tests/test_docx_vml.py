"""Check the VML picture fallback through publication and source verification."""
from io import BytesIO
from zipfile import ZipFile

from PIL import Image
from lxml import etree as LX
import pytest

from test_docx_to_hwpx import NS, R, SECTION, W, rewrite, source_docx, w, xmlpart
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from hwp_docx_ai.verify_hwpx import verify_hwpx


def _document(tmp_path, vml):
    original, source = tmp_path / 'base.docx', tmp_path / 'source.docx'
    source_docx(original)

    def edit(root):
        paragraph = root.find('.//' + w('body') + '/' + w('p'))
        paragraph.append(LX.fromstring(f'''
            <w:r xmlns:w="{W}" xmlns:r="{R}" xmlns:v="urn:schemas-microsoft-com:vml">
              <w:pict>{vml}</w:pict>
            </w:r>'''))

    rewrite(original, source, edit)
    return source


def _png(package, picture):
    ident = picture.find('hc:img', NS).get('binaryItemIDRef')
    name = f'BinData/{ident}.png'
    with ZipFile(package) as archive:
        return name, Image.open(BytesIO(archive.read(name)))


def test_vml_line_visible_and_verified(tmp_path):
    source = _document(tmp_path, '''
        <v:shape style="width:218.12pt;height:.12pt" strokecolor="#5d5d5d" strokeweight="4.25pt"
          filled="f" coordsize="21812,1" path="m 0,0 l 21812,0 e"/>''')
    output = tmp_path / 'line.hwpx'
    result = docx_to_hwpx(source, output)
    assert result['ok'], result
    assert result['verification']['checks']['source_docx_semantics']
    assert any(warning.get('fallback') == 'static_inline_picture' for warning in result['warnings'])
    picture = xmlpart(output, SECTION).find('.//hp:pic', NS)
    assert picture.find('hp:sz', NS).get('height') == '425'
    name, image = _png(output, picture)
    with image:
        assert image.mode == 'RGBA'
        assert image.getpixel((image.width // 2, image.height // 2)) == (93, 93, 93, 255)
        assert image.getpixel((0, 0))[3] == 0

    replacement = BytesIO()
    Image.new('RGBA', (1, 1)).save(replacement, 'PNG')
    changed = tmp_path / 'tampered.hwpx'
    with ZipFile(output) as before, ZipFile(changed, 'w') as after:
        for entry in before.infolist():
            after.writestr(entry, replacement.getvalue() if entry.filename == name else before.read(entry))
    assert not verify_hwpx(changed, source_docx=source)['checks']['source_docx_semantics']


def test_vml_mixed_group_keeps_outlying_ink_image_and_editable_text(tmp_path):
    source = _document(tmp_path, '''
        <v:group coordorigin="0,0" coordsize="200,100" style="width:20pt;height:10pt">
          <v:rect style="position:absolute;left:0;top:0;width:200;height:100" stroked="f">
            <v:imagedata r:id="picture"/>
          </v:rect>
          <v:shape style="position:absolute;left:-80;top:-50;width:50;height:35" coordsize="50,35"
              path="m 0,0 l 50,0 25,35 x e" stroked="f" fillcolor="#ff0000"/>
          <v:rect style="position:absolute;left:50;top:50;width:50;height:40" filled="f">
            <v:textbox><w:txbxContent><w:p><w:r><w:t>Editable group copy</w:t></w:r></w:p></w:txbxContent></v:textbox>
          </v:rect>
        </v:group>''')
    output = tmp_path / 'group.hwpx'
    result = docx_to_hwpx(source, output)
    assert result['ok'], result
    warning = next(w for w in result['warnings'] if w.get('feature') == 'vml_shape_rasterized')
    assert warning['expanded_bounds']
    assert not any(w.get('kind') == 'unsupported_word_object_skipped' for w in result['warnings'])
    section = xmlpart(output, SECTION)
    assert ''.join(section.itertext()).count('Editable group copy') == 1
    picture = section.find('.//hp:pic', NS)
    bounds = picture.find('hp:sz', NS)
    assert (bounds.get('width'), bounds.get('height')) == ('2800', '1500')
    _, image = _png(output, picture)
    with image:
        assert image.getpixel((7, 3)) == (255, 0, 0, 255)
        assert image.getpixel((image.width - 10, image.height - 10))[3] == 255
        assert image.getpixel((image.width - 10, 0))[3] == 0


WORD_LINE = '''<v:shape xmlns:o="urn:schemas-microsoft-com:office:office"
    id="Line1" o:spid="_x0000_s1026" alt="" coordsize="21812,1" path="m,l21812,e"
    style="width:218.1pt;height:.1pt;mso-width-percent:0;mso-height-percent:0;
    mso-left-percent:-10001;mso-top-percent:-10001;mso-position-horizontal:absolute;
    mso-position-horizontal-relative:char;mso-position-vertical:absolute;
    mso-position-vertical-relative:line" strokecolor="#5d5d5d" strokeweight="4.25pt" filled="f">
    <v:path o:connecttype="custom" o:connectlocs="0,0;2769870,0" o:connectangles="0,0"/>
    </v:shape>'''


def test_word_resaved_vml_line_matches_explicit_coordinates(tmp_path):
    original = '''<v:shape style="width:218.1pt;height:.1pt" coordsize="21812,1"
        path="m0,0l21812,0e" strokecolor="#5d5d5d" strokeweight="4.25pt" filled="f"/>'''
    images = []
    for i, shape in enumerate((original, WORD_LINE)):
        folder = tmp_path / str(i)
        folder.mkdir()
        output = folder / 'line.hwpx'
        result = docx_to_hwpx(_document(folder, shape), output)
        assert result['ok'] and result['verification']['checks']['source_docx_semantics']
        assert any(w.get('feature') == 'vml_shape_rasterized' for w in result['warnings'])
        pic = xmlpart(output, SECTION).find('.//hp:pic', NS)
        _, image = _png(output, pic)
        with image:
            images.append((image.size, image.tobytes(), pic.find('hp:sz', NS).attrib))
    assert images[0] == images[1]


@pytest.mark.parametrize('old,new', [
    ('m,l21812,e', 'm,lx,e'), ('m,l21812,e', 'm,l1,,3e'),
    ('mso-left-percent:-10001', 'mso-left-percent:75'),
    ('o:connecttype', 'v="m0,0l0,1e" o:connecttype'),
])
def test_word_vml_invalid_paths_and_nondefault_layout_are_still_reported(tmp_path, old, new):
    source = _document(tmp_path, WORD_LINE.replace(old, new))
    result = docx_to_hwpx(source, tmp_path / 'unsupported.hwpx')
    assert result['ok']
    assert any(w.get('feature') == 'vml_shape_render_failed' for w in result['warnings'])


def test_vml_unsupported_path_reports_loss(tmp_path):
    source = _document(tmp_path, '''
        <v:shape style="width:20pt;height:10pt" path="m 0,0 qb 40,40 70,10 e"/>''')
    output = tmp_path / 'unsupported.hwpx'
    result = docx_to_hwpx(source, output)
    assert result['ok'], result
    assert any(w.get('feature') == 'vml_shape_render_failed' for w in result['warnings'])
    assert any(w.get('kind') == 'unsupported_word_object_skipped' for w in result['warnings'])
    assert len(xmlpart(output, SECTION).findall('.//hp:pic', NS)) == 1
