"""VML wrappers in headers must not replace their nested logo with an empty raster."""
from zipfile import ZipFile

from lxml import etree as LX
import pytest

from test_docx_to_hwpx import NS, PNG, R, SECTION, W, relationships, rewrite, source_docx, w, xmlpart
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from hwp_docx_ai.verify_hwpx import verify_hwpx


def _source(tmp_path, top):
    base, edited, source = (tmp_path / n for n in ('base.docx', 'edited.docx', 'source.docx'))
    source_docx(base)

    def margins(root):
        root.find('.//' + w('pgMar')).set(w('top'), str(top))

    rewrite(base, edited, margins)

    def header(root):
        root.clear()
        for content in (
            '<w:drawing><wp:inline><wp:extent cx="1000000" cy="160000"/>'
            '<a:graphic><a:graphicData><a:blip r:embed="logo"/></a:graphicData></a:graphic>'
            '</wp:inline></w:drawing>',
            '<w:t>Paper size</w:t>',
        ):
            root.append(LX.fromstring(f"""
            <w:p xmlns:w="{W}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="{R}"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <w:r><w:pict><v:rect style="width:90pt;height:20pt" filled="f">
                <v:textbox><w:txbxContent><w:p><w:r>{content}</w:r></w:p></w:txbxContent></v:textbox>
              </v:rect></w:pict></w:r>
            </w:p>"""))

    rewrite(edited, source, header, 'word/header1.xml')
    with ZipFile(source, 'a') as z:
        z.writestr('word/_rels/header1.xml.rels', relationships([('logo', 'image', 'media/one.png')]))
    return source


@pytest.mark.parametrize('top', [600, 3600])
def test_inline_header_frames(tmp_path, top):
    source = _source(tmp_path, top)
    output = tmp_path / 'out.hwpx'
    result = docx_to_hwpx(source, output)
    assert result['ok'], result
    assert verify_hwpx(output, source_docx=source)['checks']['source_docx_semantics']
    section = xmlpart(output, SECTION)
    header = section.find('.//hp:header', NS)
    assert ''.join(header.itertext()).count('Paper size') == 1
    images = header.findall('.//hc:img', NS)
    assert len(images) == 1
    with ZipFile(output) as z:
        assert z.read('BinData/' + images[0].get('binaryItemIDRef') + '.png') == PNG
    margin = section.find('.//hp:pagePr/hp:margin', NS)
    assert int(margin.get('top')) == 600 * 5
    adjusted = any(w.get('feature') == 'header_clearance' for w in result['warnings'])
    if top == 600:
        assert adjusted and int(margin.get('header')) >= 4000
    else:
        assert not adjusted and int(margin.get('header')) == (top - 600) * 5
