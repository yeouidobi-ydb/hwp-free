"""Publication of inline Word charts whose points are in the chart itself."""
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_mode_a_objects import BODY, C, R, CHART, synthetic_docx, forward, hp, w
from test_rt_row_objects import invoke
from hwp_docx_ai.verify_hwpx import verify_hwpx


def source(folder, *, external=False):
    seed, doc = folder/'seed.docx', folder/'word.docx'
    drawing = BODY.split('<wp:inline>', 1)[1].split('</wp:inline>', 1)[0]
    synthetic_docx(seed, '<w:p><w:r><w:t>앞</w:t></w:r><w:r><w:drawing><wp:inline>'
                   + drawing + '</wp:inline></w:drawing></w:r><w:r><w:t>뒤</w:t></w:r></w:p>')
    with ZipFile(seed) as z, ZipFile(doc, 'w') as out:
        for name in z.namelist():
            data = z.read(name)
            if name == 'word/charts/chart1.xml' and not external:
                data = CHART.replace('<c:externalData r:id="rId1"/>', '').encode()
            out.writestr(name, data)
    return doc


def test_inline_chart_roundtrip(tmp_path):
    src = source(tmp_path)
    out = tmp_path/'chart.hwpx'
    report = invoke('docx-to-hwpx', src, '-o', out)
    assert report['verification']['checks']['source_docx_semantics']
    parts = forward(out.read_bytes())
    doc = parts['word/document.xml']
    chart, = doc.iter('{%s}chart' % C)
    rid = chart.get('{%s}id' % R)
    target, = [rel.get('Target') for rel in parts['word/_rels/document.xml.rels'] if rel.get('Id') == rid]
    assert list(parts['word/' + target].itertext('{%s}v' % C)) == ['지표', '1분기', '2분기', '1', '3']
    assert [ET.QName(node).localname for node in doc.iter(w('t'), w('drawing'))] == ['t', 'drawing', 't']
    extent, = doc.iter('{*}extent')
    assert (extent.get('cx'), extent.get('cy')) == ('3048000', '1524000')


def test_workbook_chart_still_reports_unsupported_drawing(tmp_path):
    src = source(tmp_path, external=True)
    report = invoke('docx-to-hwpx', src, '-o', tmp_path/'workbook.hwpx')
    assert any(warn.get('kind') == 'unsupported_word_object_skipped' for warn in report['warnings'])


@pytest.mark.parametrize('mutation', ['value', 'category', 'move', 'drop', 'size', 'reference'])
def test_changed_or_lost_chart_is_not_verified(tmp_path, mutation):
    src = source(tmp_path)
    out, bad = tmp_path/'chart.hwpx', tmp_path/'bad.hwpx'
    invoke('docx-to-hwpx', src, '-o', out)
    with ZipFile(out) as z, ZipFile(bad, 'w') as result:
        for name in z.namelist():
            data = z.read(name)
            if name == 'Chart/chart1.xml':
                if mutation == 'value':
                    data = data.replace(b'>3<', b'>8<')
                if mutation == 'category':
                    data = data.replace('1분기'.encode(), '2분기'.encode())
            if name == 'Contents/section0.xml':
                section = ET.fromstring(data)
                chart, = section.iter(hp('chart'))
                switch = chart.getparent().getparent()
                if mutation == 'move':
                    run = switch.getparent()
                    run.getparent().append(run)
                if mutation == 'drop':
                    switch.getparent().remove(switch)
                if mutation == 'size':
                    chart.find(hp('sz')).set('width', '12000')
                if mutation == 'reference':
                    chart.set('chartIDRef', 'Chart/chart2.xml')
                data = ET.tostring(section)
            result.writestr(name, data)
    check = verify_hwpx(bad, source_docx=src)
    assert not check['ok']
    if mutation != 'reference':
        assert not check['checks']['source_docx_semantics']
