"""Mode A editable equations, conservative linear fallback and source verification."""
from hashlib import sha256
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai.docx_math import OMATH as M
from hwp_docx_ai.hwpx_editable_math import editable_item, structure
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from hwp_docx_ai.verify_hwpx import verify_hwpx
from hwp_docx_ai.cli import main


def formula(body):
    return ET.fromstring(('<m:oMath xmlns:m="%s">%s</m:oMath>' % (M[1:-1], body)).encode())


def run(text):
    return '<m:r><m:t>%s</m:t></m:r>' % text


def sup(base, exponent):
    return '<m:sSup><m:e>%s</m:e><m:sup>%s</m:sup></m:sSup>' % (base, exponent)


def frac(num, den, props=''):
    return '<m:f>%s<m:num>%s</m:num><m:den>%s</m:den></m:f>' % (props, num, den)


def root(body, degree=''):
    return '<m:rad><m:deg>%s</m:deg><m:e>%s</m:e></m:rad>' % (degree, body)


STACK = frac(run('5'), run('2'), '<m:fPr><m:type m:val="noBar"/></m:fPr>')
MIXED = frac(sup(run('x+y'), run('2')), root(run('z')))


@pytest.mark.parametrize('body', [STACK, root(run('8'), run('3')), run('alpha'), run('x^2'),
                                  run('SUM'), '<m:f><m:num/></m:f>', run('x' * 4100)])
def test_unrepresentable_stays_linear(body):
    assert editable_item(formula(body)) is None


@pytest.mark.parametrize('body', [MIXED, sup(sup(run('x'), run('2')), run('3')),
                                  sup(run('x'), sup(run('2'), run('3'))), root(run('8')),
                                  '<m:sSub><m:e>%s</m:e><m:sub>%s</m:sub></m:sSub>' % (run('x'), run('1')),
                                  '<m:d><m:e>%s</m:e></m:d>' % run('x+1')])
def test_can_roundtrip_tree(body):
    assert editable_item(formula(body)) is not None


def test_cells_and_nested_scope(tmp_path):
    src, output, back = (tmp_path / name for name in ('seed.docx', 'out.hwpx', 'back.docx'))
    doc = Document()
    table = doc.add_table(1, 4)
    for i, body in enumerate((MIXED, run('x+') + sup(run('y'), run('2')), STACK)):
        para = table.cell(0, i).paragraphs[0]
        para.add_run('A')
        para._p.append(formula(body))
        para.add_run('B')
    table.cell(0, 3).text = '-101.50'
    doc.save(src)
    digest = sha256(src.read_bytes()).digest()
    report = docx_to_hwpx(src, output, editable_equations=True)
    assert report['ok'], report
    assert sum(w.get('fallback') == 'linear_equation_text' for w in report['warnings']) == 1
    assert verify_hwpx(output, source_docx=src, editable_equations=True)['ok']
    assert not verify_hwpx(output, source_docx=src)['ok']
    with ZipFile(output) as archive:
        section = ET.fromstring(archive.read('Contents/section0.xml'))
        cells = list(section.iter('{*}tc'))
        assert [n.text for n in section.iter('{*}script')] == ['{{x+y}^{2}} OVER {SQRT {z}}', 'x+ {y}^{2}']
        assert [''.join(t.text or '' for t in c.iter('{*}t')) for c in cells] == ['AB', 'AB', 'Astack(5, 2)B', '-101.50']
        assert len({n.get('id') for n in section.iter('{*}equation')}) == 2
    assert main(['convert', str(output), '-o', str(back), '--verify', '--json']) == 0
    with ZipFile(back) as archive:
        root_xml = ET.fromstring(archive.read('word/document.xml'))
        assert [structure(c) for c in root_xml.iter(M + 'oMath')] == [
            (('f', (('sSup', ('x+y',), ('2',)),), (('rad', ('z',)),)),),
            ('x+', ('sSup', ('y',), ('2',)))]
    assert sha256(src.read_bytes()).digest() == digest


@pytest.mark.parametrize('mutation', ['swap', 'missing', 'scope', 'duplicate', 'floating'])
def test_verify_equation_at_its_actual_location(tmp_path, mutation):
    src, out, changed = (tmp_path / name for name in ('a.docx', 'b.hwpx', 'bad.hwpx'))
    d = Document()
    table = d.add_table(1, 2)
    table.cell(0, 0).paragraphs[0]._p.append(formula(sup(run('x+y'), run('2'))))
    table.cell(0, 1).paragraphs[0]._p.append(formula(root(run('8'))))
    d.save(src)
    assert docx_to_hwpx(src, out, editable_equations=True)['ok']
    with ZipFile(out) as archive, ZipFile(changed, 'w') as dest:
        for info in archive.infolist():
            data = archive.read(info)
            if info.filename == 'Contents/section0.xml':
                xml = ET.fromstring(data)
                a, b = xml.iter('{*}script')
                owner = a.getparent()
                if mutation == 'swap':
                    a.text, b.text = b.text, a.text
                elif mutation == 'scope':
                    a.text = 'x+ {y}^{2}'
                elif mutation == 'duplicate':
                    ET.SubElement(owner, a.tag).text = a.text
                elif mutation == 'floating':
                    owner.find('{*}pos').set('treatAsChar', '0')
                else:
                    owner.remove(a)
                data = ET.tostring(xml)
            dest.writestr(info, data)
    result = verify_hwpx(changed, source_docx=src, editable_equations=True)
    assert not result['ok']
    assert any(issue['check'] == 'source_docx_semantics' for issue in result['issues'])
