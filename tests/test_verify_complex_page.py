"""Word re-saves generated header and footer PAGE fields as complex fields."""
from zipfile import ZipFile

from lxml import etree as ET
import pytest

from test_hwpx_revisions_charts import convert_to_docx, package, para, q, verify, xml


@pytest.mark.parametrize('where', ['footer', 'header'])
@pytest.mark.parametrize('case', ['word', 'split', 'changed_code', 'argument', 'nested',
                                  'missing_end', 'literal_before', 'literal_after', 'bad_cache'])
def test_verify_complex_page(tmp_path, where, case):
    src, base, saved = (tmp_path / n for n in ('src.hwpx', 'base.docx', 'word.docx'))
    pos = 'BOTTOM_CENTER' if where == 'footer' else 'TOP_CENTER'
    package(src, para(f'<ctrl><pageNum pos="{pos}" sideChar="-"/></ctrl>'))
    convert_to_docx(src, base)
    assert verify(base, src)['ok']
    with ZipFile(base) as z, ZipFile(saved, 'w') as out:
        for name in z.namelist():
            data = z.read(name)
            if name == f'word/{where}1.xml':
                root = xml(data)
                old = next(root.iter(q('w:fldSimple')))

                def add(tag, value):
                    run = ET.Element(q('w:r'))
                    n = ET.SubElement(run, q('w:' + tag))
                    if tag == 'fldChar':
                        n.set(q('w:fldCharType'), value)
                    else:
                        n.text = value
                    old.addprevious(run)

                if case == 'literal_before':
                    add('t', '1')
                if case == 'nested':
                    add('fldChar', 'begin')
                    add('instrText', ' IF ')
                add('fldChar', 'begin')
                if case == 'split':
                    add('instrText', ' PA')
                    add('instrText', 'GE ')
                else:
                    add('instrText', {'changed_code': ' NUMPAGES ', 'argument': ' PAGE X '}.get(case, ' PAGE '))
                add('fldChar', 'separate')
                add('t', 'bad' if case == 'bad_cache' else '17')
                if case != 'missing_end':
                    add('fldChar', 'end')
                if case == 'nested':
                    add('fldChar', 'end')
                if case == 'literal_after':
                    add('t', '1')
                old.getparent().remove(old)
                data = ET.tostring(root)
            out.writestr(name, data)
    result = verify(saved, src)
    checks = result['checks']
    literal = case.startswith('literal_')
    assert checks['page_fields'] == (case in ('word', 'split') or literal)
    assert checks[f'accepted_{where}_text'] == (case in ('word', 'split'))
    assert result['ok'] == (case in ('word', 'split'))
