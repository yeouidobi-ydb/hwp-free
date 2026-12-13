"""A Word page count cache must never turn into a printed page count."""
from docx import Document
from docx.oxml import parse_xml
import pytest

from test_docx_to_hwpx import NS, SECTION, W, rewrite, xmlpart
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from hwp_docx_ai.verify_hwpx import verify_hwpx


def field(name, form):
    if form == 'simple':
        return f'<w:fldSimple w:instr="{name}"><w:r><w:t>1</w:t></w:r></w:fldSimple>'
    result = ('<w:fldChar w:fldCharType="separate"/><w:t>1</w:t>'
              if form == 'complex' else '')
    return (f'<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> {name[:2]}</w:instrText>'
            f'<w:instrText>{name[2:]} </w:instrText>{result}<w:fldChar w:fldCharType="end"/></w:r>')


@pytest.mark.parametrize('form', ['simple', 'complex', 'no_cache'])
def test_page_count_rejects_stale_cache(tmp_path, form):
    source, target = tmp_path / 'pages.docx', tmp_path / 'pages.hwpx'
    doc = Document()
    doc.add_paragraph('A')
    doc.add_page_break()
    doc.add_paragraph('B')
    footer = doc.sections[0].footer.paragraphs[0]
    footer.add_run('발행 1 · ')
    tokens = (field('PAGE', form) + '<w:r><w:t> / </w:t></w:r>'
              + field('numPages', form) + '<w:r><w:t> 끝</w:t></w:r>')
    footer._p.extend(parse_xml(f'<w:p xmlns:w="{W}">{tokens}</w:p>'))
    doc.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    output = xmlpart(target, SECTION).find('.//hp:footer', NS)
    assert [n.get('numType') for n in output.findall('.//hp:autoNum', NS)] == ['PAGE', 'TOTAL_PAGE']
    assert ''.join(output.itertext()) == '발행 1 ·  /  끝'
    assert not any(w.get('feature') == 'field' for w in report['warnings'])

    def stale_count(root):
        ctrl = root.find('.//hp:autoNum[@numType="TOTAL_PAGE"]', NS).getparent()
        ctrl.clear()
        ctrl.tag = '{%s}t' % NS['hp']
        ctrl.text = '1'

    corrupt = tmp_path / 'stale.hwpx'
    rewrite(target, corrupt, stale_count, SECTION)
    assert not verify_hwpx(corrupt, source_docx=source)['checks']['source_docx_semantics']


def test_total_does_not_swallow_text_or_leak_from_another_field(tmp_path):
    source, target = tmp_path / 'nested.docx', tmp_path / 'nested.hwpx'
    doc = Document()
    total = field('NUMPAGES', 'simple')
    payload = (field('PAGE', 'simple') + '<w:r><w:t> / 총 </w:t></w:r>' + total
               + '<w:r><w:t>쪽, 1 / 1</w:t></w:r>'
               + '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText> = </w:instrText></w:r>'
               + total + '<w:r><w:fldChar w:fldCharType="separate"/><w:t>22</w:t>'
                         '<w:fldChar w:fldCharType="end"/></w:r>')
    doc.add_paragraph()._p.extend(parse_xml(f'<w:p xmlns:w="{W}">{payload}</w:p>'))
    doc.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    assert ''.join(xmlpart(target, SECTION).itertext()) == ' / 총 쪽, 1 / 122'
    assert len(xmlpart(target, SECTION).findall('.//hp:autoNum[@numType="TOTAL_PAGE"]', NS)) == 1


def test_reverse_total_and_resave(tmp_path):
    from test_hwpx_revisions_charts import convert_to_docx, package, para, verify
    from lxml import etree

    source, docx, saved, wrong = (tmp_path / name for name in ('input.hwpx', 'doc.docx', 'saved.docx', 'bad.docx'))
    controls = para('<ctrl><autoNum numType="PAGE"/></ctrl><t> / </t>'
                    '<ctrl><autoNum numType="TOTAL_PAGE"/></ctrl>')
    package(source, para('<ctrl><footer applyPageType="BOTH"><subList>' + controls
                         + '</subList></footer></ctrl><t>body</t>'))
    convert_to_docx(source, docx)
    assert verify(docx, source)['ok']
    part = 'word/footer1.xml'
    fields = xmlpart(docx, part).findall('.//w:fldSimple', NS)
    assert [n.get(f'{{{W}}}instr').strip() for n in fields] == ['PAGE', 'NUMPAGES']

    def expand(root, name):
        old = root.findall('.//w:fldSimple', NS)[-1]
        run = etree.fromstring(f'<w:p xmlns:w="{W}">{field(name, "complex")}</w:p>')[0]
        old.getparent().replace(old, run)

    rewrite(docx, saved, lambda root: expand(root, 'NUMPAGES'), part)
    assert verify(saved, source)['ok']
    rewrite(docx, wrong, lambda root: expand(root, 'PAGE'), part)
    assert not verify(wrong, source)['checks']['page_fields']

    def swap(root):
        first, second = root.findall('.//w:fldSimple', NS)
        first.set(f'{{{W}}}instr', ' NUMPAGES ')
        second.set(f'{{{W}}}instr', ' PAGE ')

    swapped = tmp_path / 'swapped.docx'
    rewrite(docx, swapped, swap, part)
    assert not verify(swapped, source)['checks']['page_fields']


def test_rewrite_footer_keeps_number_formats_separate():
    from hwp_docx_ai import hwpx_rt_stories as stories
    from lxml import etree

    word = parse_xml(f'<w:p xmlns:w="{W}">{field("PAGE", "simple")}'
                     f'<w:r><w:t>/</w:t></w:r>{field("NUMPAGES", "complex")}</w:p>')
    para = etree.fromstring(f'<hp:p xmlns:hp="{NS["hp"]}"><hp:run>'
                            '<hp:ctrl><hp:autoNum numType="PAGE" num="3"/></hp:ctrl>'
                            '<hp:t>/</hp:t><hp:ctrl><hp:autoNum numType="TOTAL_PAGE" num="4"/></hp:ctrl>'
                            '</hp:run></hp:p>')
    tokens = stories.word_paragraph_tokens(word)
    assert stories.template_paragraph_tokens(para) == tokens == (('page',), '/', ('numpages',))
    stories._write_tokens(para, ['A', *tokens])
    assert stories.template_paragraph_tokens(para) == ('A', *tokens)
    assert [n.get('num') for n in para.findall('.//hp:autoNum', NS)] == ['3', '4']
