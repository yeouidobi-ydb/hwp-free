"""Regression coverage for reported Word metadata loss and VML rendering."""
from io import BytesIO
import math
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from docx import Document
from docx.oxml import parse_xml
from PIL import Image
import pytest

from test_docx_to_hwpx import NS, R, SECTION, W, xmlpart
from hwp_docx_ai.docx_math import M
from hwp_docx_ai.docx_vml import V, render_vml
from hwp_docx_ai.hwpx_writer import docx_to_hwpx
from mac_convert import warning_messages


def test_math_fallback_distinguishes_stacked_operands_from_division(tmp_path):
    source, target = tmp_path / 'fraction.docx', tmp_path / 'fraction.hwpx'
    document = Document()
    for kind, enclosed in [('bar', False), ('noBar', False), ('bar', True), ('noBar', True)]:
        fraction = f"""
            <m:f><m:fPr><m:type m:val="{kind}"/></m:fPr>
              <m:num><m:r><m:t>5</m:t></m:r></m:num>
              <m:den><m:r><m:t>2</m:t></m:r></m:den>
            </m:f>"""
        expr = f'<m:d><m:e>{fraction}</m:e></m:d>' if enclosed else fraction
        document.add_paragraph()._p.append(parse_xml(f'<m:oMath xmlns:m="{M}">{expr}</m:oMath>'))
    document.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    texts = [node.text for node in xmlpart(target, SECTION).findall('.//hp:t', NS) if node.text]
    assert texts == ['(5)/(2)', 'stack(5, 2)', '((5)/(2))', '(stack(5, 2))']
    assert [w['fallback'] for w in report['warnings'] if w.get('feature') == 'oMath'] == ['linear_equation_text'] * 4


def test_math_fallback_preserves_script_base_scope(tmp_path):
    def run(text):
        return f'<m:r><m:t>{text}</m:t></m:r>'

    def script(base, kind='sSup'):
        sub = f'<m:sub>{run("i")}</m:sub>' if kind != 'sSup' else ''
        sup = f'<m:sup>{run("2")}</m:sup>' if kind != 'sSub' else ''
        return f'<m:{kind}><m:e>{base}</m:e>{sub}{sup}</m:{kind}>'

    cases = [
        (script(run('x+y')), '(x+y)^(2)'),
        (script(run('x') + run('+') + run('y')), '(x+y)^(2)'),
        (run('x+') + script(run('y')), 'x+y^(2)'),
        (script(f'<m:d><m:e>{run("x+y")}</m:e></m:d>'), '(x+y)^(2)'),
        (script(run('−3')), '(−3)^(2)'),
        (script(script(run('x'))), '(x^(2))^(2)'),
        (script(run('x×y'), 'sSub'), '(x×y)_(i)'),
        (script(run('x/y'), 'sSubSup'), '(x/y)_(i)^(2)'),
        (script(run('x'), 'sSubSup'), 'x_(i)^(2)'),
    ]
    source, target = tmp_path / 'scripts.docx', tmp_path / 'scripts.hwpx'
    document = Document()
    for expr, _ in cases:
        document.add_paragraph()._p.append(parse_xml(f'<m:oMath xmlns:m="{M}">{expr}</m:oMath>'))
    document.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    texts = [node.text for node in xmlpart(target, SECTION).findall('.//hp:t', NS) if node.text]
    assert texts == [expected for _, expected in cases]


def test_math_fallback_keeps_bars_accents_and_group_symbols(tmp_path):
    source, target = tmp_path / 'math.docx', tmp_path / 'math.hwpx'
    document = Document()
    document.add_paragraph()._p.append(parse_xml(f'''
        <m:oMath xmlns:m="{M}">
          <m:bar><m:barPr><m:pos m:val="top"/></m:barPr>
            <m:e><m:box><m:e><m:r><m:t>x</m:t></m:r></m:e></m:box></m:e>
          </m:bar>
          <m:r><m:t>+</m:t></m:r>
          <m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:bar>
          <m:r><m:t>+</m:t></m:r>
          <m:acc><m:accPr><m:chr m:val="&#770;"/></m:accPr><m:e><m:r><m:t>z</m:t></m:r></m:e></m:acc>
          <m:r><m:t>+</m:t></m:r>
          <m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/></m:groupChrPr>
            <m:e><m:r><m:t>u+v</m:t></m:r></m:e>
          </m:groupChr>
        </m:oMath>'''))
    document.add_paragraph()._p.append(parse_xml(f'''
        <m:oMath xmlns:m="{M}">
          <m:borderBox><m:borderBoxPr><m:strikeBLTR m:val="on"/></m:borderBoxPr>
            <m:e><m:r><m:t>a</m:t></m:r></m:e>
          </m:borderBox>
        </m:oMath>'''))
    document.save(source)
    report = docx_to_hwpx(source, target)
    assert report['verification']['checks']['source_docx_semantics']
    texts = [node.text for node in xmlpart(target, SECTION).findall('.//hp:t', NS) if node.text]
    assert texts == ['overline(x)+underline(y)+hat(z)+undergroup[⏟](u+v)', '[borderBox](a)']
    equation_warnings = [w for w in report['warnings'] if w.get('fallback') == 'linear_equation_text']
    assert 'unsupported_constructs' not in equation_warnings[0]
    assert equation_warnings[1]['unsupported_constructs'] == ['borderBox']
    assert any('기호나 구조' in message for message in warning_messages(equation_warnings))


@pytest.mark.parametrize('encoding', ['simple', 'complex', 'relationship'])
def test_hyperlink_metadata_warns_and_keeps_url_and_display(tmp_path, encoding):
    source, target = tmp_path / 'link.docx', tmp_path / 'link.hwpx'
    url = 'https://example.com/report'
    document = Document()
    paragraph = document.add_paragraph()
    metadata = {'tooltip', 'target_frame'}
    if encoding == 'relationship':
        rid = document.part.relate_to(url, R + '/hyperlink', is_external=True)
        payload = f'''<w:hyperlink xmlns:w="{W}" xmlns:r="{R}" r:id="{rid}"
          w:tooltip="Link help" w:tgtFrame="_blank" w:docLocation="page2"><w:r><w:t>link text</w:t></w:r></w:hyperlink>'''
        metadata.add('document_location')
    elif encoding == 'simple':
        instruction = rf'HYPERLINK "{url}" \o "Link help" \t "_blank"'
        payload = f'''<w:fldSimple xmlns:w="{W}" w:instr='{instruction}'><w:r><w:t>link text</w:t></w:r></w:fldSimple>'''
    else:
        instruction = rf'HYPERLINK "{url}" \o "Link help" \n \m'
        payload = f'''<w:smartTag xmlns:w="{W}">
            <w:r><w:fldChar w:fldCharType="begin"/></w:r>
            <w:r><w:instrText>{instruction}</w:instrText></w:r>
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            <w:r><w:t>link text</w:t></w:r>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:smartTag>'''
        metadata.add('image_map')
    paragraph._p.append(parse_xml(payload))
    document.save(source)
    report = docx_to_hwpx(source, target)
    semantic = report['verification']['semantic_comparison']
    assert semantic['equal'] and not semantic['full_text_fidelity']
    warnings = [warning for warning in semantic['source_degradations'] if warning['feature'] == 'hyperlink_metadata']
    assert len(warnings) == 1 and set(warnings[0]['metadata']) == metadata
    assert '화면 설명과 열기 위치' in warning_messages(warnings)[0]
    section = xmlpart(target, SECTION)
    assert [node.text for node in section.findall('.//hp:stringParam[@name="Path"]', NS)] == [url]
    assert [node.text for node in section.findall('.//hp:t', NS) if node.text] == ['link text']


def _render(shape):
    return render_vml(ET.fromstring(shape), None)


def test_compact_vml_path_matches_spaced_commands():
    template = (f'<v:shape xmlns:v="{V}" style="width:3pt;height:3pt" coordsize="300,300" '
                'stroked="f" path="{path}"/>')
    spaced = _render(template.format(path='m 0,0 l 300,0 150,300 x e'))
    compact = _render(template.format(path='m0,0l300,0 150,300xe'))
    assert spaced == compact


@pytest.mark.parametrize('weight', [0.01, 0.2, 0.32])
@pytest.mark.parametrize('end', ['80pt,0', '0,80pt'])
def test_thin_vml_stroke_fills_its_single_pixel_viewport(weight, end):
    png, width, height, _ = _render(
        f'<v:line xmlns:v="{V}" from="0,0" to="{end}" strokeweight="{weight}pt"/>')
    vertical = end.startswith('0,')
    extent = (width, height) if vertical else (height, width)
    assert extent == (round(weight * 12700), round((80 + weight) * 12700))
    with Image.open(BytesIO(png)) as image:
        pixels = (image.width, image.height) if vertical else (image.height, image.width)
        assert pixels == (1, math.ceil((80 + weight) * 3))
        assert image.getpixel((image.width // 2, image.height // 2))[3] >= 180


def test_sum_warnings_follow_only_emitted_result_text(tmp_path):
    def text(value):
        return f'<w:r><w:t xml:space="preserve">{value}</w:t></w:r>'

    def marker(kind):
        return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'

    def simple(value):
        return f'<w:fldSimple w:instr=" =SUM(ABOVE) ">{value}</w:fldSimple>'

    def complex_sum(value, nested=''):
        command = '<w:r><w:instrText>=su</w:instrText></w:r><w:r><w:instrText>m (ABOVE)</w:instrText></w:r>'
        body = marker('separate') + value if value is not None else ''
        return marker('begin') + command + nested + body + marker('end')

    rows = [
        (simple('') + text('42') + complex_sum(text('0')), '420', [False, True]),
        (complex_sum(None) + text('7'), '7', [False]),
        (complex_sum('') + simple(text('0')), '0', [False, True]),
        (simple(text('   ')) + complex_sum(text('')), '   ', [False, False]),
        (complex_sum(text('-') + text('1,230.00')), '-1,230.00', [True]),
        (complex_sum('', simple(text('9'))) + text('8'), '8', [False, False]),
        (complex_sum(simple(text('3'))), '3', [True, True]),
        (simple('') + '<w:fldSimple w:instr=" REF item ">' + text('11') + '</w:fldSimple>', '11', [False]),
    ]
    source, target = tmp_path / 'sums.docx', tmp_path / 'sums.hwpx'
    doc = Document()
    table = doc.add_table(rows=len(rows), cols=1)
    for row, (content, _, _) in zip(table.rows, rows):
        p = row.cells[0].paragraphs[0]._p
        p.extend(parse_xml(f'<w:p xmlns:w="{W}">{content}</w:p>'))
    doc.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    cells = xmlpart(target, SECTION).findall('.//hp:tc', NS)
    assert [''.join(t.text or '' for t in cell.findall('.//hp:t', NS)) for cell in cells] == [r[1] for r in rows]
    fields = [item for item in report['warnings'] if item.get('feature') in ('field', 'field_without_result')]
    assert fields[-1]['instruction'].strip() == 'REF item' and 'has_cached_result' not in fields[-1]
    sums = fields[:-1]
    assert [item['has_cached_result'] for item in sums] == [flag for _, _, flags in rows for flag in flags]
    assert all(item['recalculated'] is False for item in sums)
    assert sums[2]['feature'] == 'field_without_result'
    missing, = warning_messages([sums[0], sums[2]])
    saved, = warning_messages([sums[1]])
    legacy, = warning_messages([{'kind': 'degraded_word_feature', 'feature': 'field', 'instruction': '=SUM(A1)'}])
    assert '옮겼습니다' not in missing and '옮겼습니다' not in legacy
    assert '옮겼습니다' in saved and '저장된 결과값' in saved
    assert all('재계산하지 않았습니다' in message for message in (missing, saved, legacy))
    assert set(warning_messages(sums)) == {missing, saved}


def test_nested_page_emits_only_in_visible_field_results(tmp_path):
    def text(value):
        return f'<w:r><w:t>{value}</w:t></w:r>'

    def marker(kind):
        return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'

    def instruction(value):
        return f'<w:r><w:instrText>{value}</w:instrText></w:r>'

    def field(command, cache):
        return marker('begin') + command + marker('separate') + cache + marker('end')

    pages = ['<w:fldSimple w:instr=" PAGE ">' + text('1') + '</w:fldSimple>',
             field(instruction(' PA') + instruction('GE '), text('1'))]
    document = Document()
    table = document.add_table(rows=2, cols=4)
    for row, page in zip(table.rows, pages):
        cases = [field(instruction(' = ') + page + instruction(' + 1 '), text('2')),
                 field(instruction(' PAGE '), page), field(instruction(' REF x '), page), page]
        for cell, payload in zip(row.cells, cases):
            content = text('A') + payload + text('B')
            cell.paragraphs[0]._p.extend(parse_xml(f'<w:p xmlns:w="{W}">{content}</w:p>'))
    source, target = tmp_path / 'fields.docx', tmp_path / 'fields.hwpx'
    document.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    assert len([w for w in report['warnings'] if w.get('feature') == 'field']) == 4
    cells = xmlpart(target, SECTION).findall('.//hp:tc', NS)
    def events(cell):
        return [n.get('numType') if n.tag.endswith('}autoNum') else n.text
                for n in cell.iter() if n.tag.endswith(('}t', '}autoNum'))]
    assert [events(cell) for cell in cells] == ([['A', '2', 'B']] + [['A', 'PAGE', 'B']] * 3) * 2


def test_dynamic_hyperlink_never_uses_a_partial_address(tmp_path):
    def marker(kind):
        return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'

    def command(value):
        return f'<w:r><w:instrText>{value}</w:instrText></w:r>'

    def field(instruction, result):
        return marker('begin') + instruction + marker('separate') + result + marker('end')

    def text(value):
        return f'<w:r><w:t>{value}</w:t></w:r>'

    base = 'https://example.invalid/'
    prefix = command(' HYPER') + command('LINK "' + base)
    suffix = command('" ')
    label = text('링크')
    dynamic = [f'<w:fldSimple w:instr=" DOCPROPERTY Ref ">{text("r42")}</w:fldSimple>',
               field(command(' DOCPROPERTY Ref '), text('r42')),
               marker('begin') + command(' DOCPROPERTY Ref ') + marker('end'),
               field(command(' PAGE '), text('1'))]
    static = prefix + command('r42') + suffix
    cases = [field(prefix + inner + suffix, label) for inner in dynamic]
    cases.append(field(static + command(r' \l "') + dynamic[0] + suffix, label))
    cases.extend([field(static, field(command(' REF title '), label)), field(static, label),
                  field(static + command(r' \o "') + dynamic[0] + suffix, label)])
    document = Document()
    table = document.add_table(rows=len(cases), cols=1)
    for row, payload in zip(table.rows, cases):
        row.cells[0].paragraphs[0]._p.extend(parse_xml(f'<w:p xmlns:w="{W}">{payload}</w:p>'))
    source, target = tmp_path / 'links.docx', tmp_path / 'links.hwpx'
    document.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    cells = xmlpart(target, SECTION).findall('.//hp:tc', NS)
    assert [''.join(t.text or '' for t in cell.findall('.//hp:t', NS)) for cell in cells] == ['링크'] * len(cases)
    assert [len(c.findall('.//hp:fieldBegin[@type="HYPERLINK"]', NS)) for c in cells] == [0] * 5 + [1] * 3
    assert [t.text for c in cells for t in c.findall('.//hp:stringParam[@name="Path"]', NS)] == [base + 'r42'] * 3
    warnings = [w for w in report['warnings'] if w.get('feature') == 'dynamic_hyperlink']
    assert len(warnings) == 5
    assert '주소' in warning_messages(warnings)[0]


def test_rich_text_does_not_inherit_a_nested_checkbox_state(tmp_path):
    w14 = 'http://schemas.microsoft.com/office/word/2010/wordml'

    def wrap(props, content):
        return f'<w:sdt><w:sdtPr>{props}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>'

    def text(value):
        return f'<w:r><w:t>{value}</w:t></w:r>'

    doc = Document()
    expected = []
    for state, literal, display in [('1', '☐', '☑'), ('0', '☑', '☐')]:
        checkbox = wrap(f'<w14:checkbox><w14:checked w14:val="{state}"/></w14:checkbox>', text(literal))
        content = text('A' + literal + 'B') + checkbox + text('C')
        for depth in range(3):
            if depth:
                content = wrap('<w:richText/>', content)
            doc.add_paragraph()._p.extend(parse_xml(f'<w:p xmlns:w="{W}" xmlns:w14="{w14}">{content}</w:p>'))
            expected.append('A' + literal + 'B' + display + 'C')
    source, target = tmp_path / 'checks.docx', tmp_path / 'checks.hwpx'
    doc.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    paragraphs = xmlpart(target, SECTION).findall('hp:p', NS)
    assert [''.join(t.text or '' for t in p.findall('.//hp:t', NS)) for p in paragraphs] == expected


def test_hidden_text_warning_follows_effective_output_without_disclosing_text(tmp_path):
    import json
    from docx.enum.style import WD_STYLE_TYPE

    source = tmp_path / 'runs.docx'
    marker = 'internal-content-36'
    doc = Document()
    hidden = doc.styles.add_style('HiddenChar', WD_STYLE_TYPE.CHARACTER)
    hidden.font.hidden = True
    child = doc.styles.add_style('Derived', WD_STYLE_TYPE.CHARACTER)
    child.base_style = hidden
    toggled = doc.styles.add_style('VisibleAgain', WD_STYLE_TYPE.CHARACTER)
    toggled.base_style = child
    toggled.font.hidden = True
    paragraph = doc.styles.add_style('HiddenParagraph', WD_STYLE_TYPE.PARAGRAPH)
    paragraph.font.hidden = True
    p = doc.add_paragraph()
    p.add_run('plain')
    p.add_run('off', style=child).font.hidden = False
    p.add_run('visible', style=toggled)
    p.add_run('').font.hidden = True
    p.add_run('  ').font.hidden = True
    p._p.extend(parse_xml(f'''<w:p xmlns:w="{W}">
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:rPr><w:vanish/></w:rPr><w:instrText> PAGE </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:rPr><w:vanish/></w:rPr><w:t>1</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'''))
    doc.save(source)
    control = docx_to_hwpx(source, tmp_path / 'visible.hwpx')
    assert control['published'] and not any(w.get('feature') == 'hidden_text' for w in control['warnings'])
    for case in ('direct', 'inherited', 'paragraph'):
        p = doc.add_paragraph(style=paragraph if case == 'paragraph' else None)
        for _ in range(2):
            r = p.add_run(marker, style=child if case == 'inherited' else None)
            if case == 'direct':
                r.font.hidden = True
        doc.save(source)
        target = tmp_path / f'{case}.hwpx'
        report = docx_to_hwpx(source, target)
        assert report['published'] and report['verification']['checks']['source_docx_semantics']
        assert sum((t.text or '').count(marker) for t in xmlpart(target, SECTION).findall('.//hp:t', NS)) == 2
        warning, = [w for w in report['warnings'] if w.get('feature') == 'hidden_text']
        assert warning['reason'] == 'HIDDEN_TEXT_MAY_BE_VISIBLE'
        assert marker not in json.dumps(report['warnings'])
        messages = warning_messages([{'code': 'x' * 600}, warning, warning])
        assert '숨김' in messages[0] and sum('숨김' in msg for msg in messages) == 1
        p._p.getparent().remove(p._p)


def test_move_history_keeps_only_destination_text(tmp_path):
    source, target = tmp_path / 'moves.docx', tmp_path / 'moves.hwpx'
    doc = Document()
    p = doc.add_paragraph('A')
    p._p.extend(parse_xml(f'''<w:p xmlns:w="{W}">
        <w:moveFromRangeStart w:id="1" w:name="M" w:author="A"/>
        <w:moveFrom w:id="2" w:author="A"><w:r><w:t>7</w:t></w:r></w:moveFrom>
        <w:moveFromRangeEnd w:id="1"/>
        <w:r><w:t>B</w:t></w:r>
        <w:moveToRangeStart w:id="3" w:name="M" w:author="A"/>
        <w:moveTo w:id="4" w:author="A"><w:r><w:t>7</w:t></w:r></w:moveTo>
        <w:moveToRangeEnd w:id="3"/></w:p>'''))
    cell = doc.add_table(1, 1).cell(0, 0)
    cell.paragraphs[0]._p.extend(parse_xml(f'''<w:p xmlns:w="{W}">
        <w:moveFrom w:id="5" w:author="A"><w:r><w:delText>8</w:delText></w:r></w:moveFrom>
        <w:r><w:t>C</w:t></w:r>
        <w:moveTo w:id="6" w:author="A"><w:r><w:t>8</w:t></w:r></w:moveTo></w:p>'''))
    doc.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    assert ''.join(t.text or '' for t in xmlpart(target, SECTION).findall('.//hp:t', NS)) == 'AB7C8'
    warning, = [w for w in report['warnings'] if w.get('feature') == 'move_revision']
    assert warning['reason'] == 'MOVE_HISTORY_NOT_PRESERVED'
    assert '이동 이력' in warning_messages([warning])[0]


def test_tracked_row_deletion_is_distinct_from_run_and_historical_deletion(tmp_path):
    source, target = tmp_path / 'rows.docx', tmp_path / 'rows.hwpx'
    doc = Document()
    table = doc.add_table(rows=4, cols=2)
    for i, row in enumerate(table.rows):
        for j, cell in enumerate(row.cells):
            cell.text = f'{i}{j}'
    table.rows[0]._tr.get_or_add_trPr().append(parse_xml(
        f'<w:trPrChange xmlns:w="{W}" w:id="1" w:author="A"><w:trPr>'
        '<w:del w:id="2" w:author="A"/></w:trPr></w:trPrChange>'))
    for row in (1, 2):
        p = table.cell(row, 0).paragraphs[0]
        p.clear()
        p._p.append(parse_xml(f'<w:del xmlns:w="{W}" w:id="{row + 2}" w:author="A">'
                              '<w:r><w:delText>REMOVED</w:delText></w:r></w:del>'))
    table.rows[1]._tr.get_or_add_trPr().append(parse_xml(f'<w:del xmlns:w="{W}" w:id="5" w:author="A"/>'))
    table.rows[3]._tr.get_or_add_trPr().append(parse_xml(f'<w:ins xmlns:w="{W}" w:id="6" w:author="A"/>'))
    doc.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    rows = xmlpart(target, SECTION).findall('.//hp:tbl/hp:tr', NS)
    assert [[''.join(t.text or '' for t in cell.findall('.//hp:t', NS))
             for cell in row.findall('hp:tc', NS)] for row in rows] == [['00', '01'], ['', '21'], ['30', '31']]
    warning, = [w for w in report['warnings'] if w.get('feature') == 'table_row_revision']
    assert 'REMOVED' not in str(report['warnings'])
    assert '행' in warning_messages([warning])[0]


@pytest.mark.parametrize('case', ['continuation', 'unrelated', 'restart', 'all'])
def test_tracked_row_deletion_protects_surviving_merge_owner(tmp_path, case):
    source, target = tmp_path / 'rows.docx', tmp_path / 'rows.hwpx'
    doc = Document()
    table = doc.add_table(rows=4, cols=2)
    for i, row in enumerate(table.rows):
        row.cells[1].text = f'R{i}'
    if case == 'restart':
        table.cell(0, 0).merge(table.cell(1, 0))
        table.cell(2, 0).merge(table.cell(3, 0))
    elif case != 'all':
        table.cell(0, 0).merge(table.cell(2 if case == 'continuation' else 1, 0))
    for i in range(4) if case == 'all' else [1 if case == 'continuation' else 2]:
        table.rows[i]._tr.get_or_add_trPr().append(parse_xml(f'<w:del xmlns:w="{W}" w:id="{i}" w:author="A"/>'))
    doc.save(source)
    report = docx_to_hwpx(source, target)
    if case in ('restart', 'all'):
        assert not report['published'] and not target.exists()
        assert 'tracked row deletion' in report['error']['message']
    else:
        assert report['published']
        tbl = xmlpart(target, SECTION).find('.//hp:tbl', NS)
        assert tbl.get('rowCnt') == '3'
        assert tbl.find('hp:tr/hp:tc/hp:cellSpan', NS).get('rowSpan') == '2'


def test_picture_transform_warning_distinguishes_identity_and_orientation(tmp_path):
    data = BytesIO()
    Image.new('RGB', (5, 2), 'blue').save(data, 'PNG')
    source, target = tmp_path / 'turn.docx', tmp_path / 'turn.hwpx'
    doc = Document()
    for attrs in ({'rot': '0', 'flipH': 'false', 'flipV': '0'}, {'rot': '5400000', 'flipV': '1'}):
        image = doc.add_picture(data)
        image._inline.find('.//{*}xfrm').attrib.update(attrs)
    doc.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    warning, = [w for w in report['warnings'] if w.get('feature') == 'image_transform']
    assert warning['attributes'] == ['rot', 'flipV']
    for alert in (warning, {'code': 'IMAGE_TRANSFORM_NOT_APPLIED'},
                  {'kind': 'degraded_word_feature', 'feature': 'image_transform'}):
        message, = warning_messages([alert, alert])
        assert '회전' in message and '반전' in message and '반영되지' in message


def test_math_fallback_distinguishes_degree_and_honors_hidden_limits(tmp_path):
    def run(text):
        return f'<m:r><m:t>{text}</m:t></m:r>'

    def radical(degree='', hide=None):
        prop = f'<m:degHide m:val="{hide}"/>' if hide is not None else ''
        return (f'<m:rad><m:radPr>{prop}</m:radPr><m:deg>{run(degree) if degree else ""}</m:deg>'
                f'<m:e>{run("8")}</m:e></m:rad>')

    def limits(flags):
        return (f'<m:nary><m:naryPr><m:chr m:val="∑"/>{flags}</m:naryPr>'
                f'<m:sub>{run("i=1")}</m:sub><m:sup>{run("n")}</m:sup><m:e>{run("x")}</m:e></m:nary>')

    cases = [
        (radical(), '√(8)'),
        (f'<m:d><m:e>{run("3")}</m:e></m:d>' + radical(), '(3)√(8)'),
        (radical('3'), 'root[3](8)'),
        (radical('n+1', '0'), 'root[n+1](8)'),
        (radical('3', '1'), '√(8)'),
        (radical('hidden', 'true'), '√(8)'),
        (limits(''), '∑_(i=1)^(n)(x)'),
        (limits('<m:subHide m:val="1"/><m:supHide m:val="0"/>'), '∑^(n)(x)'),
        (limits('<m:subHide m:val="off"/><m:supHide m:val="on"/>'), '∑_(i=1)(x)'),
        (limits('<m:subHide/><m:supHide m:val="true"/>'), '∑(x)'),
    ]
    source, target = tmp_path / 'roots.docx', tmp_path / 'roots.hwpx'
    doc = Document()
    for expr, _ in cases:
        doc.add_paragraph()._p.append(parse_xml(f'<m:oMath xmlns:m="{M}">{expr}</m:oMath>'))
    doc.save(source)
    report = docx_to_hwpx(source, target)
    assert report['published'] and report['verification']['checks']['source_docx_semantics']
    texts = [t.text for t in xmlpart(target, SECTION).findall('.//hp:t', NS) if t.text]
    assert texts == [expected for _, expected in cases]
    assert [w['fallback'] for w in report['warnings'] if w.get('feature') == 'oMath'] == ['linear_equation_text'] * len(cases)
