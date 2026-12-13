"""Unbookmarked drawing paragraphs are still insertion boundaries."""
from hashlib import sha256
from io import BytesIO
from zipfile import ZipFile

from docx import Document
from PIL import Image
from lxml import etree as ET
import pytest

from test_rt_row_objects import invoke


@pytest.mark.parametrize('image', [True, False])
@pytest.mark.parametrize('side', ['before', 'after', 'both', 'multiple'])
def test_insert_plain_paragraph_next_to_body_picture(tmp_path, image, side):
    seed, tpl, prep, edit, output, back = [
        tmp_path / p for p in ('seed.docx', 'tpl.hwpx', 'form.docx', 'edit.docx', 'out.hwpx', 'back.docx')]
    word = Document()
    for value in ('first', 'left', '100', 'right', 'last'):
        word.add_paragraph(value)
    if image:
        buf = BytesIO()
        Image.new('RGB', (24, 16), '#884400').save(buf, format='PNG')
        word.paragraphs[2].add_run().add_picture(buf)
    word.save(seed)
    invoke('docx-to-hwpx', seed, '-o', tpl)
    invoke('convert', tpl, '--roundtrip-anchors', '-o', prep)
    doc = Document(prep)
    target = doc.paragraphs[2]
    assert target.text == '100'
    if side in ('before', 'both', 'multiple'):
        target.insert_paragraph_before('-701')
    if side == 'multiple':
        target.insert_paragraph_before('250')
    if side in ('after', 'both'):
        next(p for p in doc.paragraphs if p.text == 'right').insert_paragraph_before('0.005')
    doc.save(edit)
    hashes = [sha256(p.read_bytes()).digest() for p in (seed, tpl, prep, edit)]
    expected = [p.text for p in doc.paragraphs]
    report = invoke('roundtrip', edit, '--template', tpl, '-o', output)
    assert report['ok'] and not report['unapplied']
    with ZipFile(tpl) as original, ZipFile(output) as restored:
        section = 'Contents/section0.xml'
        src = ET.fromstring(original.read(section))
        dst = ET.fromstring(restored.read(section))
        paras = dst.findall('{*}p')
        assert [''.join(p.itertext('{*}t')) for p in paras] == expected
        assert [i for i, p in enumerate(paras) if p.find('.//{*}pic') is not None] == (
            [expected.index('100')] if image else [])
        assert [dict(pic.attrib) for pic in dst.iter('{*}pic')] == [dict(pic.attrib) for pic in src.iter('{*}pic')]
        assert {n: original.read(n) for n in original.namelist() if n.startswith('BinData/')} == {
            n: restored.read(n) for n in restored.namelist() if n.startswith('BinData/')}
    invoke('convert', output, '--roundtrip-anchors', '-o', back)
    reopened = Document(back)
    assert [p.text for p in reopened.paragraphs] == expected
    assert len(reopened.inline_shapes) == int(image)
    assert [sha256(p.read_bytes()).digest() for p in (seed, tpl, prep, edit)] == hashes


@pytest.mark.parametrize('index', [2, 3, 4])
@pytest.mark.parametrize('partial', [False, True])
def test_body_insertion_cannot_use_textbox_bookmark(tmp_path, index, partial):
    import test_mode_a_objects as fixtures

    seed, tpl, prep, edit, output = [
        tmp_path / n for n in ('s.docx', 'tpl.hwpx', 'form.docx', 'edit.docx', 'out.hwpx')]
    start = '<w:r><w:drawing><wp:anchor'
    end = '</w:drawing></w:r>'
    shape = start + fixtures.BODY.split(start)[1].split(end)[0] + end
    body = ''.join('<w:p><w:r><w:t>' + text + '</w:t></w:r>' +
                   (shape if text == 'middle' else '') + '</w:p>'
                   for text in ['first', 'left', 'middle', 'right'])
    fixtures.synthetic_docx(seed, body)
    tpl.write_bytes(fixtures.HW._Writer(fixtures.read_docx(seed, rich_objects=True)).build())
    invoke('convert', tpl, '--roundtrip-anchors', '-o', prep)
    doc = Document(prep)
    doc.paragraphs[index].insert_paragraph_before('-701')
    doc.save(edit)
    output.write_bytes(b'previous')
    report = invoke('roundtrip', edit, '--template', tpl, '-o', output, '--overwrite',
                    *(['--allow-partial'] if partial else []), success=index != 3 or partial)
    if index == 3:
        assert any(x['reason'] == 'PARAGRAPH_INSERT_LOCATION_AMBIGUOUS' for x in report['unapplied'])
        if not partial:
            assert output.read_bytes() == b'previous'
            return
    else:
        assert not report['unapplied']
    with ZipFile(output) as z:
        xml = ET.fromstring(z.read('Contents/section0.xml'))
        rect, = xml.iter('{*}rect')
        assert ''.join(rect.itertext('{*}t')) == '상자 안'
        texts = [''.join(p.itertext('{*}t')) for p in xml.findall('{*}p')]
        expected = ['first', 'left', 'middle상자 안', 'right']
        if index != 3:
            expected.insert(2 if index == 2 else 3, '-701')
        assert texts == expected


@pytest.mark.parametrize(('tag', 'printable', 'text'), [
    ('checkBtn', '1', '☐ X'), ('checkBtn', '1', '☑ X'), ('radioBtn', '1', 'ordinary'), ('radioBtn', '1', '○ X'),
    ('radioBtn', '0', 'ordinary'), ('edit', '0', 'ordinary')])
@pytest.mark.parametrize('index', [2, 3])
def test_plain_insert_preserves_exactly_one_named_form_control(tmp_path, tag, printable, text, index):
    hp = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
    seed, plain, tpl, prep, edit, output, back = [
        tmp_path / n for n in ('seed.docx', 'bare.hwpx', 'tpl.hwpx', 'prep.docx', 'edit.docx', 'out.hwpx', 'back.docx')]
    word = Document()
    for label in ('first', 'left', 'target', 'right'):
        word.add_paragraph(label)
    word.save(seed)
    invoke('docx-to-hwpx', seed, '-o', plain)
    with ZipFile(plain) as src, ZipFile(tpl, 'w') as dst:
        for entry in src.infolist():
            data = src.read(entry)
            if entry.filename == 'Contents/section0.xml':
                root = ET.fromstring(data)
                original = next(root.findall(hp + 'p')[2].iter(hp + 't'))
                field = ET.Element(hp + tag, value='UNCHECKED', caption='X', name='named1', printable=printable)
                if printable == '1':
                    original.getparent().replace(original, field)
                else:
                    original.addnext(field)
                data = ET.tostring(root)
            dst.writestr(entry, data)
    invoke('convert', tpl, '--roundtrip-anchors', '-o', prep)
    document = Document(prep)
    document.paragraphs[index].insert_paragraph_before(text)
    document.save(edit)
    report = invoke('roundtrip', edit, '--template', tpl, '-o', output)
    assert not report['unapplied']
    with ZipFile(output) as z:
        root = ET.fromstring(z.read('Contents/section0.xml'))
        button, = root.iter(hp + tag)
        assert button.get('name') == 'named1' and button.get('value') == 'UNCHECKED'
        assert root.findall(hp + 'p')[5-index].find('.//' + hp + tag) is button
        inserted = root.findall(hp + 'p')[index]
        assert ''.join(inserted.itertext(hp + 't')) == text
    invoke('convert', output, '--roundtrip-anchors', '-o', back)
    assert [p.text for p in Document(back).paragraphs] == [p.text for p in document.paragraphs]


@pytest.mark.parametrize(('kind', 'explicit'), [
    ('page', None), ('column', None), (None, None), ('page', True), ('page', False), (None, True)])
@pytest.mark.parametrize('index', [2, 3])
@pytest.mark.parametrize('value', ['-701', ''])
def test_inserted_paragraph_keeps_only_requested_breaks(tmp_path, kind, explicit, index, value):
    seed, bare, tpl, prep, edit, output, back = [
        tmp_path / n for n in ('s.docx', 'bare.hwpx', 'tpl.hwpx', 'prep.docx', 'edit.docx', 'out.hwpx', 'back.docx')]
    word = Document()
    for text in ('first', 'left', '100', 'right', 'last'):
        word.add_paragraph(text)
    word.save(seed)
    invoke('docx-to-hwpx', seed, '-o', bare)
    section = 'Contents/section0.xml'
    with ZipFile(bare) as src, ZipFile(tpl, 'w') as dst:
        for item in src.infolist():
            raw = src.read(item)
            if item.filename == section:
                root = ET.fromstring(raw)
                ps = root.findall('{*}p')
                for i, para in enumerate(ps):
                    para.set('id', str(101 + i))
                if kind:
                    ps[2].set(kind + 'Break', '1')
                raw = ET.tostring(root)
            dst.writestr(item, raw)
    invoke('convert', tpl, '--roundtrip-anchors', '-o', prep)
    doc = Document(prep)
    added = doc.paragraphs[index].insert_paragraph_before(value)
    if explicit is not None:
        added.paragraph_format.page_break_before = explicit
    doc.save(edit)
    expected = [p.text for p in doc.paragraphs]
    cuts = [(expected.index('100'), kind)] if kind else []
    if explicit:
        cuts = sorted(cuts + [(index, 'page')])
    report = invoke('roundtrip', edit, '--template', tpl, '-o', output)
    assert report['ok'] and not report['unapplied']
    with ZipFile(output) as z:
        ps = ET.fromstring(z.read(section)).findall('{*}p')
        assert [''.join(p.itertext('{*}t')) for p in ps] == expected
        ids = [p.get('id') for p in ps]
        assert ids.pop(index) not in ids
        assert ids == ['101', '102', '103', '104', '105']
        header = ET.fromstring(z.read('Contents/header.xml'))
        page_styles = {pr.get('id') for pr in header.iter('{*}paraPr')
                       if pr.find('./{*}breakSetting[@pageBreakBefore="1"]') is not None}
        effective = []
        for i, p in enumerate(ps):
            if p.get('pageBreak') == '1' or p.get('paraPrIDRef') in page_styles:
                effective.append((i, 'page'))
            if p.get('columnBreak') == '1':
                effective.append((i, 'column'))
        assert effective == cuts
    invoke('convert', output, '--roundtrip-anchors', '-o', back)
    reopened = Document(back)
    assert [p.text for p in reopened.paragraphs] == expected
    reopened_cuts = []
    for i, p in enumerate(reopened.paragraphs):
        if p.paragraph_format.page_break_before:
            reopened_cuts.append((i, 'page'))
        for br in p._p.xpath('.//w:br[@w:type="column"]'):
            reopened_cuts.append((i, 'column'))
    assert reopened_cuts == cuts


@pytest.mark.parametrize('direct', [True, False])
@pytest.mark.parametrize('flag', [True, False, None])
def test_insert_before_page_style_keeps_source_style_intact(tmp_path, direct, flag):
    seed, bare, tpl, prep, edit, output, back = [
        tmp_path / n for n in ('s.docx', 'bare.hwpx', 'tpl.hwpx', 'prep.docx', 'edit.docx', 'out.hwpx', 'back.docx')]
    word = Document()
    for text in ('first', 'left', '100', 'right'):
        word.add_paragraph(text)
    word.paragraphs[2].paragraph_format.page_break_before = True
    word.save(seed)
    invoke('docx-to-hwpx', seed, '-o', bare)
    section = 'Contents/section0.xml'
    with ZipFile(bare) as src, ZipFile(tpl, 'w') as dst:
        for item in src.infolist():
            raw = src.read(item)
            if item.filename == section:
                root = ET.fromstring(raw)
                old = root.findall('{*}p')[2]
                old.set('pageBreak', '1' if direct else '0')
                ident = old.get('paraPrIDRef')
                raw = ET.tostring(root)
            dst.writestr(item, raw)
    invoke('convert', tpl, '--roundtrip-anchors', '-o', prep)
    doc = Document(prep)
    assert doc.paragraphs[2].paragraph_format.page_break_before
    target = doc.paragraphs[2]
    for text in ('-701', '0.10'):
        inserted = target.insert_paragraph_before(text)
        if flag is not None:
            inserted.paragraph_format.page_break_before = flag
    doc.save(edit)
    report = invoke('roundtrip', edit, '--template', tpl, '-o', output)
    assert report['ok'] and not report['unapplied']

    def styles(z):
        header = ET.fromstring(z.read('Contents/header.xml'))
        return {p.get('id'): ET.tostring(p, method='c14n') for p in header.iter('{*}paraPr')}

    with ZipFile(tpl) as original, ZipFile(output) as restored:
        before, after = styles(original), styles(restored)
        assert all(after[k] == value for k, value in before.items())
        ps = ET.fromstring(restored.read(section)).findall('{*}p')
        assert ps[4].get('paraPrIDRef') == ident
        if not flag:
            assert ps[2].get('paraPrIDRef') == ps[3].get('paraPrIDRef') != ident
    invoke('convert', output, '--roundtrip-anchors', '-o', back)
    reopened = Document(back)
    assert [p.text for p in reopened.paragraphs] == ['first', 'left', '-701', '0.10', '100', 'right']
    assert [i for i, p in enumerate(reopened.paragraphs)
            if p.paragraph_format.page_break_before] == ([2, 3, 4] if flag else [4])
