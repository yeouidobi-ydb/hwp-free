"""Explicit picture-attribute edits never change image payloads or other cells."""
from contextlib import redirect_stdout
from hashlib import sha256
from io import BytesIO, StringIO
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from docx import Document
from docx.shared import Inches
from lxml import etree as ET
from PIL import Image
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai import hwpx_align
from hwp_docx_ai.cli import main


def cli(*args, ok=True):
    text = StringIO()
    with redirect_stdout(text):
        flags = [] if args[0] == 'verify-hwpx' else ['--verify']
        code = main([str(a) for a in args] + flags + ['--json'])
    assert code == (0 if ok else 1), text.getvalue()
    return json.loads(text.getvalue())


def prepare(folder):
    image = Image.new('RGB', (17, 13), 'red')
    image.paste('blue', (0, 0, 4, 6))
    data = BytesIO()
    image.save(data, 'PNG')
    doc = Document()
    for cell in doc.add_table(1, 2).rows[0].cells:
        p = cell.paragraphs[0]
        p.add_run('100')
        p.add_run().add_picture(data, width=Inches(1), height=Inches(0.5))
    src, base, prepared = [folder / name for name in ('s.docx', 't.hwpx', 'p.docx')]
    doc.save(src)
    cli('docx-to-hwpx', src, '-o', base)
    cli('convert', base, '--roundtrip-anchors', '-o', prepared)
    return base, prepared


def edit(prepared, dst, *, angle='5400000', crop='25%', reset=False):
    with ZipFile(prepared) as source, ZipFile(dst, 'w') as out:
        for part in source.namelist():
            payload = source.read(part)
            if part == 'word/document.xml':
                root = ET.fromstring(payload)
                cell = root.findall('.//{*}tr/{*}tc')[1]
                xf = cell.find('.//{*}xfrm')
                fill = cell.find('.//{*}blipFill')
                if reset:
                    xf.attrib.update({'rot': '0', 'flipH': 'false', 'flipV': '0'})
                    fill.remove(fill.find('{*}srcRect'))
                else:
                    xf.attrib.update({'rot': angle, 'flipH': 'true', 'flipV': '1'})
                    fill.insert(1, ET.Element(fill[0].tag.replace('blip', 'srcRect'), l=crop))
                payload = ET.tostring(root)
            out.writestr(part, payload)


def state(path):
    with ZipFile(path) as z:
        media = {p: z.read(p) for p in z.namelist() if p.startswith('BinData/')}
        root = ET.fromstring(z.read('Contents/section0.xml'))
        return media, list(root.iter('{*}pic'))


def test_picture_edits_are_opt_in_and_local_to_the_second_occurrence(tmp_path):
    base, prepared = prepare(tmp_path)
    src, out = tmp_path / 'e.docx', tmp_path / 'o.hwpx'
    edit(prepared, src)
    hashes = [sha256(p.read_bytes()).digest() for p in (base, prepared, src)]
    args = ['roundtrip', src, '--template', base, '-o', out]
    result = cli(*args, ok=False)
    assert {'PICTURE_CROP_NOT_APPLIED', 'PICTURE_TRANSFORM_NOT_APPLIED'} <= {u['reason'] for u in result['unapplied']}
    assert not out.exists()
    result = cli(*args, '--apply-picture-edits')
    assert result['verification']['ok'] and not result['unapplied']
    assert 'PICTURE_EDITS_DISPLAY_UNVERIFIED' in [w['code'] for w in result['warnings']]
    media, original = state(base)
    updated, pics = state(out)
    assert media == updated and len(media) == 1
    assert ET.tostring(pics[0]) == ET.tostring(original[0])
    assert pics[1].find('{*}rotationInfo').get('angle') == '90'
    assert pics[1].find('{*}flip').attrib == {'horizontal': '1', 'vertical': '1'}
    assert pics[1].find('{*}imgClip').get('left') == '2400'
    assert pics[1].find('{*}imgDim').get('dimwidth') == '9600'
    assert [sha256(p.read_bytes()).digest() for p in (base, prepared, src)] == hashes
    back, reset, restored = tmp_path / 'back.docx', tmp_path / 'reset.docx', tmp_path / 'restored.hwpx'
    cli('convert', out, '--roundtrip-anchors', '-o', back)
    edit(back, reset, reset=True)
    cli('roundtrip', reset, '--template', out, '--apply-picture-edits', '-o', restored)
    media2, final = state(restored)
    assert media2 == media
    assert ET.tostring(final[1]) == ET.tostring(original[1])


def test_rounded_edges_report_requested_and_actual_crop(tmp_path):
    base, prepared = prepare(tmp_path)
    src, out = tmp_path / 'e.docx', tmp_path / 'o.hwpx'
    edit(prepared, src, crop='12.5%')
    result = cli('roundtrip', src, '--template', base, '--apply-picture-edits', '-o', out)
    warning = next(w for w in result['warnings'] if w['code'] == 'PICTURE_CROP_ROUNDED')
    assert warning['unit'] == '0.001%'
    row, = warning['items']
    assert row['picture'] == 2 and row['requested']['l'] == 12500
    back = tmp_path / 'back.docx'
    cli('convert', out, '-o', back)
    with ZipFile(back) as z:
        rect = ET.fromstring(z.read('word/document.xml')).find('.//{*}srcRect')
        assert int(rect.get('l')) == row['projected']['l'] != 12500


@pytest.mark.parametrize('change', [{'angle': '30000'}, {'crop': '100%'}, {'crop': '-10%'}, {'crop': 'bad'}])
def test_inexact_or_invalid_picture_edits_are_refused(tmp_path, change):
    base, prepared = prepare(tmp_path)
    src, out = tmp_path / 'e.docx', tmp_path / 'o.hwpx'
    edit(prepared, src, **change)
    result = cli('roundtrip', src, '--template', base, '--apply-picture-edits', '-o', out, ok=False)
    assert 'PICTURE_TRANSFORM_NOT_APPLIED' in [u['reason'] for u in result['unapplied']]
    assert not out.exists()


def test_reprojection_gate_detects_wrong_picture_despite_identical_bytes(tmp_path, monkeypatch):
    base, prepared = prepare(tmp_path)
    src, out = tmp_path / 'e.docx', tmp_path / 'o.hwpx'
    edit(prepared, src)
    convert = hwpx_align.reconvert_package

    def swap(data):
        parts = convert(data)
        root = ET.fromstring(parts['word/document.xml'])
        a, b = list(root.iter('{*}xfrm'))
        a.set('rot', b.attrib.pop('rot'))
        parts['word/document.xml'] = ET.tostring(root)
        return parts

    monkeypatch.setattr(hwpx_align, 'reconvert_package', swap)
    result = cli('roundtrip', src, '--template', base, '--apply-picture-edits', '--allow-partial', '-o', out, ok=False)
    assert 'TEXT_NOT_CONSERVED' in [u['reason'] for u in result['unapplied']]
    assert not out.exists()


@pytest.mark.parametrize('attribute', ['flip', 'rotationInfo', 'imgClip', 'imgDim', 'sz'])
def test_new_document_checks_picture_settings_at_each_cell(tmp_path, attribute):
    base, prepared = prepare(tmp_path)
    src, out, changed = (tmp_path / name for name in ('edited.docx', 'new.hwpx', 'tampered.hwpx'))
    edit(prepared, src, angle='-5400000', crop='12.5%')
    before = sha256(src.read_bytes()).digest()
    report = cli('docx-to-hwpx', src, '-o', out, '--apply-picture-edits')
    assert report['verification']['ok']
    assert {w.get('code') for w in report['warnings']} >= {'PICTURE_CROP_ROUNDED', 'PICTURE_EDITS_DISPLAY_UNVERIFIED'}
    media, pics = state(out)
    assert media == state(base)[0] and len(media) == 1
    assert [pic.find('{*}rotationInfo').get('angle') for pic in pics] == ['0', '270']
    assert [pic.find('{*}flip').get('horizontal') for pic in pics] == ['0', '1']
    flags = ['--source-docx', src, '--apply-picture-edits']
    cli('verify-hwpx', out, *flags)
    with ZipFile(out) as initial, ZipFile(changed, 'w') as target:
        for name in initial.namelist():
            data = initial.read(name)
            if name == 'Contents/section0.xml':
                root = ET.fromstring(data)
                a, b = [p.find('{*}' + attribute) for p in root.iter('{*}pic')]
                if attribute == 'sz':
                    b.set('width', str(int(b.get('width')) + 1))
                else:
                    first, second = dict(a.attrib), dict(b.attrib)
                    a.attrib.update(second)
                    b.attrib.update(first)
                data = ET.tostring(root)
            target.writestr(name, data)
    cli('verify-hwpx', changed, *flags, ok=False)
    assert sha256(src.read_bytes()).digest() == before


def test_new_document_picture_option_checks_the_unedited_default(tmp_path):
    _, prepared = prepare(tmp_path)
    src, out = tmp_path / 'edit.docx', tmp_path / 'legacy.hwpx'
    edit(prepared, src)
    report = cli('docx-to-hwpx', src, '-o', out)
    assert {'cropped_image', 'image_transform'} <= {w.get('feature') for w in report['warnings']}
    cli('verify-hwpx', out, '--source-docx', prepared, '--apply-picture-edits')
    cli('verify-hwpx', out, '--source-docx', src, '--apply-picture-edits', ok=False)


@pytest.mark.parametrize('change', [{'angle': '30000'}, {'crop': '100%'}, {'crop': '-1%'}])
def test_new_document_rejects_unrepresentable_picture_geometry(tmp_path, change):
    _, prepared = prepare(tmp_path)
    src, out = tmp_path / 'edited.docx', tmp_path / 'new.hwpx'
    edit(prepared, src, **change)
    cli('docx-to-hwpx', src, '-o', out, '--apply-picture-edits', ok=False)
    assert not out.exists()


@pytest.mark.parametrize('degrees,padding', [
    (0, None), (30, (53047, 197974)), (90, (0, 228600)),
    (180, None), (270, (0, 228600)), (330, (53047, 197974)),
])
def test_rotated_inline_image_reserves_only_the_overhang(tmp_path, degrees, padding):
    _, prepared = prepare(tmp_path)
    src, hwpx, back = [tmp_path / n for n in ('edit.docx', 'new.hwpx', 'back.docx')]
    edit(prepared, src, angle=str(degrees * 60000))
    cli('docx-to-hwpx', src, '-o', hwpx, '--apply-picture-edits')
    cli('convert', hwpx, '--roundtrip-anchors', '-o', back)
    with ZipFile(back) as z:
        root = ET.fromstring(z.read('word/document.xml'))
    plain, rotated = root.iter('{*}inline')
    assert plain.find('{*}effectExtent') is None
    assert rotated.find('{*}extent').attrib == {'cx': '914400', 'cy': '457200'}
    assert int(rotated.find('.//{*}xfrm').get('rot', '0')) == degrees * 60000
    effect = rotated.find('{*}effectExtent')
    if padding is None:
        assert effect is None
    else:
        assert effect is not None
        x, y = map(str, padding)
        assert effect.attrib == dict(l=x, t=y, r=x, b=y)
        assert effect.getprevious() == rotated.find('{*}extent')


def test_pre_padding_picture_manifest_still_roundtrips(tmp_path):
    from hwp_docx_ai.converter_hwpx import Engine
    from hwp_docx_ai.hwpx_roundtrip import _hash, embed_anchors
    from hwp_docx_ai.hwpx_xml import Source
    from hwp_docx_ai.source_fonts import add_to_package

    _, prepared = prepare(tmp_path)
    src, hwpx, prior, out = [tmp_path / n for n in ('edit.docx', 'new.hwpx', 'prior.docx', 'out.hwpx')]
    edit(prepared, src, angle='1800000')
    cli('docx-to-hwpx', src, '-o', hwpx, '--apply-picture-edits')
    with ZipFile(hwpx) as z:
        engine = Engine(Source(z), True, True, legacy_inline_rotation=True)
        engine.convert()
        add_to_package(engine)
        embed_anchors(engine, _hash(hwpx.read_bytes()))
        engine.pkg.save(prior)
    with ZipFile(prior) as z:
        assert ET.fromstring(z.read('word/document.xml')).find('.//{*}effectExtent') is None
    cli('roundtrip', prior, '--template', hwpx, '-o', out)
    assert out.read_bytes() == hwpx.read_bytes()
