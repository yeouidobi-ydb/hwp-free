"""Run with pytest -s on Windows or macOS. No installed office app is required."""
from hashlib import sha256
import json
from pathlib import Path
import platform
import subprocess
import sys
from zipfile import ZipFile

from docx import Document
from lxml import etree as ET

CLI = Path(__file__).resolve().parents[1] / 'scripts' / 'hwp2docx.py'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def invoke(*args, success=True):
    proc = subprocess.run([sys.executable, '-X', 'utf8', str(CLI), *map(str, args), '--json'],
                          capture_output=True, encoding='utf-8', timeout=120)
    assert proc.returncode == (0 if success else 1), (proc.stdout, proc.stderr)
    return json.loads(proc.stdout)


def digest(path):
    return sha256(path.read_bytes()).digest()


def test_local_document_cycle(tmp_path):
    print('Host', platform.system(), platform.machine(), platform.python_version())
    work = tmp_path / '연도별 금액 (2) & 합계'
    work.mkdir()
    src, base, prepared, changed, restored, final = [
        work / name for name in ('원본.docx', '첫 변환.hwpx', '준비.docx', '편집.docx', '복원.hwpx', '최종.docx')]
    doc = Document()
    tbl = doc.add_table(3, 2)
    for i, label in enumerate(('인건비', '재료비', '합계')):
        tbl.cell(i, 0).text = label
        tbl.cell(i, 1).text = ('100', '200', '99')[i]
    run = tbl.cell(2, 1).paragraphs[0]._p.find(W + 'r')
    formula = ET.Element(W + 'fldSimple', {W + 'instr': '=SUM(ABOVE)'})
    run.addprevious(formula)
    formula.append(run)
    doc.save(src)
    originals = {src: digest(src)}
    flags = ['--verify', '--recalculate-sum']
    invoke('docx-to-hwpx', src, '-o', base, *flags)
    originals[base] = digest(base)
    invoke('convert', base, '-o', prepared, '--roundtrip-anchors', *flags)
    originals[prepared] = digest(prepared)
    with ZipFile(prepared) as source, ZipFile(changed, 'w') as target:
        for item in source.infolist():
            data = source.read(item)
            if item.filename == 'word/document.xml':
                xml = ET.fromstring(data)
                amount = next(list(xml.iter(W+'tc'))[1].iter(W+'t'))
                assert amount.text == '100'
                amount.text = '700'
                data = ET.tostring(xml)
            target.writestr(item, data)
    originals[changed] = digest(changed)
    invoke('roundtrip', changed, '--template', base, '-o', restored, *flags)
    originals[restored] = digest(restored)
    invoke('convert', restored, '-o', final, *flags)
    result = invoke('verify', final, '--source', restored, '--recalculate-sum')
    assert result['ok'] and result['checks']['word_sum_fields']
    sdk = result['open_xml_sdk']
    print('Open XML SDK', sdk)
    if not sdk.get('skipped'):
        assert sdk['errors'] == 0
    with ZipFile(final) as z:
        xml = ET.fromstring(z.read('word/document.xml'))
        assert [n.get(W+'instr') for n in xml.iter(W+'fldSimple')] == ['=SUM(ABOVE)']
        assert [''.join(c.itertext(W+'t')) for c in xml.iter(W+'tc')] == [
            '인건비', '700', '재료비', '200', '합계', '900']
    originals[final] = digest(final)
    invoke('convert', restored, '-o', final, *flags, success=False)
    assert all(digest(path) == original for path, original in originals.items())


def test_windows_no_replace_branch(tmp_path, monkeypatch):
    """Simulate an unavailable hard link and the Windows rename contract."""
    from unittest.mock import Mock
    import pytest
    sys.path.insert(0, str(CLI.parent))
    from hwp_docx_ai import filesystem
    staged = tmp_path / '테스트 원본.hwpx'
    output = tmp_path / '결과.hwpx'
    staged.write_bytes(b'new')
    output.write_bytes(b'existing')
    for winerror in (1, 17, 50):
        unsupported = OSError('unsupported link')
        unsupported.winerror = winerror
        win = Mock(name='Windows')
        win.name = 'nt'
        win.link.side_effect = unsupported
        win.rename.side_effect = FileExistsError(output)
        monkeypatch.setattr(filesystem, 'os', win)
        with pytest.raises(FileExistsError):
            filesystem.publish_exclusive(staged, output)
        win.rename.assert_called_once_with(staged, output)
        assert staged.read_bytes() == b'new' and output.read_bytes() == b'existing'


def test_native_windows_collision(tmp_path):
    """Exercise the real no-replace fallback on NT when this suite runs there."""
    import pytest
    if sys.platform != 'win32':
        pytest.skip('Requires native Windows os.rename semantics')
    sys.path.insert(0, str(CLI.parent))
    from hwp_docx_ai.filesystem import rename_exclusive
    a, b = tmp_path / '복원 A', tmp_path / '복원 B'
    a.write_bytes(b'new')
    b.write_bytes(b'old')
    with pytest.raises(FileExistsError):
        rename_exclusive(a, b)
    assert a.read_bytes() == b'new' and b.read_bytes() == b'old'
