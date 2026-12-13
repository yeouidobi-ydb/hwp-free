"""Dense imported forms should grow with text, not empty continuation marks."""
import sys
from pathlib import Path
from types import SimpleNamespace

from lxml import etree as ET
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from hwp_docx_ai import font_metrics
from hwp_docx_ai.hwpx_tables import _compact_merged_rows
from hwp_docx_ai.hwpx_xml import q, w


def test_word_bundled_metrics_are_narrowly_selected(monkeypatch):
    def opened(path, lazy):
        assert path == font_metrics._WORD_MALGUN
        assert lazy
        return Handle()

    class Handle:
        def __enter__(self):
            return {'OS/2': SimpleNamespace(usWinAscent=1100, usWinDescent=230),
                    'head': SimpleNamespace(unitsPerEm=1000)}

        def __exit__(self, *args):
            pass

    monkeypatch.setattr(font_metrics, 'fonts', lambda: {})
    monkeypatch.setattr(font_metrics, 'win_span', lambda face: 1.)
    monkeypatch.setattr(font_metrics, 'TTFont', opened)
    span = font_metrics.hwpx_line_span.__wrapped__
    assert span('Malgun Gothic') == span('맑은 고딕') == 1.33
    assert span('Malgun Gothic Semilight') == 1.
    monkeypatch.setattr(font_metrics, 'fonts', lambda: {'맑은 고딕': ('registered', 0)})
    assert span('맑은 고딕') == 1.


def form():
    table = ET.Element(q('w:tbl'))
    for i in range(10):
        row = w(table, 'tr')
        w(w(row, 'trPr'), 'trHeight', val=240, hRule='atLeast')
        cell = w(row, 'tc')
        props = w(cell, 'tcPr')
        w(props, 'vMerge', val='continue' if i else 'restart')
        w(w(props, 'tcMar'), 'top', w=28, type='dxa')
        p = w(cell, 'p')
        if i == 0:
            w(w(p, 'pPr'), 'spacing', line=208, lineRule='auto', after=60)
            w(w(p, 'r'), 't').text = '긴 입력 ' * 50
        elif i == 1:
            w(w(p, 'pPr'), 'keepNext', val=1)
    return table


def test_only_empty_continuations_get_exact_spacing():
    table = form()
    assert _compact_merged_rows(table)
    owner, kept, blank = table[:3]
    assert owner.find('.//{*}spacing').get(q('w:lineRule')) == 'auto'
    assert owner.find('.//{*}spacing').get(q('w:line')) == '208'
    assert owner.find('.//{*}spacing').get(q('w:after')) == '0'
    assert owner.find('.//{*}t').text == '긴 입력 ' * 50
    assert kept.find('.//{*}keepNext') is not None
    assert kept.find('.//{*}top').get(q('w:w')) == '8'
    assert blank.find('.//{*}hideMark') is not None
    assert blank.find('.//{*}spacing').get(q('w:line')) == '20'
    assert all(h.get(q('w:hRule')) == 'atLeast' for h in table.iter(q('w:trHeight')))


@pytest.mark.parametrize('kind', ['drawing', 'tbl', 'textDirection', 'custom_height', 'exact'])
def test_skip_nonstandard_grids(kind):
    table = form()
    if kind in ('custom_height', 'exact'):
        h = table[-1].find('.//{*}trHeight')
        if kind == 'exact':
            h.set(q('w:hRule'), 'exact')
        else:
            h.set(q('w:val'), '400')
    else:
        w(table[-1].find('.//{*}p'), kind)
    before = ET.tostring(table)
    assert not _compact_merged_rows(table)
    assert ET.tostring(table) == before
