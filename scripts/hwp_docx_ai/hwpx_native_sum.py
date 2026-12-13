"""Protect native HWPX table SUMs displayed as plain text in prepared DOCX."""
from io import BytesIO
import re
from zipfile import ZipFile

from lxml import etree as ET

if __package__:
    from .hwpx_xml import Source
else:
    from hwpx_xml import Source


class NativeSumError(ValueError):
    pass


_RANGE = re.compile(r'=SUM\(([A-Z])\?:([A-Z])\?\)')
_INTEGER = re.compile(r'-?(?:0|[1-9][0-9]*|[1-9][0-9]{0,2}(?:,[0-9]{3})+)')


def _require(ok):
    if not ok:
        raise NativeSumError('Cannot verify the native HWPX SUM range, result or cache.')


def _fields(root):
    for field in root.iter('{*}fieldBegin'):
        if field.get('type') != 'FORMULA':
            continue
        params = field.findall('{*}parameters/{*}stringParam')
        if any(re.match(r'\s*=\s*SUM\s*\(', p.text or '', re.I) for p in params):
            yield field


def _text(cell):
    return ''.join(t.text or '' for t in cell.iter('{*}t'))


def _coordinates(cell):
    addr = cell.find('{*}cellAddr')
    span = cell.find('{*}cellSpan')
    _require(addr is not None and span is not None)
    return (addr.get('rowAddr'), addr.get('colAddr'), span.get('rowSpan'), span.get('colSpan'))


def _row(field):
    cell = next(field.iterancestors('{*}tc'), None)
    _require(cell is not None)
    row = cell.getparent()
    table = row.getparent()
    cells = row.findall('{*}tc')
    address = _coordinates(cell)
    key = (table.get('id'), table.get('colCnt'), table.get('rowCnt'), address,
           tuple(map(_coordinates, cells)), field.get('id'), field.get('fieldid'))
    return key, cell, cells


def _plain_amount(cell):
    paras = cell.findall('{*}subList/{*}p')
    _require(len(paras) == 1)
    for run in paras[0]:
        if ET.QName(run).localname == 'linesegarray':
            continue
        _require(ET.QName(run).localname == 'run' and
                 all(ET.QName(t).localname == 't' and not len(t) for t in run))
    return _text(cell).strip()


def _total(cells):
    values = []
    for cell in cells:
        text = _plain_amount(cell)
        if text:
            _require(len(text) <= 24 and _INTEGER.fullmatch(text))
            values.append(int(text.replace(',', '')))
    # Avoid assuming how the word processor rounds high-precision results.
    _require(values and sum(map(abs, values)) < 10**15)
    return f'{sum(values):,}'


def _cache(field, cell, formula, expected):
    params = field.findall('{*}parameters/{*}stringParam')
    items = {p.get('name'): p for p in params}
    _require(len(items) == len(params) == 4 and items.keys() ==
             {'Formula', 'Command', 'LastResult', 'ResultFormat'})
    prefix = formula + '??%g,;;'
    _require(items['Formula'].text == formula and items['ResultFormat'].text == '%g,'
             and items['LastResult'].text == expected and items['Command'].text == prefix + expected)
    begin = field.getparent()
    # Word fits narrow amounts by separating the last digit into a run
    # with its own spacing. Only text inside the matching field is writable.
    paras = cell.findall('{*}subList/{*}p')
    _require(len(paras) == 1 and len(begin) == 1)
    runs = paras[0].findall('{*}run')
    _require(len(runs) in (1, 2) and runs[0] is begin.getparent())
    parts = [child for run in runs for child in run]
    _require(parts and parts[0] is begin)
    if ET.QName(parts[-1]).localname == 't':
        _require(not parts[-1].text and not len(parts[-1]))
        parts.pop()
    _require(len(parts) == len(runs) + 2)
    values, end = parts[1:-1], parts[-1]
    _require(all(ET.QName(n).localname == 't' and not len(n) and n.getparent() is run
                 for n, run in zip(values, runs)))
    if len(values) == 2:
        _require(values[0].text and re.fullmatch('[0-9]', values[1].text or ''))
    _require(ET.QName(end).localname == 'ctrl' and len(end) == 1
             and ET.QName(end[0]).localname == 'fieldEnd' and field.get('id')
             and end[0].get('beginIDRef') == field.get('id')
             and end[0].get('fieldid') == field.get('fieldid')
             and _text(cell) == ''.join(n.text or '' for n in values))
    return items, prefix, values


def _range_indices(field, key, cell):
    formula = field.findtext('{*}parameters/{*}stringParam[@name="Formula"]', '')
    match = _RANGE.fullmatch(formula)
    _require(match)
    left, right = (ord(ch) - ord('A') for ch in match.groups())
    row_id, dest, rs, cs = _coordinates(cell)
    _require(rs == cs == '1' and dest and dest.isdecimal() and left <= right < int(dest))
    indices = []
    for col in range(left, right + 1):
        addr = (row_id, str(col), '1', '1')
        _require(key[4].count(addr) == 1)
        indices.append(key[4].index(addr))
    return formula, indices


def amount_cells(table):
    """Identify plain amount slots in columns proven by a same-row SUM."""
    columns = set()
    amounts = set()
    for tr in table.findall('{*}tr'):
        for field in _fields(tr):
            if next(field.iterancestors('{*}tbl'), None) is not table:
                continue
            try:
                key, cell, row = _row(field)
                formula, indices = _range_indices(field, key, cell)
                operands = [row[i] for i in indices]
                total = _total(operands)
                _require(_text(cell) == total)
                _cache(field, cell, formula, total)
            except (ValueError, TypeError, AttributeError):
                return set()
            amounts.add(cell)
            columns.update(_coordinates(c)[1] for c in operands + [cell])
        if not columns:
            continue
        for cell in tr.findall('{*}tc'):
            addr, span = cell.find('{*}cellAddr'), cell.find('{*}cellSpan')
            if (addr is None or addr.get('colAddr') not in columns or span is None
                    or span.get('rowSpan') != '1' or span.get('colSpan') != '1'):
                continue
            try:
                text = _plain_amount(cell)
            except (ValueError, TypeError):
                continue
            if text in ('', '...') or (len(text) <= 24 and _INTEGER.fullmatch(text)):
                amounts.add(cell)
    return amounts


def _update(before, after, enabled):
    old_key, old_cell, old_row = _row(before)
    key, cell, row = _row(after)
    _require(key == old_key)
    formula, indices = _range_indices(before, key, cell)
    prior = [old_row[i] for i in indices]
    current = [row[i] for i in indices]
    if list(map(_text, prior)) == list(map(_text, current)):
        _require(_text(old_cell) == _text(cell))
        return False
    if not enabled:
        raise NativeSumError('A native HWPX SUM operand changed. Retry with --recalculate-sum.')
    previous = _total(prior)
    total = _total(current)
    _require(_text(old_cell) == previous and _text(cell) in (previous, total))
    _cache(before, old_cell, formula, previous)
    items, prefix, values = _cache(after, cell, formula, previous)
    items['Command'].text = prefix + total
    items['LastResult'].text = total
    if len(values) == 2:
        _require(len(total) >= 2)
        values[0].text, values[1].text = total[:-1], total[-1]
    else:
        values[0].text = total
    return True


def finish_native_sums(original, candidate, parse, warnings):
    """Check the final HWPX on both publication paths, even with --allow-partial."""
    if candidate == original:
        return candidate
    replacements = {}
    count = 0
    with ZipFile(BytesIO(original)) as src, ZipFile(BytesIO(candidate)) as dst:
        for name in Source(src).sections:
            data = src.read(name)
            updated = dst.read(name)
            if data == updated:
                continue
            fields = list(_fields(parse(data)))
            if not fields:
                continue
            root = parse(updated)
            changed = list(_fields(root))
            _require(len(fields) == len(changed))
            # A merged or unsupported range in an untouched table must not
            # prevent edits elsewhere in the same section. Compare once per table.
            untouched = {}
            edits = 0
            for a, b in zip(fields, changed):
                tables = (next(a.iterancestors('{*}tbl'), None), next(b.iterancestors('{*}tbl'), None))
                _require(None not in tables)
                if tables not in untouched:
                    untouched[tables] = (ET.tostring(tables[0], with_tail=False) ==
                                         ET.tostring(tables[1], with_tail=False))
                if not untouched[tables]:
                    edits += _update(a, b, warnings is not None)
            if edits:
                replacements[name] = ET.tostring(root, encoding='UTF-8', xml_declaration=True)
                count += edits
        if not count:
            return candidate
        output = BytesIO()
        with ZipFile(output, 'w') as out:
            for info in dst.infolist():
                out.writestr(info, replacements[info.filename] if info.filename in replacements else dst.read(info))
    warnings.append({'code':'HWPX_SUM_RECALCULATED', 'count':count,
                     'message':'Updated native same-row HWPX SUM fields and their cached results.'})
    return output.getvalue()
