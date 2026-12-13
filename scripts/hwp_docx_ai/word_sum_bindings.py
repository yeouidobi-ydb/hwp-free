"""Keep only bounded, proven table SUM descriptors across HWPX saves.

The HPF marker and table digest detect accidental edits, not authorship.
No Word instruction or XML is copied from the side file. A field is generated
only on explicit request and after the literal grid recomputes its exact value.
"""
from collections import Counter
from copy import deepcopy
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
import json
import re
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as ET

if __package__:
    from .word_sum import W, _FORMULA, _NUMBER, _calculate, _number, _runs, has_sum, recalculate_table
else:
    from word_sum import W, _FORMULA, _NUMBER, _calculate, _number, _runs, has_sum, recalculate_table

SIDE = 'META-INF/hwp-free-sums-v1.json'
STATIC = 'hwp-free-static-sums-v1'
MARK = 'hwp-free-sums-v1'
HPF = 'Contents/content.hpf'
SEC = 'Contents/section0.xml'
OPF = '{http://www.idpf.org/2007/opf/}'
HP = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
LIMIT = 1024 * 1024


class StaticSumEditError(ValueError):
    """A cached total has no field that could safely be recalculated."""


def _check(ok):
    if not ok:
        raise ValueError('Unmatched or unsupported SUM table')


def _xml(raw):
    root = ET.fromstring(raw, ET.XMLParser(resolve_entities=False, no_network=True))
    _check(not root.getroottree().docinfo.doctype)
    return root


def _json(obj):
    return json.dumps(obj, ensure_ascii=True, separators=(',', ':')).encode()


def _formula(arg, picture):
    _check(type(arg) is str and (picture is None or type(picture) is str))
    text = '=SUM(' + arg + ')' + ('' if picture is None else ' \\# "' + picture + '"')
    match = _FORMULA.fullmatch(text)
    _check(match and match.groups() == (arg, picture) and arg == arg.upper() and not re.search(r'\s', arg))
    return text


def _validate(rules, values):
    _check(type(rules) is list and len(rules) <= 4096)
    _check(values and values[0] and all(len(r) == len(values[0]) for r in values))
    numbers = []
    for row in values:
        numbers.append([Decimal(v.replace(',', '')) if len(v) <= 256 and _NUMBER.fullmatch(v) else None
                        for v in row])
    seen = set()
    for rule in rules:
        _check(type(rule) is list and len(rule) == 4)
        y, x, arg, picture = rule
        _check(type(y) is type(x) is int and 0 <= y < len(values) and 0 <= x < len(values[0]))
        _check((y, x) not in seen)
        seen.add((y, x))
        _formula(arg, picture)
        numbers[y][x] = None
    budget = [1_000_000]
    for y, x, arg, picture in rules:
        _check(_calculate(numbers, y, x, arg, picture, budget) == values[y][x])


def _groups(rules):
    # Preserve the original single-table wire format. A multi-table descriptor
    # has one ordered entry per top-level table, even where there is no field.
    if isinstance(rules, list):
        _check(rules)
        return [rules]
    _check(type(rules) is dict and rules.keys() == {'tables'})
    groups = rules['tables']
    _check(type(groups) is list and len(groups) >= 2 and all(type(g) is list for g in groups))
    _check(0 < sum(map(len, groups)) <= 4096)
    return groups


def _grid(z, rules):
    _check([n for n in z.namelist() if re.fullmatch(r'Contents/section\d+\.xml', n)] == [SEC])
    root = _xml(z.read(SEC))
    tables = root.findall(HP+'p/'+HP+'run/'+HP+'tbl')
    values, digests = [], []
    for table, group in zip(tables, _groups(rules), strict=True):
        values.append(_hwpx_values(table, group))
        digests.append(sha256(ET.tostring(table, with_tail=False)).hexdigest())
    digest = digests[0] if len(digests) == 1 else sha256(_json(digests)).hexdigest()
    return values, digest


def _hwpx_values(table, rules):
    values = []
    for y, tr in enumerate(table.findall(HP+'tr')):
        row = []
        for x, cell in enumerate(tr.findall(HP+'tc')):
            addr, = cell.findall(HP+'cellAddr')
            span, = cell.findall(HP+'cellSpan')
            _check(addr.get('rowAddr') == str(y) and addr.get('colAddr') == str(x))
            _check(span.get('rowSpan') == span.get('colSpan') == '1')
            sub, = cell.findall(HP+'subList')
            p, = sub.findall(HP+'p')
            _check(all(n.tag in (HP+'run', HP+'linesegarray') for n in p))
            _check(all(t.tag == HP+'t' and not len(t) for run in p.findall(HP+'run') for t in run))
            row.append(''.join(p.itertext(HP+'t')).strip())
        values.append(row)
    _validate(rules, values)
    return values


def source_rules(document):
    if len(document['sections']) == 1:
        tables = [b for b in document['sections'][0]['blocks'] if b['kind'] == 'tbl']
        if tables and all(t.get('sum_plain') for t in tables):
            groups = [t['sum_rules'] for t in tables]
            if 0 < sum(map(len, groups)) <= 4096:
                return groups[0] if len(groups) == 1 else {'tables': groups}
    return None


def _write(src, payload, header=None):
    _check(len(payload) <= LIMIT)
    result = BytesIO()
    with ZipFile(result, 'w') as out:
        for info in src.infolist():
            if info.filename != SIDE:
                raw = header if info.filename == HPF and header is not None else src.read(info)
                out.writestr(info, raw)
        if payload:
            out.writestr(SIDE, payload, compress_type=ZIP_DEFLATED)
    return result.getvalue()


def embed(data, document, warnings):
    rules = source_rules(document)
    # An uncomputed SUM also becomes static when its original field is
    # flattened. Keep the guard even when no formula could be calculated.
    sums = [d for d in warnings if d.get('code') in ('SUM_RECALCULATED', 'SUM_NOT_RECALCULATED')]
    if not sums:
        return data
    with ZipFile(BytesIO(data)) as z:
        header = _xml(z.read(HPF))
        meta = ET.SubElement(header.find(OPF+'metadata'), OPF+'meta',
                             name=MARK if rules else STATIC, content='text')
        payload = b''
        if rules:
            _, digest = _grid(z, rules)
            original = sha256(z.read(SEC)).hexdigest()
            meta.text = sha256(_json([rules, original])).hexdigest()
            payload = _json([rules, original, digest])
        else:
            meta.text = '1'
        data = _write(z, payload, ET.tostring(header, encoding='UTF-8', xml_declaration=True))
    for d in sums:
        d['word_sum_preserved'] = bool(rules and d['recalculated'] and d['part'] == document['main_part'])
    if not all(d['word_sum_preserved'] for d in sums):
        warnings.append(dict(kind='word_sum', code='SUM_STATIC_ONLY',
                             message='At least one total is static. Later edits cannot recalculate it.'))
    return data


def _static(z):
    return _xml(z.read(HPF)).find(f"{OPF}metadata/{OPF}meta[@name='{STATIC}']") is not None


def read(z):
    markers = _xml(z.read(HPF)).findall(f"{OPF}metadata/{OPF}meta[@name='{MARK}']")
    if not markers and SIDE not in z.namelist():
        return None
    marker, = markers
    _check(z.namelist().count(SIDE) == 1 and z.getinfo(SIDE).file_size <= LIMIT)
    raw = z.read(SIDE)
    payload = json.loads(raw)
    _check(type(payload) is list and raw == _json(payload))
    rules, original, digest = payload
    _check(type(original) is str and re.fullmatch(r"[0-9a-f]{64}", original))
    _check(marker.text == sha256(_json([rules, original])).hexdigest())
    values, actual = _grid(z, rules)
    _check(actual == digest)
    return rules, original, values


def _tables(root):
    body = root if root.tag == W+'body' else root.find(W+'body')
    _check(body is not None)
    return body.findall(W+'tbl')


def _cells(table):
    return [tr.findall(W+'tc') for tr in table.findall(W+'tr')]


def _values(rows):
    return [[''.join(tc.itertext(W+'t')).strip() for tc in row] for row in rows]


def _check_formulae(table, rules, warnings):
    field_count = sum(1 for n in table.iter(W+'fldSimple', W+'fldChar')
                      if n.tag == W+'fldSimple' or n.get(W+'fldCharType') == 'begin')
    _check(field_count == len(rules))
    actual = []
    recalculate_table(table, 'word/document.xml', warnings, rules=actual)
    _check(actual == rules)


def validate_word(source_zip, word_root, required=False):
    """Compare both SUM descriptors and their caches with the bound HWPX grids."""
    try:
        tables = _tables(word_root)
        has_fields = any(next(table.iter(W+'fldSimple', W+'fldChar', W+'instrText'), None)
                         is not None for table in tables)
        if not required and not has_fields:
            return True
        binding = read(source_zip)
        if not binding:
            return not any(has_sum(p) for t in tables for p in t.iter(W+'p'))
        rules, _, grids = binding
        for table, group, grid in zip(tables, _groups(rules), grids, strict=True):
            _check(_values(_cells(table)) == grid)
            _check_formulae(deepcopy(table), group, [])
        return True
    except (ValueError, TypeError, KeyError, IndexError, AttributeError, RecursionError, ET.XMLSyntaxError):
        return False


def restore(engine):
    try:
        binding = read(engine.src.z)
        if not binding:
            if _static(engine.src.z):
                engine.notice('SUM_STATIC_ONLY', 'Only the cached total is available.', 'warning')
            return
        rules, _, grids = binding
        replacements = []
        for table, group, values in zip(_tables(engine.body), _groups(rules), grids, strict=True):
            _check(_values(_cells(table)) == values)
            if not group:
                continue
            candidate = deepcopy(table)
            rows = _cells(candidate)
            for y, x, arg, picture in group:
                tc = rows[y][x]
                _check(_number(tc) is not None)
                p, = tc.findall(W+'p')
                runs = _runs(p)
                field = ET.Element(W+'fldSimple', {W+'instr': _formula(arg, picture)})
                runs[0].addprevious(field)
                field.extend(runs)
            _check_formulae(deepcopy(candidate), group, [])
            replacements.append((table, candidate))
        for table, candidate in replacements:
            table.getparent().replace(table, candidate)
    except (ValueError, TypeError, KeyError, IndexError, AttributeError, RecursionError, ET.XMLSyntaxError):
        engine.notice('SUM_BINDING_IGNORED', 'Unsupported or changed SUM metadata. Only cached text was retained.', 'warning')


def _anchors(rows):
    anchors = []
    for row in rows:
        group = []
        for cell in row:
            mark, = [n.get(W+'name') for n in cell.iter(W+'bookmarkStart')
                     if n.get(W+'name', '').startswith('Db')]
            group.append(mark)
        anchors.append(group)
    return anchors


def _normalize_sum_starts(root, rows, group, anchors, counts):
    """Word may put the start of a whole-field bookmark just before its cell."""
    for y, x, _, _ in group:
        cell = rows[y][x]
        start = cell.getprevious()
        if start is None or start.tag != W+'bookmarkStart' or start.get(W+'name') != anchors[y][x]:
            continue
        # Accept only the observed, unambiguous whole-cell complex field.
        _check(set(start.attrib) == {W+'name', W+'id'} and not len(start))
        p, = cell.findall(W+'p')
        end, = cell.iter(W+'bookmarkEnd')
        ident = start.get(W+'id')
        _check(ident and re.fullmatch('[0-9]+', ident) and len(p) and end is p[-1])
        _check(dict(end.attrib) == {W+'id': ident} and not len(end))
        _check(next(cell.iter(W+'bookmarkStart'), None) is None)
        runs = _runs(p)
        _check(runs and all(r.tag == W+'r' for r in runs))
        _check(runs[0].find(W+'fldChar') is not None)
        if not counts:
            for mark in root.iter(W+'bookmarkStart', W+'bookmarkEnd'):
                counts[mark.get(W+'id')] += 1
                if mark.tag == W+'bookmarkStart':
                    counts[mark.get(W+'name')] += 1
        _check(counts[ident] == 2 and counts[anchors[y][x]] == 1)
        runs[0].addprevious(start)


def prepare(raw, baseline, edited, warnings):
    """Bind ordered grids to their original cell bookmarks and formulae."""
    with ZipFile(BytesIO(raw)) as z:
        binding = read(z)
        if binding is None and _static(z):
            if _numeric_snapshot(baseline) != _numeric_snapshot(edited):
                raise StaticSumEditError('A static SUM cannot be recalculated. Edit the original Word table instead.')
    if not binding:
        return None
    rules, original, grids = binding
    expected = []
    counts = Counter()
    pairs = zip(_tables(baseline), _tables(edited), _groups(rules), grids, strict=True)
    for old, table, group, values in pairs:
        ref, rows = _cells(old), _cells(table)
        anchors = _anchors(ref)
        if warnings is not None:
            _normalize_sum_starts(edited, rows, group, anchors, counts)
        _check(_values(ref) == values and anchors == _anchors(rows))
        if warnings is None:
            if group:
                _check(_numeric_grid(values) == _numeric_grid(_values(rows)))
        else:
            _check_formulae(table, group, warnings)
        expected.append(_values(rows))
    return rules, original, expected


def _numeric_grid(values):
    return [[v if _NUMBER.fullmatch(v) else None for v in row] for row in values]


def _numeric_snapshot(root):
    # No usable rule survived. Do not let changed inputs silently leave a
    # stale total, but permit unrelated text edits and formatting.
    return [_numeric_grid(_values(_cells(t))) for t in root.iter(W+'tbl')]


def finish(data, plan):
    if plan is None:
        return data
    rules, original, expected = plan
    with ZipFile(BytesIO(data)) as z:
        actual, digest = _grid(z, rules)
        _check(actual == expected)
        payload = _json([rules, original, digest])
        return data if payload == z.read(SIDE) else _write(z, payload)
