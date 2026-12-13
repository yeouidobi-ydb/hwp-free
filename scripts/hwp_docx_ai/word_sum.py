"""Opt-in projection of standalone Word table SUM fields to static text.

Only direct literal operands are accepted. No formula dependency is followed,
so even a cached numeric result can never feed a circular or stale calculation.
Both stdlib and lxml trees are supported. The original ZIP stays untouched.
"""
from copy import deepcopy
from decimal import Decimal, localcontext
import re

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
_SUM = re.compile(r'\s*=\s*SUM\s*\(', re.I | re.ASCII)
_FORMULA = re.compile(
    r'\s*=\s*SUM\s*\(\s*(ABOVE|LEFT|[A-Z]{1,4}[1-9][0-9]{0,6}\s*:\s*[A-Z]{1,4}[1-9][0-9]{0,6})\s*\)'
    r'(?:\s*\\#\s*"((?:#,##)?0(?:\.0{1,20})?)")?\s*', re.I | re.ASCII)
_NUMBER = re.compile(r'[+-]?(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?')
_MARKS = {W + 'bookmarkStart', W + 'bookmarkEnd', W + 'proofErr'}
_UNSAFE = {W + n for n in ('vMerge', 'hMerge', 'gridBefore', 'gridAfter', 'ins', 'del',
                             'moveTo', 'moveFrom', 'cellMerge', 'cellIns', 'cellDel')}


def _runs(p):
    return [c for c in p if c.tag != W + 'pPr' and c.tag not in _MARKS]


def _parts(runs):
    for run in runs:
        if run.tag != W + 'r' or run.find('.//' + W + 'vanish') is not None:
            raise ValueError('non_plain_content')
        for item in run:
            if item.tag != W + 'rPr':
                if len(item):
                    raise ValueError('non_plain_content')
                yield run, item


def _literal(tc):
    ps = tc.findall(W + 'p')
    if len(ps) != 1 or any(n.tag not in (W + 'p', W + 'tcPr') for n in tc):
        return None
    try:
        parts = list(_parts(_runs(ps[0])))
    except ValueError:
        return None
    if any(n.tag != W + 't' for _, n in parts):
        return None
    return ''.join(n.text or '' for _, n in parts).strip()


def _number(tc):
    text = _literal(tc)
    if text is None:
        return None
    if len(text) <= 256 and _NUMBER.fullmatch(text):
        return Decimal(text.replace(',', ''))
    return None


def _field(p):
    """Require exactly one field with no adjacent text or nested objects."""
    runs = _runs(p)
    if len(runs) == 1 and runs[0].tag == W + 'fldSimple':
        field = runs[0]
        instr = field.get(W + 'instr', '')
        result = list(_parts(field))
        if any(n.tag != W + 't' for _, n in result):
            raise ValueError('non_plain_result')
    else:
        children = list(p)
        if not runs or children[children.index(runs[0]):children.index(runs[-1]) + 1] != runs:
            raise ValueError('interleaved_bookmarks')
        parts = list(_parts(runs))
        instructions, result, state = [], [], 'start'
        field = None
        for run, n in parts:
            if n.tag == W + 'fldChar' and len(n) == 0:
                mark = n.get(W + 'fldCharType')
                if mark == 'begin' and state == 'start':
                    field, state = n, 'instruction'
                elif mark == 'separate' and state == 'instruction':
                    state = 'result'
                elif mark == 'end' and state in ('instruction', 'result'):
                    state = 'end'
                else:
                    raise ValueError('unsupported_field')
            elif n.tag == W + 'instrText' and state == 'instruction':
                instructions.append(n.text or '')
            elif n.tag == W + 't' and state == 'result':
                result.append((run, n))
            else:
                raise ValueError('unsupported_field')
        if state != 'end':
            raise ValueError('incomplete_field')
        instr = ''.join(instructions)
    if field.get(W + 'fldLock', '0').lower() not in ('0', 'false', 'off'):
        raise ValueError('locked')
    match = _FORMULA.fullmatch(instr)
    if not match:
        raise ValueError('unsupported_formula')
    return match.groups(), runs, result


def _point(reference):
    letters, digits = re.fullmatch(r'([A-Z]+)([0-9]+)', reference.strip()).groups()
    col = 0
    for ch in letters:
        col = 26 * col + ord(ch) - 64
    return int(digits) - 1, col - 1


def _calculate(numbers, row, col, arg, picture, budget):
    arg = arg.upper()
    if arg == 'ABOVE':
        y1, x1, y2, x2 = 0, col, row - 1, col
    elif arg == 'LEFT':
        y1, x1, y2, x2 = row, 0, row, col - 1
    else:
        (y1, x1), (y2, x2) = map(_point, arg.split(':'))
    if y1 > y2 or x1 > x2 or y2 >= len(numbers) or x2 >= len(numbers[0]):
        raise ValueError('invalid_range')
    if y1 <= row <= y2 and x1 <= col <= x2:
        raise ValueError('self_reference')
    budget[0] -= (x2 - x1 + 1) * (y2 - y1 + 1)
    if budget[0] < 0:
        raise ValueError('calculation_limit')
    # At most 256 digits on either side of the decimal plus carry digits.
    with localcontext() as ctx:
        ctx.prec = 540
        total = Decimal(0)
        for y in range(y1, y2 + 1):
            for x in range(x1, x2 + 1):
                number = numbers[y][x]
                if number is None:
                    raise ValueError('non_literal_operand')
                total += number
        if picture:
            digits = len(picture.partition('.')[2])
            if total != round(total, digits):
                raise ValueError('rounding_required')
            return format(total, (',' if ',' in picture else '') + f'.{digits}f')
        text = format(total, 'f')
        return text.rstrip('0').rstrip('.') if '.' in text else text


def _replace(p, runs, result, text):
    replacement = p.makeelement(W + 'r', {})
    if result:
        props = result[0][0].find(W + 'rPr')
        if props is not None:
            replacement.append(deepcopy(props))
    value = p.makeelement(W + 't', {})
    value.text = text
    replacement.append(value)
    p.insert(list(p).index(runs[0]), replacement)
    for run in runs:
        p.remove(run)


def _plain_grid(table, rows):
    grid = table.find(W + 'tblGrid')
    cols = len(grid.findall(W + 'gridCol')) if grid is not None else 0
    table_tags = {W + 'tblPr', W + 'tblGrid', W + 'tr'} | _MARKS
    row_tags = {W + 'trPr', W + 'tblPrEx', W + 'tc'} | _MARKS
    return (cols > 0 and all(len(row) == cols for row in rows)
            and all(child.tag in table_tags for child in table)
            and all(child.tag in row_tags for tr in table.findall(W + 'tr') for child in tr)
            and not any(n.tag in _UNSAFE or n.tag == W + 'gridSpan' and n.get(W + 'val') != '1'
                        or n.tag == W + 'tbl' and n is not table for n in table.iter()))


def supports_binding(table):
    """A numeric grid may have a separate first column of text labels."""
    rows = [tr.findall(W + 'tc') for tr in table.findall(W + 'tr')]
    if not rows or not _plain_grid(table, rows):
        return False
    labels = len(rows[0]) > 1 and _number(rows[0][0]) is None
    for row in rows:
        if labels:
            title = _literal(row[0])
            if not title or _NUMBER.fullmatch(title):
                return False
        if any(_number(tc) is None for tc in row[1 if labels else 0:]):
            return False
    return True


def has_sum(p):
    return (any(_SUM.match(n.get(W + 'instr', '')) for n in p.iter(W + 'fldSimple'))
            or bool(_SUM.match(''.join(n.text or '' for n in p.iter(W + 'instrText')))))


def recalculate_table(table, part, warnings, *, rules=None):
    """Replace only proven sums in memory, using a snapshot before any changes."""
    rows = [tr.findall(W + 'tc') for tr in table.findall(W + 'tr')]
    fields = []
    for i, row in enumerate(rows):
        for j, tc in enumerate(row):
            for p in tc.findall(W + 'p'):
                if has_sum(p):
                    fields.append((i, j, tc, p))
    if not fields:
        return False
    plain = _plain_grid(table, rows)
    numbers = [[_number(tc) for tc in row] for row in rows] if plain else []
    budget = [1_000_000]
    proven = []
    changed = False
    for i, j, tc, p in fields:
        diagnostic = dict(kind='word_sum', part=part, row=i, column=j, recalculated=False)
        try:
            if not plain:
                raise ValueError('ambiguous_grid')
            if len(tc.findall(W + 'p')) != 1 or any(n.tag not in (W + 'p', W + 'tcPr') for n in tc):
                raise ValueError('mixed_cell')
            (arg, picture), runs, result = _field(p)
            text = _calculate(numbers, i, j, arg, picture, budget)
            _replace(p, runs, result, text)
            if rules is not None:
                proven.append([i, j, ''.join(arg.upper().split()), picture])
            diagnostic.update(code='SUM_RECALCULATED', recalculated=True,
                              has_cached_result=any((n.text or '').strip() for _, n in result))
            changed = True
        except ValueError as exc:
            diagnostic.update(code='SUM_NOT_RECALCULATED', reason=str(exc))
        warnings.append(diagnostic)
    if (rules is not None and len(proven) == len(fields) <= 4096
            and supports_binding(table)):
        rules.extend(proven)
    return changed
