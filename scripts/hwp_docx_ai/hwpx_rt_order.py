"""Project verified row permutations before matching a simultaneous column edit."""
from copy import deepcopy

if __package__:
    from .hwpx_align import h, w, _permute_rows, _row_height, _write_fresh, _prepare_clone
    from .hwpx_rt_tables import ANCHOR_PREFIX, plan_regrid, reset_cloned_cell_identity, section_text_width
else:
    from hwpx_align import h, w, _permute_rows, _row_height, _write_fresh, _prepare_clone
    from hwpx_rt_tables import ANCHOR_PREFIX, plan_regrid, reset_cloned_cell_identity, section_text_width


def complete_continuations(pairs, bt, ct, grid):
    """A deleted column can leave an entire row of only continuation cells."""
    if len(bt.rows) != len(ct.rows):
        return None
    pairs = dict(pairs)
    claimed = set(pairs.values())
    for cell in grid:
        origin = cell['row']
        if origin not in pairs:
            continue
        for k in range(1, cell['rs']):
            i, j = origin + k, pairs[origin] + k
            if i in pairs or j in claimed or j >= len(ct.rows):
                continue
            cells = ct.rows[j].cells
            if cells and all(c.vcont for c in cells):
                pairs[i] = j
                claimed.add(j)
    return pairs if len(pairs) == len(bt.rows) else None


def _groups(cell, pairs):
    """Do not join unrelated rows, even for two identical merge origins."""
    groups = []
    for old in sorted(range(cell['row'], cell['row'] + cell['rs']), key=pairs.get):
        if not groups or pairs[old] != pairs[groups[-1][-1]] + 1 or old < groups[-1][-1]:
            groups.append([])
        groups[-1].append(old)
    return groups


def _blank_cell(owner):
    tc = deepcopy(owner)
    if any(n.tag not in {h('subList'), h('cellAddr'), h('cellSpan'), h('cellSz'), h('cellMargin')}
           for n in tc):
        return None
    sub = tc.find(h('subList'))
    if sub is None or len(sub) != 1 or sub[0].tag != h('p') or not _write_fresh(sub[0], ''):
        return None
    _prepare_clone(sub[0])
    reset_cloned_cell_identity(tc)
    return tc


def _anchors(cells):
    return [n.get(w('name')) for tc in cells for n in tc.iter(w('bookmarkStart'))
            if n.get(w('name'), '').startswith(ANCHOR_PREFIX)]


def project_order(st, bt, ct, grid, pairs, order):
    """Plan on copies. Bind surviving cells back to their real nodes for apply."""
    if st.find(h('cellzoneList')) is not None and len(st.find(h('cellzoneList'))):
        return None
    baseline, template = deepcopy(bt.node), deepcopy(st)
    _permute_rows(baseline, w('tr'), order)
    _permute_rows(template, h('tr'), order)
    rows = template.findall(h('tr'))
    heights = [_row_height(row) for row in rows]
    projected, originals, word_cells = {}, {}, {}
    for j, (row, wr) in enumerate(zip(rows, baseline.findall(w('tr')))):
        for tc in row.findall(h('tc')):
            a = tc.find(h('cellAddr'))
            projected[order[j], int(a.get('colAddr'))] = tc
            a.set('rowAddr', str(j))
        col = 0
        for cell, old in zip(wr.findall(w('tc')), bt.rows[order[j]].cells):
            word_cells[order[j], col] = cell
            originals[cell] = old.node
            col += old.span
    resized, fresh, protected = [], [], set()
    for cell in grid:
        start, col = cell['row'], cell['col']
        owner = projected[start, col]
        originals[owner] = cell['tc']
        if cell['rs'] == 1:
            continue
        groups = _groups(cell, pairs)
        if len(groups) == 1:
            continue
        protected.add(owner)
        occupied = [heights[pairs[i]] for g in groups for i in g]
        size = owner.find(h('cellSz'))
        if size is None or not all(occupied) or str(sum(occupied)) != size.get('height'):
            return None
        for group in groups:
            j = pairs[group[0]]
            height = sum(heights[pairs[i]] for i in group)
            if group[0] == start:
                tc = owner
                resized.append((cell['tc'], len(group), height))
            else:
                # A detached continuation acquires a blank cell, never the
                # origin's text, IDs or embedded objects.
                tc = _blank_cell(owner)
                if tc is None:
                    return None
                tc.find(h('cellAddr')).set('rowAddr', str(j))
                rows[j].append(tc)
                fresh.append(tc)
            tc.find(h('cellSpan')).set('rowSpan', str(len(group)))
            tc.find(h('cellSz')).set('height', str(height))
            lead = word_cells.get((group[0], col))
            mark = lead.find(w('tcPr') + '/' + w('vMerge')) if lead is not None else None
            if mark is None:
                return None
            if len(group) == 1:
                mark.getparent().remove(mark)
            else:
                mark.set(w('val'), 'restart')
    try:
        width = section_text_width(st.getroottree().getroot())
    except (ValueError, TypeError, AttributeError):
        width = None
    plan = plan_regrid(template, baseline, ct.node, text_width=width)
    if not plan.ok or plan.kind not in ('add_col', 'del_col', 'width_only', 'unchanged'):
        return None
    # Never discard a split origin or a newly exposed slot as a missing column.
    if not protected.union(fresh).isdisjoint(plan.removed):
        return None
    plan.table = st
    for cells in plan.rows:
        for cell in cells:
            if cell['sources'] and _anchors(cell['baseline']) != _anchors([cell['current']]):
                return None
            cell['baseline'] = [originals[n] for n in cell['baseline']]
            cell['sources'] = [originals.get(n, n) for n in cell['sources']]
    return baseline, plan, resized, fresh


def apply_order(op, ids):
    _permute_rows(op['table'], h('tr'), op['order'])
    for tc, span, height in op['resized']:
        tc.find(h('cellSpan')).set('rowSpan', str(span))
        tc.find(h('cellSz')).set('height', str(height))
    for tc in op['fresh']:
        for p in tc.iter(h('p')):
            p.set('id', str(ids.next_paragraph_id()))
