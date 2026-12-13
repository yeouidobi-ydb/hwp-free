"""Optional, range-bound Word comment extensions. No executable or raw XML payload."""
import io
import json
import re
from datetime import datetime
from hashlib import sha256
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET

if __package__:
    from .resource_guard import current_budget, guarded_conversion
    from .docx_source import _Reader
else:
    from resource_guard import current_budget, guarded_conversion
    from docx_source import _Reader

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
P = '{http://schemas.microsoft.com/office/word/2010/wordml}paraId'
X = '{http://schemas.microsoft.com/office/word/2012/wordml}'
HP = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
REL = 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended'
EXT = 'word/commentsExtended.xml'
EXT_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml'
COMMENTS = 'word/comments.xml'
MAIN = 'word/document.xml'
IGNORABLE = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable'
TEXT_ID = '{http://schemas.microsoft.com/office/word/2010/wordml}textId'
MARKERS = (W+'commentRangeStart', W+'commentRangeEnd', W+'commentReference')
SIDE = 'META-INF/hwp-free-comment-threads-v1.json'
PREFIX = 'hwp-free:comment-threads:v1:'
LIMIT = 1024 * 1024
MAX_COMMENTS = 2048


def _check(condition):
    if not condition:
        raise ValueError('Unmatched or unsupported comment thread')


def _validate_graph(edges):
    for key in edges:
        seen = set()
        while key is not None:
            _check(key in edges and key not in seen and len(seen) < 64)
            seen.add(key)
            key = edges[key][0]


def word_graph(comments, extension):
    """Resolve Word paragraph identifiers to comment IDs before any renumbering."""
    _check(comments is not None and extension.tag == X+'commentsEx' and
           0 < len(comments) <= MAX_COMMENTS and len(extension) <= MAX_COMMENTS)
    ids, last, seen = {}, {}, set()
    for comment in comments:
        ident = comment.get(W+'id', '')
        _check(comment.tag == W+'comment' and re.fullmatch(r'0|[1-9][0-9]{0,9}', ident) and ident not in ids)
        ids[ident] = (None, False)
        ps = comment.findall(W+'p')
        _check(ps)
        for p in ps:
            if P not in p.attrib:
                continue
            pid = p.get(P).upper()
            _check(re.fullmatch('[0-9A-F]{8}', pid) and pid not in seen)
            seen.add(pid)
            if p is ps[-1]:
                last[pid] = ident
    visited = set()
    for entry in extension:
        pid = entry.get(X+'paraId', '').upper()
        parent = entry.get(X+'paraIdParent', '').upper()
        done = entry.get(X+'done', '0').lower()
        _check(entry.tag == X+'commentEx' and pid in last and pid not in visited)
        _check(not parent or parent in last)
        _check(done in ('1', 'true', 'on', '0', 'false', 'off'))
        visited.add(pid)
        ids[last[pid]] = (last.get(parent), done in ('1', 'true', 'on'))
    _validate_graph(ids)
    return ids


def _plain_reply(comment):
    lines = []
    for p in comment:
        _check(p.tag == W+'p')
        fragments = []
        for r in p:
            if r.tag == W+'pPr':
                continue
            _check(r.tag == W+'r' and r.find('.//'+W+'vanish') is None)
            for n in r:
                _check(n.tag in (W+'rPr', W+'annotationRef', W+'t'))
                if n.tag == W+'t':
                    fragments.append(n.text or '')
        lines.append(''.join(fragments))
    return dict(author=comment.get(W+'author', ''), date=comment.get(W+'date', ''),
                initials=comment.get(W+'initials', ''), lines=lines)


@guarded_conversion
def source_records(path, fields):
    with ZipFile(path) as z:
        budget = current_budget()
        budget.zip_directory(z)
        budget.xml_parts(z)
        reader = _Reader(z)
        main = reader.by_type('', 'officeDocument')
        part = reader.by_type(main, 'commentsExtended')
        if not part:
            return []
        comments = reader.xml(reader.by_type(main, 'comments'))
        graph = word_graph(comments, reader.xml(part))
        if not any(parent or done for parent, done in graph.values()):
            return []
        marks = {n.get(W+'id') for n in reader.xml(main).iter()
                 if n.tag in (W+'commentRangeStart', W+'commentRangeEnd', W+'commentReference')}
        _check(marks == fields.keys() and marks <= graph.keys())
        indices = {ident: i for i, ident in enumerate(graph)}
        records = []
        for node in comments:
            ident = node.get(W+'id')
            parent, done = graph[ident]
            item = dict(parent=indices.get(parent), done=done, field=fields.get(ident))
            if ident not in fields:
                _check(parent is not None)
                item.update(_plain_reply(node))
            records.append(item)
        _validate(records)
        return records


def _validate(records):
    _check(isinstance(records, list) and 0 < len(records) <= MAX_COMMENTS)
    edges, fields = {}, set()
    for i, record in enumerate(records):
        _check(isinstance(record, dict))
        parent, done, field = record['parent'], record['done'], record['field']
        _check(type(done) is bool and (parent is None or type(parent) is int))
        edges[i] = (parent, done)
        keys = {'parent', 'done', 'field'}
        if field is not None:
            _check(type(field) is int and 0 < field <= 0xffffffff and field not in fields)
            fields.add(field)
        else:
            keys.update(('lines', 'date', 'initials', 'author'))
            _check(parent is not None and isinstance(record['lines'], list) and 1 <= len(record['lines']) <= 256)
            for text in [record['author'], record['initials'], record['date'], *record['lines']]:
                _check(isinstance(text, str) and len(text) <= 65536)
                ET.Element('test').text = text  # XML-compatible scalar values only
            if record['date']:
                datetime.fromisoformat(record['date'])
        _check(record.keys() == keys)
    _validate_graph(edges)
    return fields


def _original_paths(previous, current):
    """Map only proven shifts of intact hosts across plain body paragraphs."""
    def index(root):
        paragraphs = {p.get('id'): p for p in root}
        _check(len(paragraphs) == len(root) and None not in paragraphs and '' not in paragraphs)
        _check(all(p.tag == HP+'p' for p in root))
        return paragraphs

    before, after = index(previous), index(current)
    _check([i for i in before if i in after] == [i for i in after if i in before])
    for ident in before.keys() ^ after.keys():
        p = before[ident] if ident in before else after[ident]
        _check(all(n.tag in {HP+'run', HP+'linesegarray'} for n in p))
        _check(all(n.tag == HP+'t' and not len(n) for run in p.findall(HP+'run') for n in run))
        _check(not any(n.tag == HP+'ctrl' for n in p.iter()))
    return {after[i]: p for i, p in before.items() if i in after}


def _seal(z, payload, fields, *, writing=False, replacing=False, script_source=None, prior_order=None):
    """Bind the records to field IDs, exact locations and covered paragraphs.

    Other paragraphs may be edited. A moved, rewritten or incomplete range
    invalidates the whole graph. A digest detects changes, not authorship.
    """
    digest = sha256(payload)
    digest.update(sha256(z.read('Contents/content.hpf')).digest())
    seen, marker, patched = set(), None, None
    for name in sorted(n for n in z.namelist() if re.fullmatch(r'Contents/section[0-9]+\.xml', n)):
        root = ET.fromstring(z.read(name), ET.XMLParser(resolve_entities=False, no_network=True))
        tree = root.getroottree()
        _check(not tree.docinfo.doctype)
        paths = None
        if prior_order is not None:
            _check(not writing)
            previous = ET.fromstring(prior_order.read(name), ET.XMLParser(resolve_entities=False, no_network=True))
            paths = _original_paths(previous, root)
        if script_source is not None:
            # Only the verified math writer may change a covered equation.
            # Reproduce the original digest with just those scripts reverted.
            old = ET.fromstring(script_source.read(name), ET.XMLParser(resolve_entities=False, no_network=True))
            scripts = {old.getroottree().getelementpath(s): s.text
                       for s in old.iter(HP+'script') if s.getparent().tag == HP+'equation'}
            for s in root.iter(HP+'script'):
                if s.getparent().tag == HP+'equation' and tree.getelementpath(s) in scripts:
                    s.text = scripts[tree.getelementpath(s)]
        active, covered = set(), set()
        for n in root.iter():
            if n.tag == HP+'fieldBegin' and n.get('type') == 'MEMO':
                key = int(n.get('id', ''))
                _check(key in fields and key not in seen)
                seen.add(key)
                active.add(str(key))
                if marker is None:
                    marker = n.get('metaTag', '')
                    patched = (name, root, n)
                    n.set('metaTag', '')
                else:
                    _check(not n.get('metaTag'))
            elif n.tag == HP+'fieldEnd' and n.get('beginIDRef') in active:
                active.remove(n.get('beginIDRef'))
            elif n.tag == HP+'p' and active:
                covered.add(n)
                continue
            else:
                continue
            p = next(n.iterancestors(HP+'p'), None)
            _check(p is not None)
            covered.add(p)
            path = tree.getelementpath(n)
            if paths is not None:
                # Adjust only the top-level index. The original digest still
                # authenticates each relative path and every covered paragraph,
                # including intervening paragraphs of multi-paragraph ranges.
                host = p
                while host.getparent() is not root:
                    host = host.getparent()
                _check(host in paths)
                original = previous.getroottree().getelementpath(paths[host])
                path = original + path[len(tree.getelementpath(host)):]
            digest.update(path.encode())
        _check(not active)
        for p in root.iter(HP+'p'):
            if p in covered:
                digest.update(name.encode())
                digest.update(sha256(ET.tostring(p, with_tail=False)).digest())
    _check(seen == fields and patched is not None)
    expected = PREFIX + digest.hexdigest()
    if writing:
        _check(marker.startswith(PREFIX) if replacing else not marker)
        name, root, node = patched
        node.set('metaTag', expected)
        return name, ET.tostring(root, encoding='UTF-8', xml_declaration=True)
    _check(marker == expected)


def _resave_warning(records):
    # A detached reply is preserved in XML but Mac Word drops it on save.
    # Inventing a body range changes the protected anchors and can also
    # change the reply's resolution state to match its parent.
    if any(r['field'] is None for r in records):
        return dict(code='DETACHED_REPLY_RESAVE_RISK',
                    detail='Word may delete replies without a body reference when saving the DOCX again. '
                           'Keep the original file and check replies after saving.')


def embed(data, path, fields, warnings):
    try:
        records = source_records(path, fields)
        if not records:
            return data
        payload = json.dumps(records, ensure_ascii=False, separators=(',', ':')).encode()
        _check(len(payload) <= LIMIT)
        result = io.BytesIO()
        with ZipFile(io.BytesIO(data)) as src, ZipFile(result, 'w') as dst:
            name, replacement = _seal(src, payload, set(fields.values()), writing=True)
            for info in src.infolist():
                dst.writestr(info, replacement if info.filename == name else src.read(info))
            dst.writestr(SIDE, payload, compress_type=ZIP_DEFLATED)
    except (ValueError, TypeError, KeyError, OverflowError, ET.XMLSyntaxError):
        warnings.append(dict(kind='comment_threads', code='COMMENT_THREADS_UNSUPPORTED',
                             detail='Unsupported or inconsistent Word comment data. Only native HWPX memos were written.'))
        return data
    risk = _resave_warning(records)
    if risk:
        warnings.append(dict(kind='comment_threads', **risk))
    warnings.append(dict(kind='comment_threads', code='COMMENT_THREADS_EMBEDDED',
                         detail='Word reply text and thread state may be stored separately in the HWPX package. '
                                'They are not native Hancom thread controls.'))
    return result.getvalue()


def read_records(z):
    _check(z.namelist().count(SIDE) == 1 and z.getinfo(SIDE).file_size <= LIMIT)
    payload = z.read(SIDE)
    records = json.loads(payload.decode('utf-8'))
    _check(json.dumps(records, ensure_ascii=False, separators=(',', ':')).encode() == payload)
    fields = _validate(records)
    _seal(z, payload, fields)
    return records


def restore(engine):
    z = engine.src.z
    if SIDE not in z.namelist() and not any(tag.startswith(PREFIX) for _, _, tag in engine.thread_fields):
        return
    try:
        records = read_records(z)
        fields = {int(key): comment for key, comment, _ in engine.thread_fields}
        _check(len(fields) == len(engine.thread_fields) and fields.keys() == _validate(records))
        comments = engine.pkg.tree('word/comments.xml')
        _check(len(comments) == len(fields))
        extension = ET.Element(X+'commentsEx', nsmap={'w15': X[1:-1]})
        used = {n.get(P).upper() for tree in engine.pkg.trees.values() for n in tree.iter() if P in n.attrib}
        ids, candidate = [], 1
        for _ in records:
            while f'{candidate:08X}' in used:
                candidate += 1
            ids.append(f'{candidate:08X}')
            candidate += 1
        for i, r in enumerate(records):
            if r['field'] is not None:
                _check(fields[r['field']].find(W+'p') is not None)
            entry = ET.SubElement(extension, X+'commentEx', {X+'paraId': ids[i], X+'done': str(int(r['done']))})
            if r['parent'] is not None:
                entry.set(X+'paraIdParent', ids[r['parent']])
    except (ValueError, TypeError, KeyError, OverflowError, RecursionError, ET.XMLSyntaxError):
        engine.notice('COMMENT_THREADS_IGNORED', 'Auxiliary Word comment data is missing, changed or inconsistent. '
                      'Only the native memos were converted.', 'warning')
        return
    for i, r in enumerate(records):
        if r['field'] is not None:
            node = fields[r['field']]
        else:
            node = ET.SubElement(comments, W+'comment', {W+'id': str(len(comments)), W+'author': r['author']})
            for key in ('initials', 'date'):
                if r[key]:
                    node.set(W+key, r[key])
            for text in r['lines']:
                p = ET.SubElement(node, W+'p')
                t = ET.SubElement(ET.SubElement(p, W+'r'), W+'t')
                t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                t.text = text
        node.findall(W+'p')[-1].set(P, ids[i])
    engine.pkg.part(EXT, extension, EXT_CONTENT_TYPE)
    engine.pkg.rel('word/document.xml', EXT, 'commentsExtended')
    engine.pkg.tree('word/_rels/document.xml.rels')[-1].set('Type', REL)
    risk = _resave_warning(records)
    if risk:
        engine.notice(risk['code'], risk['detail'], 'warning')
    engine.notice('COMMENT_THREADS_RESTORED', 'This DOCX includes Word comment threads and may include reply text '
                  'from auxiliary HWPX data. Review before sharing.', 'warning')


def _positions(root):
    """Protect both ends and the reference, including equal-text ranges."""
    tree = root.getroottree()
    return [(tree.getelementpath(n), n.get(W+'id'), n.getparent().index(n))
            for n in root.iter(*MARKERS)]


def _new_reply(comment, entry):
    """Only plain text and Word's standard comment labels can be flattened safely."""
    _check(set(entry.attrib) <= {X+'paraId', X+'paraIdParent', X+'done'} and not len(entry)
           and not (entry.text or '').strip() and not (entry.tail or '').strip())
    _check(set(comment.attrib) <= {W+'id', W+'date', W+'author', W+'initials'})
    children = {
        W+'comment': {W+'p'}, W+'p': {W+'pPr', W+'r'}, W+'pPr': {W+'pStyle'},
        W+'r': {W+'rPr', W+'annotationRef', W+'t'}, W+'rPr': {W+'rStyle'},
    }
    for node in comment.iter():
        _check(not (node.tail or '').strip())
        if node.tag != W+'t':
            _check(not (node.text or '').strip())
        _check(all(child.tag in children.get(node.tag, ()) for child in node))
        if node.tag == W+'pStyle':
            _check(node.get(W+'val') == 'CommentText')
        if node.tag == W+'rStyle':
            _check(node.get(W+'val') == 'CommentReference')
    return _plain_reply(comment)


def _collect_new_replies(old, new, comments, edited, graph):
    """Detach proven additions before comparing all original comments and edges."""
    if len(edited) == len(comments):
        return []
    # Record order follows commentsExtended. Word comment definitions can be
    # in a different order, and their IDs need not be consecutive.
    prior = {entry.get(X+'paraId'): i for i, entry in enumerate(old)}
    indices = {node.findall(W+'p')[-1].get(P): node.get(W+'id') for node in comments}
    positions = {indices[pid]: i for pid, i in prior.items()}
    added = [node for node in edited if node.get(W+'id') not in positions]
    _check(len(added) == len(edited) - len(comments))
    positions.update((node.get(W+'id'), i) for i, node in enumerate(added, len(old)))
    entries = {entry.get(X+'paraId').upper(): entry for entry in new}
    replies = []
    for node in added:
        parent, done = graph[node.get(W+'id')]
        pid = node.findall(W+'p')[-1].get(P, '').upper()
        _check(parent in positions and pid not in prior and pid in entries)
        entry = entries[pid]
        replies.append(dict(parent=positions[parent], done=done, field=None, **_new_reply(node, entry)))
        edited.remove(node)
        new.remove(entry)
    return replies


def _saved_comment_view(root, expected_dates):
    """Recognize the annotation label and timestamp serialization used by Word."""
    _check(root.getprevious() is None and root.getnext() is None)
    _check(root.tag == W+'comments')
    root.attrib.pop(IGNORABLE, None)
    for comment in root:
        if comment.get(W+'initials') == '':
            del comment.attrib[W+'initials']
        date = expected_dates.get(comment.get(W+'id'), '')
        if (re.fullmatch(r'\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z', date)
                and comment.get(W+'date') == date[:-3]+'00Z'):
            comment.set(W+'date', date)
        for paragraph in comment.findall(W+'p'):
            paragraph.attrib.pop(TEXT_ID, None)
            paragraph.attrib.pop(P, None)
        first = comment.find(W+'p')
        label = first.find(W+'r')
        if label is not None and [c.tag for c in label] == [W+'rPr', W+'annotationRef']:
            properties, reference = label
            style = properties.find(W+'rStyle')
            if (len(properties) == 1 and style is not None and set(style.attrib) == {W+'val'}
                    and not properties.attrib and not reference.attrib and not len(reference)
                    and all(not (n.text or '').strip() and not (n.tail or '').strip() for n in label.iter())
                    and all(k in {W+'rsidR', W+'rsidRPr'} for k in label.attrib)):
                first.remove(label)
    for node in root.iter():
        for key in list(node.attrib):
            if key in {W+'rsidR', W+'rsidRPr', W+'rsidRDefault', W+'rsidP', W+'rsidDel'}:
                del node.attrib[key]
    return root


def _range_offsets(root):
    if __package__:
        from .hwpx_rt_notes import _word_offsets
    else:
        from hwpx_rt_notes import _word_offsets
    offsets = {}
    def record_marker(node, offset):
        if node.tag in MARKERS:
            offsets[node] = offset
    for paragraph in root.iter(W+'p'):
        _word_offsets(paragraph, record_marker)
    return [offsets[node] for node in root.iter(*MARKERS)]


def plan_detached_recovery(template, expected, current, *, editable_equations=False):
    """Prove the current package lost only the previously unanchored replies.

    The original replies come from the sealed template. The two current
    comment parts must independently account for every surviving definition and
    edge before they may be replaced with their regenerated counterparts.
    A user deletion can leave the same XML as a Word save that drops the reply.
    The caller requires explicit consent before applying this plan.
    """
    if __package__:
        from .roundtrip_opc import document_view, normalize, parse, semantic
    else:
        from roundtrip_opc import document_view, normalize, parse, semantic
    if EXT not in expected:
        return None
    _check(EXT in current and COMMENTS in current)
    old, new = parse(expected[EXT]), parse(current[EXT])
    if len(new) >= len(old):
        return None
    with ZipFile(io.BytesIO(template)) as package:
        records = read_records(package)
    detached = {entry.get(X+'paraId') for entry, record in zip(old, records, strict=True)
                if record['field'] is None}
    _check(detached and len(old) - len(new) == len(detached))
    comments, edited = parse(expected[COMMENTS]), parse(current[COMMENTS])
    word_graph(comments, old)
    word_graph(edited, new)
    _check(new.getprevious() is None and new.getnext() is None)
    new.attrib.pop(IGNORABLE, None)
    old[:] = [entry for entry in old if entry.get(X+'paraId') not in detached]
    old[:] = sorted(old, key=lambda entry: entry.get(X+'paraId'))
    new[:] = sorted(new, key=lambda entry: entry.get(X+'paraId'))
    _check(semantic(old) == semantic(new))
    comments[:] = [node for node in comments if node.findall(W+'p')[-1].get(P) not in detached]
    old_ids = {node.findall(W+'p')[-1].get(P): node.get(W+'id') for node in comments}
    new_ids = {node.findall(W+'p')[-1].get(P): node.get(W+'id') for node in edited}
    _check(old_ids.keys() == new_ids.keys())
    inverse = {ident: old_ids[pid] for pid, ident in new_ids.items()}
    for node in edited:
        node.set(W+'id', inverse[node.get(W+'id')])
    comments[:] = sorted(comments, key=lambda node: node.get(W+'id'))
    edited[:] = sorted(edited, key=lambda node: node.get(W+'id'))
    dates = {node.get(W+'id'): node.get(W+'date', '') for node in comments}
    original = document_view(_saved_comment_view(comments, {}))
    actual = document_view(_saved_comment_view(edited, dates))
    _check(semantic(original) == semantic(actual))
    remapped = parse(current[MAIN])
    for node in remapped.iter(*MARKERS):
        node.set(W+'id', inverse[node.get(W+'id')])
    before = document_view(normalize(parse(expected[MAIN])))
    after = document_view(normalize(remapped))
    positions = _positions(before)
    _check(positions == _positions(after) and _range_offsets(before) == _range_offsets(after))
    _check({ident for _, ident, _ in positions} == set(old_ids.values()))
    return dict(records=records, changes={}, template=template, editable_equations=editable_equations,
                resave_warning=_resave_warning(records), recovered_detached=len(detached),
                overlay={EXT: expected[EXT], COMMENTS: expected[COMMENTS],
                         MAIN: ET.tostring(remapped, encoding='UTF-8')})


def plan_update(template, expected, current, *, editable_equations=False):
    """Accept done flags, detached reply text and new detached plain replies.

    The expected parts were independently regenerated from the verified form.
    Normalize only deltas compared in full here, after OPC and revision checks.
    """
    if __package__:
        from .roundtrip_opc import parse, semantic
    else:
        from roundtrip_opc import parse, semantic
    body = 'word/comments.xml'
    main = 'word/document.xml'
    if EXT not in expected:
        return None
    with ZipFile(io.BytesIO(template)) as package:
        records = read_records(package)
    old, new = parse(expected[EXT]), parse(current[EXT])
    comments, edited = parse(expected[body]), parse(current[body])
    _check(len(records) == len(old) == len(comments) <= len(edited) == len(new))
    graph = word_graph(edited, new)
    replies = _collect_new_replies(old, new, comments, edited, graph)
    # Word may assign IDs to previously unnumbered paragraphs on save.
    # word_graph already checked uniqueness and rejects all references to
    # non-final IDs. Ignore only these new, unreferenced IDs in the comparison.
    for before, after in zip(comments, edited, strict=True):
        for original_p, edited_p in zip(before.findall(W+'p')[:-1], after.findall(W+'p')[:-1], strict=True):
            if P not in original_p.attrib and P in edited_p.attrib:
                _check(0 < int(edited_p.get(P), 16) < 0x80000000)
                del edited_p.attrib[P]
    by_pid = {node.findall(W+'p')[-1].get(P): node for node in edited}
    changes = {}
    for i, (original, entry, record) in enumerate(zip(old, new, records)):
        pid = original.get(X+'paraId')
        node = by_pid[pid]
        _, done = graph[node.get(W+'id')]
        if done != record['done']:
            changes['comment_states'] = changes.get('comment_states', 0) + 1
            record['done'] = done
        entry.set(X+'done', original.get(X+'done'))
        if record['field'] is None:
            ps = node.findall(W+'p')
            _check(len(ps) == len(record['lines']))
            lines = []
            for p, before in zip(ps, record['lines']):
                texts = list(p.iter(W+'t'))
                _check(len(texts) == 1)
                lines.append(texts[0].text or '')
                texts[0].text = before
            if lines != record['lines']:
                changes['reply_texts'] = changes.get('reply_texts', 0) + 1
                record['lines'] = lines
    _check(semantic(old) == semantic(new) and semantic(comments) == semantic(edited))
    if replies:
        changes['replies_added'] = len(replies)
        records.extend(replies)
    if changes:
        _check(_positions(parse(expected[main])) == _positions(parse(current[main])))
    _validate(records)
    return dict(records=records, changes=changes, template=template, editable_equations=editable_equations,
                resave_warning=_resave_warning(records),
                overlay={EXT: expected[EXT], body: expected[body]})


def finish_update(data, plan):
    """Recheck all native ranges before sealing and reopening the final output."""
    records = plan['records']
    fields = _validate(records)
    payload = json.dumps(records, ensure_ascii=False, separators=(',', ':')).encode()
    _check(len(payload) <= LIMIT)
    result = io.BytesIO()
    with ZipFile(io.BytesIO(data)) as src:
        old = src.read(SIDE)
        with ZipFile(io.BytesIO(plan['template'])) as original:
            _check(old == original.read(SIDE))
            scripts = original if plan['editable_equations'] else None
            try:
                _seal(src, old, fields, script_source=scripts)
            except ValueError:
                # Check the *old* seal first, before binding the new locations.
                _seal(src, old, fields, prior_order=original)
            else:
                if old == payload and scripts is None:
                    return data
        name, replacement = _seal(src, payload, fields, writing=True, replacing=True)
        if old == payload and src.read(name) == replacement:
            return data
        with ZipFile(result, 'w') as dst:
            for info in src.infolist():
                if info.filename == name:
                    content = replacement
                elif info.filename == SIDE:
                    content = payload
                else:
                    content = src.read(info)
                dst.writestr(info, content)
    with ZipFile(result) as check:
        _check(read_records(check) == records)
    return result.getvalue()
