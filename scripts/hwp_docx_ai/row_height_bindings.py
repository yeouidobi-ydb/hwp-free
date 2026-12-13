"""Keep edited Word minima out of automatic one-page form compaction.

HWPX stores the actual cell height. The optional side file only exempts
a matching row from compaction. It cannot supply a height or force clipping.
"""
from hashlib import sha256
from io import BytesIO
import json
from zipfile import ZIP_DEFLATED, ZipFile

SIDE = 'META-INF/hwp-free-row-heights-v1.json'
HP = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
LIMIT = 1024 * 1024


def _height(row, index):
    cells = row.findall(HP + 'tc')
    if not cells:
        return None
    values = set()
    for cell in cells:
        addr, size = cell.find(HP + 'cellAddr'), cell.find(HP + 'cellSz')
        if addr is None or addr.get('rowAddr') != str(index) or size is None:
            return None
        values.add(size.get('height'))
    return values.pop() if len(values) == 1 else None


def _binding(digest, part, table, row, value):
    # Bind the coordinates too, even when neighbouring heights coincide.
    # This detects accidental edits, not authorship.
    key = json.dumps([part, table, row, value], separators=(',', ':')).encode()
    return sha256(digest + key).hexdigest()


def read(archive):
    if archive.namelist().count(SIDE) != 1 or archive.getinfo(SIDE).file_size > LIMIT:
        return {}
    try:
        records = json.loads(archive.read(SIDE))
        if not isinstance(records, list):
            return {}
        sections = {}
        for part, digest, table, row, value in records:
            if not all(isinstance(x, str) for x in (part, digest, value)) or not value.isascii() or not value.isdigit():
                return {}
            if type(table) is not int or type(row) is not int or min(table, row) < 0:
                return {}
            entries = sections.setdefault(part, {})
            if (table, row) in entries:
                return {}
            entries[table, row] = (digest, value)
        return sections
    except (ValueError, TypeError, RecursionError):
        return {}


def resolve(sections, part, data, root):
    if part not in sections:
        return set()
    entries = sections[part]
    digest = sha256(data).digest()
    found = set()
    for t, table in enumerate(root.iter(HP + 'tbl')):
        for r, row in enumerate(table.findall(HP + 'tr')):
            if (t, r) in entries:
                binding, value = entries[t, r]
                if binding != _binding(digest, part, t, r, value) or value != _height(row, r):
                    return set()
                found.add(row)
    return found if len(found) == len(entries) else set()


def existing(archive, roots):
    sections = read(archive)
    return {row for part, root in roots.items() if part in sections
            for row in resolve(sections, part, archive.read(part), root)}


def save(data, roots, selected):
    if not selected:
        return data
    records = []
    with ZipFile(BytesIO(data)) as source:
        for part, root in roots.items():
            digest = None
            for t, table in enumerate(root.iter(HP + 'tbl')):
                for r, row in enumerate(table.findall(HP + 'tr')):
                    if row not in selected:
                        continue
                    value = _height(row, r)
                    if value:
                        digest = digest or sha256(source.read(part)).digest()
                        records.append([part, _binding(digest, part, t, r, value), t, r, value])
        if not records:
            return data
        raw = json.dumps(records, separators=(',', ':')).encode()
        if len(raw) > LIMIT:
            raise ValueError('Too many edited form row heights')
        output = BytesIO()
        with ZipFile(output, 'w') as dest:
            for info in source.infolist():
                if info.filename != SIDE:
                    dest.writestr(info, source.read(info))
            dest.writestr(SIDE, raw, compress_type=ZIP_DEFLATED)
    return output.getvalue()
