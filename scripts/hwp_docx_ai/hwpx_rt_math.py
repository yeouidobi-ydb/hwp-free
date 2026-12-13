"""Edit an existing equation in place after authenticating its prepared projection."""
from __future__ import annotations

import copy
from dataclasses import dataclass
from io import BytesIO
from zipfile import ZipFile

from lxml import etree as ET

if __package__:
    from .hwpx_editable_math import M, W, editable_item, parse_script, structure
    from .hwpx_xml import Source
else:
    from hwpx_editable_math import M, W, editable_item, parse_script, structure
    from hwpx_xml import Source

HP = "{http://www.hancom.co.kr/hwpml/2011/paragraph}"


def _signature(node):
    try:
        return structure(node)
    except ValueError:
        # An unsupported expression may remain untouched, but it cannot
        # serve as the source of an editable replacement.
        return ET.tostring(node, method="c14n", exclusive=True, with_comments=False)


def _locations(root):
    """Record the paragraph (including cell path) and the inline position."""
    result = []
    for para in root.iter(W + "p"):
        offset = 0
        for child in para:
            if child.tag == M + "oMath":
                result.append(((root.getroottree().getelementpath(para), offset), child))
                offset += 1
            elif child.tag == W + "r":
                for atom in child:
                    if atom.tag == W + "t":
                        offset += len(atom.text or "")
                    elif atom.tag != W + "rPr":
                        offset += 1
            elif child.tag not in (W + "pPr", W + "bookmarkStart", W + "bookmarkEnd", W + "proofErr"):
                offset += 1 + sum(len(t.text or "") for t in child.iter(W + "t"))
    if len(result) != sum(1 for _ in root.iter(M + "oMath")):
        raise ValueError("unsupported equation container")
    return result


@dataclass
class EquationPlan:
    before: list
    after: list
    replacements: dict


def plan_equations(baseline, current, enabled):
    """Remove only proven edits from the comparison copy. Keep all other XML."""
    if baseline.find(".//" + M + "oMath") is None and current.find(".//" + M + "oMath") is None:
        return None
    original, edited = _locations(baseline), _locations(current)
    if len(original) != len(edited):
        raise ValueError("equation count changed")
    for (old_pos, old), (new_pos, new) in zip(original, edited):
        if old_pos == new_pos:
            continue
        # A preceding insertion shifts the paragraph path, and a longer
        # prefix shifts the offset. The host bookmark can still establish
        # identity. Verify the exact new position after applying text edits.
        def host(math):
            p = math.getparent()
            marks = tuple(b.get(W + "name") for b in p.findall(W + "bookmarkStart")
                          if (b.get(W + "name") or "").startswith("Db"))
            return marks, "".join(n.text or "" for n in p.iter(W + "t"))
        before_host, before_text = host(old)
        after_host, after_text = host(new)
        if (before_host != after_host or
                (old_pos[1] != new_pos[1] and before_text == after_text)):
            raise ValueError("equation moved within the document")
    before = [(pos, _signature(n)) for pos, n in original]
    after = [(pos, _signature(n)) for pos, n in edited]
    if before == after:
        return None
    prior = {tree for _, tree in before}
    replacements = {}
    for i, ((_, old), (_, new)) in enumerate(zip(original, edited)):
        if before[i][1] == after[i][1]:
            continue
        if not enabled:
            raise ValueError("editing equations requires --editable-equations")
        if enabled != "advanced":
            # Reducing an advanced expression to a plain one is still an
            # advanced edit. Check the source as well as its replacement.
            structure(old, advanced=False)
        item = editable_item(new, advanced=enabled == "advanced")
        if item is None or isinstance(before[i][1], bytes):
            raise ValueError("equation outside the reversible subset")
        if after[i][1] in prior:
            raise ValueError("possible transfer from another equation")
        replacements[i] = item["script"]
        new.getparent().replace(new, copy.deepcopy(old))
    return EquationPlan(before, after, replacements)


def apply_equations(data, plan, parse):
    """Patch only hp:script and check the resulting Word structures and positions."""
    if __package__:
        from .hwpx_align import convert_output
    else:
        from hwpx_align import convert_output
    if not plan.replacements:
        reopened = convert_output(data, parse)
        if [(pos, _signature(n)) for pos, n in _locations(reopened)] != plan.after:
            raise ValueError("reopened equation or its location differs")
        return data
    changes = {}
    index = 0
    with ZipFile(BytesIO(data)) as src:
        for part in Source(src).sections:
            root = parse(src.read(part))
            touched = False
            for eq in root.iter(HP + "equation"):
                if any(n.tag in (HP + "header", HP + "footer", HP + "footNote", HP + "endNote", HP + "memo")
                       for n in eq.iterancestors()):
                    continue
                if index in plan.replacements:
                    scripts = eq.findall(HP + "script")
                    if (len(scripts) != 1 or len(scripts[0]) or
                            parse_script(scripts[0].text) != plan.before[index][1]):
                        raise ValueError("different source equation")
                    scripts[0].text = plan.replacements[index]
                    touched = True
                index += 1
            if touched:
                changes[part] = ET.tostring(root, encoding="UTF-8", xml_declaration=True)
        if index != len(plan.before):
            raise ValueError("ambiguous source equation count")
        output = BytesIO()
        with ZipFile(output, "w") as dest:
            for info in src.infolist():
                body = changes[info.filename] if info.filename in changes else src.read(info)
                dest.writestr(copy.copy(info), body)
    result = output.getvalue()
    reopened = convert_output(result, parse)
    if [(pos, _signature(n)) for pos, n in _locations(reopened)] != plan.after:
        raise ValueError("reopened equation or its location differs")
    return result
