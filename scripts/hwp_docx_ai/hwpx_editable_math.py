"""Bounded, reversible subset of OMML for inline HWPX equation objects."""
import re
from xml.etree import ElementTree as ET

if __package__:
    from .docx_math import OMATH as M, math_children
    from .hwpx_equations import equation
    from .hwpx_package import qn
else:
    from docx_math import OMATH as M, math_children
    from hwpx_equations import equation
    from hwpx_package import qn

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_ARGUMENTS = {"f": ("num", "den"), "sSub": ("e", "sub"), "sSup": ("e", "sup"),
              "sSubSup": ("e", "sub", "sup"), "rad": ("deg", "e"), "d": ("e",)}
_PROPERTIES = {"f": {"type"}, "rad": {"degHide"}, "d": {"begChr", "endChr"}}
_MAX_SCRIPT = 4096


def structure(node, *, advanced=True):
    """Preserve argument boundaries; ignore run segmentation and plain grouping boxes."""
    if node.tag != M + "oMath":
        raise ValueError("expected oMath")

    # A box with properties was previously unsupported. Only accept Word's
    # font-only expansion if no other run or control formatting is discarded.
    word_boxes = next(node.iter(M + "boxPr"), None) is not None

    def sequence(parent, depth):
        if depth > 32:
            raise ValueError("deep expression")
        terms = []
        for child in parent:
            name = child.tag.removeprefix(M)
            if name == "r":
                parts = []
                for element in math_children(child):
                    if element.tag == M + "t":
                        parts.append(element.text or "")
                    elif word_boxes or element.tag not in (M + "rPr", W + "rPr"):
                        raise ValueError("unsupported math run")
                terms.append("".join(parts))
                continue
            args = list(math_children(child))
            if name == "box" and len(args) == 1 and args[0].tag == M + "e":
                terms.extend(sequence(args[0], depth + 1))
                continue
            if name not in _ARGUMENTS:
                raise ValueError("unsupported operator")
            props = {}
            if args and args[0].tag == M + name + "Pr":
                for entry in args.pop(0):
                    key = entry.tag.removeprefix(M)
                    if key == "ctrlPr" and not word_boxes:
                        continue
                    if key not in _PROPERTIES.get(name, ()) or key in props:
                        raise ValueError("unsupported property")
                    props[key] = entry.get(M + "val", "1")
            if name == "rad" and len(args) == 1 and args[0].tag == M + "e":
                # Some producers omit the empty degree of a square root.
                pass
            elif tuple(a.tag for a in args) != tuple(M + arg for arg in _ARGUMENTS[name]):
                raise ValueError("unexpected arguments")
            elif name == "rad":
                degree = args.pop(0)
                if any(c.tag not in (M + "r", M + "rPr", W + "rPr", M + "t") or c.text
                       for c in degree.iter() if c is not degree):
                    # Never make a hidden index visible or discard it silently.
                    if not advanced or props.get("degHide", "0").lower() not in ("0", "false", "off"):
                        raise ValueError("unsupported radical index")
                    name = "root"
                    args.insert(0, degree)
            if name == "f" and props.get("type", "bar") != "bar":
                if not advanced or props["type"] != "noBar":
                    raise ValueError("unsupported fraction type")
                name = "atop"
            if name == "d":
                pair = props.get("begChr", "("), props.get("endChr", ")")
                if pair not in (("(", ")"), ("[", "]")):
                    raise ValueError("unsupported delimiters")
                name = "".join(pair)
            terms.append((name, *(sequence(a, depth + 1) for a in args)))
        merged = []
        parts = []
        for term in terms:
            if isinstance(term, str):
                parts.append(term)
            else:
                if parts:
                    merged.append("".join(parts))
                    parts = []
                merged.append(term)
        if parts:
            merged.append("".join(parts))
        if not merged or "" in merged:
            raise ValueError("empty argument")
        return tuple(merged)

    return sequence(node, 0)


def _script(terms):
    tokens = []
    for term in terms:
        if isinstance(term, str):
            if not re.fullmatch(r"[a-zA-Z0-9α-ωΑ-Ω+\-−=.,*/<>×÷±≤≥≠ ]+", term):
                raise ValueError("literal requires escaping")
            tokens.append(term.replace(" ", "~"))
            continue
        op, *args = term
        groups = ["{" + _script(arg) + "}" for arg in args]
        if op in ("f", "atop"):
            tokens.append(groups[0] + (" OVER " if op == "f" else " ATOP ") + groups[1])
        elif op == "root":
            tokens.append("ROOT " + groups[0] + " OF " + groups[1])
        elif op == "rad":
            tokens.append("SQRT " + groups[0])
        elif op in ("()", "[]"):
            tokens.append("LEFT " + op[0] + " " + groups[0] + " RIGHT " + op[1])
        else:
            base = groups[0]
            if op in ("sSub", "sSubSup"):
                base += "_" + groups[1]
            if op in ("sSup", "sSubSup"):
                base += "^" + groups[-1]
            tokens.append(base)
    return " ".join(tokens)


def parse_script(script):
    if not script or len(script) > _MAX_SCRIPT:
        raise ValueError("invalid equation length")
    math, error = equation(script)
    if error:
        raise ValueError("invalid equation script")
    return structure(math)


def editable_item(node, *, advanced=False):
    """Never opt in if parsing the generated script changes the source tree."""
    try:
        if sum(len(t.text or "") for t in node.iter(M + "t")) > _MAX_SCRIPT:
            return None
        tree = structure(node, advanced=advanced)
        script = _script(tree)
        if parse_script(script) == tree:
            return {"kind": "equation", "script": script, "omml": node}
    except (ValueError, RecursionError):
        pass
    return None


def _size(terms):
    """Estimate an inline box in em units. HWPX stores the initial layout."""
    width, height = 0, 1.2
    for term in terms:
        if isinstance(term, str):
            width += 0.65 * len(term)
            continue
        op, *args = term
        sizes = [_size(a) for a in args]
        x, y = sizes[0]
        if op == "root":
            x, y = sizes[1][0] + 1 + x * 0.65, sizes[1][1] + y * 0.55
        elif op in ("f", "atop"):
            x, y = max(x, sizes[1][0]) + 0.4, y + sizes[1][1] + 0.25
        elif op == "rad" or op in ("()", "[]"):
            x, y = x + 1, y + 0.25
        else:
            x += 0.75 * max(a[0] for a in sizes[1:])
            y += 0.55 * sum(a[1] for a in sizes[1:])
        width, height = width + x, max(height, y)
    return width, height


def write_equation(run, item, ident):
    unit = 1000
    width, height = _size(structure(item["omml"]))

    def child(parent, name, **values):
        return ET.SubElement(parent, qn("hp", name), {k: str(v) for k, v in values.items()})

    obj = child(run, "equation", id=ident, zOrder=0, numberingType="EQUATION", textWrap="TOP_AND_BOTTOM",
                textFlow="BOTH_SIDES", lock=0, dropcapstyle="None", version="Equation Version 60",
                baseLine=round(50 + 30 / height), textColor="#000000", baseUnit=unit, lineMode="CHAR", font="HYhwpEQ")
    child(obj, "sz", width=round(unit * width), widthRelTo="ABSOLUTE", height=round(unit * height),
          heightRelTo="ABSOLUTE", protect=0)
    child(obj, "pos", treatAsChar=1, affectLSpacing=0, flowWithText=1, allowOverlap=0, holdAnchorAndSO=0,
          vertRelTo="PARA", horzRelTo="PARA", vertAlign="TOP", horzAlign="LEFT", vertOffset=0, horzOffset=0)
    child(obj, "outMargin", left=0, right=0, top=0, bottom=0)
    child(obj, "script").text = item["script"]


def object_structure(node):
    scripts = node.findall(qn("hp", "script"))
    pos, size = node.find(qn("hp", "pos")), node.find(qn("hp", "sz"))
    if (len(scripts) != 1 or len(scripts[0]) or pos is None or pos.get("treatAsChar") != "1"
            or size is None or any(int(size.get(k, "0")) <= 0 for k in ("width", "height"))):
        raise ValueError("invalid inline equation")
    return parse_script(scripts[0].text)
