"""Readable linear text for Word equations when writing an HWPX text run."""
import unicodedata

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
OMATH = f"{{{M}}}"
_WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_CONTAINERS = {"oMath", "r", "e", "num", "den", "deg", "sub", "sup", "lim", "fName", "box"}
_ACCENTS = {
    "\u0300": "grave", "\u0301": "acute", "\u0302": "hat", "\u0303": "tilde",
    "\u0304": "overline", "\u0306": "breve", "\u0307": "dot", "\u0308": "doubleDot",
    "\u030c": "check", "\u20d7": "vector",
}


def _tag(name):
    return OMATH + name


def math_children(node):
    """Skip only the exact default font chain Word adds to a fraction on save."""
    if node.tag in (_tag("box"), _tag("f")):
        path = (node.tag + "Pr", _tag("ctrlPr"), _WORD + "rPr")
    elif node.tag == _tag("r"):
        path = (_WORD + "rPr",)
    else:
        return node
    if len(node) < 2 or node[0].tag != path[0] or any(c.tag == path[0] for c in node[1:]):
        return node
    prop = node[0]
    for tag in path:
        if prop.tag != tag or prop.attrib or prop.text or prop.tail or len(prop) != 1:
            return node
        prop = prop[0]
    if (prop.tag == _WORD + "rFonts" and not len(prop) and not prop.text and not prop.tail
            and prop.attrib == {_WORD + "ascii": "Cambria Math", _WORD + "hAnsi": "Cambria Math"}):
        return node[1:]
    return node


def _property(node, name, default=""):
    value = node.find(name)
    return value.get(_tag("val"), default) if value is not None else default


def _hidden(node, prop, flag):
    value = node.find(f"{_tag(prop)}/{_tag(flag)}")
    return value is not None and value.get(_tag("val"), "1").lower() in ("1", "true", "on")


def _symbol(value):
    if unicodedata.category(value[0]).startswith("M"):
        return "\u25cc" + value
    return value


def _script_base(element, text):
    """Keep an operator or a prior script in the scope of the outer script."""
    if len(element) == 1 and element[0].tag == _tag("d"):
        delimiter = element[0]
        if (_property(delimiter, f"{_tag('dPr')}/{_tag('begChr')}", "(")
                and _property(delimiter, f"{_tag('dPr')}/{_tag('endChr')}", ")")):
            return text
    # A run boundary need not be an operand boundary. Scan the rendered base,
    # ignoring operators inside grouped arguments such as overline(x+y).
    closers = {"(": ")", "[": "]", "{": "}"}
    stack = []
    for char in text:
        if char in closers:
            stack.append(closers[char])
        elif stack and char == stack[-1]:
            stack.pop()
        elif not stack and char in "+-−±∓*×⋅·∗/÷∕⁄^_=<>≤≥≠":
            return f"({text})"
    return text


def _render(node, unsupported):
    name = node.tag.removeprefix(OMATH)
    children = list(node)

    def part(name):
        value = node.find(_tag(name))
        return _render(value, unsupported) if value is not None else ""

    if name == "oMathPara":
        return "\n".join(_render(child, unsupported) for child in children if child.tag != _tag("oMathParaPr"))
    if name in ("t", _WORD + "t"):
        return node.text or ""
    if name == "f":
        numerator, denominator = part("num"), part("den")
        if _property(node, f"{_tag('fPr')}/{_tag('type')}") == "noBar":
            return f"stack({numerator}, {denominator})"
        return f"({numerator})/({denominator})"
    if name == "d":
        left = _property(node, f"{_tag('dPr')}/{_tag('begChr')}", "(")
        right = _property(node, f"{_tag('dPr')}/{_tag('endChr')}", ")")
        sep = _property(node, f"{_tag('dPr')}/{_tag('sepChr')}", "|")
        return left + sep.join(_render(child, unsupported) for child in node.findall(_tag("e"))) + right
    if name == "bar":
        position = _property(node, f"{_tag('barPr')}/{_tag('pos')}", "top")
        operator = {"top": "overline", "bot": "underline"}.get(position)
        if operator is None:
            unsupported.add("bar.pos")
            operator = "[bar]"
        return f"{operator}({part('e')})"
    if name == "acc":
        accent = _property(node, f"{_tag('accPr')}/{_tag('chr')}", "\u0302")
        operator = _ACCENTS.get(accent) if accent else None
        if operator is None:
            if accent:
                operator = f"accent[{_symbol(accent)}]"
            else:
                unsupported.add("acc.chr")
                operator = "[acc]"
        return f"{operator}({part('e')})"
    if name == "groupChr":
        position = _property(node, f"{_tag('groupChrPr')}/{_tag('pos')}", "bot")
        operator = {"top": "overgroup", "bot": "undergroup"}.get(position)
        symbol = _property(node, f"{_tag('groupChrPr')}/{_tag('chr')}")
        if operator is None:
            unsupported.add("groupChr.pos")
            operator = "[groupChr]"
        if symbol:
            operator += f"[{_symbol(symbol)}]"
        else:
            unsupported.add("groupChr.chr")
        return f"{operator}({part('e')})"
    if name == "rad":
        degree = "" if _hidden(node, "radPr", "degHide") else part("deg")
        # Prefixing √ with (n) would read as a multiplying coefficient.
        operator = f"root[{degree}]" if degree else "√"
        return f"{operator}({part('e')})"
    if name in ("sSub", "sSup", "sSubSup", "sPre", "nary"):
        sub = "" if name == "nary" and _hidden(node, "naryPr", "subHide") else part("sub")
        sup = "" if name == "nary" and _hidden(node, "naryPr", "supHide") else part("sup")
        scripts = (f"_({sub})" if sub else "") + (f"^({sup})" if sup else "")
        base = part("e")
        if name == "nary":
            operator = _property(node, f"{_tag('naryPr')}/{_tag('chr')}", "∫")
            return operator + scripts + (f"({base})" if base else "")
        if name == "sPre":
            return scripts + base
        if base and scripts:
            base = _script_base(node.find(_tag("e")), base)
        return base + scripts
    if name in ("limLow", "limUpp"):
        direction = "_" if name == "limLow" else "^"
        return f"{part('e')}{direction}({part('lim')})"
    if name == "func":
        return f"{part('fName')}({part('e')})"
    if name in ("m", "eqArr"):
        rows = (_render(child, unsupported) for child in children if child.tag in (_tag("mr"), _tag("e")))
        return "[" + " | ".join(rows) + "]"
    if name == "mr":
        return ", ".join(_render(child, unsupported) for child in node.findall(_tag("e")))
    if name.endswith("Pr"):
        return ""
    operands = "".join(_render(child, unsupported) for child in children)
    if name in _CONTAINERS or name == _WORD + "r":
        return operands
    name = name.rsplit("}", 1)[-1]
    unsupported.add(name)
    return f"[{name}]({operands})" if operands else f"[{name}]"


def equation_text(node, *, unsupported=None):
    """Keep displayed operands, common operators and grouping in a linear expression."""
    unsupported = set() if unsupported is None else unsupported
    text = _render(node, unsupported)
    if text.strip():
        return text
    unsupported.add("empty_equation")
    return "[equation]"
