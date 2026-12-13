"""Translate Hancom equation groups, fractions, scripts, matrices and operators to OMML."""
import re
from lxml import etree

NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML = "http://www.w3.org/XML/1998/namespace"
TOKENS = re.compile(r'"[^"]*"|[A-Za-z]+|[0-9]+(?:\.[0-9]+)?|<=|>=|!=|->|\S')
GREEK = dict(zip("alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon phi chi psi omega".split(), "αβγδεζηθικλμνξοπρστυφχψω"))
SYMBOL = dict(zip("times cdot div pm mp neq leq geq approx equiv infinity inf partial nabla in notin subset supset cup cap rightarrow leftarrow forall exists ldots cdots".split(),"×⋅÷±∓≠≤≥≈≡∞∞∂∇∈∉⊂⊃∪∩→←∀∃…⋯"))
SYMBOL.update({"<=":"≤",">=":"≥","!=":"≠","->":"→","~":" ","\x60":"\u2009"})
NARY = {"SUM":"∑","INT":"∫","IINT":"∬","PROD":"∏","BIGCUP":"⋃","BIGCAP":"⋂"}
UNSUPPORTED = {"CASES", "PILE", "RPILE", "LPILE", "EQALIGN", "CHOOSE", "UNDERBRACE", "OVERBRACE"}


def m(tag, *children, val=None):
    el = etree.Element("{%s}%s"%(NS,tag))
    el.extend(children)
    if val is not None:
        el.set("{%s}val"%NS,str(val))
    return el


def run(token):
    if token.lower() in GREEK:
        glyph=GREEK[token.lower()]
        token=glyph.upper() if token.isupper() else glyph
    else:
        token=SYMBOL.get(token.lower(),token.strip('"'))
    t=m("t")
    t.text=token
    if token!=token.strip():
        t.set("{%s}space"%XML,"preserve")
    return m("r",t)


class Parser:
    def __init__(self,text):
        self.tokens=TOKENS.findall(text)
        self.i=0

    def peek(self):
        return self.tokens[self.i] if self.i<len(self.tokens) else ""

    def take(self):
        if not self.peek():
            raise ValueError("Unexpected end of equation")
        self.i+=1
        return self.tokens[self.i-1]

    def expect(self,token):
        if self.take().upper()!=token:
            raise ValueError(f"Expected {token}")

    def expression(self,stop=()):
        nodes=[]
        while self.peek() and self.peek().upper() not in stop:
            token=self.peek().upper()
            if token in ("OVER", "ATOP"):
                self.take()
                if not nodes:
                    raise ValueError("Missing numerator")
                numerator=nodes.pop()
                denominator=self.term()
                props=[m("fPr",m("type",val="noBar"))] if token=="ATOP" else []
                nodes.append(m("f",*props,m("num",numerator),m("den",denominator)))
            else:
                nodes.append(self.term())
        return nodes

    def argument(self):
        if self.peek()=="{":
            self.take()
            content=self.expression(("}",))
            self.expect("}")
            return content
        return [self.atom()]

    def limits(self):
        sub=sup=None
        while self.peek().upper() in ("_","^","SUB","SUP","FROM","TO"):
            op=self.take().upper()
            args=self.argument()
            if op in ("_","SUB","FROM"):
                sub=args
            else:
                sup=args
        return sub,sup

    def term(self):
        base=self.atom()
        sub,sup=self.limits()
        if sub is not None and sup is not None:
            return m("sSubSup",m("e",base),m("sub",*sub),m("sup",*sup))
        if sub is not None:
            return m("sSub",m("e",base),m("sub",*sub))
        if sup is not None:
            return m("sSup",m("e",base),m("sup",*sup))
        return base

    def delimiter(self,left,right,content):
        return m("d",m("dPr",m("begChr",val=left),m("endChr",val=right)),m("e",*content))

    def atom(self):
        token=self.take()
        key=token.upper()
        if token=="{":
            content=self.expression(("}",))
            self.expect("}")
            return m("box",m("e",*content))
        if token in ("(","["):
            end={"(":")","[":"]"}[token]
            content=self.expression((end,))
            self.expect(end)
            return self.delimiter(token,end,content)
        if key=="LEFT":
            left=self.take()
            content=self.expression(("RIGHT",))
            self.expect("RIGHT")
            right=self.take()
            return self.delimiter("" if left=="." else left,"" if right=="." else right,content)
        if key in ("ROOT","SQRT"):
            first=self.argument()
            if self.peek().upper()=="OF":
                self.take()
                if not first:
                    raise ValueError("Missing root index")
                return m("rad",m("radPr",m("degHide",val=0)),m("deg",*first),m("e",*self.argument()))
            return m("rad",m("radPr",m("degHide",val=1)),m("deg"),m("e",*first))
        if key in NARY:
            sub,sup=self.limits()
            props=m("naryPr",m("chr",val=NARY[key]),m("limLoc",val="undOvr"),
                    m("subHide",val=int(sub is None)),m("supHide",val=int(sup is None)))
            operand=self.argument() if self.peek() and self.peek().upper() not in ("}","#","&","RIGHT",")","]","+","-","=") else []
            return m("nary",props,m("sub",*(sub or [])),m("sup",*(sup or [])),m("e",*operand))
        if key=="LIM":
            sub,sup=self.limits()
            base=run("lim")
            if sub is not None:
                base=m("limLow",m("e",base),m("lim",*sub))
            if sup is not None:
                base=m("limUpp",m("e",base),m("lim",*sup))
            return base
        if key in ("MATRIX","BMATRIX","PMATRIX"):
            self.expect("{")
            rows=[]
            cells=[]
            while True:
                cells.append(m("e",*self.expression(("&","#","}"))))
                mark=self.take()
                if mark!="&":
                    rows.append(cells)
                    cells=[]
                if mark=="}":
                    break
            width=max(map(len,rows))
            matrix=m("m",*(m("mr",*row,*(m("e") for _ in range(width-len(row)))) for row in rows))
            if key=="MATRIX":
                return matrix
            a,b=("(",")") if key=="PMATRIX" else ("[","]")
            return self.delimiter(a,b,[matrix])
        if key in ("}","OVER","ATOP"):
            raise ValueError("Unexpected group terminator or fraction operator")
        return run(token)


def equation(script):
    try:
        unsupported=next((token for token in TOKENS.findall(script) if token.upper() in UNSUPPORTED),None)
        if unsupported:
            raise ValueError(f"Unsupported Hancom construct {unsupported}")
        parsed=Parser(script).expression()
        return m("oMath",*parsed), None
    except (ValueError,IndexError,RecursionError) as exc:
        return m("oMath",run(script)), str(exc)
