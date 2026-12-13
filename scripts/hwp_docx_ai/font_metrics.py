"""Windows-registered faces and their physical metrics, shared by both readers."""
from functools import lru_cache
import os
from pathlib import Path
import re

from fontTools.ttLib import TTCollection, TTFont, TTLibError
from PIL import ImageFont


def decode_face(name):
    return "".join(chr(ord(c)-0xf000) if 0xf020 <= ord(c) <= 0xf07e else c for c in name).strip().strip('"')


@lru_cache(maxsize=1)
def fonts():
    roots = [Path(os.environ.get("WINDIR", "C:/Windows"))/"Fonts",
             Path(os.environ.get("LOCALAPPDATA", "."))/"Microsoft/Windows/Fonts"]
    names = {}
    try:
        import winreg
    except ImportError:
        return names
    paths = set()
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            key = winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
        except FileNotFoundError:
            continue
        with key:
            for i in range(winreg.QueryInfoKey(key)[1]):
                _, value, _ = winreg.EnumValue(key, i)
                if not isinstance(value, str):
                    continue
                for root in roots:
                    path = (root / os.path.expandvars(value)).resolve()
                    if path.parent in roots and path.suffix.lower() in (".ttf",".ttc",".otf") and path.is_file():
                        paths.add(path)
    # Regular faces take precedence over their bold/italic relatives.
    scores = {}
    for path in sorted(paths):
        try:
            obj = TTCollection(path,lazy=True) if path.suffix.lower()==".ttc" else TTFont(path,lazy=True)
            try:
                for index,font in enumerate(getattr(obj,"fonts",[obj])):
                    score = abs(font["OS/2"].usWeightClass-400) + 1000*bool(font["head"].macStyle & 2)
                    for rec in font["name"].names:
                        if rec.nameID in (1,4,16):
                            name = rec.toUnicode().lower()
                            if score < scores.get(name,10000):
                                names[name], scores[name] = (str(path),index), score
            finally:
                obj.close()
        except (OSError,KeyError,ValueError,UnicodeError,TTLibError):
            continue
    return names


def resolve_face(name, primary=None, slot=None):
    name = decode_face(name)
    registry = fonts()
    if primary and (name.startswith("HCI ") or name.lower()=="open sans" and name.lower() not in registry
                    or slot in (4,5,"symbol","other") and name in ("한양신명조","함초롬바탕","신명조")):
        return primary
    if name.lower() in registry:
        return name
    serif = re.search(r"명조|바탕|serif|mincho|myeongjo|batang",name,re.I)
    heavy = re.search(r"견고딕|heavy|black",name,re.I)
    options = (("함초롬바탕","HCR Batang","Noto Serif KR","바탕","Batang") if serif else
               ("맑은 고딕","Malgun Gothic","함초롬돋움") if heavy else
               ("함초롬돋움","HCR Dotum","맑은 고딕","Malgun Gothic"))
    return next((f for f in options if f.lower() in registry),primary or options[0])


@lru_cache(maxsize=256)
def win_span(face):
    entry = fonts().get(face.lower())
    if not entry:
        return 1.
    with TTFont(entry[0],fontNumber=entry[1],lazy=True) as f:
        height = (f["OS/2"].usWinAscent + f["OS/2"].usWinDescent if "OS/2" in f
                  else f["hhea"].ascent - f["hhea"].descent)
        return height/f["head"].unitsPerEm if height>0 else 1.


_WORD_MALGUN = Path("/Applications/Microsoft Word.app/Contents/Resources/DFonts/malgun.ttf")


@lru_cache(maxsize=256)
def hwpx_line_span(face):
    """Use Word's own Korean font metrics when Windows registration is absent."""
    if face.casefold() not in ("맑은 고딕", "malgun gothic") or face.lower() in fonts():
        return win_span(face)
    try:
        with TTFont(_WORD_MALGUN, lazy=True) as font:
            metrics = font["OS/2"]
            span = (metrics.usWinAscent + metrics.usWinDescent) / font["head"].unitsPerEm
            if span > 0:
                return span
    except (OSError, KeyError, ValueError, TTLibError, ZeroDivisionError):
        pass
    return win_span(face)


@lru_cache(maxsize=128)
def measured_font(face,bold):
    entry = (fonts().get((face+" Bold").lower()) if bold else None) or fonts().get(face.lower())
    return ImageFont.truetype(entry[0],128,index=entry[1]) if entry else None


@lru_cache(maxsize=65536)
def text_em(face,bold,text):
    font = measured_font(face,bold)
    return font.getlength(text)/128 if font else None


@lru_cache(maxsize=128)
def symbol_em(face,codepoint):
    entry=fonts().get(face.lower())
    if not entry:return None
    with TTFont(entry[0],fontNumber=entry[1],lazy=True) as font:
        for table in font["cmap"].tables:
            if table.platformID==3 and table.platEncID==0 and codepoint in table.cmap:
                return font["hmtx"][table.cmap[codepoint]][0]/font["head"].unitsPerEm
    return None


def advance(label, face, size, width, offset, percent, bold=False, hwp5=False):
    template = re.sub(r"(?:\^|%)(?:\d+|[nN])","1",label)
    marker=0.
    for i,c in enumerate(template):
        measured=text_em(face,bold,c) or .5
        if hwp5 and c=="·":measured=max(.5,measured)
        elif hwp5 and c=="◯":measured=max(1.,measured)
        elif hwp5 and c in ("\uf06e","\uf06c","\uf06d","\uf06f"):
            measured=symbol_em("Wingdings",ord(c)) or measured
        elif 0xe000<=ord(c)<=0xf8ff:measured=1.
        elif template=="-":measured=.5
        elif c==" " and not template[i:].strip():
            # HWP reserves at least a half-width cell for trailing marker blanks.
            measured=max(.5,measured)
        marker+=measured*size
    return max(size*.15,marker+width/100+(size*offset/100 if percent else offset/100))


def contextual_groups(text, classify, latin):
    from itertools import groupby
    def script(i):
        if text[i] in "’‘" and any(0<=j<len(text) and text[j].isascii() and text[j].isalnum() for j in (i-1,i+1)):
            return latin
        return classify(text[i])
    for key, indices in groupby(range(len(text)),script):
        yield key, "".join(text[i] for i in indices)
