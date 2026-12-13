"""Shared, deterministic HWP/HWPX private-use symbol translations.

Wingdings: Unicode WG2 N4384, normative source-reference table (2012),
https://www.unicode.org/L2/L2012/12368-n4384.pdf (Wingdings indexes 1033..1254).
Symbol: Adobe's mapping distributed by the Unicode Consortium (2011),
https://www.unicode.org/Public/MAPPINGS/VENDORS/ADOBE/symbol.txt .
The supplied source mapping copyright/permission notice follows below.
Hancom: installed C:/Windows/Fonts/HANDotum.ttf (HCR Dotum), cmap and actual
glyph atlas checked against rendered glyph images.

Legacy Symbol and Wingdings overlap: explicit source font names select their
own tables. PUA is the compatibility default for Hancom documents with a
normal text font, which often retain Windows symbol bytes without that font.
Only identified glyphs are mapped. Unknown PUA stays visible to verification.
No installed font or network lookup is required at conversion time.
"""
import re

#  Copyright (c) 1991-2011 Unicode, Inc. All Rights reserved.
#  
#  This file is provided as-is by Unicode, Inc. (The Unicode Consortium). No
#  claims are made as to fitness for any particular purpose. No warranties of
#  any kind are expressed or implied. The recipient agrees to determine
#  applicability of information provided. If this file has been provided on
#  magnetic media by Unicode, Inc., the sole remedy for any claim will be
#  exchange of defective media within 90 days of receipt.
#  
#  Unicode, Inc. hereby grants the right to freely use the information
#  supplied in this file in the creation of products supporting the
#  Unicode Standard, and to make copies of this file in any form for
#  internal or external distribution as long as this notice remains
#  attached.

WINGDINGS_PUA = {
    0x0f020: ' ', 0x0f021: '\U0001f589', 0x0f022: '\u2702', 0x0f023: '\u2701',
    0x0f024: '\U0001f453', 0x0f025: '\U0001f56d', 0x0f026: '\U0001f56e', 0x0f027: '\U0001f56f',
    0x0f028: '\U0001f57f', 0x0f029: '\u2706', 0x0f02a: '\U0001f582', 0x0f02b: '\U0001f583',
    0x0f02c: '\U0001f4ea', 0x0f02d: '\U0001f4eb', 0x0f02e: '\U0001f4ec', 0x0f02f: '\U0001f4ed',
    0x0f030: '\U0001f5c0', 0x0f031: '\U0001f5c1', 0x0f032: '\U0001f5ce', 0x0f033: '\U0001f5cf',
    0x0f034: '\U0001f5d0', 0x0f035: '\U0001f5c4', 0x0f036: '\u23f3', 0x0f037: '\U0001f5ae',
    0x0f038: '\U0001f5b0', 0x0f039: '\U0001f5b2', 0x0f03a: '\U0001f5b3', 0x0f03b: '\U0001f5b4',
    0x0f03c: '\U0001f5ab', 0x0f03d: '\U0001f5ac', 0x0f03e: '\u2707', 0x0f03f: '\u270d',
    0x0f040: '\U0001f58e', 0x0f041: '\u270c', 0x0f042: '\U0001f58f', 0x0f043: '\U0001f44d',
    0x0f044: '\U0001f44e', 0x0f045: '\u261c', 0x0f046: '\u261e', 0x0f047: '\u261d',
    0x0f048: '\U0001f597', 0x0f049: '\U0001f590', 0x0f04a: '\u263a', 0x0f04b: '\U0001f610',
    0x0f04c: '\u2639', 0x0f04d: '\U0001f4a3', 0x0f04e: '\U0001f571', 0x0f04f: '\U0001f3f3',
    0x0f050: '\U0001f3f1', 0x0f051: '\u2708', 0x0f052: '\u263c', 0x0f053: '\U0001f322',
    0x0f054: '\u2744', 0x0f055: '\U0001f546', 0x0f056: '\u271e', 0x0f057: '\U0001f548',
    0x0f058: '\u2720', 0x0f059: '\u2721', 0x0f05a: '\u262a', 0x0f05b: '\u262f',
    0x0f05c: '\U0001f549', 0x0f05d: '\u2638', 0x0f05e: '\u2648', 0x0f05f: '\u2649',
    0x0f060: '\u264a', 0x0f061: '\u264b', 0x0f062: '\u264c', 0x0f063: '\u264d',
    0x0f064: '\u264e', 0x0f065: '\u264f', 0x0f066: '\u2650', 0x0f067: '\u2651',
    0x0f068: '\u2652', 0x0f069: '\u2653', 0x0f06a: '\U0001f670', 0x0f06b: '\U0001f675',
    0x0f06c: '\u26ab', 0x0f06d: '\U0001f53e', 0x0f06e: '\u25fc', 0x0f06f: '\U0001f78f',
    0x0f070: '\U0001f790', 0x0f071: '\u2751', 0x0f072: '\u2752', 0x0f073: '\U0001f79f',
    0x0f074: '\u29eb', 0x0f075: '\u25c6', 0x0f076: '\u2756', 0x0f077: '\U0001f799',
    0x0f078: '\u2327', 0x0f079: '\u2bb9', 0x0f07a: '\u2318', 0x0f07b: '\U0001f3f5',
    0x0f07c: '\U0001f3f6', 0x0f07d: '\U0001f676', 0x0f07e: '\U0001f677', 0x0f080: '\U0001f10b',
    0x0f081: '\u2780', 0x0f082: '\u2781', 0x0f083: '\u2782', 0x0f084: '\u2783',
    0x0f085: '\u2784', 0x0f086: '\u2785', 0x0f087: '\u2786', 0x0f088: '\u2787',
    0x0f089: '\u2788', 0x0f08a: '\u2789', 0x0f08b: '\U0001f10c', 0x0f08c: '\u278a',
    0x0f08d: '\u278b', 0x0f08e: '\u278c', 0x0f08f: '\u278d', 0x0f090: '\u278e',
    0x0f091: '\u278f', 0x0f092: '\u2790', 0x0f093: '\u2791', 0x0f094: '\u2792',
    0x0f095: '\u2793', 0x0f096: '\U0001f662', 0x0f097: '\U0001f660', 0x0f098: '\U0001f661',
    0x0f099: '\U0001f663', 0x0f09a: '\U0001f65e', 0x0f09b: '\U0001f65c', 0x0f09c: '\U0001f65d',
    0x0f09d: '\U0001f65f', 0x0f09e: '\u2219', 0x0f09f: '\u2022', 0x0f0a0: '\u2b1d',
    0x0f0a1: '\u2b58', 0x0f0a2: '\U0001f786', 0x0f0a3: '\U0001f788', 0x0f0a4: '\U0001f78a',
    0x0f0a5: '\U0001f78b', 0x0f0a6: '\U0001f53f', 0x0f0a7: '\u25aa', 0x0f0a8: '\U0001f78e',
    0x0f0a9: '\U0001f7c1', 0x0f0aa: '\U0001f7c5', 0x0f0ab: '\u2605', 0x0f0ac: '\U0001f7cb',
    0x0f0ad: '\U0001f7cf', 0x0f0ae: '\U0001f7d3', 0x0f0af: '\U0001f7d1', 0x0f0b0: '\u2bd0',
    0x0f0b1: '\u2316', 0x0f0b2: '\u2bce', 0x0f0b3: '\u2bcf', 0x0f0b4: '\u2bd1',
    0x0f0b5: '\u272a', 0x0f0b6: '\u2730', 0x0f0b7: '\U0001f550', 0x0f0b8: '\U0001f551',
    0x0f0b9: '\U0001f552', 0x0f0ba: '\U0001f553', 0x0f0bb: '\U0001f554', 0x0f0bc: '\U0001f555',
    0x0f0bd: '\U0001f556', 0x0f0be: '\U0001f557', 0x0f0bf: '\U0001f558', 0x0f0c0: '\U0001f559',
    0x0f0c1: '\U0001f55a', 0x0f0c2: '\U0001f55b', 0x0f0c3: '\u2bb0', 0x0f0c4: '\u2bb1',
    0x0f0c5: '\u2bb2', 0x0f0c6: '\u2bb3', 0x0f0c7: '\u2bb4', 0x0f0c8: '\u2bb5',
    0x0f0c9: '\u2bb6', 0x0f0ca: '\u2bb7', 0x0f0cb: '\U0001f66a', 0x0f0cc: '\U0001f66b',
    0x0f0cd: '\U0001f655', 0x0f0ce: '\U0001f654', 0x0f0cf: '\U0001f657', 0x0f0d0: '\U0001f656',
    0x0f0d1: '\U0001f650', 0x0f0d2: '\U0001f651', 0x0f0d3: '\U0001f652', 0x0f0d4: '\U0001f653',
    0x0f0d5: '\u232b', 0x0f0d6: '\u2326', 0x0f0d7: '\u2b98', 0x0f0d8: '\u2b9a',
    0x0f0d9: '\u2b99', 0x0f0da: '\u2b9b', 0x0f0db: '\u2b88', 0x0f0dc: '\u2b8a',
    0x0f0dd: '\u2b89', 0x0f0de: '\u2b8b', 0x0f0df: '\U0001f868', 0x0f0e0: '\U0001f86a',
    0x0f0e1: '\U0001f869', 0x0f0e2: '\U0001f86b', 0x0f0e3: '\U0001f86c', 0x0f0e4: '\U0001f86d',
    0x0f0e5: '\U0001f86f', 0x0f0e6: '\U0001f86e', 0x0f0e7: '\U0001f878', 0x0f0e8: '\U0001f87a',
    0x0f0e9: '\U0001f879', 0x0f0ea: '\U0001f87b', 0x0f0eb: '\U0001f87c', 0x0f0ec: '\U0001f87d',
    0x0f0ed: '\U0001f87f', 0x0f0ee: '\U0001f87e', 0x0f0ef: '\u21e6', 0x0f0f0: '\u21e8',
    0x0f0f1: '\u21e7', 0x0f0f2: '\u21e9', 0x0f0f3: '\u2b04', 0x0f0f4: '\u21f3',
    0x0f0f5: '\u2b01', 0x0f0f6: '\u2b00', 0x0f0f7: '\u2b03', 0x0f0f8: '\u2b02',
    0x0f0f9: '\U0001f8ac', 0x0f0fa: '\U0001f8ad', 0x0f0fb: '\U0001f5f6', 0x0f0fc: '\u2713',
    0x0f0fd: '\U0001f5f7', 0x0f0fe: '\U0001f5f9', 0x0f0ff: '\u229e',
}

SYMBOL_PUA = {
    0x0f020: ' ', 0x0f021: '!', 0x0f022: '\u2200', 0x0f023: '#',
    0x0f024: '\u2203', 0x0f025: '%', 0x0f026: '&', 0x0f027: '\u220b',
    0x0f028: '(', 0x0f029: ')', 0x0f02a: '\u2217', 0x0f02b: '+',
    0x0f02c: ',', 0x0f02d: '\u2212', 0x0f02e: '.', 0x0f02f: '/',
    0x0f030: '0', 0x0f031: '1', 0x0f032: '2', 0x0f033: '3',
    0x0f034: '4', 0x0f035: '5', 0x0f036: '6', 0x0f037: '7',
    0x0f038: '8', 0x0f039: '9', 0x0f03a: ':', 0x0f03b: ';',
    0x0f03c: '<', 0x0f03d: '=', 0x0f03e: '>', 0x0f03f: '?',
    0x0f040: '\u2245', 0x0f041: '\u0391', 0x0f042: '\u0392', 0x0f043: '\u03a7',
    0x0f044: '\u0394', 0x0f045: '\u0395', 0x0f046: '\u03a6', 0x0f047: '\u0393',
    0x0f048: '\u0397', 0x0f049: '\u0399', 0x0f04a: '\u03d1', 0x0f04b: '\u039a',
    0x0f04c: '\u039b', 0x0f04d: '\u039c', 0x0f04e: '\u039d', 0x0f04f: '\u039f',
    0x0f050: '\u03a0', 0x0f051: '\u0398', 0x0f052: '\u03a1', 0x0f053: '\u03a3',
    0x0f054: '\u03a4', 0x0f055: '\u03a5', 0x0f056: '\u03c2', 0x0f057: '\u03a9',
    0x0f058: '\u039e', 0x0f059: '\u03a8', 0x0f05a: '\u0396', 0x0f05b: '[',
    0x0f05c: '\u2234', 0x0f05d: ']', 0x0f05e: '\u22a5', 0x0f05f: '_',
    0x0f060: '\u23af', 0x0f061: '\u03b1', 0x0f062: '\u03b2', 0x0f063: '\u03c7',
    0x0f064: '\u03b4', 0x0f065: '\u03b5', 0x0f066: '\u03c6', 0x0f067: '\u03b3',
    0x0f068: '\u03b7', 0x0f069: '\u03b9', 0x0f06a: '\u03d5', 0x0f06b: '\u03ba',
    0x0f06c: '\u03bb', 0x0f06d: '\xb5', 0x0f06e: '\u03bd', 0x0f06f: '\u03bf',
    0x0f070: '\u03c0', 0x0f071: '\u03b8', 0x0f072: '\u03c1', 0x0f073: '\u03c3',
    0x0f074: '\u03c4', 0x0f075: '\u03c5', 0x0f076: '\u03d6', 0x0f077: '\u03c9',
    0x0f078: '\u03be', 0x0f079: '\u03c8', 0x0f07a: '\u03b6', 0x0f07b: '{',
    0x0f07c: '|', 0x0f07d: '}', 0x0f07e: '\u223c', 0x0f0a0: '\u20ac',
    0x0f0a1: '\u03d2', 0x0f0a2: '\u2032', 0x0f0a3: '\u2264', 0x0f0a4: '\u2044',
    0x0f0a5: '\u221e', 0x0f0a6: '\u0192', 0x0f0a7: '\u2663', 0x0f0a8: '\u2666',
    0x0f0a9: '\u2665', 0x0f0aa: '\u2660', 0x0f0ab: '\u2194', 0x0f0ac: '\u2190',
    0x0f0ad: '\u2191', 0x0f0ae: '\u2192', 0x0f0af: '\u2193', 0x0f0b0: '\xb0',
    0x0f0b1: '\xb1', 0x0f0b2: '\u2033', 0x0f0b3: '\u2265', 0x0f0b4: '\xd7',
    0x0f0b5: '\u221d', 0x0f0b6: '\u2202', 0x0f0b7: '\u2022', 0x0f0b8: '\xf7',
    0x0f0b9: '\u2260', 0x0f0ba: '\u2261', 0x0f0bb: '\u2248', 0x0f0bc: '\u2026',
    0x0f0bd: '\u23d0', 0x0f0be: '\u23af', 0x0f0bf: '\u21b5', 0x0f0c0: '\u2135',
    0x0f0c1: '\u2111', 0x0f0c2: '\u211c', 0x0f0c3: '\u2118', 0x0f0c4: '\u2297',
    0x0f0c5: '\u2295', 0x0f0c6: '\u2205', 0x0f0c7: '\u2229', 0x0f0c8: '\u222a',
    0x0f0c9: '\u2283', 0x0f0ca: '\u2287', 0x0f0cb: '\u2284', 0x0f0cc: '\u2282',
    0x0f0cd: '\u2286', 0x0f0ce: '\u2208', 0x0f0cf: '\u2209', 0x0f0d0: '\u2220',
    0x0f0d1: '\u2207', 0x0f0d2: '\xae', 0x0f0d3: '\xa9', 0x0f0d4: '\u2122',
    0x0f0d5: '\u220f', 0x0f0d6: '\u221a', 0x0f0d7: '\u22c5', 0x0f0d8: '\xac',
    0x0f0d9: '\u2227', 0x0f0da: '\u2228', 0x0f0db: '\u21d4', 0x0f0dc: '\u21d0',
    0x0f0dd: '\u21d1', 0x0f0de: '\u21d2', 0x0f0df: '\u21d3', 0x0f0e0: '\u25ca',
    0x0f0e1: '\u2329', 0x0f0e2: '\xae', 0x0f0e3: '\xa9', 0x0f0e4: '\u2122',
    0x0f0e5: '\u2211', 0x0f0e6: '\u239b', 0x0f0e7: '\u239c', 0x0f0e8: '\u239d',
    0x0f0e9: '\u23a1', 0x0f0ea: '\u23a2', 0x0f0eb: '\u23a3', 0x0f0ec: '\u23a7',
    0x0f0ed: '\u23a8', 0x0f0ee: '\u23a9', 0x0f0ef: '\u23aa', 0x0f0f1: '\u232a',
    0x0f0f2: '\u222b', 0x0f0f3: '\u2320', 0x0f0f4: '\u23ae', 0x0f0f5: '\u2321',
    0x0f0f6: '\u239e', 0x0f0f7: '\u239f', 0x0f0f8: '\u23a0', 0x0f0f9: '\u23a4',
    0x0f0fa: '\u23a5', 0x0f0fb: '\u23a6', 0x0f0fc: '\u23ab', 0x0f0fd: '\u23ac',
    0x0f0fe: '\u23ad',
}

# Defaults preserve the established Hancom bullet conventions and the
# arithmetic bytes used by Symbol even when source font metadata was lost.
PUA = dict(WINGDINGS_PUA)
PUA.update({
    0xf028: "☎", 0xf02d: "-", 0xf06c: "●", 0xf06d: "❍", 0xf06e: "■",
    0xf06f: "□", 0xf071: "□", 0xf072: "□", 0xf075: "◆", 0xf076: "❖",
    0xf077: "⬩", 0xf09e: "·", 0xf09f: "∙", 0xf0a7: "▪", 0xf0a8: "◇",
    0xf0b0: "°", 0xf0b1: "±", 0xf0b4: "×", 0xf0b7: "•", 0xf0b8: "÷",
    0xf0d8: "➢", 0xf0df: "←", 0xf0e0: "→", 0xf0e1: "↑", 0xf0e2: "↓",
    0xf0e3: "↖", 0xf0e4: "↗", 0xf0e5: "↙", 0xf0e6: "↘", 0xf0e7: "⬅",
    0xf0e8: "➔", 0xf0e9: "⬆", 0xf0ea: "⬇", 0xf0eb: "⬉", 0xf0ec: "⬈",
    0xf0ed: "⬋", 0xf0ee: "⬊", 0xf0ef: "←", 0xf0f0: "→", 0xf0f1: "↑",
    0xf0f2: "↓", 0xf0fc: "✓", 0xf0fe: "☑",
    # Historic Hanyang syllable decomposed into standard Hangul jamo.
    0xf53a: "\u1112\u119e\u11ab",
})

# Hancom mathematical construction glyphs and arrows, visually checked in
# HCR Dotum. Arrowhead/weight variants use portable directional equivalents.
HANCOM_PUA = dict(zip(range(0xf0000, 0xf0040), (
    "⦼", "∫", "√", "≤", "≥", "‖", "⌒", "⌒",
    "⎨", "⎬", "⎛", "⎞", "⎛", "⎞", "⎡", "⎤",
    "⎡", "⎤", "⌣", "⌣", "⏞", "⏟", "⎝", "⎠",
    "⎝", "⎠", "⎣", "⎦", "⎣", "⎦", "…", "⋮",
    "=", "‖", "⤶", "⤷", "⤺", "⤻", "⤴", "⤴",
    "⤵", "⤵", "↶", "↷", "⤺", "⤻", "⇐", "⇒",
    "⇐", "⇒", "↳", "↲", "←", "↑", "↓", "↔↕",
    "⤡⤢", "⬅", "⬆", "↓", "↖", "⇖", "⊆", "⊇",
)))
# HCR Dotum rounded box and circled Korean seal marker.
HANCOM_PUA.update({0xf03c5: "▢", 0xf012b: "(인)"})
HANCOM_PUA.update({0xf0850: "‘", 0xf0851: "’", 0xf0852: "“", 0xf0853: "”",
                   0xf0854: "『", 0xf0855: "』"})
for _digit in range(10):
    HANCOM_PUA[0xf0288 + _digit] = "⓪" if _digit == 0 else chr(0x2460 + _digit-1)
    HANCOM_PUA[0xf0292 + _digit] = str(_digit)
    # Half-circle fragments have no standalone Unicode equivalent; preserve
    # their digit/enclosure meaning. tcps pairs are composed before this map.
    _negative = "⓿" if _digit == 0 else chr(0x2776 + _digit-1)
    HANCOM_PUA[0xf029c + _digit] = _negative
    HANCOM_PUA[0xf02a6 + _digit] = _negative
    HANCOM_PUA[0xf02b0 + _digit] = HANCOM_PUA[0xf0288 + _digit]
    if _digit:
        HANCOM_PUA[0xf02b9 + _digit] = str(_digit) + "\u20de"
    HANCOM_PUA[0xf02c3 + _digit] = str(_digit)
    # Negative squared decimal digits lack standard precomposed characters.
    # A standard combining square retains the numeral without inventing PUA.
    HANCOM_PUA[0xf02cd + _digit] = str(_digit) + "\u20de"
    if _digit:
        HANCOM_PUA[0xf02d6 + _digit] = str(_digit) + "\u20de"
    HANCOM_PUA[0xf02e0 + _digit] = str(_digit) + "\u20de"
HANCOM_PUA.update(dict(zip(range(0xf02ea,0xf0300), (
    "□", "□", "◇", "◇", "◆", "⬩", "▵", "▵", "▴", "▿", "▿", "▾",
    "◃", "◃", "◂", "▹", "▹", "▸", "▶", "◀", "▲", "▼",
))))
PUA.update(HANCOM_PUA)


def is_pua(codepoint):
    return (0xe000 <= codepoint <= 0xf8ff or 0xf0000 <= codepoint <= 0xffffd
            or 0x100000 <= codepoint <= 0x10fffd)


def legacy_symbol_font(name):
    """Identify only the two byte encodings represented by the shared tables."""
    return (name or "").strip().casefold() in ("symbol", "wingdings")


def hwp5_pua_font(info, shape):
    if 0 <= shape < len(info.chars):
        index = info.chars[shape]["face"][6]
        names = info.fonts[6]
        return names[index] if index < len(names) else ""
    return ""


def hwpx_pua_font(charpr, faces):
    refs = charpr.find("{*}fontRef") if charpr is not None else None
    return faces.get("user", {}).get(refs.get("user"), "") if refs is not None else ""


def translate_pua(text, font=""):
    """Translate known symbols; select an explicit legacy font when available."""
    face = (font or "").strip().casefold()
    mapping = SYMBOL_PUA if face == "symbol" else WINGDINGS_PUA if face == "wingdings" else None
    if mapping is None:
        return text.translate(PUA)
    # Preserve unidentified codes in an explicit legacy font instead of
    # borrowing the unrelated glyph at that byte from the other encoding.
    return "".join(mapping.get(ord(c), c) if 0xf020 <= ord(c) <= 0xf0ff
                   else PUA.get(ord(c), c) for c in text)


SYMBOL_FONT_FACES = ("symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings")


def symbol_font_glyphs(text, font=""):
    """Translate text drawn in a Windows symbol font to standard Unicode.

    Word stores such glyphs either as PUA U+F020..U+F0FF or as the legacy
    byte itself (Wingdings bullet "§" U+00A7 is the byte 0xA7). Both forms are
    lifted to PUA and looked up: Symbol uses its own table and Wingdings the
    portable bullet defaults (0xA7 ▪, 0x6C ●, 0x6E ■, 0x76 ❖, 0xFC ✓).
    Wingdings 2/3 and Webdings have no identified table here, so their codes
    stay unchanged. Returns (text, unmapped original characters).
    """
    face = (font or "").strip().casefold()
    if face not in SYMBOL_FONT_FACES:
        return text, []
    table = SYMBOL_PUA if face == "symbol" else PUA if face == "wingdings" else {}
    out, unmapped = [], []
    for char in text:
        code = ord(char)
        lifted = code + 0xf000 if 0x20 <= code <= 0xff else code
        if 0xf020 <= lifted <= 0xf0ff:
            mapped = table.get(lifted)
            if mapped is None:
                unmapped.append(char)
                mapped = char
            out.append(mapped)
        else:
            out.append(char)
    return "".join(out), unmapped


def pua_spans(text, font=""):
    """Keep translated glyphs separate from unchanged text for run formatting."""
    buffer = []
    previous = None
    for char in text:
        mapped = translate_pua(char, font)
        changed = mapped != char
        if buffer and changed != previous:
            yield "".join(buffer), previous
            buffer = []
        buffer.append(mapped)
        previous = changed
    if buffer:
        yield "".join(buffer), previous


_CIRCLED_PAIR = re.compile("([\U000f0288-\U000f0291])([\U000f0292-\U000f029b])")


def translate_control(text, control="tcps"):
    """Compose overlapping Hancom circled digits before mapping each glyph.

    tcps records hold a circled tens digit and a half-width units digit:
    F0289 + F0298 means circled sixteen, not the two labels '①6'.
    tdut is ordinary annotation text and must not perform overlap composition.
    """
    def circled(match):
        number = (ord(match[1])-0xf0288)*10 + ord(match[2])-0xf0292
        if number == 0:
            return "⓪"
        if number <= 20:
            return chr(0x2460 + number-1)
        if number <= 35:
            return chr(0x3251 + number-21)
        if number <= 50:
            return chr(0x32b1 + number-36)
        return "(" + str(number) + ")"
    return translate_pua(_CIRCLED_PAIR.sub(circled, text) if control == "tcps" else text)
