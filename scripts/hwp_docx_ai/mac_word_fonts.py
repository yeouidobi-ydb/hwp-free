"""Names available to Word for Mac, separate from Windows layout metrics."""
from functools import lru_cache
from pathlib import Path
import sys

from fontTools.ttLib import TTCollection, TTFont, TTLibError


def _system_families():
    # Core Text excludes disabled families. Do not register fonts or open apps.
    import ctypes as c
    cf = c.CDLL("/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation")
    ct = c.CDLL("/System/Library/Frameworks/CoreText.framework/CoreText")
    ptr = c.c_void_p
    copy = ct.CTFontManagerCopyAvailableFontFamilyNames
    copy.argtypes, copy.restype = [], ptr
    count = cf.CFArrayGetCount
    count.argtypes, count.restype = [ptr], c.c_long
    item = cf.CFArrayGetValueAtIndex
    item.argtypes, item.restype = [ptr, c.c_long], ptr
    string = cf.CFStringGetCString
    string.argtypes, string.restype = [ptr, c.c_char_p, c.c_long, c.c_uint32], c.c_bool
    release = cf.CFRelease
    release.argtypes, release.restype = [ptr], None
    families = copy()
    names = set()
    if families:
        try:
            buf = c.create_string_buffer(1024)
            for i in range(count(families)):
                if string(item(families, i), buf, len(buf), 0x08000100):  # UTF-8
                    names.add(buf.value.decode().casefold())
        finally:
            release(families)
    return names


def _bundled_families(directory):
    # DFonts are private to Word. Only read family names from actual files,
    # not Office's catalog (which includes optional downloads).
    names = set()
    try:
        paths = list(directory.iterdir())
    except OSError:
        return names
    for path in paths:
        ext = path.suffix.lower()
        if ext not in (".otf", ".ttf", ".ttc") or path.is_symlink():
            continue
        try:
            reader = TTCollection if ext == ".ttc" else TTFont
            with reader(path, lazy=True) as data:
                for face in getattr(data, "fonts", [data]):
                    for rec in face["name"].names:
                        if rec.nameID in (1, 16):
                            names.add(rec.toUnicode().casefold())
        except (OSError, KeyError, ValueError, TTLibError):
            continue
    return names


@lru_cache(maxsize=1)
def available_families():
    if sys.platform != "darwin":
        return frozenset()
    try:
        names = _system_families()
    except (OSError, AttributeError):
        names = set()
    for apps in (Path("/Applications"), Path.home() / "Applications"):
        names.update(_bundled_families(apps / "Microsoft Word.app/Contents/Resources/DFonts"))
    return frozenset(names)
