"""Make private dependencies available on the Windows ABI shipped with this package."""
import os
from pathlib import Path
import sys
import sysconfig

_dll_directory = None


def activate():
    global _dll_directory
    if sys.implementation.cache_tag != "cpython-312" or sysconfig.get_platform() != "win-amd64":
        return
    root = Path(__file__).resolve().parent / "runtime" / "cp312-win-amd64"
    if not root.is_dir():
        return
    for directory in (root, root / "win32", root / "win32" / "lib"):
        if str(directory) not in sys.path:
            sys.path.insert(0, str(directory))
    if _dll_directory is None:
        _dll_directory = os.add_dll_directory(str(root / "pywin32_system32"))
