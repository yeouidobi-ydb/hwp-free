"""Check filesystem aliases and install staged files without replacing a name."""
from __future__ import annotations

import errno
import os
from pathlib import Path
import sys
import unicodedata


def same_path(first: Path, second: Path) -> bool:
    """Recognize existing aliases and common aliases of paths planned on macOS."""
    if first == second:
        return True
    try:
        return first.samefile(second)
    except (FileNotFoundError, NotADirectoryError):
        pass
    first, second = first.resolve(), second.resolve()
    if first == second:
        return True
    if sys.platform != 'darwin':
        return False
    left, right = (unicodedata.normalize('NFD', os.fspath(path)) for path in (first, second))
    if left == right:
        return True
    if left.casefold() != right.casefold():
        return False
    for parent in first.parents:
        if parent.is_dir():
            # Darwin sys/unistd.h. Python omits this name from pathconf_names.
            try:
                return os.pathconf(parent, 11) != 1  # _PC_CASE_SENSITIVE
            except OSError:
                return True  # Preserve both outputs when the filesystem cannot answer.
    return True


def within_path(path: Path, directory: Path) -> bool:
    """Whether a path or one of its parent directories aliases directory."""
    path = path.resolve()
    return any(same_path(parent, directory) for parent in (path, *path.parents))


def unsupported_link(error: OSError) -> bool:
    return (error.errno in (errno.EXDEV, errno.ENOSYS, errno.ENOTSUP, errno.EOPNOTSUPP, errno.EPERM)
            or getattr(error, 'winerror', None) in (1, 17, 50))


def publish_exclusive(staged: Path, target: Path) -> None:
    """Install a file exclusively and atomically, leaving it staged on failure."""
    try:
        os.link(staged, target)
    except OSError as error:
        if not unsupported_link(error):
            raise
        rename_exclusive(staged, target)


def rename_exclusive(staged: Path, target: Path) -> None:
    if os.name == 'nt':
        # Windows os.rename fails when the destination already exists.
        os.rename(staged, target)
        return
    import ctypes

    libc = ctypes.CDLL(None, use_errno=True)
    if sys.platform == 'darwin' and hasattr(libc, 'renamex_np'):
        rename = libc.renamex_np
        rename.argtypes = (ctypes.c_char_p, ctypes.c_char_p, ctypes.c_uint)
        args = (os.fsencode(staged), os.fsencode(target), 4)  # RENAME_EXCL
    elif sys.platform.startswith('linux') and hasattr(libc, 'renameat2'):
        rename = libc.renameat2
        rename.argtypes = (ctypes.c_int, ctypes.c_char_p, ctypes.c_int, ctypes.c_char_p, ctypes.c_uint)
        args = (-100, os.fsencode(staged), -100, os.fsencode(target), 1)  # AT_FDCWD, RENAME_NOREPLACE
    else:
        raise OSError(errno.ENOTSUP, 'Exclusive publication is unavailable on this platform', target)
    rename.restype = ctypes.c_int
    if rename(*args) != 0:
        code = ctypes.get_errno()
        raise OSError(code, os.strerror(code), target)
