"""The optional bundled runtime is used when present and silently skipped when absent."""
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai import bundled_runtime


def stub_sys():
    return types.SimpleNamespace(implementation=types.SimpleNamespace(cache_tag="cpython-312"), path=[])


class Activate(unittest.TestCase):
    def activate(self, folder):
        stub = stub_sys()
        with patch.object(bundled_runtime, "sys", stub), \
             patch.object(bundled_runtime.sysconfig, "get_platform", return_value="win-amd64"), \
             patch.object(bundled_runtime, "__file__", str(folder / "bundled_runtime.py")), \
             patch.object(bundled_runtime.os, "add_dll_directory", create=True) as add_dll, \
             patch.object(bundled_runtime, "_dll_directory", None):
            result = bundled_runtime.activate()
        return result, stub, add_dll

    def test_missing_runtime_directory_is_ignored(self):
        with tempfile.TemporaryDirectory() as tmp:
            result, stub, add_dll = self.activate(Path(tmp))
        self.assertIsNone(result)
        self.assertEqual(stub.path, [])
        add_dll.assert_not_called()

    def test_existing_runtime_directory_is_put_on_the_path(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp).resolve() / "runtime" / "cp312-win-amd64"
            root.mkdir(parents=True)
            _, stub, add_dll = self.activate(Path(tmp))
            self.assertIn(str(root), stub.path)
            add_dll.assert_called_once_with(str(root / "pywin32_system32"))

    def test_other_abi_returns_without_touching_the_path(self):
        stub = stub_sys()
        stub.implementation.cache_tag = "cpython-311"
        with patch.object(bundled_runtime, "sys", stub):
            self.assertIsNone(bundled_runtime.activate())
        self.assertEqual(stub.path, [])


if __name__ == "__main__":
    unittest.main()
