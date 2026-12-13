"""Open XML SDK validation is optional: a missing SDK is reported as a skip, not a failure."""
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai import verifier


class SdkValidation(unittest.TestCase):
    def test_missing_dll_is_a_reported_skip(self):
        real_is_file = Path.is_file
        def is_file(path):
            return False if path.name == "DocumentFormat.OpenXml.dll" else real_is_file(path)
        with patch.object(verifier, "os") as fake_os, patch.object(verifier.shutil, "which", return_value="powershell.exe"), \
             patch.object(Path, "is_file", is_file), patch.object(verifier.subprocess, "run") as run:
            fake_os.name = "nt"
            result = verifier.sdk_validation("unused.docx")
        run.assert_not_called()
        self.assertTrue(result["skipped"])
        self.assertIsNone(result["errors"])
        self.assertIn("DocumentFormat.OpenXml", result["reason"])

    def test_missing_powershell_is_a_reported_skip(self):
        with patch.object(verifier.shutil, "which", return_value=None), patch.object(verifier.subprocess, "run") as run:
            result = verifier.sdk_validation("unused.docx")
        run.assert_not_called()
        self.assertTrue(result["skipped"])
        self.assertIn("PowerShell", result["reason"])


class VerifyUsesSdkResult(unittest.TestCase):
    def verify(self, sdk_result):
        from docx import Document
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "input.docx"
            Document().save(path)
            with patch.object(verifier, "sdk_validation", return_value=sdk_result):
                return verifier.verify(path)

    def test_skip_is_visible_and_does_not_fail_verification(self):
        result = self.verify({"skipped": True, "reason": "SDK absent", "errors": None})
        self.assertTrue(result["ok"], result)
        self.assertNotIn("open_xml_schema", result["checks"])
        self.assertEqual(result["skipped_checks"], {"open_xml_schema": "SDK absent"})
        self.assertTrue(result["open_xml_sdk"]["skipped"])

    def test_sdk_errors_still_fail_and_clean_run_passes(self):
        failed = self.verify({"errors": 3, "examples": []})
        self.assertFalse(failed["checks"]["open_xml_schema"])
        self.assertFalse(failed["ok"])
        self.assertNotIn("skipped_checks", failed)
        passed = self.verify({"errors": 0, "examples": []})
        self.assertTrue(passed["checks"]["open_xml_schema"])
        self.assertTrue(passed["ok"], passed)


if __name__ == "__main__":
    unittest.main()
