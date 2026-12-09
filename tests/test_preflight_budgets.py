"""Format diagnosis and per-document cooperative budgets."""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from hwp_docx_ai import ai_pack, converter_hwp5, converter_hwpx
from hwp_docx_ai.resource_guard import BudgetLimits

EXPECTED_KOREAN_GUIDANCE = 'HWPML 2.x 단일 XML 형식은 미지원입니다. 한글에서 HWP 5.x 또는 HWPX로 다시 저장해 주세요.'


class PreflightTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def make_hwpx(self, section=None, extra=False):
        src = self.root / "source.hwpx"
        with ZipFile(src, "w") as z:
            z.writestr("Contents/content.hpf", '<package><manifest><item id="header" href="header.xml" media-type="application/xml"/><item id="s" href="section0.xml" media-type="application/xml"/></manifest><spine><itemref idref="header"/><itemref idref="s"/></spine></package>')
            z.writestr("Contents/header.xml", "<head><refList/></head>")
            z.writestr("Contents/section0.xml", section or "<sec><p><run><t>hello</t></run></p></sec>")
            if extra:
                z.writestr("small.txt", "ok")
        return src

    def test_hwpml_dispatch_and_direct_hwp5(self):
        for data in (b"<?xml version='1.0'?>\n<HWPML Version='2.0'/>",
                     "<?xml version='1.0'?><HWPML/>".encode("utf-16"), b"  <HWPML/>", b"<?xml version='1.0'?><!DOCTYPE HWPML><HWPML/>"):
            source = self.root / "legacy.hwp"
            source.write_bytes(data)
            for invoke in (lambda: ai_pack.convert(source, self.root / "out.docx"),
                           lambda: converter_hwp5.convert_to_docx(source, self.root / "out.docx")):
                with self.assertRaises(ValueError) as raised:
                    invoke()
                self.assertIn(EXPECTED_KOREAN_GUIDANCE, str(raised.exception))
                self.assertFalse((self.root / "out.docx").exists())

    def test_non_hwpml_xml_is_not_misdiagnosed(self):
        source = self.root / "other.hwp"
        source.write_bytes(b"<?xml version='1.0'?><other/>")
        with self.assertRaisesRegex(ValueError, "Unrecognized"):
            ai_pack.detect(source)

    def test_small_valid_document_converts_on_both_entry_paths(self):
        src = self.make_hwpx()
        for i, convert in enumerate((converter_hwpx.convert_to_docx, ai_pack.convert)):
            output = self.root / f"ok{i}.docx"
            report = convert(src, output)
            self.assertEqual(report["format"], "hwpx")
            with ZipFile(output) as docx:
                self.assertIn(b"hello", docx.read("word/document.xml"))

    def test_zip_entry_and_size_budgets_on_both_entry_paths(self):
        src = self.make_hwpx(extra=True)
        cases = ((BudgetLimits(max_zip_entries=3), "entry count"),
                 (BudgetLimits(max_zip_uncompressed=10), "uncompressed size"))
        for limits, message in cases:
            for convert in (converter_hwpx.convert_to_docx, ai_pack.convert):
                out = self.root / "limited.docx"
                with self.assertRaisesRegex(ValueError, message):
                    convert(src, out, budget_limits=limits)
                self.assertFalse(out.exists())

    def test_xml_depth_budget_on_both_entry_paths(self):
        src = self.make_hwpx("<sec><p><run><t>hello</t></run></p></sec>")
        for convert in (converter_hwpx.convert_to_docx, ai_pack.convert):
            out = self.root / "depth.docx"
            with self.assertRaisesRegex(ValueError, "nesting depth"):
                convert(src, out, budget_limits=BudgetLimits(max_xml_depth=3))
            self.assertFalse(out.exists())

    def test_timeout_rejects_both_format_engines_before_publish(self):
        hwpx = self.make_hwpx()
        hwp = self.root / "source.hwp"
        hwp.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1"))
        for src, convert in ((hwpx, converter_hwpx.convert_to_docx),
                             (hwp, converter_hwp5.convert_to_docx),
                             (hwpx, ai_pack.convert), (hwp, ai_pack.convert)):
            out = self.root / "timeout.docx"
            with patch("hwp_docx_ai.resource_guard.time.monotonic", side_effect=[0, 2]):
                with self.assertRaisesRegex(TimeoutError, "time budget"):
                    convert(src, out, budget_limits=BudgetLimits(timeout_seconds=1))
            self.assertFalse(out.exists())

    def test_timeout_after_conversion_discards_staged_output(self):
        src = self.make_hwpx()
        now = [0.0]
        original = converter_hwpx.Engine.convert
        def expire_after_convert(engine):
            original(engine)
            now[0] = 2.0
        with patch("hwp_docx_ai.resource_guard.time.monotonic", side_effect=lambda: now[0]), \
             patch.object(converter_hwpx.Engine, "convert", expire_after_convert):
            with self.assertRaisesRegex(TimeoutError, "time budget"):
                converter_hwpx.convert_to_docx(src, self.root / "expired.docx", budget_limits=BudgetLimits(timeout_seconds=1))
        self.assertFalse((self.root / "expired.docx").exists())
        self.assertEqual([], list(self.root.glob("*.docx")))

    def test_limits_must_be_positive(self):
        with self.assertRaises(ValueError):
            BudgetLimits(max_xml_depth=0)
        with self.assertRaises(ValueError):
            BudgetLimits(timeout_seconds=float("nan"))


if __name__ == "__main__":
    unittest.main()
