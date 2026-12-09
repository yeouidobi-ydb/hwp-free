"""List-reference parity for HWP 5 sources built in memory; no document renderer is started."""
from copy import deepcopy
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from hwp_docx_ai import converter_hwp5, hwp5_parity, hwp5_records, verifier
from hwp_docx_ai.hwpx_xml import NS, q, xml
import hwp5_builder

PARAGRAPHS = [("plain heading", 0), ("bullet one", 1), ("filler a", 0), ("bullet two", 1), ("filler b", 0),
              ("unresolved one", 2), ("unresolved two", 2)]
SHAPES = ((0, 0), (3, 1), (3, 0))


class ListParity(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.source = Path(cls.temp.name) / "source.hwp"
        hwp5_builder.hwp5_file(cls.source, PARAGRAPHS, para_shapes=SHAPES)
        cls.docx = Path(cls.temp.name) / "result.docx"
        cls.report = converter_hwp5.convert_to_docx(cls.source, cls.docx)

    @classmethod
    def tearDownClass(cls):
        cls.temp.cleanup()

    def parity(self, docx):
        counts, grid, _, _ = verifier.read_doc(docx)
        return hwp5_parity.verify_source(self.source, docx, counts, grid)

    def altered(self, mode):
        target = Path(self.temp.name) / (mode + ".docx")
        with ZipFile(self.docx) as source, ZipFile(target, "w") as output:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == "word/document.xml":
                    root = xml(data)
                    refs = root.findall(".//w:p/w:pPr/w:numPr", NS)
                    self.assertEqual(len(refs), 2)
                    if mode == "missing":
                        refs[0].getparent().remove(refs[0])
                    elif mode == "invalid":
                        refs[0].find("w:numId", NS).set(q("w:val"), "999999")
                    elif mode.startswith("move"):
                        index = int(mode[-1])
                        paragraphs = list(root.iter(q("w:p")))
                        donor = refs[index].getparent()
                        if mode.startswith("move_same_offset"):
                            recipient = paragraphs[paragraphs.index(donor.getparent()) + 1]
                        else:
                            recipient = next(p for p in paragraphs if "plain heading" in
                                             "".join(p.itertext(q("w:t"))))
                        ppr = recipient.find(q("w:pPr"))
                        self.assertIsNotNone(ppr)
                        self.assertIsNone(ppr.find(q("w:numPr")))
                        donor.remove(refs[index])
                        ppr.append(refs[index])
                    elif mode == "level":
                        refs[0].find("w:ilvl", NS).set(q("w:val"), "1")
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif item.filename == "word/numbering.xml" and mode in ("marker", "format", "override"):
                    root = xml(data)
                    document = xml(source.read("word/document.xml"))
                    num_id = document.find(".//w:numPr/w:numId", NS).get(q("w:val"))
                    num = next(n for n in root.findall(q("w:num")) if n.get(q("w:numId")) == num_id)
                    aid = num.find(q("w:abstractNumId")).get(q("w:val"))
                    abstract = next(a for a in root.findall(q("w:abstractNum")) if a.get(q("w:abstractNumId")) == aid)
                    level = next(l for l in abstract.findall(q("w:lvl")) if l.get(q("w:ilvl")) == "0")
                    if mode == "override":
                        override = etree.SubElement(num, q("w:lvlOverride"), {q("w:ilvl"): "0"})
                        level = deepcopy(level)
                        override.append(level)
                    if mode == "format":
                        level.find(q("w:numFmt")).set(q("w:val"), "decimal")
                    else:
                        level.find(q("w:lvlText")).set(q("w:val"), "*")
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                output.writestr(item, data)
        return target

    def test_unmodified_conversion_passes_with_advisory_warnings(self):
        checks, evidence = self.parity(self.docx)
        self.assertTrue(checks["list_paragraphs"])
        self.assertEqual(evidence["list_paragraphs"], 2)
        self.assertEqual(evidence["unresolved_bullet_ref_zero_count"], 2)
        warnings = [x for x in self.report["issues"] if x["code"] == "unresolved_bullet_ref_zero"]
        self.assertEqual(len(warnings), 2)
        self.assertEqual({x["location"] for x in warnings},
                         {x["location"] for x in evidence["unresolved_bullet_ref_zero"]})
        self.assertTrue(all(x["head_type"] == 3 and x["raw_ref"] == 0 and x["para_shape_id"] == 2
                            for x in warnings))
        self.assertFalse(any(x["code"] == "undefined_numbering" for x in self.report["issues"]))

    def test_missing_and_invalid_output_lists_fail(self):
        for mode in ("missing", "invalid"):
            with self.subTest(mode=mode):
                self.assertFalse(self.parity(self.altered(mode))[0]["list_paragraphs"])

    def test_moved_markers_fail_even_when_count_is_unchanged(self):
        for mode in ("move0", "move1", "move_same_offset0"):
            with self.subTest(mode=mode):
                checks, evidence = self.parity(self.altered(mode))
                self.assertFalse(checks["list_paragraphs"])
                self.assertTrue(evidence["list_paragraph_mapping_issues"])

    def test_valid_but_wrong_level_marker_format_and_override_fail(self):
        for mode in ("level", "marker", "format", "override"):
            with self.subTest(mode=mode):
                checks, evidence = self.parity(self.altered(mode))
                self.assertFalse(checks["list_paragraphs"])
                self.assertTrue(evidence["list_paragraph_mapping_issues"])

    def test_other_broken_references_remain_strict(self):
        original = hwp5_records.HwpFile
        for heading, ref in ((2, 0), (3, 999)):
            def changed(path):
                file = original(path)
                for index in (1, 2):
                    file.info.paras[index] = dict(file.info.paras[index], heading=heading, num=ref)
                return file
            with self.subTest(heading=heading, ref=ref), patch.object(hwp5_parity.hw, "HwpFile", changed):
                checks, evidence = self.parity(self.docx)
                self.assertFalse(checks["list_paragraphs"])
                self.assertEqual(evidence["unresolved_bullet_ref_zero_count"], 0)


if __name__ == "__main__":
    unittest.main()
