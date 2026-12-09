"""Small unit checks: package location, table banner rules, borders, list labels, font aliases."""
from pathlib import Path
import sys
import unittest

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "scripts"))
import hwp_docx_ai
from hwp_docx_ai.hwp5_ooxml import add, border, el, q, unicode_list_labels
from hwp_docx_ai.pua_map import PUA
from hwp_docx_ai.table_pagination import banner_spacer_rows, form_banner_rows
from hwp_docx_ai.verifier import visual_sanity


def cell(**kw):
    result = dict(col=0, cs=1, rs=1, h=400, empty=True, safe=True, text="")
    result.update(kw)
    return result


class PackageLocation(unittest.TestCase):
    def test_tests_import_the_repository_scripts(self):
        self.assertEqual(Path(hwp_docx_ai.__file__).resolve().parents[1], REPO / "scripts")


class SpacerRules(unittest.TestCase):
    def test_only_short_empty_complete_spacer_after_banner(self):
        heading = [cell(empty=False, text="Heading", cs=2)]
        content = [cell(h=1000, empty=False, text="Content", cs=2)]

        def check(spacer, after=content, banners={0}):
            return banner_spacer_rows(banners, [heading, spacer, after], 2, 70000)
        self.assertEqual(check([cell(cs=2)]), {1})
        for spacer in ([cell(cs=2, h=501)], [cell(cs=2, h=0)], [cell(cs=2, empty=False)],
                       [cell(cs=2, rs=2)], [cell(col=1, cs=1)], []):
            self.assertEqual(check(spacer), set())
        self.assertEqual(check([cell(cs=2)], [cell(cs=2, h=50000, text="content")]), set())
        self.assertEqual(check([cell(cs=2)], [cell(cs=2, text="")]), set())
        self.assertEqual(check([cell(cs=2)], [cell(cs=2, text="content", safe=False)]), set())
        self.assertEqual(check([cell(cs=2)], banners=set()), set())

    def test_single_column_boundaries(self):
        content = cell(h=1000, empty=False, text="content")

        def run(spacer, next_row=content):
            return banner_spacer_rows({0}, [[cell(text="heading")], [spacer], [next_row]], 1, 10000)
        self.assertEqual(run(cell()), {1})
        self.assertEqual(run(cell(h=501)), set())
        self.assertEqual(run(cell(empty=False, text="not empty")), set())
        self.assertEqual(run(cell(rs=2)), set())
        self.assertEqual(run(cell(col=1)), set())
        self.assertEqual(run(cell(), cell(safe=False, empty=False, text="content")), set())
        self.assertEqual(run(cell(), cell(empty=True, text="")), set())


class BannerRows(unittest.TestCase):
    def banner(self, label_text="확인", label_col=9, title_w=9000, label_w=1000, rows=2):
        title = dict(row=0, col=0, cs=9, rs=1, h=500, w=title_w, text="Title", lines=1, nested=False)
        label = dict(row=0, col=label_col, cs=1, rs=1, h=500, w=label_w, text=label_text, lines=1, nested=False)
        return form_banner_rows([title, label], 10, rows, 70000)

    def test_title_beside_confirmation_label_is_a_banner(self):
        self.assertEqual(self.banner(), {0})

    def test_other_label_or_narrow_title_is_not(self):
        self.assertEqual(self.banner(label_text="Amount"), set())
        self.assertEqual(self.banner(title_w=8000, label_w=2000), set())
        self.assertEqual(self.banner(label_col=8), set())
        self.assertEqual(self.banner(rows=1), set())


class Borders(unittest.TestCase):
    def test_double_border_and_single_control(self):
        double = border("top", (8, 9, 0))
        single = border("top", (1, 9, 0))
        self.assertEqual(double.get(q("w:val")), "double")
        self.assertEqual(single.get(q("w:val")), "single")
        self.assertEqual(int(single.get(q("w:sz"))), round(0.7 * 72 * 8 / 25.4))
        self.assertLessEqual(abs(3 * int(double.get(q("w:sz"))) - int(single.get(q("w:sz")))), 2)
        self.assertGreaterEqual(int(border("top", (8, 0, 0)).get(q("w:sz"))), 4)


class ListLabels(unittest.TestCase):
    def numbering(self, label, font):
        numbering = el("w:numbering")
        level = add(add(numbering, "w:abstractNum"), "w:lvl")
        add(level, "w:lvlText", val=label)
        props = add(level, "w:rPr")
        add(props, "w:rFonts", ascii=font)
        return numbering, props

    def test_private_use_label_is_translated_and_given_a_symbol_font(self):
        raw = chr(next(code for code, mapped in PUA.items() if mapped != chr(code) and mapped.strip()))
        numbering, props = self.numbering(raw, "Wingdings")
        unicode_list_labels(numbering)
        label = numbering.find(".//" + q("w:lvlText")).get(q("w:val"))
        self.assertNotEqual(label, raw)
        fonts = props.find(q("w:rFonts"))
        for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
            self.assertNotIn(fonts.get(q("w:" + slot)).lower(), ("wingdings", "symbol"))

    def test_untranslated_label_keeps_its_source_font(self):
        numbering, props = self.numbering("A", "Wingdings")
        unicode_list_labels(numbering)
        self.assertEqual(props.find(q("w:rFonts")).get(q("w:ascii")), "Wingdings")


class FontAliases(unittest.TestCase):
    class Pix:
        width = 2
        height = 2
        samples = b"\xff" * 12

    def pdf(self, font):
        pix = self.Pix

        class Page:
            number = 0

            def get_pixmap(self, **kwargs):
                return pix()

            def get_fonts(self):
                return [(0, "ttf", "Type3", font)]

        class PDF:
            pages = [Page()]

            def __iter__(self):
                return iter(self.pages)

            def __len__(self):
                return len(self.pages)
        return PDF()

    def substitutions(self, requested, actual):
        warnings = visual_sanity(self.pdf(actual), {"body": []}, [requested])
        return [x for x in warnings if x["code"] == "possible_font_substitution"]

    def test_known_aliases_are_not_flagged(self):
        aliases = [("HY헤드라인M", "ABCDEF+H2hdrM"), ("HY중고딕", "H2gtrM"), ("HY견고딕", "H2gtrE"),
                   ("함초롬바탕", "HCRBatang"), ("함초롬돋움", "HCRDotum"), ("맑은 고딕", "MalgunGothic"),
                   ("굴림", "Gulim"), ("굴림체", "GulimChe"), ("돋움", "Dotum"),
                   ("휴먼둥근헤드라인", "HeadlineR-HM")]
        for requested, actual in aliases:
            with self.subTest(requested=requested):
                self.assertFalse(self.substitutions(requested, actual))

    def test_missing_weights_and_unknown_fonts_are_flagged(self):
        for requested, actual in [("HY견고딕", "H2gtrM"), ("HY중고딕", "H2gtrE"), ("굴림체", "Gulim"),
                                  ("함초롬바탕", "HCRBatang-Bold"), ("존재하지않는글꼴", "MalgunGothic")]:
            with self.subTest(requested=requested):
                self.assertTrue(self.substitutions(requested, actual))


if __name__ == "__main__":
    unittest.main()
