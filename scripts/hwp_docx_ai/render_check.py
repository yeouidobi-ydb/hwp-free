"""Optional checks on a caller-supplied viewer printout, in PDF points."""
import re
from collections import defaultdict

import pymupdf as pdf


def check_printout(path):
    """Report suspicious geometry. The caller must supply the matching PDF."""
    issues = []
    with pdf.open(path, filetype="pdf") as doc:
        if not doc.is_pdf or doc.needs_pass or not len(doc):
            raise ValueError("Expected a readable, non-empty PDF")
        for page in doc:
            number = page.number + 1
            area = page.rect * page.derotation_matrix

            def flag(kind):
                issues.append({"page": number, "kind": kind})

            # Allow for stroke widths, rounding, and printer bleed at edges.
            limit = area + (-3, -3, 3, 3)
            drawings = page.get_drawings()
            if any(not limit.contains(d["rect"]) for d in drawings
                   if d["rect"].width > 0 or d["rect"].height > 0):
                flag("drawing_outside_page")
            words = page.get_text("words")
            images = page.get_image_info()
            if not words and not images and not drawings:
                flag("empty_page")
            elif 1 < number < len(doc):
                body = area + (0, .15 * area.height, 0, -.15 * area.height)
                if not (any(body.intersects(w[:4]) for w in words)
                        or any(body.intersects(i["bbox"]) for i in images)
                        or any(body.intersects(d["rect"]) for d in drawings)):
                    flag("possible_empty_body")

            # Identify numeric page fractions in the bottom band only.
            footer = pdf.Rect(area.x0, area.y1 - area.height * .10, area.x1, area.y1)
            for line in page.get_text(clip=footer).splitlines():
                match = re.search(r"(?<![\d./])(\d{1,6})\s*/\s*(\d{1,6})\s*$", line)
                if match and int(match[2]) != len(doc):
                    flag("unexpected_footer_total")
                    break

            # Distinct text lines sharing a substantial part of a word box.
            # Index both outer bands by vertical slices.
            bins = defaultdict(list)
            for x, y, right, bottom, text, block, line, _ in words:
                if .20 * area.height < y < .85 * area.height or len(text) < 2:
                    continue
                box = pdf.Rect(x, y, right, bottom)
                slots = range(int(y // 12), int(bottom // 12) + 1)
                if any((block, line) != other_id and
                       (box & other).get_area() > .42 * min(box.get_area(), other.get_area())
                       for slot in slots for other, other_id in bins[slot]):
                    flag("possible_header_overlap" if y < area.height / 2
                         else "possible_footer_overlap")
                    break
                for slot in slots:
                    bins[slot].append((box, (block, line)))
        return {"pages": len(doc), "issues": issues, "ok": not issues}
