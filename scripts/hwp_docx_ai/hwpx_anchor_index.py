"""Resolve verified template anchors using the same paths as converter_hwpx."""

PARAGRAPH = "{http://www.hancom.co.kr/hwpml/2011/paragraph}p"


def source_paragraphs(roots, records):
    # ElementPath.find scans siblings for each positional predicate. On long
    # forms this used to consume minutes even when no text had been edited.
    wanted = {(r["part"], r["path"]): r["name"] for r in records}
    result = {}
    for part, root in roots.items():
        tree = root.getroottree()
        for paragraph in root.iter(PARAGRAPH):
            name = wanted.get((part, tree.getelementpath(paragraph)))
            if name is not None:
                result[name] = paragraph
    return result
