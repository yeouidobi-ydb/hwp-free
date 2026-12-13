"""Validate exported AI-pack text, tables and chart caches against source.docx."""
from itertools import zip_longest


def _display(blocks):
    """Retain paragraph boundaries and the placement of nested tables, ignoring block IDs."""
    for block in blocks:
        kind = block["kind"]
        if kind == "paragraph":
            tokens = block["tokens"]
            pieces = [t.get("text") for t in tokens if t["kind"] in ("text", "symbol", "equation")]
            text = "".join(pieces) if all(isinstance(v, str) for v in pieces) else None
            yield kind, block.get("text"), text
            for token in tokens:
                if token["kind"] == "textbox":
                    yield "textbox", tuple(_display(token["blocks"]))
        else:
            yield kind  # nested tables have their own coordinates below


def _stories(model):
    yield "body", None, model["body"]
    for part, story in sorted(model["stories"].items()):
        yield part, None, story.get("blocks", [])
        for entry in sorted(story.get("entries", []), key=lambda e: str(e["ref"])):
            yield part, entry["ref"], entry["blocks"]


def _paragraphs(model):
    # Keep the position relative to tables. Cell paragraphs are checked separately.
    for part, ref, blocks in _stories(model):
        for ordinal, block in enumerate(blocks, 1):
            if block["kind"] == "paragraph":
                yield (part, ref, ordinal), tuple(_display([block]))


def _table_cells(model):
    from .sync_view import flatten

    for part, ref, blocks in _stories(model):
        tables = (b for b in flatten(blocks, True) if b["kind"] == "table")
        for ordinal, table in enumerate(tables, 1):
            for row_index, row in enumerate(table["rows"]):
                for cell in row["cells"]:
                    location = (part, ref, ordinal, row_index, cell["col"])
                    yield location, cell["rowspan"], cell["colspan"], tuple(_display(cell["blocks"]))


def source_text_model(z):
    """Regenerate final-view text from the source, independently of the pack and index."""
    from .ooxml_view import Reader

    class TextReader(Reader):
        def chart(self, part, e):
            # No workbook or chart cache is needed for paragraph text.
            return {"kind": "chart"}

    return TextReader(z).read()


def paragraph_text_mismatch(source, model):
    for expected, actual in zip_longest(_paragraphs(source), _paragraphs(model)):
        if expected != actual:
            part, ref, index = (expected or actual)[0]
            return {"story": part, "ref": ref, "block": index}
    return None


def table_text_mismatch(z, model, *, source=None):
    if source is None:
        source = source_text_model(z)
    for expected, actual in zip_longest(_table_cells(source), _table_cells(model)):
        if expected != actual:
            if expected is None:
                return {"extra_cell": True}
            return dict(zip(("story", "ref", "table", "row", "col"), expected[0]))
    return None


def check_chart_points(z, blocks):
    """Check each cached channel and its lexical point values independently."""
    from .ooxml_view import NS
    from lxml import etree as E
    count=0
    for block in blocks:
        if block["kind"]!="chart":
            continue
        root=E.fromstring(z.read(block["target"]))
        rows=root.xpath("//c:plotArea/*/c:ser",namespaces=NS)
        if len(rows)!=len(block["series"]):
            raise ValueError("Chart series count differs in "+block["target"])
        for source,series in zip(rows,block["series"]):
            for k in ("cat","tx","val","xVal","yVal","bubbleSize"):
                channel=source.find("c:"+k,NS)
                if channel is None:
                    continue
                target=series["channels"][k]
                points=[(int(pt.get("idx")),pt.findtext("c:v",namespaces=NS)) for pt in channel.xpath(".//c:pt",namespaces=NS)]
                literal=channel.findtext("c:v",namespaces=NS)
                if literal is not None:
                    points=[(0,literal)]
                if points!=[(p["idx"],p["v"]) for p in target["points"]]:
                    raise ValueError(f"Chart point mismatch {block['target']} channel {k}")
                levels = channel.findall(".//c:lvl", NS)
                if levels or "levels" in target:
                    expected = [[{"idx": int(p.get("idx")), "v": p.findtext("c:v", namespaces=NS)}
                                 for p in level.findall("c:pt", NS)] for level in levels]
                    if expected != target.get("levels"):
                        raise ValueError(f"Chart level mismatch {block['target']} channel {k}")
                if channel.findtext(".//c:f",namespaces=NS)!=target["formula"]:
                    raise ValueError(f"Chart formula mismatch {block['target']} channel {k}")
                count+=len(points)
    return count


def verify(folder, source=None):
    from importlib import import_module
    parent=__package__.rpartition(".")[0]
    checker=import_module((parent+"." if parent else "")+"verifier")
    return checker.verify(folder,source)
