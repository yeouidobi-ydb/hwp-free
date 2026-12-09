"""Validate exported AI-pack chart caches and run the production verifier."""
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
                if channel.findtext(".//c:f",namespaces=NS)!=target["formula"]:
                    raise ValueError(f"Chart formula mismatch {block['target']} channel {k}")
                count+=len(points)
    return count


def verify(folder, source=None):
    from importlib import import_module
    parent=__package__.rpartition(".")[0]
    checker=import_module((parent+"." if parent else "")+"verifier")
    return checker.verify(folder,source)
