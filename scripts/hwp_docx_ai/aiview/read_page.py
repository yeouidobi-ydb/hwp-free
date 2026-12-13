"""Read an AI pack one physical page, table or slice of chart points at a time."""
import argparse
import json
from pathlib import Path
import sys
from .sync_view import flatten


def document_blocks(doc):
    """Walk all stories without inferring printed pages from anchor evidence."""
    yield from flatten(doc["body"], True)
    for story in doc.get("stories", {}).values():
        yield from flatten(story.get("blocks", []), True)
        for entry in story.get("entries", []):
            yield from flatten(entry["blocks"], True)


def block_summary(block):
    return {"id":block["id"],"kind":block["kind"],"pages":block.get("pages",[]),"title":block.get("title"),
            "row_count":len(block["rows"]) if "rows" in block else None,
            "series_count":len(block["series"]) if "series" in block else None}


def read_page(pack,page,block_id=None,series=0,start=0,count=20,*,document=None,manifest=None):
    manifest=manifest or json.loads((pack/"manifest.json").read_text("utf8"))
    if not 1<=page<=manifest["page_count"]:raise ValueError("Physical page out of range")
    doc=document or json.loads((pack/"document.json").read_text("utf8"))
    all_blocks=list(document_blocks(doc))
    found=[b for b in all_blocks if page in b.get("pages",[])]
    if block_id:
        b=next((b for b in all_blocks if b["id"]==block_id and page in b.get("pages",[])+b.get("ambiguous_pages",[])),None)
        if not b:raise ValueError("Block is absent from this physical page")
        if b["kind"]=="table":
            return {"id":b["id"],"grid":b["grid"],"total_rows":len(b["rows"]),
                    "rows":[{"row":i,**r} for i,r in enumerate(b["rows"]) if start<=i<start+count]}
        if b["kind"]=="chart":
            if not 0<=series<len(b["series"]):raise ValueError("Series out of range")
            s=b["series"][series];channels={}
            for k,ch in s["channels"].items():
                channels[k]={"format":ch["format"],"formula":ch["formula"],"declared_count":ch["declared_count"],
                             "points":[p for p in ch["points"] if k=="tx" or start<=p["idx"]<start+count]}
            return {"page":page,"block":block_id,"chart":b["target"],"title":b["title"],"series":series,"channels":channels}
        return b
    ambiguous = [b for b in all_blocks if b.get("ambiguous_pages") and page in b["ambiguous_pages"]]
    return page_data(page, manifest, doc, found, ambiguous)


def page_data(page, manifest, doc, found, ambiguous):
    pg = manifest["pages"][page-1]
    return {"page":page,"png":pg["png"],"renderer":manifest["engine"],"source_sha256":manifest["source"]["sha256"],
            "text_lines":["".join(s["text"] for s in line["spans"]) for line in doc["pdf_pages"][page-1]["pdf_lines"]],
            "objects":[block_summary(b) for b in found if b["kind"]!="paragraph"],
            "story_evidence":pg.get("story_evidence",[]),
            "ambiguous_text":[{"id":b["id"],"text":b.get("text",""),"pages":b.get("pages",[]),
                               "ambiguous_pages":b["ambiguous_pages"],"page_confidence":b["page_confidence"]}
                              for b in ambiguous]}


if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("pack",type=Path);p.add_argument("page",type=int)
    p.add_argument("--block");p.add_argument("--series",type=int,default=0);p.add_argument("--start",type=int,default=0)
    p.add_argument("--count",type=int,default=20);a=p.parse_args()
    if a.count<1 or a.start<0:p.error("start >= 0 and count >= 1 required.")
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps(read_page(a.pack,a.page,a.block,a.series,a.start,a.count),ensure_ascii=False,indent=1))

