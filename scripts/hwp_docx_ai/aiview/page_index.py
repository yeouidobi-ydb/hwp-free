"""Read selected pages and blocks without parsing a large document.json."""
import json
import sqlite3
import zlib
from contextlib import closing
from pathlib import Path
from .sync_view import flatten


def pack(value):
    return zlib.compress(json.dumps(value,ensure_ascii=False,separators=(",",":")).encode("utf8"),1)


def unpack(value):
    return json.loads(zlib.decompress(value))


def build(folder,doc,manifest):
    blocks=list(flatten(doc["body"],True))
    for story in doc["stories"].values():
        blocks.extend(flatten(story.get("blocks",[]),True))
        for entry in story.get("entries",[]):blocks.extend(flatten(entry["blocks"],True))
    objects={i:[] for i in range(1,manifest["page_count"]+1)}
    records=[]
    for block in blocks:
        kind=block["kind"]
        record={"id":block["id"],"kind":kind,"pages":block.get("pages",[]),"title":block.get("title"),
                "row_count":len(block["rows"]) if "rows" in block else None,
                "series_count":len(block["series"]) if "series" in block else None}
        records.append((block["id"],kind,pack(record),pack(block)))
        if kind!="paragraph":
            for i in record["pages"]:
                if i in objects:objects[i].append(record)
    with closing(sqlite3.connect(folder/"read_index.sqlite")) as db:
        db.execute("create table blocks(id text primary key,kind text,summary blob,detail blob)")
        db.execute("create index by_kind on blocks(kind)")
        db.execute("create table pages(page integer primary key, data blob)")
        db.executemany("insert into blocks values(?,?,?,?)",records)
        for pg,real in zip(manifest["pages"],doc["pdf_pages"]):
            i=pg["page"]
            data={"page":i,"png":pg["png"],"renderer":manifest["engine"],"source_sha256":manifest["source"]["sha256"],
                  "text_lines":["".join(s["text"] for s in line["spans"]) for line in real["pdf_lines"]],
                  "objects":objects[i],"story_evidence":pg.get("story_evidence",[]),
                  "ambiguous_text":[{"id":b["id"],"text":b.get("text",""),"pages":b.get("pages",[]),
                                     "ambiguous_pages":b["ambiguous_pages"],"page_confidence":b["page_confidence"]}
                                    for b in blocks if b.get("ambiguous_pages") and i in b["ambiguous_pages"]]}
            db.execute("insert into pages values(?,?)",(i,pack(data)))
        db.commit()


def query(folder,start,end,block=None,kinds=(),global_search=False):
    uri=(folder/"read_index.sqlite").resolve().as_uri()+"?mode=ro&immutable=1"
    with closing(sqlite3.connect(uri,uri=True)) as db:
        if block:
            row=db.execute("select detail from blocks where id=?",(block,)).fetchone()
            if row is None:raise ValueError("Unknown block "+block)
            detail=unpack(row[0])
            if not global_search and not set(range(start,end+1)).intersection(detail.get("pages",[])+detail.get("ambiguous_pages",[])):
                raise ValueError("Block absent from selected pages")
            return detail
        if kinds and global_search:
            params=",".join("?" for k in kinds)
            return {"objects":[unpack(r[0]) for r in db.execute(f"select summary from blocks where kind in ({params}) order by id",tuple(kinds))]}
        rows=[]
        for (value,) in db.execute("select data from pages where page between ? and ? order by page",(start,end)):
            page=unpack(value)
            if kinds:page={"page":page["page"],"objects":[b for b in page["objects"] if b["kind"] in kinds]}
            rows.append(page)
        if len(rows)!=end-start+1:raise ValueError("Physical page range out of bounds")
        return rows[0] if len(rows)==1 else rows

