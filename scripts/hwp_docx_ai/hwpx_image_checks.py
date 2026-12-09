"""Independent per-picture crop, anchor-order and embedded-content checks."""
from hashlib import sha256
from io import BytesIO
import posixpath
import re
from collections import defaultdict
from zipfile import ZipFile
from PIL import Image

if __package__:
    from .hwpx_xml import Source,attr,first,num,q,xml,local,selected,advance_revision_markers
    from .hwpx_drawings import SHAPES,vector_bitmap,box
else:
    from hwpx_xml import Source,attr,first,num,q,xml,local,selected,advance_revision_markers
    from hwpx_drawings import SHAPES,vector_bitmap,box


def accepted_pictures(root):
    """Visit selected source content in revision order, excluding deleted objects."""
    def walk(node,deleted):
        kind=local(node)
        if kind in ("header","footer","footNote","endNote","drawText") or (kind=="fieldBegin" and node.get("type")=="MEMO"):
            deleted=set()
        if kind=="deleteBegin":deleted.add(attr(node,"Id",attr(node,"id")))
        elif kind=="deleteEnd":deleted.discard(attr(node,"Id",attr(node,"id")))
        if deleted and (kind=="tbl" or kind in SHAPES):
            advance_revision_markers(node,deleted)
            return
        if kind=="pic":yield node
        if kind=="switch":
            branch=selected(node)
            if hasattr(branch,"tag"):yield from walk(branch,deleted)
            return
        for child in node:yield from walk(child,deleted)
    yield from walk(root,set())


def pixels(blob):
    with Image.open(BytesIO(blob)) as im:
        rgb=im.convert("RGBA")
        return rgb.size,sha256(rgb.tobytes()).digest()


def check_images(source,docx):
    with ZipFile(source) as a,ZipFile(docx) as b:
        src=Source(a);references=defaultdict(list)
        for n in src.sections:
            root=xml(a.read(n))
            for pic in accepted_pictures(root):
                # OLE/picture fallbacks for a supported chart are a separate rendering.
                if any(x.tag.endswith("}default") and x.getparent().find("./{*}case/{*}chart") is not None for x in pic.iterancestors()):
                    continue
                key=attr(first(pic,"img"),"binaryItemIDRef");path=src.lookup(key)
                if not path:continue
                clip=first(pic,"imgClip");dim=first(pic,"imgDim");wd=num(dim,"dimwidth");ht=num(dim,"dimheight")
                cut=(0,0,0,0)
                if clip is not None and wd and ht:
                    cut=tuple(round(x*100000) for x in (num(clip,"left")/wd,num(clip,"top")/ht,1-num(clip,"right",wd)/wd,1-num(clip,"bottom",ht)/ht))
                story="body"
                for ancestor in pic.iterancestors():
                    name=ancestor.tag.rsplit("}",1)[-1]
                    if name in ("header","footer","footNote","endNote") or (name=="fieldBegin" and ancestor.get("type")=="MEMO"):
                        story={"footNote":"footnotes","endNote":"endnotes","fieldBegin":"comments"}.get(name,name);break
                references[story].append((key,path,box(pic),cut))
        pics=defaultdict(list)
        for owner in ["word/document.xml",*sorted(n for n in b.namelist() if n.startswith(("word/header","word/footer","word/footnotes","word/endnotes","word/comments")) and n.endswith(".xml"))]:
            part=xml(b.read(owner))
            path="word/_rels/"+posixpath.basename(owner)+".rels"
            rels=({node.get("Id"):posixpath.normpath(posixpath.join("word",node.get("Target"))) for node in xml(b.read(path))} if path in b.NameToInfo else {})
            for pic in part.iter(q("pic:pic")):
                blip=pic.find(".//"+q("a:blip"));cut=pic.find(".//"+q("a:srcRect"))
                crop=tuple(int(cut.get(s,"0")) if cut is not None else 0 for s in "ltrb")
                story=re.sub(r"\d+","",posixpath.basename(owner)[:-4]).replace("document","body")
                pics[story].append((rels[blip.get(q("r:embed"))],crop))
        if {k:len(v) for k,v in pics.items()}!={k:len(v) for k,v in references.items()}:
            return {"ok":False,"expected":{k:len(v) for k,v in references.items()},"actual":{k:len(v) for k,v in pics.items()}}
        order=sorted(references)
        pics=[x for story in order for x in pics[story]]
        references=[x for story in order for x in references[story]]
        verified=set();errors=[]
        for i,((key,path,size,crop),(dest,actual)) in enumerate(zip(references,pics)):
            if crop!=actual:errors.append({"picture":i,"id":key,"property":"crop"})
            if (path,dest) in verified:continue
            a_bytes=a.read(path);b_bytes=b.read(dest)
            if a_bytes.startswith((b"\x89PNG",b"\xff\xd8\xff")):ok=a_bytes==b_bytes
            elif path.casefold().endswith((".wmf",".emf",".svg")) or b"<svg" in a_bytes[:4096].lower():
                ok=pixels(vector_bitmap(a_bytes,*size))==pixels(b_bytes)
            else:ok=pixels(a_bytes)==pixels(b_bytes)
            if not ok:errors.append({"picture":i,"id":key,"property":"image_data"})
            verified.add((path,dest))
        return {"ok":not errors,"picture_instances":len(pics),"distinct_resource_pairs":len(verified),"differences":errors}

