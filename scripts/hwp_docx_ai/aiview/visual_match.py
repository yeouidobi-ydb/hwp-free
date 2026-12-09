"""Match document bitmaps to PDF image objects without OCR or remote services."""
from collections import defaultdict
from io import BytesIO
import math
import numpy as np
from PIL import Image, ImageOps, UnidentifiedImageError
import pymupdf

def descriptor(buf):
    try:
        with Image.open(BytesIO(buf)) as im:
            if im.width * im.height > 80_000_000:return None
            aspect=im.width/im.height
            im.thumbnail((96,96))
            rgba=im.convert("RGBA")
            white=Image.new("RGBA",rgba.size,"white");white.alpha_composite(rgba)
            img=white.convert("RGB").resize((32,32),Image.Resampling.LANCZOS)
            return aspect,np.asarray(img,dtype=np.float32)
    except (OSError,ValueError,Image.DecompressionBombError):return None

def match_images(z,body,pdf_path):
    from .sync_view import flatten
    images=[b for b in flatten(body,True) if b["kind"]=="image" and not b["relationship"].get("external")]
    if not images:return
    desc={};locations=defaultdict(list)
    with pymupdf.open(pdf_path) as doc:
        for i,page in enumerate(doc,1):
            for im in page.get_image_info(xrefs=True):
                x=im["xref"]
                if x<=0:continue
                if x not in desc:
                    data=doc.extract_image(x);desc[x]=descriptor(data["image"]) if data else None
                locations[x].append([i,[round(k,2) for k in im["bbox"]]])
    signatures={}
    for b in images:
        name=b["relationship"].get("target")
        if name not in z.NameToInfo:continue
        if name not in signatures:signatures[name]=descriptor(z.read(name))
        src=signatures[name]
        if src is None:continue
        scores=[]
        for x,data in desc.items():
            if data is None or abs(math.log(src[0]/data[0]))>0.045:continue
            dist=float(np.abs(src[1]-data[1]).mean())
            scores.extend((dist,i,bb) for i,bb in locations[x])
        if not scores:continue
        scores.sort();first,p,bb=scores[0]
        runner=next((s[0] for s in scores if s[1]!=p),255)
        if first<=5 and runner-first>=1.5:
            b["pages"]=[p];b["alignment"]="pdf-image-match"
            b["image_match"]={"bbox_pt":bb,"rgb_mean_abs_0_255":round(first,4),
                              "next_page_distance_0_255":round(runner,4)}

