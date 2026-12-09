"""Join final-view body paragraphs against Word's physical page ranges and the actual PDF."""
from bisect import bisect_right
from collections import Counter, defaultdict, deque
from difflib import SequenceMatcher
from itertools import chain
import re
import unicodedata


def norm(s):
    return "".join(c for c in unicodedata.normalize("NFKC",s or "")
                   if not c.isspace() and ord(c)>=32 and c not in "\xad\u200b\u200c\u200d\ufeff")


def flatten(blocks, nested_stories=False):
    for b in blocks:
        yield b
        if b["kind"]=="table":
            for row in b["rows"]:
                for cell in row["cells"]:yield from flatten(cell["blocks"],nested_stories)
        elif b["kind"]=="paragraph":
            for token in b["tokens"]:
                if "id" in token:
                    yield token
                    if nested_stories and token["kind"]=="textbox":yield from flatten(token["blocks"],True)


def merge_pages(items):
    return sorted({p for b in items for p in b.get("pages",[])})


def page_edge_fragments(pages):
    """Index complete printed lines at opposite ends of possible cell continuations."""
    edges=[]
    for p in pages:
        height=p["size_pt"][1]
        top,bottom=[],[]
        for line in p["pdf_lines"]:
            text=norm("".join(s["text"] for s in line["spans"]))
            if not text:continue
            x,y,right,base=line["bbox"]
            if y<height*.26:top.append((text,x,right))
            if base>height*.74:bottom.append((text,x,right))
        edges.append((top,bottom))
    return edges


def crosses_page(needle, left, right, left_text, right_text, extension=None):
    # Match the entire paragraph across two pages, including both printed
    # boundary lines in the same column. This also admits short labels split
    # across a row, while a repeated prefix on its own proves nothing.
    for end,x0,x1 in left:
        for start,u0,u1 in right:
            if min(x1,u1)<=max(x0,u0) or abs(u0-x0)>36:continue
            pos=needle.find(end+start)
            if pos<0:continue
            cut=pos+len(end)
            prefix=needle[:cut]
            suffix=needle[cut:]
            if extension=="before":suffix=suffix[:max(24,len(start))]
            if extension=="after":prefix=prefix[-max(24,len(end)):]
            if min(len(prefix),len(suffix))>=3 and prefix in left_text and suffix in right_text:
                return True
    return False


def synchronize(doc,pages,word):
    body=list(flatten(doc["body"]))
    paras=[b for b in body if b["kind"]=="paragraph"]
    pdftext=[norm("".join(s["text"] for line in p["pdf_lines"] for s in line["spans"])) for p in pages]
    # Word gives the range text for the main story of every physical page. Group
    # paragraph fragments across physical breaks before matching complete paragraphs.
    word_pages=word.get("page_ranges",[])
    if len(word_pages)!=len(pages):
        if word_pages:doc["issues"].append({"word_pdf_page_count_mismatch":[len(word_pages),len(pages)]})
        word_pages=[]
    joined="".join(p["text"] for p in word_pages)
    bounds=[];size=0
    for p in word_pages:
        size+=len(p["text"]);bounds.append(size)
    wordparas=[]
    for m in re.finditer(r"[^\r\x07]+",joined):
        v=norm(m.group())
        if v:
            pos=[m.start()+i for i,c in enumerate(m.group()) if norm(c)]
            wordparas.append((v,bisect_right(bounds,pos[0])+1,bisect_right(bounds,pos[-1])+1))
    source=[(b,norm(b["text"])) for b in paras if norm(b["text"])]
    groups=SequenceMatcher(None,[s for _,s in source],[p[0] for p in wordparas],autojunk=False)
    def place(b,p,method):
        b["pages"]=list(p);b["alignment"]=method
    for i,j,k in groups.get_matching_blocks():
        for n in range(k):
            _,first,last=wordparas[j+n];place(source[i+n][0],range(first,last+1),"word-paragraph-sequence")
    native=word.get("native_charts",[])
    chart_blocks=[block for block in body if block["kind"]=="chart"]
    if native and len(native)==len(chart_blocks):
        # Word enumerates inline charts in main-story anchor order.
        if all(1<=row["page"]<=len(pages) and row.get("series",len(block["series"]))==len(block["series"])
               for row,block in zip(native,chart_blocks)):
            for row,block in zip(native,chart_blocks):
                place(block,[row["page"]],"Word.InlineShape.Range")
    # Use title text only if the rendered PDF contains it on exactly one page.
    # Small repeated cell values never establish an independent page.
    for b in body:
        if b["kind"] not in ("chart","paragraph") or b.get("pages"):continue
        needle=norm(b.get("title") if b["kind"]=="chart" else b.get("text"))
        if len(needle)<5:continue
        hits=[i+1 for i,t in enumerate(pdftext) if needle in t]
        if len(hits)==1:place(b,hits,"unique-pdf-title" if b["kind"]=="chart" else "unique-pdf-text")
    for b in paras:
        matched=merge_pages(b["tokens"])
        if matched and not b.get("pages"):place(b,matched,"anchored-object")
    # Consecutive blocks surrounded by the same physical page are bounded there.
    def reconcile(b):
        assigned=b.get("pages",[])
        needle=norm(b.get("text"))
        if not assigned or len(needle)<5:return
        if needle in "".join(pdftext[i-1] for i in assigned):return
        nearby={n for i in assigned for n in (i-1,i+1) if 1<=n<=len(pdftext) and n not in assigned}
        hits=[i for i in nearby if needle in pdftext[i-1]]
        if not hits:hits=[i+1 for i,t in enumerate(pdftext) if needle in t]
        if len(hits)==1:place(b,hits,"pdf-verified-text")

    for b in paras:reconcile(b)
    edges=page_edge_fragments(pages)
    def extend_span(b):
        assigned=b.get("pages",[])
        needle=norm(b.get("text"))
        if not assigned or len(needle)<8 or any(needle in pdftext[n-1] for n in assigned):return
        bounds=(assigned[0]-2,assigned[-1]-1)
        matches=[]
        for j,side in zip(bounds,("before","after")):
            if 0<=j<len(pages)-1 and crosses_page(needle,edges[j][1],edges[j+1][0],pdftext[j],pdftext[j+1],
                                                  side if len(assigned)>1 else None):
                matches.append(j+1 if side=="before" else j+2)
        if matches and (len(assigned)>1 or len(matches)==1):
            place(b,sorted(set(assigned+matches)),"pdf-verified-page-span")
    prev=None;following=[None]*len(paras)
    for i in reversed(range(len(paras))):
        following[i]=prev
        if paras[i].get("pages"):prev=min(paras[i]["pages"])
    prev=None
    boxes=[token for token in body if token["kind"]=="textbox"]
    box_text_counts=Counter(value for box in boxes for value in
                            {norm(o.get("text")) for o in flatten(box["blocks"],True) if o["kind"]=="paragraph"})
    textbox_hits={}
    def printed_pages(value):
        if value not in textbox_hits:
            textbox_hits[value]=[i+1 for i,t in enumerate(pdftext) if value in t]
        return textbox_hits[value]
    for i,b in enumerate(paras):
        if not b.get("pages"):
            if prev is not None and prev==following[i]:
                place(b,[prev],"bounded-by-neighbors")
                reconcile(b)
            else:
                b["pages"]=[];b["alignment"]="unresolved";b["page_bounds"]=[prev,following[i]]
        extend_span(b)
        if b["pages"]:prev=max(b["pages"])
        for child in b["tokens"]:
            if "id" not in child:continue
            if not child.get("pages"):
                place(child,b["pages"],"anchor-paragraph" if b["pages"] else "unresolved")
            if child["kind"]=="textbox":
                inner_blocks=list(flatten(child["blocks"],True))
                # Repeated labels are not independent evidence of
                # which textbox printed there. Use distinctive neighbours
                # from this box to resolve multiple physical occurrences.
                context_pages=set()
                for inner in inner_blocks:
                    label=norm(inner.get("text"))
                    if inner["kind"]=="paragraph" and len(label)>=5 and box_text_counts[label]==1:
                        candidates=printed_pages(label)
                        if len(candidates)==1:context_pages.update(candidates)
                for inner in inner_blocks:
                    if inner["kind"]!="paragraph":continue
                    needle=norm(inner.get("text"))
                    if not needle:continue
                    hits=printed_pages(needle)
                    if box_text_counts[needle]>1 and context_pages:
                        inner["pdf_text_candidates"]=hits
                        hits=[i for i in hits if i in context_pages]
                    anchor=child["pages"]
                    nearby=[i for i in hits if any(abs(i-a)<=1 for a in anchor)]
                    if len(nearby)==1:place(inner,nearby,"textbox-nearby-pdf")
                    elif len(hits)==1:place(inner,hits,"textbox-unique-pdf")
                printed=merge_pages(inner_blocks)
                if printed:place(child,printed,"textbox-printed-paragraphs")
                fallback=child["pages"] or [n for n in b.get("page_bounds",[]) if n is not None][:1]
                for inner in inner_blocks:
                    if not inner.get("pages"):place(inner,fallback,"textbox-anchor" if fallback else "unresolved")
    # Word may represent a Symbol-font bullet with an unmapped private codepoint.
    # Only transliterate a known font/glyph; keep the original glyph and typeface too.
    labels=defaultdict(deque)
    for row in word.get("list_labels",[]):
        page=bisect_right([p["start"] for p in word_pages],row["pos"]) if word_pages else 0
        labels[(page,norm(row["text"]))].append(row["label"])
    for b in paras:
        n=b.get("number");key=(b["pages"][0] if b["pages"] else 0,norm(b["text"]))
        if n is None and not labels[key]:continue
        if n is None:n=b["number"]={}
        if labels[key]:
            raw=labels[key].popleft();n["word_label"]=raw;n["label_source"]="Word.ListString"
        else:raw=n.get("xml_label","");n["label_source"]="OOXML" if n.get("resolved") else "unresolved"
        if raw=="\uf0b7" and n.get("font","")=="Symbol":n["label"]="•"
        else:n["label"]=raw
    for b in reversed(body):
        if b["kind"]=="table":
            for row in b["rows"]:
                for cell in row["cells"]:cell["pages"]=merge_pages(cell["blocks"])
                row["pages"]=merge_pages(row["cells"])
            place(b,merge_pages(b["rows"]),"cell-paragraph-union")
    # PDF text alone cannot distinguish identical labels or amounts on different pages.
    # Preserve the positional assignment, but expose all text candidates and its basis.
    for b in flatten(doc["body"],True):
        if b["kind"] != "paragraph":continue
        needle=norm(b.get("text"))
        if not needle:continue
        hits=printed_pages(needle)
        if len(hits)>1:
            b["ambiguous_pages"]=hits
            b["page_confidence"]="medium" if b.get("alignment")=="word-paragraph-sequence" else "low"
    doc["sync_counts"]=dict(Counter(b["alignment"] for b in paras))
    section=1
    for b in doc["body"]:
        b["section"]=section
        if b.get("ends_section"):section+=1
    page_blocks=list(flatten(doc["body"],True))
    for page in pages:
        p=page["page"]
        page["body_blocks"]=[b["id"] for b in page_blocks if p in b.get("pages",[])]
        page["body_sections"]=sorted({b["section"] for b in doc["body"] if p in b.get("pages",[])})
        page["story_evidence"]=[]
    # Keep a note's anchor page and the page where its body prints separately.
    # Header/footer matches require a line in the corresponding vertical margin.
    anchors=defaultdict(set)
    for b in paras:
        for t in b["tokens"]:
            if t["kind"] in ("footnoteReference","endnoteReference","commentReference"):
                anchors[(t["kind"].removesuffix("Reference"),t["ref"])].update(b["pages"])
    for part,story in doc["stories"].items():
        kind=story["kind"]
        for entry in story.get("entries",[]):
            entry["anchor_pages"]=sorted(anchors[(kind.removesuffix("s"),entry["ref"])])
            texts=[norm(b.get("text")) for b in flatten(entry["blocks"]) if b["kind"]=="paragraph" and len(norm(b.get("text")))>=5]
            if kind=="comments" or not texts:continue
            for i,t in enumerate(pdftext):
                if any(s in t for s in texts):
                    entry.setdefault("pdf_text_pages",[]).append(i+1)
                    pages[i]["story_evidence"].append({"part":part,"ref":entry["ref"],"basis":"note-text"})
        if kind not in ("header","footer"):continue
        patterns=[]
        for b in flatten(story["blocks"]):
            if b["kind"]!="paragraph":continue
            text=norm(b["text"])
            if any(t.get("kind")=="field" and re.match(r"^PAGE\b",(t.get("code") or "").strip(),re.I) for t in b["tokens"]):
                # A cached PAGE result can vary on every physical page.
                pattern=re.sub(r"\d+",lambda _:r"\d+",re.escape(text))
            else:pattern=re.escape(text)
            if text and len(text)>=4:patterns.append(re.compile(pattern))
        for pg in pages:
            h=pg["size_pt"][1]
            margin=[norm("".join(s["text"] for s in l["spans"])) for l in pg["pdf_lines"]
                    if (l["bbox"][1]<h*.18 if kind=="header" else l["bbox"][3]>h*.82)]
            if any(p.fullmatch(line) for p in patterns for line in margin):
                # Identical variants can have indistinguishable text.
                pg["story_evidence"].append({"part":part,"basis":"margin-text-candidate"})
    return pdftext

