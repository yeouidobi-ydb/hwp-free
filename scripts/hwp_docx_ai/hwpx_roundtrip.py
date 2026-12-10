"""Conservative, anchored HWPX template editing. Unsupported changes are reported."""
from __future__ import annotations
import base64
import copy
from difflib import SequenceMatcher
import hashlib
import io
import json
import zlib
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as ET

if __package__:
    from .hwpx_xml import MAIN, q, button_label
    from .hwpx_package import publish_hwpx
    from .verify_hwpx import verify_hwpx
    from .resource_guard import BudgetLimits, ConversionBudget
else:
    from hwpx_xml import MAIN, q, button_label
    from hwpx_package import publish_hwpx
    from verify_hwpx import verify_hwpx
    from resource_guard import BudgetLimits, ConversionBudget

HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
MANIFEST = "urn:hwp-free:hwpx-roundtrip:1"
ITEM = "customXml/hwpRoundtrip.xml"

def _hash(data):
    return hashlib.sha256(data).hexdigest()

def _parse(data):
    if len(data) > 64 * 1024 * 1024:
        raise ValueError('Roundtrip XML exceeds the 64 MiB limit')
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, remove_blank_text=False))
    if root.getroottree().docinfo.doctype or any(isinstance(node, ET._Entity) for node in root.iter()):
        raise ValueError('Roundtrip XML must not contain DTDs or entities')
    return root

def _text(p):
    return "".join((x.text or "") for x in p.iter(q("w:t")))

def _canonical(node):
    # Compare expanded element/attribute names, not arbitrary namespace prefixes
    # or indentation produced by a different XML serializer.
    def project(el):
        if not isinstance(el.tag,str):
            return ("comment",el.text or "")
        value=el.text or ""
        if el.tag!=q("w:t") and not value.strip(): value=""
        children=[]
        for child in el:
            tail=child.tail or ""
            children.append((project(child),tail if tail.strip() else ""))
        return (el.tag,tuple(sorted(el.attrib.items())),value,tuple(children))
    return repr(project(node)).encode("utf-8")

def _part_bytes(pkg, name):
    return (ET.tostring(pkg.trees[name],encoding="UTF-8",xml_declaration=True,standalone=True)
            if name in pkg.trees else pkg.parts[name])

def protected_part_digest(name, data, package_names):
    """Fingerprint OPC declarations by meaning and other protected parts by bytes."""
    if name == '[Content_Types].xml':
        from urllib.parse import unquote
        namespace='http://schemas.openxmlformats.org/package/2006/content-types'
        root=_parse(data)
        if root.tag!='{%s}Types' % namespace or root.attrib:
            raise ValueError('Invalid OPC content types root')
        defaults={}; overrides={}
        for node in root:
            if node.tag=='{%s}Default' % namespace:
                if set(node.attrib)!={'Extension','ContentType'} or len(node):
                    raise ValueError('Invalid OPC default content type')
                ext=node.get('Extension').lower(); mime=node.get('ContentType')
                if not ext or not mime or ext in defaults:
                    raise ValueError('Duplicate or invalid OPC default content type')
                defaults[ext]=mime
            elif node.tag=='{%s}Override' % namespace:
                if set(node.attrib)!={'PartName','ContentType'} or len(node):
                    raise ValueError('Invalid OPC content type override')
                path=node.get('PartName'); mime=node.get('ContentType')
                if not path or not path.startswith('/') or not mime:
                    raise ValueError('Invalid OPC override path or content type')
                path=unquote(path[1:],errors='strict')
                if not path or '\\' in path or any(part in ('','.','..') for part in path.split('/')) or path in overrides:
                    raise ValueError('Duplicate or invalid OPC content type override')
                overrides[path]=mime
            else:
                raise ValueError('Unknown OPC content type declaration')
        effective={}
        for part in sorted(package_names):
            if part=='[Content_Types].xml' or part.endswith('/'):
                continue
            filename=part.rsplit('/',1)[-1]
            ext=filename.rsplit('.',1)[-1].lower() if '.' in filename else ''
            mime=overrides.get(part,defaults.get(ext))
            if not mime:
                raise ValueError('No content type for OPC part: '+part)
            effective[part]=mime
        return _hash(json.dumps(effective,sort_keys=True,ensure_ascii=False,separators=(',',':')).encode())
    if name.endswith('.rels'):
        namespace='http://schemas.openxmlformats.org/package/2006/relationships'
        root=_parse(data)
        if root.tag!='{%s}Relationships' % namespace or root.attrib:
            raise ValueError('Invalid OPC relationships root')
        relationships={}
        for node in root:
            if node.tag!='{%s}Relationship' % namespace or len(node) or not {'Id','Type','Target'}.issubset(node.attrib) or set(node.attrib)-{'Id','Type','Target','TargetMode'}:
                raise ValueError('Invalid OPC relationship declaration')
            ident=node.get('Id'); typ=node.get('Type'); target=node.get('Target'); mode=node.get('TargetMode','Internal')
            if not ident or not typ or not target or ident in relationships or mode not in ('Internal','External'):
                raise ValueError('Duplicate or invalid OPC relationship')
            relationships[ident]=[typ,target,mode]
        return _hash(json.dumps(relationships,sort_keys=True,ensure_ascii=False,separators=(',',':')).encode())
    return _hash(data)

def embed_anchors(engine, template_hash, *, legacy=False, old_projection=False):
    """Attach mappings to unambiguous direct text runs of source paragraphs."""
    pkg = engine.pkg
    item = ITEM
    namespace = MANIFEST
    if ITEM in pkg.parts or ITEM in pkg.trees:
        raise ValueError("Roundtrip manifest part already exists")
    records = []
    seen = set()
    for part, path, source, target in engine.anchor_candidates:
        if target.getparent() is None or not any(ancestor is engine.body for ancestor in target.iterancestors()) or target in seen or source.find(".//{%s}tbl" % HP) is not None:
            continue
        texts = list(source.iter("{%s}t" % HP))
        checks = list(source.iter("{%s}checkBtn" % HP))
        segments=[]
        kind = "text"
        if legacy:
            # Reconstruct the original preparation projection for documents
            # prepared before empty cells and native controls were supported.
            if not texts or any(len(t) or t.getparent().tag != "{%s}run" % HP or t.getparent().getparent() is not source for t in texts):
                continue
            source_text=''.join(t.text or '' for t in texts)
            if any(x.tag in (q("w:tab"),q("w:br"),q("w:drawing"),q("w:fldChar")) for x in target.iter()):
                continue
            offset=0
            for index,t in enumerate(texts):
                value=t.text or ''
                segments.append({'text_index':index,'text':value,'start':offset,'end':offset+len(value)})
                offset+=len(value)
        elif checks:
            # A native control is represented by its printable mark and caption.
            # Only direct run content can be mapped without losing other objects.
            pieces=[]; positions=[]
            for run in source.findall("{%s}run" % HP):
                for node in run:
                    if node.tag == "{%s}t" % HP and not len(node):
                        pieces.append(node.text or "")
                    elif node.tag == "{%s}checkBtn" % HP:
                        label=button_label(node)
                        if not label or node.get("value", "UNCHECKED").upper() not in ("UNCHECKED", "CHECKED", "0", "1", "FALSE", "TRUE"):
                            pieces=[]; break
                        positions.append(sum(map(len,pieces)))
                        pieces.append(label)
                    else:
                        pieces=[]; break
                if not pieces and len(run): break
            source_text=''.join(pieces)
            if len(positions)!=len(checks) or source_text!=_text(target): continue
            kind="checkbox"
        elif any(len(t) for t in texts):
            # Full-width-space controls stay in the source. Their tail text is
            # independently editable, but the projected space is protected.
            slots=[]; protected=[]; pieces=[]; offset=0
            for index,t in enumerate(texts):
                if t.getparent().tag != "{%s}run" % HP or t.getparent().getparent() is not source:
                    break
                for child in t:
                    if child.tag != "{%s}fwSpace" % HP or len(child) or child.attrib or child.text:
                        break
                else:
                    value=t.text or ''
                    slots.append({'text_index':index,'child_index':None,'text':value,'start':offset,'end':offset+len(value)})
                    pieces.append(value); offset+=len(value)
                    for child_index,child in enumerate(t):
                        protected.append(offset); pieces.append(' '); offset+=1
                        value=child.tail or ''
                        slots.append({'text_index':index,'child_index':child_index,'text':value,'start':offset,'end':offset+len(value)})
                        pieces.append(value); offset+=len(value)
                    continue
                break
            else:
                kind='inline_spaces'; source_text=''.join(pieces)
            if kind!='inline_spaces': continue
        else:
            # Restrict text to direct, childless run nodes.
            if any(len(t) or t.getparent().tag != "{%s}run" % HP or t.getparent().getparent() is not source for t in texts):
                continue
            source_text = ''.join(t.text or '' for t in texts)
            if not texts:
                runs=source.findall("{%s}run" % HP)
                if (target.getparent().tag!=q("w:tc") or any(len(run) for run in runs) or
                        any(child.tag not in ("{%s}run" % HP,"{%s}linesegarray" % HP) for child in source)):
                    continue
                kind="empty"
                if not runs:
                    chars=engine.styles.maps['charPr']
                    empty_char='0' if '0' in chars else next(iter(chars),None)
                    if empty_char is None: continue
                # Make a plain editable run available to Word and XML editors.
                empty=ET.SubElement(target,q("w:r"))
                ET.SubElement(empty,q("w:t"))
            start=0
            for index, text in enumerate(texts):
                value=text.text or ''
                segments.append({'text_index':index, 'text':value, 'start':start, 'end':start+len(value)})
                start+=len(value)
        if (not old_projection and not legacy and texts and not source_text
                and target.getparent().tag == q("w:tc") and not list(target.iter(q("w:t")))):
            # A childless hp:t may be suppressed by conversion (e.g. after colPr).
            # Expose the existing source text slot as a plain editable Word run.
            empty = ET.SubElement(target, q("w:r"))
            ET.SubElement(empty, q("w:t"))
        if source_text != _text(target) or any(x.tag in (q("w:tab"),q("w:br"),q("w:drawing"),q("w:fldChar")) for run in target.iter(q("w:r")) for x in run.iter()):
            continue
        token = "Db" + base64.b32encode(hashlib.sha256((part+"|"+path).encode()).digest()[:12]).decode().rstrip("=")
        bookmark_id = str(1000000 + len(records))
        start = ET.Element(q("w:bookmarkStart"), {q("w:id"):bookmark_id, q("w:name"):token})
        end = ET.Element(q("w:bookmarkEnd"), {q("w:id"):bookmark_id})
        pos = 1 if len(target) and target[0].tag == q("w:pPr") else 0
        target.insert(pos,start)
        target.append(end)
        seen.add(target)
        record={"name":token,"part":part,"path":path,"text":source_text,"text_index":0,"segments":segments}
        if kind=="checkbox": record.update(kind=kind,check_positions=positions)
        elif kind=="inline_spaces": record.update(kind=kind,slots=slots,protected_positions=protected)
        elif kind=="empty":
            record.update(kind=kind)
            if not runs: record.update(empty_char=empty_char)
        records.append(record)
    baseline = _part_bytes(pkg, MAIN)
    root = ET.Element("{%s}roundtrip" % namespace, nsmap={None:namespace})
    pkg.part(item,root,"application/xml")
    pkg.rel(MAIN,item,"customXml")
    names=pkg.parts.keys() | pkg.trees.keys()
    protected = {n:protected_part_digest(n,_part_bytes(pkg,n),names) for n in names if n not in (MAIN,item)}
    manifest = {"version":1,"template_sha256":template_hash,"anchors":records,
                "baseline":base64.b64encode(zlib.compress(baseline)).decode(),"protected":protected}
    root.text = base64.b64encode(json.dumps(manifest,ensure_ascii=False,separators=(",",":")).encode()).decode()

def _bookmarks(root):
    found = {}
    for p in root.iter(q("w:p")):
        for mark in p.iter(q("w:bookmarkStart")):
            if _nearest(mark, q("w:p")) is not p:
                continue
            name = mark.get(q("w:name"), "")
            if name.startswith("Db"):
                found.setdefault(name,[]).append(p)
    return found

def _masked(root, names):
    root = copy.deepcopy(root)
    for p in root.iter(q("w:p")):
        if any(x.get(q("w:name")) in names and _nearest(x, q("w:p")) is p for x in p.iter(q("w:bookmarkStart"))):
            for t in p.iter(q("w:t")):
                t.text = ""
                t.attrib.pop("{http://www.w3.org/XML/1998/namespace}space", None)
            # Word may split one plain run into several equally styled runs.
            # Treat that as one run but retain style changes and other controls.
            previous=None; previous_style=None
            for child in list(p):
                if child.tag != q("w:r") or any(x.tag not in (q("w:rPr"),q("w:t")) for x in child):
                    previous=None; previous_style=None; continue
                props=child.find(q("w:rPr"))
                style=(tuple(sorted(child.attrib.items())), _canonical(props) if props is not None else None)
                texts=child.findall(q("w:t"))
                if len(texts)>1:
                    for extra in texts[1:]: child.remove(extra)
                if previous is not None and style==previous_style:
                    p.remove(child)
                else:
                    previous=child; previous_style=style
    return _canonical(root)

def _row_anchors(row):
    return tuple(x.get(q("w:name")) for x in row.iter(q("w:bookmarkStart"))
                 if x.get(q("w:name"), "").startswith("Db"))

def _row_shape(row):
    node = copy.deepcopy(row)
    for el in list(node.iter()):
        if el.tag in (q("w:bookmarkStart"), q("w:bookmarkEnd")):
            el.getparent().remove(el)
        elif el.tag == q("w:t"):
            el.text = ""
            el.attrib.pop("{http://www.w3.org/XML/1998/namespace}space", None)
    return _canonical(node)

def _nearest(node, tag):
    return next((p for p in node.iterancestors() if p.tag == tag), None)

def _simple_source_row(row, source_records, allow_column_spans=False):
    """Require represented cells without vertical merges or embedded controls."""
    if row is None:
        return False
    for cell in row.findall("{%s}tc" % HP):
        span=cell.find("{%s}cellSpan" % HP)
        col_span=span.get("colSpan", "1") if span is not None else ""
        if (span is None or span.get("rowSpan", "1") != "1" or not col_span.isdigit()
                or int(col_span)<1 or (not allow_column_spans and col_span!="1")):
            return False
        subs=cell.findall("{%s}subList" % HP)
        if len(subs)!=1:
            return False
        for p in subs[0]:
            if p.tag != "{%s}p" % HP or p not in source_records:
                return False
            if any(x.tag in ("{%s}tbl" % HP, "{%s}ctrl" % HP, "{%s}pic" % HP,
                             "{%s}secPr" % HP) for x in p.iter()):
                return False
    return True

def _simple_inserted_para(p):
    if p.tag != q("w:p"):
        return False
    allowed={q("w:p"),q("w:pPr"),q("w:r"),q("w:rPr"),q("w:t")}
    # Property subtrees are preserved from the sibling template; only blank or
    # default formatting on the newly supplied paragraph can be inferred.
    return all(x.tag in allowed for x in p.iter()) and all(len(x)==0 for x in p.iter(q("w:pPr"))) and all(len(x)==0 for x in p.iter(q("w:rPr")))

def _source_paragraph_for_block(block, lookup, table_map):
    if block.tag == q("w:p"):
        names=_row_anchors(block)
        return lookup.get(names[0]) if len(names)==1 else None
    if block.tag == q("w:tbl"):
        table=table_map.get(block)
        return _nearest(table,"{%s}p" % HP) if table is not None else None
    return None

def _plan_inserts_in_complex_table(bt, ct, st, br, cr, source_rows, by_name, source_by_name, source_records):
    """Match every original row in order; allow only adjacent, safe row clones."""
    if len(cr) <= len(br) or len(br) != len(source_rows) or len(source_rows) != int(st.get("rowCnt", "0")):
        return None
    ids=[_row_anchors(row) for row in br]
    nonempty=[x for x in ids if x]
    if len(nonempty)!=len(set(nonempty)):
        return None
    for idx, row in enumerate(br):
        if any(n not in source_by_name or _nearest(source_by_name[n], "{%s}tr" % HP) is not source_rows[idx]
               for n in _row_anchors(row)):
            return None
    parsed=[]; cursor=0
    for row in cr:
        aid=_row_anchors(row)
        if cursor < len(br) and ((aid and aid==ids[cursor] and _masked(row,set(aid))==_masked(br[cursor],set(aid)))
                                 or (not aid and not ids[cursor] and _canonical(row)==_canonical(br[cursor]))):
            parsed.append(("keep",cursor,row)); cursor+=1
        else:
            # A copied bookmark set is accepted only immediately after its
            # retained original. All other duplicate anchors remain errors.
            if aid and (not parsed or parsed[-1][0]!="keep" or aid!=ids[parsed[-1][1]]):
                return None
            parsed.append(("insert",None,row))
    if cursor!=len(br):
        return None
    local=[]; strip=[]
    for pos,(kind,_,row) in enumerate(parsed):
        if kind!="insert": continue
        before=next((i for k,i,_ in parsed[pos+1:] if k=="keep"),None)
        after=next((i for k,i,_ in reversed(parsed[:pos]) if k=="keep"),None)
        candidate=after if after is not None else before
        if candidate is None or _row_shape(row)!=_row_shape(br[candidate]) or not _simple_source_row(source_rows[candidate],source_records,allow_column_spans=True):
            return None
        def bookmarks(element):
            return [_canonical(x) for x in element.iter() if x.tag in (q("w:bookmarkStart"),q("w:bookmarkEnd"))]
        marks=bookmarks(row)
        if marks and marks!=bookmarks(br[candidate]):
            return None
        boundary=before if before is not None else len(source_rows)
        # Inserting inside a vertical merge would change the merged cell's
        # meaning; rows elsewhere in the table may safely contain merges.
        for ri, original in enumerate(source_rows):
            for cell in original.findall("{%s}tc" % HP):
                span=cell.find("{%s}cellSpan" % HP)
                if span is None or not span.get("rowSpan", "1").isdigit(): return None
                if ri < boundary < ri+int(span.get("rowSpan", "1")): return None
        bparas=list(br[candidate].iter(q("w:p"))); iparas=list(row.iter(q("w:p")))
        if len(bparas)!=len(iparas): return None
        values=[]
        for bp,ip in zip(bparas,iparas):
            names=_row_anchors(bp)
            if len(names)!=1 or names[0] not in source_by_name: return None
            source_p=source_by_name[names[0]]; value=_text(ip)
            if not _replace_source_text(copy.deepcopy(source_p),by_name[names[0]],value): return None
            values.append((source_p,value))
        local.append(("insert_row",st,source_rows[candidate],source_rows[before] if before is not None else None,values))
        if _row_anchors(row): strip.append(row)
    for row in strip:
        for node in list(row.iter()):
            if node.tag in (q("w:bookmarkStart"),q("w:bookmarkEnd")):
                node.getparent().remove(node)
    return local

def _structure_plan(baseline, current, records, source_roots):
    """Find operations that can be mapped unambiguously to source objects."""
    issues=[]; ops=[]; removed=set(); table_map={}
    by_name={r["name"]:r for r in records}
    source_by_name={}
    for rec in records:
        root=source_roots.get(rec["part"])
        if root is None:
            continue
        try: node=root.find(rec["path"])
        except (SyntaxError, ValueError): node=None
        if node is not None and node.tag == "{%s}p" % HP:
            source_by_name[rec["name"]]=node
    source_records={p:name for name,p in source_by_name.items()}
    base_tables=list(baseline.iter(q("w:tbl")))
    curr_tables=list(current.iter(q("w:tbl")))
    normalized=copy.deepcopy(current)
    norm_tables=list(normalized.iter(q("w:tbl")))
    if len(base_tables)!=len(curr_tables):
        issues.append({"reason":"UNREPRESENTED_TABLE_CHANGE"})
    else:
        for bt,ct,nt in zip(base_tables,curr_tables,norm_tables):
            br=bt.findall(q("w:tr")); cr=ct.findall(q("w:tr"))
            anchors=[name for row in br for name in _row_anchors(row)]
            sources={_nearest(source_by_name[name],"{%s}tbl" % HP) for name in anchors if name in source_by_name}
            if len(sources)!=1 or not anchors:
                if _masked(bt,set(by_name))!=_masked(ct,set(by_name)):
                    issues.append({"reason":"TABLE_ANCHOR_AMBIGUOUS"})
                continue
            st=next(iter(sources)); table_map[bt]=st
            if st is None or any(_nearest(x,"{%s}tbl" % HP) is not st for x in st.iter("{%s}tbl" % HP) if x is not st):
                if _masked(bt,set(by_name))!=_masked(ct,set(by_name)):
                    issues.append({"reason":"NESTED_TABLE_STRUCTURE_UNSUPPORTED"})
                continue
            row_sources=[]
            for row in br:
                srcs={_nearest(source_by_name[n],"{%s}tr" % HP) for n in _row_anchors(row) if n in source_by_name}
                row_sources.append(next(iter(srcs)) if len(srcs)==1 else None)
            source_rows=st.findall("{%s}tr" % HP)
            if len(cr)>len(br):
                bcopy=copy.deepcopy(bt); ccopy=copy.deepcopy(ct)
                for node in (bcopy,ccopy):
                    for row in node.findall(q("w:tr")): node.remove(row)
                local=(_plan_inserts_in_complex_table(bt,ct,st,br,cr,source_rows,by_name,source_by_name,source_records)
                       if _canonical(bcopy)==_canonical(ccopy) else None)
                if local is not None:
                    ops.extend(local)
                    nt.getparent().replace(nt,copy.deepcopy(bt))
                    continue
            if len(br)!=len(source_rows) or row_sources!=source_rows:
                if _masked(bt,set(by_name))!=_masked(ct,set(by_name)):
                    issues.append({"reason":"TABLE_ROW_ANCHOR_AMBIGUOUS"})
                continue
            # Table properties outside rows must match before any structural edit.
            bcopy=copy.deepcopy(bt); ccopy=copy.deepcopy(ct)
            for node in (bcopy,ccopy):
                for row in node.findall(q("w:tr")): node.remove(row)
            if _canonical(bcopy)!=_canonical(ccopy):
                issues.append({"reason":"TABLE_PROPERTIES_CHANGED"})
                continue
            ids=[_row_anchors(r) for r in br]
            if any(not x for x in ids) or len(set(ids))!=len(ids):
                issues.append({"reason":"TABLE_ROW_ANCHOR_AMBIGUOUS"})
                continue
            seen=set(); parsed=[]; valid=True
            for row in cr:
                aid=_row_anchors(row)
                if aid:
                    if aid not in ids or aid in seen:
                        valid=False; break
                    idx=ids.index(aid); seen.add(aid)
                    if _masked(row,set(aid))!=_masked(br[idx],set(aid)):
                        valid=False; break
                    parsed.append(("keep",idx,row))
                else:
                    parsed.append(("insert",None,row))
            retained=[idx for kind,idx,_ in parsed if kind=="keep"]
            if not valid or retained!=sorted(retained):
                issues.append({"reason":"TABLE_ROW_CHANGE_AMBIGUOUS"}); continue
            if not retained:
                issues.append({"reason":"DELETE_ALL_ROWS_UNSUPPORTED"}); continue
            deleted=[i for i in range(len(br)) if i not in retained]
            if deleted and any(k=="insert" for k,_,_ in parsed):
                # A bookmark-stripped existing row is indistinguishable from a
                # deletion followed by a new row at that position.
                issues.append({"reason":"ROW_REPLACEMENT_AMBIGUOUS"}); continue
            structural=deleted or any(k=="insert" for k,_,_ in parsed)
            if structural and (any(not _simple_source_row(r,source_records) for r in source_rows)
                               or len(source_rows)!=int(st.get("rowCnt", "0"))):
                issues.append({"reason":"MERGED_OR_COMPLEX_ROW_UNSUPPORTED"}); continue
            local=[]
            for i in deleted:
                local.append(("delete_row",st,source_rows[i]))
                removed.update(ids[i])
            for pos,(kind,_,row) in enumerate(parsed):
                if kind!="insert": continue
                before=next((i for k,i,_ in parsed[pos+1:] if k=="keep"),None)
                after=next((i for k,i,_ in reversed(parsed[:pos]) if k=="keep"),None)
                candidate=after if after is not None else before
                if candidate is None or _row_shape(row)!=_row_shape(br[candidate]):
                    valid=False; break
                bparas=list(br[candidate].iter(q("w:p"))); iparas=list(row.iter(q("w:p")))
                if len(bparas)!=len(iparas): valid=False; break
                values=[]
                for bp,ip in zip(bparas,iparas):
                    names=_row_anchors(bp)
                    if len(names)!=1 or names[0] not in source_by_name:
                        valid=False; break
                    source_p=source_by_name[names[0]]; value=_text(ip)
                    if not _replace_source_text(copy.deepcopy(source_p),by_name[names[0]],value):
                        valid=False; break
                    values.append((source_p,value))
                if not valid: break
                local.append(("insert_row",st,source_rows[candidate],source_rows[before] if before is not None else None,values))
            if not valid:
                issues.append({"reason":"INSERTED_ROW_NOT_A_SAFE_CLONE"}); continue
            ops.extend(local)
            # Matched rows were compared above; normalize the whole table so
            # unrelated differences outside it can still be detected.
            nt.getparent().replace(nt,copy.deepcopy(bt))
    # Direct-body paragraph additions are mapped between surrounding source blocks.
    bbody=baseline.find(q("w:body")); cbody=current.find(q("w:body")); nbody=normalized.find(q("w:body"))
    if bbody is not None and cbody is not None and nbody is not None:
        bblocks=list(bbody); cblocks=list(cbody)
        def key(block, tables):
            if block.tag==q("w:p"):
                names=_row_anchors(block)
                return ("p",names) if names else ("raw",_canonical(block))
            if block.tag==q("w:tbl"):
                return ("tbl",tables.index(block))
            return ("other",block.tag)
        if len(base_tables)==len(curr_tables):
            bk=[key(x,base_tables) for x in bblocks]; ck=[key(x,curr_tables) for x in cblocks]
            matcher=SequenceMatcher(a=bk,b=ck,autojunk=False)
            insertions=[]
            for tag,i1,i2,j1,j2 in matcher.get_opcodes():
                if tag=="equal": continue
                if tag!="insert":
                    issues.append({"reason":"UNREPRESENTED_BODY_CHANGE"}); continue
                inserted=cblocks[j1:j2]
                if not all(_simple_inserted_para(p) for p in inserted):
                    issues.append({"reason":"UNREPRESENTED_PARAGRAPH_INSERT"}); continue
                left=_source_paragraph_for_block(bblocks[i1-1],source_by_name,table_map) if i1 else None
                right=_source_paragraph_for_block(bblocks[i1],source_by_name,table_map) if i1<len(bblocks) else None
                parent=left.getparent() if left is not None else (right.getparent() if right is not None else None)
                if parent is None or (right is not None and right.getparent() is not parent) or (left is not None and left.getparent() is not parent):
                    issues.append({"reason":"PARAGRAPH_INSERT_LOCATION_AMBIGUOUS"}); continue
                template=right if right in source_records else left if left in source_records else None
                if template is None or any(x.tag in ("{%s}tbl"%HP,"{%s}ctrl"%HP,"{%s}secPr"%HP) for x in template.iter()):
                    issues.append({"reason":"PARAGRAPH_INSERT_TEMPLATE_UNSAFE"}); continue
                if any(not _replace_source_text(copy.deepcopy(template),by_name[source_records[template]],_text(paragraph)) for paragraph in inserted):
                    issues.append({"reason":"PARAGRAPH_INSERT_STYLE_BOUNDARY_AMBIGUOUS"}); continue
                for paragraph in inserted:
                    ops.append(("insert_para",parent,right,template,_text(paragraph)))
                    insertions.append(cblocks.index(paragraph))
            for index in reversed(insertions):
                nbody.remove(nbody[index])
    return ops,removed,issues,normalized,source_by_name

def _replace_source_text(paragraph, rec, value):
    texts=list(paragraph.iter("{%s}t" % HP))
    if rec.get('kind')=='inline_spaces':
        slots=rec['slots']; original=rec['text']; protected=rec['protected_positions']
        if any(i<0 or i>=len(original) or original[i]!=' ' for i in protected): return False
        for slot in slots:
            idx=slot['text_index']; child=slot['child_index']
            if not 0<=idx<len(texts): return False
            node=texts[idx] if child is None else texts[idx][child]
            actual=node.text if child is None else node.tail
            if (actual or '')!=slot['text']: return False
        replacement=['' for _ in slots]
        for tag,i1,i2,j1,j2 in SequenceMatcher(a=original,b=value,autojunk=False).get_opcodes():
            if tag=='equal':
                for i,slot in enumerate(slots):
                    lo=max(i1,slot['start']); hi=min(i2,slot['end'])
                    if lo<hi: replacement[i]+=original[lo:hi]
            else:
                if any(i1<=pos<i2 for pos in protected): return False
                if tag in ('replace','insert'):
                    owner=next((i for i,s in enumerate(slots) if s['start']<=i1<s['end']),None)
                    if owner is None: owner=next((i for i,s in enumerate(slots) if s['start']==i1),None)
                    if owner is None: owner=next((i for i in range(len(slots)-1,-1,-1) if slots[i]['end']==i1),None)
                    if owner is None: return False
                    replacement[owner]+=value[j1:j2]
        # Reconstruct before mutation to ensure controls remain in position.
        projection=[]
        for i,slot in enumerate(slots):
            if slot['child_index'] is not None: projection.append(' ')
            projection.append(replacement[i])
        if ''.join(projection)!=value: return False
        for slot,new in zip(slots,replacement):
            node=texts[slot['text_index']]
            if slot['child_index'] is None: node.text=new
            else: node[slot['child_index']].tail=new
        return True
    if rec.get("kind")=="empty":
        runs=paragraph.findall("{%s}run" % HP)
        if (rec["text"] or texts or any(len(run) for run in runs) or
                any(child.tag not in ("{%s}run" % HP,"{%s}linesegarray" % HP) for child in paragraph)):
            return False
        if not runs:
            if not isinstance(rec.get('empty_char'),str): return False
            run=ET.Element("{%s}run" % HP, charPrIDRef=rec['empty_char'])
            paragraph.insert(0,run); runs=[run]
        ET.SubElement(runs[0],"{%s}t" % HP).text=value
        return True
    if rec.get("kind")=="checkbox":
        checks=list(paragraph.iter("{%s}checkBtn" % HP))
        positions=rec["check_positions"]; original=rec["text"]
        if len(checks)!=len(positions) or len(value)!=len(original): return False
        positions_set=set(positions)
        if any(a!=b for i,(a,b) in enumerate(zip(original,value)) if i not in positions_set): return False
        for node,pos in zip(checks,positions):
            if button_label(node)[:1]!=original[pos] or value[pos] not in ("\u2610","\u25a1","\u2611","\u2612"): return False
        for node,pos in zip(checks,positions):
            node.set("value","CHECKED" if value[pos] in ("\u2611","\u2612") else "UNCHECKED")
        return True
    segments=rec.get("segments")
    if segments is None:
        ti=rec.get("text_index",0)
        segments=[{"text_index":ti,"text":rec["text"],"start":0,"end":len(rec["text"])}]
    if not segments:
        return False
    original=rec["text"]
    offset=0
    for segment in segments:
        idx=segment.get("text_index")
        if (not isinstance(idx,int) or not 0<=idx<len(texts) or len(texts[idx]) or
                segment.get("start")!=offset or segment.get("text")!=(texts[idx].text or "") or
                segment.get("end")!=offset+len(segment["text"])):
            return False
        offset=segment["end"]
    if offset!=len(original) or original!="".join(s["text"] for s in segments):
        return False
    active=[i for i,s in enumerate(segments) if s["end"]>s["start"]]
    if len(active)<=1:
        replacement=[s["text"] for s in segments]
        replacement[active[0] if active else 0]=value
    else:
        # Keep unchanged characters in their source runs. Place each changed
        # span in the first affected run (or the run to the right of an
        # insertion boundary), preserving the other runs and their styles.
        replacement=['' for _ in segments]
        for tag,i1,i2,j1,j2 in SequenceMatcher(a=original,b=value,autojunk=False).get_opcodes():
            if tag=="equal":
                for i,seg in enumerate(segments):
                    lo=max(i1,seg["start"]); hi=min(i2,seg["end"])
                    if lo<hi: replacement[i]+=original[lo:hi]
            elif tag in ("insert","replace"):
                owner=next((i for i in active if segments[i]["end"]>i1),active[-1])
                replacement[owner]+=value[j1:j2]
        if "".join(replacement)!=value: return False
    for segment,text in zip(segments,replacement):
        texts[segment["text_index"]].text=text
    return True

def _clone_relative(source_root, cloned_root, target):
    indices=[]; node=target
    while node is not source_root:
        parent=node.getparent()
        if parent is None: raise ValueError("Source target is outside cloned row")
        indices.append(parent.index(node)); node=parent
    for i in reversed(indices): cloned_root=cloned_root[i]
    return cloned_root

def _fresh_paragraph_ids(root, next_id):
    for p in root.iter("{%s}p" % HP):
        p.set("id",str(next_id[0])); next_id[0]+=1


def _result(code, message, out, unapplied=None):
    return {"ok":False,"mode":"B","published":False,"output_path":str(out),"error_code":code,
            "error":message,"unapplied":unapplied or []}

def roundtrip(edited_docx, template_hwpx, output_path, *, verify=True, allow_partial=False, overwrite=False):
    """Apply proven text edits only; refuse unrepresented structural changes."""
    src, template, out = Path(edited_docx).resolve(strict=True), Path(template_hwpx).resolve(strict=True), Path(output_path).resolve()
    with template.open("rb") as f:
        magic=f.read(8)
    if template.suffix.lower()==".hwp" or magic==bytes.fromhex("D0CF11E0A1B11AE1"):
        return _result("TEMPLATE_IS_HWP5","Save the template as HWPX in Hancom, or use docx-to-hwpx.",out)
    if out in (src,template):
        return _result("DESTINATION_COLLISION","Output must differ from both inputs.",out)
    if out.exists() and not overwrite:
        return _result("OUTPUT_EXISTS","Output already exists.",out)
    budget=ConversionBudget(BudgetLimits())
    with ZipFile(src) as z:
        budget.zip_directory(z)
        budget.xml_parts(z)
        entries=z.namelist()
        if len(set(entries)) != len(entries):
            return _result('ANCHORS_LOST','Duplicate DOCX ZIP entries are not allowed.',out)
        manifest_items = [n for n in (ITEM,) if n in entries]
        if len(manifest_items) != 1:
            return _result("ANCHORS_LOST","Roundtrip manifest is missing or ambiguous.",out)
        item = manifest_items[0]
        namespace = MANIFEST
        try:
            def no_duplicates(pairs):
                result={}
                for key,value in pairs:
                    if key in result:
                        raise ValueError('Duplicate manifest key: '+key)
                    result[key]=value
                return result
            if z.getinfo(item).file_size > 64 * 1024 * 1024:
                raise ValueError('Manifest exceeds the 64 MiB limit')
            manifest_root=_parse(z.read(item))
            if manifest_root.tag != '{%s}roundtrip' % namespace or len(manifest_root) or manifest_root.attrib:
                raise ValueError('Invalid roundtrip manifest XML')
            manifest=json.loads(base64.b64decode((manifest_root.text or ''),validate=True),object_pairs_hook=no_duplicates)
            if not isinstance(manifest,dict) or set(manifest)!={'version','template_sha256','anchors','baseline','protected'} or type(manifest['version']) is not int or manifest['version']!=1:
                raise ValueError('Invalid roundtrip manifest keys or version')
            if template.stat().st_size > 512 * 1024 * 1024:
                raise ValueError('Template exceeds the 512 MiB compressed size limit')
            raw_template=template.read_bytes()
            if _hash(raw_template)!=manifest['template_sha256']:
                return _result('TEMPLATE_MISMATCH','Template does not match the prepared DOCX.',out)
            compressed=base64.b64decode(manifest['baseline'],validate=True)
            if len(compressed)>32*1024*1024:
                raise ValueError('Compressed baseline exceeds the 32 MiB limit')
            decoder=zlib.decompressobj()
            baseline_data=decoder.decompress(compressed,64*1024*1024+1)
            if len(baseline_data)>64*1024*1024 or not decoder.eof or decoder.unused_data or decoder.unconsumed_tail:
                raise ValueError('Invalid or oversized compressed baseline')
            # Rebuild the prepare projection from the immutable source bytes.
            # This binds baseline, every selector, segment and protected-part
            # hash to the template rather than trusting editable DOCX metadata.
            if __package__:
                from .converter_hwpx import Engine
                from .hwpx_xml import Source
                from .resource_guard import guarded_conversion
            else:
                from converter_hwpx import Engine
                from hwpx_xml import Source
                from resource_guard import guarded_conversion
            @guarded_conversion
            def regenerate(legacy=False, source_fonts=True, old_projection=False):
                with ZipFile(io.BytesIO(raw_template)) as original:
                    budget.zip_directory(original)
                    budget.xml_parts(original)
                    names=original.namelist()
                    if len(set(names)) != len(names):
                        raise ValueError('Duplicate template ZIP entries are not allowed')
                    engine=Engine(Source(original),True,True)
                    engine.convert()
                    if source_fonts:
                        if __package__:
                            from .source_fonts import add_to_package
                        else:
                            from source_fonts import add_to_package
                        add_to_package(engine)
                    embed_anchors(engine,_hash(raw_template),legacy=legacy,old_projection=old_projection)
                    root=_parse(_part_bytes(engine.pkg,item))
                    return json.loads(base64.b64decode(root.text or '',validate=True),object_pairs_hook=no_duplicates)
            expected=regenerate()
            canonical=lambda value: json.dumps(value,sort_keys=True,ensure_ascii=False,separators=(',',':'))
            if canonical(manifest)!=canonical(expected) and not any(canonical(manifest)==canonical(regenerate(legacy=legacy, source_fonts=fonts, old_projection=old)) for legacy, fonts, old in ((True, True, False), (False, False, False), (True, False, False), (False, True, True), (False, False, True))):
                raise ValueError('Manifest differs from the independently regenerated template projection')
            current=_parse(z.read(MAIN))
            baseline=_parse(baseline_data)
        except (ValueError, TypeError, KeyError, OSError, EOFError, zlib.error, ET.XMLSyntaxError) as exc:
            return _result('ANCHORS_LOST','Invalid or untrusted roundtrip manifest: '+str(exc),out)
        if any(x.tag in (q("w:ins"),q("w:del"),q("w:moveFrom"),q("w:moveTo")) for x in current.iter()):
            return _result("TRACKED_CHANGES_PRESENT","Accept or reject tracked changes before applying.",out)
        issues=[]
        protected=manifest.get("protected",{})
        names=set(z.namelist())
        for name,expected in protected.items():
            try:
                actual=protected_part_digest(name,z.read(name),names) if name in names else None
            except (ValueError, TypeError, ET.XMLSyntaxError) as exc:
                return _result('ANCHORS_LOST','Invalid protected OPC declaration: '+str(exc),out)
            if actual!=expected:
                issues.append({"reason":"UNREPRESENTED_PART_CHANGE","part":name})
        extra=names-set(protected)-{MAIN,item}
        issues.extend({"reason":"UNREPRESENTED_PART_ADDED","part":name} for name in sorted(extra))
        before=_bookmarks(baseline)
        records=manifest.get("anchors",[])
        known={r["name"] for r in records}
        if len(known)!=len(records):
            return _result("ANCHORS_LOST","Duplicate manifest anchors.",out)
        for name in set(_bookmarks(current))-known:
            issues.append({"reason":"UNKNOWN_ANCHOR","anchor":name})
        with ZipFile(io.BytesIO(raw_template)) as source:
            budget.zip_directory(source)
            budget.xml_parts(source)
            if __package__:
                from .hwpx_xml import Source
            else:
                from hwpx_xml import Source
            valid_parts=set(Source(source).sections)
            roots={}
            for rec in records:
                name,part,path=rec.get("name"),rec.get("part"),rec.get("path")
                expected="Db"+base64.b32encode(hashlib.sha256((str(part)+"|"+str(path)).encode()).digest()[:12]).decode().rstrip("=")
                if part not in valid_parts or name!=expected or not isinstance(path,str):
                    return _result("ANCHORS_LOST","Invalid source anchor mapping.",out)
                if part not in roots: roots[part]=_parse(source.read(part))
            ops,removed,struct_issues,normalized,source_by_name=_structure_plan(baseline,current,records,roots)
            issues.extend(struct_issues)
            bm=_bookmarks(current)
            normalized_bm=_bookmarks(normalized)
            updates=[]
            for rec in records:
                name=rec["name"]
                original=before.get(name,[]); edited=bm.get(name,[])
                if name in removed:
                    continue
                if len(edited)!=1 or len(original)!=1:
                    issue={"reason":"ANCHOR_MISSING_OR_AMBIGUOUS","anchor":name,
                           "source_part":rec["part"],"source_path":rec["path"],
                           "guidance":"Edit the existing runs in the prepared DOCX to preserve bookmarks, or use docx-to-hwpx (Mode A) to create a new HWPX from the edited document."}
                    if len(original)==1:
                        issue["baseline_docx_paragraph_path"]=baseline.getroottree().getelementpath(original[0])
                        cell=_nearest(original[0],q("w:tc"))
                        if cell is not None:
                            issue["baseline_docx_cell_path"]=baseline.getroottree().getelementpath(cell)
                    if edited:
                        issue["current_docx_paragraph_paths"]=[current.getroottree().getelementpath(p) for p in edited]
                    issues.append(issue)
                    continue
                old,new=_text(original[0]),_text(edited[0])
                if old==new: continue
                # Location in the structurally normalized document must remain
                # the original location, even when partial changes are allowed.
                norm=normalized_bm.get(name,[])
                basepath=baseline.getroottree().getelementpath(original[0])
                normpath=normalized.getroottree().getelementpath(norm[0]) if len(norm)==1 else None
                if normpath!=basepath or _masked(original[0],{name})!=_masked(edited[0],{name}):
                    issues.append({"reason":"EDIT_ANCHOR_CONTEXT_CHANGED","anchor":name})
                    continue
                updates.append((rec,new))
            if _masked(normalized,known)!=_masked(baseline,known):
                issues.append({"reason":"UNREPRESENTED_DOCUMENT_CHANGE"})
            if issues and not allow_partial:
                return _result("PARTIAL_APPLY_BLOCKED","Document contains edits that cannot be applied safely.",out,issues)
            # A failed table or body mapping must not leave partial structural
            # operations whose target context was not verified.
            if struct_issues:
                ops=[]
            changed=set(); updated_parts=set(); applied=0; layout_cache_unverified=False
            all_ids=[]
            for root in roots.values():
                for p in root.iter("{%s}p" % HP):
                    try: all_ids.append(int(p.get("id", "0")))
                    except ValueError: pass
            next_id=[max(all_ids,default=0)+1]
            by_element={source_by_name[r["name"]]:r for r in records if r["name"] in source_by_name}
            inserted_rows=deleted_rows=inserted_paras=0
            row_heights={}
            for op in ops:
                if op[0] in ("insert_row","delete_row"):
                    table=op[1]
                    if table not in row_heights:
                        row_heights[table]=sum(max((int(sz.get("height","0")) for sz in row.iter("{%s}cellSz" % HP)),default=0)
                                               for row in table.findall("{%s}tr" % HP))
            for op in ops:
                kind=op[0]
                if kind=="delete_row":
                    _,table,row=op
                    table.remove(row); deleted_rows+=1
                elif kind=="insert_row":
                    _,table,base_row,before_row,values=op
                    clone=copy.deepcopy(base_row)
                    for original_p,value in values:
                        cp=_clone_relative(base_row,clone,original_p)
                        if not _replace_source_text(cp,by_element[original_p],value):
                            raise ValueError("Inserted row source anchor mismatch")
                        if cp.find("{%s}linesegarray" % HP) is not None:
                            layout_cache_unverified=True
                    _fresh_paragraph_ids(clone,next_id)
                    table.insert(table.index(before_row) if before_row is not None else len(table),clone)
                    inserted_rows+=1
                elif kind=="insert_para":
                    _,parent,right,base_p,value=op
                    clone=copy.deepcopy(base_p)
                    if not _replace_source_text(clone,by_element[base_p],value):
                        raise ValueError("Inserted paragraph source anchor mismatch")
                    for lines in clone.findall("{%s}linesegarray" % HP): clone.remove(lines)
                    _fresh_paragraph_ids(clone,next_id)
                    parent.insert(parent.index(right) if right is not None else len(parent),clone)
                    inserted_paras+=1
            for op in ops:
                if op[0] in ("insert_row","delete_row"):
                    table=op[1]; rows=table.findall("{%s}tr" % HP)
                    table.set("rowCnt",str(len(rows)))
                    for row_index,row in enumerate(rows):
                        for cell in row.findall("{%s}tc" % HP):
                            addr=cell.find("{%s}cellAddr" % HP)
                            if addr is not None: addr.set("rowAddr",str(row_index))
            for table,previous_height in row_heights.items():
                size=table.find("{%s}sz" % HP)
                if size is not None and size.get("height", "").isdigit():
                    height=sum(max((int(sz.get("height","0")) for sz in row.iter("{%s}cellSz" % HP)),default=0)
                               for row in table.findall("{%s}tr" % HP))
                    size.set("height",str(max(0,int(size.get("height"))+height-previous_height)))
            for rec,value in updates:
                paragraph=source_by_name.get(rec["name"])
                if paragraph is None or not _replace_source_text(paragraph,rec,value):
                    issues.append({"reason":"TEXT_STYLE_BOUNDARY_AMBIGUOUS_OR_SOURCE_MISMATCH","anchor":rec["name"]})
                    continue
                if paragraph.find("{%s}linesegarray" % HP) is not None:
                    layout_cache_unverified=True
                applied+=1
                updated_parts.add(rec["part"])
            if issues and not allow_partial:
                return _result("PARTIAL_APPLY_BLOCKED","Source anchor could not be applied.",out,issues)
            if ops or applied:
                for part,root in roots.items():
                    # Only serialize roots actually changed by an operation.
                    if any((op[1] is root or root in op[1].iterancestors()) for op in ops) or part in updated_parts:
                        changed.add(part)
                buf=io.BytesIO()
                with ZipFile(buf,"w") as dest:
                    for info in source.infolist():
                        data0=(ET.tostring(roots[info.filename],encoding="UTF-8",xml_declaration=True)
                               if info.filename in changed else source.read(info.filename))
                        dest.writestr(info,data0)
                data=buf.getvalue()
            else:
                data=raw_template

    verification={}
    def gate(path):
        nonlocal verification
        verification=verify_hwpx(path)
        return verification
    try:
        out.parent.mkdir(parents=True,exist_ok=True)
        publish_hwpx(data,out,verify=gate,overwrite=overwrite)
    except Exception as exc:
        return {**_result("VERIFY_FAILED",str(exc),out,issues),"verification":verification}
    return {"ok":True,"mode":"B","fidelity":"template_patched","published":True,"output_path":str(out),
            "template_sha256":manifest["template_sha256"],"changes":{"patched":applied,"rows_inserted":inserted_rows,"rows_deleted":deleted_rows,"paragraphs_inserted":inserted_paras,"unapplied_structural":len(issues)},
            "unapplied":issues,"verification":verification,
            "warnings":[{"code":"LAYOUT_CACHE_UNVERIFIED","message":"Edited paragraphs retain source layout caches; rendering has not been verified."}] if layout_cache_unverified else []}
