"""Conservative, anchored HWPX template editing. Unsupported changes are reported."""
from __future__ import annotations
import base64
import copy
from difflib import SequenceMatcher
import hashlib
import io
import json
import re
import zlib
from collections import ChainMap, Counter
from collections.abc import Mapping
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as ET

if __package__:
    from .hwpx_xml import MAIN, q, button_label, button_char_key
    from . import row_height_bindings
    from .hwpx_rt_tables import inserted_run_context, inherited_form_height, compacted_form_row, can_clone_row_paragraph, removable_row_control, prepare_inserted_cell_paragraph, _write_plain
    from .pua_map import hwpx_pua_font, translate_pua
    from .filesystem import same_path
    from .hwpx_package import publish_hwpx
    from .hwpx_native_sum import NativeSumError, finish_native_sums
    from .verify_hwpx import verify_hwpx
    from .resource_guard import BudgetLimits, ConversionBudget
    from .roundtrip_opc import custom_roots, compare, normalize, document_view, select_alternates, normalize_fields, has_tracked_changes, row_height_warnings
else:
    from hwpx_xml import MAIN, q, button_label, button_char_key
    import row_height_bindings
    from hwpx_rt_tables import inserted_run_context, inherited_form_height, compacted_form_row, can_clone_row_paragraph, removable_row_control, prepare_inserted_cell_paragraph, _write_plain
    from pua_map import hwpx_pua_font, translate_pua
    from filesystem import same_path
    from hwpx_package import publish_hwpx
    from hwpx_native_sum import NativeSumError, finish_native_sums
    from verify_hwpx import verify_hwpx
    from resource_guard import BudgetLimits, ConversionBudget
    from roundtrip_opc import custom_roots, compare, normalize, document_view, select_alternates, normalize_fields, has_tracked_changes, row_height_warnings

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
            return ("processing-instruction",el.target,el.text or "") if isinstance(el,ET._ProcessingInstruction) else ("comment",el.text or "")
        value=el.text or ""
        if el.tag!=q("w:t") and not value.strip(): value=""
        children=[]
        for child in el:
            tail=child.tail or ""
            children.append((project(child),tail if tail.strip() else ""))
        return (el.tag,tuple(sorted(el.attrib.items())),value,tuple(children))
    return repr(project(node)).encode("utf-8")

def _projection_canonical(root):
    """Canonicalize expanded names and namespace-sensitive QName values."""
    root=copy.deepcopy(root)
    mc='http://schemas.openxmlformats.org/markup-compatibility/2006'
    xsi='http://www.w3.org/2001/XMLSchema-instance'
    prefix_lists={'Ignorable','MustUnderstand'}
    qname_lists={'ProcessContent','PreserveElements','PreserveAttributes'}
    for el in root.iter():
        if not isinstance(el.tag,str): continue
        for key,value in list(el.attrib.items()):
            namespace,local=(key[1:].split('}',1) if key.startswith('{') else ('',key))
            prefixes=(namespace==mc and local in prefix_lists) or (el.tag=='{%s}Choice' % mc and key=='Requires')
            qnames=(namespace==mc and local in qname_lists) or (namespace==xsi and local=='type')
            if not (prefixes or qnames): continue
            values=[]
            for token in value.split():
                if prefixes:
                    uri=el.nsmap.get(token)
                    if uri is None: raise ValueError('Unbound namespace prefix in compatibility attribute')
                    values.append('{%s}' % uri)
                else:
                    prefix,sep,name=token.partition(':')
                    if sep:
                        uri=el.nsmap.get(prefix)
                        if uri is None or not name: raise ValueError('Unbound QName value')
                    else:
                        name=prefix;uri=el.nsmap.get(None,'')
                    values.append('{%s}%s' % (uri,name))
            el.set(key,' '.join(values))
    def project(node):
        if not isinstance(node.tag,str):
            return ('processing-instruction',node.target,node.text or '',node.tail or '') if isinstance(node,ET._ProcessingInstruction) else ('comment',node.text or '',node.tail or '')
        return (node.tag,tuple(sorted(node.attrib.items())),node.text or '',node.tail or '',
                tuple(project(child) for child in node))
    return repr(project(root)).encode('utf-8')

def _part_bytes(pkg, name):
    return (ET.tostring(pkg.trees[name],encoding="UTF-8",xml_declaration=True,standalone=True)
            if name in pkg.trees else pkg.parts[name])

class _ZipParts(Mapping):
    """Read one archive member at a time, rather than inflating the archive."""
    def __init__(self, archive, names):
        self.archive = archive
        self.names = {n for n in names if not n.endswith('/')}
    def __len__(self): return len(self.names)
    def __iter__(self): return iter(self.names)
    def __getitem__(self, name):
        if name not in self.names: raise KeyError(name)
        if (name.lower().endswith(('.xml','.rels')) and
                self.archive.getinfo(name).file_size > 64 * 1024 * 1024):
            raise ValueError('XML part exceeds the 64 MiB limit')
        return self.archive.read(name)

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

def _empty_story_prefix(p):
    """Count only the writer's empty header/footer placeholders before direct text."""
    hp = "{%s}" % HP
    parent = p.getparent()
    if (parent is None or parent.tag != "{http://www.hancom.co.kr/hwpml/2011/section}sec"
            or parent.find(hp+"p") is not p or len(p) < 2 or any(r.tag != hp+"run" for r in p)):
        return 0
    head = p[0]
    if (len(head) < 3 or head[0].tag != hp+"secPr"
            or any(c.tag != hp+"ctrl" or len(c) != 1 for c in head[1:])
            or head[1][0].tag != hp+"colPr"):
        return 0
    # Do not qualify a story by its displayed text: even an empty drawing,
    # field, nested paragraph or tab must keep the paragraph protected.
    for ctrl in head[2:]:
        node = ctrl[0]
        if node.tag not in (hp+"header", hp+"footer"):
            return 0
        for tag in ("subList", "p", "run", "t"):
            if len(node) != 1 or node[0].tag != hp+tag:
                return 0
            node = node[0]
        if len(node) or node.text or node.attrib:
            return 0
    count = len(head) - 2
    if sum(1 for _ in head.iter(hp+"t")) != count:
        return 0
    if any(t.tag != hp+"t" or len(t) for r in p[1:] for t in r):
        return 0
    return count if any(t.text for r in p[1:] for t in r) else 0


def embed_anchors(engine, template_hash, *, legacy=False, old_projection=False, empty_stories=True, legacy_labels=False):
    """Attach mappings to unambiguous direct text runs of source paragraphs."""
    pkg = engine.pkg
    item = ITEM
    namespace = MANIFEST
    if ITEM in pkg.parts or ITEM in pkg.trees:
        raise ValueError("Roundtrip manifest part already exists")
    def checkbox_text(text, key):
        # This record can only change the marks. Measure their positions in
        # Word's displayed string, keeping the original caption and runs intact.
        if legacy_labels:
            return text
        char = engine.styles.maps["charPr"].get(key)
        return translate_pua(text, hwpx_pua_font(char, engine.styles.faces))

    records = []
    seen = set()
    for part, path, source, target in engine.anchor_candidates:
        if target.getparent() is None or not any(ancestor is engine.body for ancestor in target.iterancestors()) or target in seen or source.find(".//{%s}tbl" % HP) is not None:
            continue
        texts = list(source.iter("{%s}t" % HP))
        checks = list(source.iter("{%s}checkBtn" % HP))
        segments=[]
        text_offset = 0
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
                key=run.get("charPrIDRef")
                for node in run:
                    if node.tag == "{%s}t" % HP and not len(node):
                        pieces.append(checkbox_text(node.text or "", key))
                    elif node.tag == "{%s}checkBtn" % HP:
                        label=button_label(node)
                        if not label or node.get("value", "UNCHECKED").upper() not in ("UNCHECKED", "CHECKED", "0", "1", "FALSE", "TRUE"):
                            pieces=[]; break
                        positions.append(sum(map(len,pieces)))
                        pieces.append(checkbox_text(label, button_char_key(node, key)))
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
            # Keep absolute indices into paragraph.iter(hp:t) for fill-back.
            if any(t.getparent().tag != "{%s}run" % HP or t.getparent().getparent() is not source for t in texts):
                text_offset = _empty_story_prefix(source) if empty_stories and not old_projection else 0
                if not text_offset:
                    continue
                texts = texts[text_offset:]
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
            for index, text in enumerate(texts, text_offset):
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
        record={"name":token,"part":part,"path":path,"text":source_text,"text_index":text_offset,"segments":segments}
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

def _recover_unchanged_hyperlink_fields(baseline,current,expected_parts):
    """Recover a lost bookmark on an unchanged, uniquely proven Word field.

    This only modifies the private comparison copy; it never edits the DOCX.
    No edited paragraph can qualify. Link targets and location must agree.
    """
    relname='word/_rels/document.xml.rels'
    if relname not in expected_parts: return current, set(), set()
    relroot=_parse(expected_parts[relname]); by_id={x.get('Id'):x for x in relroot}
    old=_bookmarks(baseline); seen=_bookmarks(current)
    recovered=set(); hyperlinks=set()
    for name in old.keys()-seen.keys():
        if len(old[name])!=1: continue
        bp=old[name][0]; path=baseline.getroottree().getelementpath(bp)
        try: cp=current.find(path)
        except (SyntaxError,ValueError): continue
        if cp is None or cp.tag!=q('w:p'): continue
        oldmarks=[x for x in bp if x.tag==q('w:bookmarkStart') and x.get(q('w:name'))==name]
        links=bp.findall(q('w:hyperlink'))
        if len(oldmarks)!=1 or len(links)!=1 or _text(bp)!=_text(cp) or not _text(bp): continue
        if any(c.tag not in (q('w:pPr'),q('w:bookmarkStart'),q('w:bookmarkEnd'),q('w:hyperlink')) for c in bp): continue
        link=links[0]; relid=link.get(q('r:id')); rel=by_id.get(relid)
        if rel is None or rel.get('Type')!='http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink' or rel.get('TargetMode')!='External': continue
        if sum(1 for n in baseline.iter() if n.get(q('r:id'))==relid)!=1: continue
        target=rel.get('Target')
        if sum(1 for p in current.iter(q('w:p')) if _text(p)==_text(cp))!=1: continue
        folded=normalize_fields(normalize(cp)); fields=folded.findall(q('w:fldSimple'))
        if len(fields)!=1 or any(c.tag not in (q('w:pPr'),q('w:fldSimple'),q('w:bookmarkEnd')) for c in folded): continue
        match=re.fullmatch(r'HYPERLINK\s+"([^"\r\n]+)"(?:\s+\\h)?',fields[0].get(q('w:instr'),''),re.I)
        if match is None or match.group(1)!=target or _text(fields[0])!=_text(bp): continue
        ends=folded.findall(q('w:bookmarkEnd'))
        if len(ends)!=1: continue
        eid=ends[0].get(q('w:id'))
        starts=[m for m in current.iter(q('w:bookmarkStart')) if m.get(q('w:id'))==eid]
        if not eid or sum(1 for m in current.iter(q('w:bookmarkEnd')) if m.get(q('w:id'))==eid)!=1: continue
        if starts:
            # Word can put the start immediately before the containing cell.
            # Do not accept a bookmark in another cell, row, or location.
            cell=_nearest(cp,q('w:tc'))
            if (len(starts)!=1 or starts[0].get(q('w:name'))!=name or cell is None or
                    starts[0].getparent() is not cell.getparent() or starts[0].getnext() is not cell): continue
        if sum(1 for m in current.iter(q('w:bookmarkStart')) if m.get(q('w:name'))==name)!=(1 if starts else 0): continue
        # Rebuild only this comparison paragraph using the actual field result.
        rebuilt=ET.Element(q('w:p'))
        prop=folded.find(q('w:pPr'))
        if prop is not None: rebuilt.append(copy.deepcopy(prop))
        rebuilt.append(copy.deepcopy(oldmarks[0]))
        result=ET.SubElement(rebuilt,q('w:hyperlink'),{q('r:id'):relid})
        for c in fields[0]: result.append(copy.deepcopy(c))
        original_end=next((e for e in bp if e.tag==q('w:bookmarkEnd') and e.get(q('w:id'))==oldmarks[0].get(q('w:id'))),None)
        if original_end is None: continue
        rebuilt.append(copy.deepcopy(original_end))
        if starts: starts[0].getparent().remove(starts[0])
        cp.getparent().replace(cp,rebuilt)
        recovered.add(name); hyperlinks.add((rel.get('Type'),target,'External'))
    return current,recovered,hyperlinks

def _masked(root, names, *, picture_defaults=False):
    root = copy.deepcopy(root)
    if picture_defaults:
        # Mirror document_view's zero defaults only for the formatting check.
        # Structure, manifest and anchor comparisons keep their own inputs.
        for frame in root.iter(q("wp:inline"), q("wp:anchor")):
            if frame.getparent() is None or frame.getparent().tag != q("w:drawing"):
                continue
            pic = frame.find("/".join(map(q, ("a:graphic", "a:graphicData", "pic:pic"))))
            if pic is None:
                continue
            for parent, tag, keys in (("pic:spPr", "a:xfrm", ("flipH", "flipV")),
                                      ("pic:blipFill", "a:srcRect", ("l", "t", "r", "b"))):
                prop = pic.find(q(parent) + "/" + q(tag))
                if prop is not None:
                    for key in keys:
                        if prop.get(key) == "0":
                            del prop.attrib[key]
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
                if (child.find(q('w:rPr')) is None and not child.attrib and
                        all(not t.attrib and not len(t) and not (t.tail or '').strip() for t in child.findall(q('w:t')))):
                    p.remove(child)
                    continue
                props=child.find(q("w:rPr"))
                style=(tuple(sorted(child.attrib.items())), _canonical(props) if props is not None else None)
                texts=child.findall(q("w:t"))
                if any(t.attrib or len(t) or (t.tail or '').strip() for t in texts):
                    previous=None; previous_style=None; continue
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

def _split_coalesced_tables(baseline, current):
    """Reverse Word's adjacent-table merge only with proven cell geometry.

    Each row must retain its unique anchors, cell count and exact grid-derived
    horizontal boundaries. Other properties remain in the comparison tree.
    """
    bbody=baseline.find(q('w:body')); cbody=current.find(q('w:body'))
    if bbody is None or cbody is None: return
    def rows(table): return table.findall(q('w:tr'))
    def boundaries(table,row):
        grid=table.find(q('w:tblGrid'))
        if grid is None: return None
        try:
            cols=grid.findall(q('w:gridCol'))
            if len(cols)!=len(grid) or any(set(x.attrib)!={q('w:w')} or len(x) or (x.text or '').strip() or (x.tail or '').strip() for x in cols): return None
            widths=[int(x.get(q('w:w'))) for x in cols]
            if not widths or any(x<0 for x in widths): return None
            props=row.find(q('w:trPr'))
            if props is not None and any(props.find(q('w:'+name)) is not None for name in ('gridBefore','gridAfter')): return None
            cursor=0; result=[]
            for cell in row.findall(q('w:tc')):
                cp=cell.find(q('w:tcPr')); span=cp.find(q('w:gridSpan')) if cp is not None else None
                if span is not None and (set(span.attrib)!={q('w:val')} or len(span) or (span.text or '').strip() or (span.tail or '').strip()): return None
                n=int(span.get(q('w:val'))) if span is not None else 1
                if n<1 or cursor+n>len(widths): return None
                result.append((sum(widths[:cursor]),sum(widths[:cursor+n])))
                cursor+=n
            return result if cursor==len(widths) else None
        except (TypeError,ValueError): return None
    bchildren=list(bbody)
    for first,second in zip(bchildren,bchildren[1:]):
        if first.tag!=q('w:tbl') or second.tag!=q('w:tbl'): continue
        oldrows=rows(first)+rows(second)
        keys=[_row_anchors(r) for r in oldrows]
        if not keys or any(not k for k in keys) or len(set(keys))!=len(keys): continue
        matches=[t for t in cbody.findall(q('w:tbl')) if [_row_anchors(r) for r in rows(t)]==keys]
        if len(matches)!=1: continue
        merged=matches[0]; newrows=rows(merged)
        merged_grid=merged.find(q('w:tblGrid'))
        if merged_grid is None: continue
        if any(t.find(q('w:tblGrid')) is None or t.find(q('w:tblGrid')).attrib!=merged_grid.attrib or
               (t.find(q('w:tblGrid')).text or '')!=(merged_grid.text or '') for t in (first,second)): continue
        if any(first.find(q('w:tblPr')) is None or t.find(q('w:tblPr')) is None or
               _canonical(first.find(q('w:tblPr')))!=_canonical(t.find(q('w:tblPr'))) for t in (second,merged)):
            continue
        source_tables=[first]*len(rows(first))+[second]*len(rows(second))
        if any(boundaries(t,old) is None or boundaries(t,old)!=boundaries(merged,new)
               for t,old,new in zip(source_tables,oldrows,newrows)):
            continue
        replacements=[]; offset=0
        for template in (first,second):
            copy_table=copy.deepcopy(merged)
            for r in rows(copy_table): copy_table.remove(r)
            grid=copy_table.find(q('w:tblGrid')); source_grid=template.find(q('w:tblGrid'))
            if grid is None or source_grid is None: break
            copy_table.replace(grid,copy.deepcopy(source_grid))
            for old in rows(template):
                current_row=copy.deepcopy(newrows[offset]); offset+=1
                for a,b in zip(old.findall(q('w:tc')),current_row.findall(q('w:tc'))):
                    ap=a.find(q('w:tcPr')); bp=b.find(q('w:tcPr'))
                    if ap is None or bp is None: break
                    oldspan=ap.find(q('w:gridSpan')); newsp=bp.find(q('w:gridSpan'))
                    if newsp is not None: bp.remove(newsp)
                    if oldspan is not None:
                        pos=ap.index(oldspan); bp.insert(min(pos,len(bp)),copy.deepcopy(oldspan))
                copy_table.append(current_row)
            replacements.append(copy_table)
        if len(replacements)==2:
            position=cbody.index(merged); cbody.remove(merged)
            for replacement in replacements:
                cbody.insert(position,replacement); position+=1

def _remove_terminal_word_paragraph(baseline,current):
    """Word adds a final blank paragraph when the body ends with a table."""
    b=baseline.find(q('w:body')); c=current.find(q('w:body'))
    if b is None or c is None or len(b)<2 or len(c)<3: return
    if (b[-1].tag==q('w:sectPr') and b[-2].tag==q('w:tbl') and
            c[-1].tag==q('w:sectPr') and c[-2].tag==q('w:p') and
            not len(c[-2]) and not c[-2].attrib and c[-3].tag==q('w:tbl')):
        c.remove(c[-2])

def _restore_phantom_grid(baseline,current):
    """Undo Word's collapse of an unoccupied one-twip grid column in a view."""
    old=list(baseline.iter(q('w:tbl'))); new=list(current.iter(q('w:tbl')))
    if len(old)!=len(new): return False
    restored=False
    for a,b in zip(old,new):
        ga=a.find(q('w:tblGrid')); gb=b.find(q('w:tblGrid'))
        if ga is None or gb is None: continue
        try:
            ac=ga.findall(q('w:gridCol'));bc=gb.findall(q('w:gridCol'))
            if ga.attrib!=gb.attrib or (ga.text or '')!=(gb.text or ''): continue
            if len(ac)!=len(ga) or len(bc)!=len(gb) or any(set(c.attrib)!={q('w:w')} or len(c) or (c.text or '').strip() or (c.tail or '').strip() for c in ac+bc): continue
            wa=[int(x.get(q('w:w'))) for x in ac]
            wb=[int(x.get(q('w:w'))) for x in bc]
            if len(wa)!=len(wb)+1 or wa.count(1)!=1 or sum(wa)!=sum(wb): continue
            index=wa.index(1); options=[]
            if index>0: options.append(wa[:index-1]+[wa[index-1]+1]+wa[index+1:])
            if index+1<len(wa): options.append(wa[:index]+[wa[index+1]+1]+wa[index+2:])
            if wb not in options: continue
            ar=a.findall(q('w:tr')); br=b.findall(q('w:tr'))
            if len(ar)!=len(br) or any(_row_anchors(x)!=_row_anchors(y) for x,y in zip(ar,br)): continue
            valid=True
            for x,y in zip(ar,br):
                ac=x.findall(q('w:tc'));bc=y.findall(q('w:tc'))
                if len(ac)!=len(bc): valid=False; break
                ca=cb=0
                for one,two in zip(ac,bc):
                    ap=one.find(q('w:tcPr'));bp=two.find(q('w:tcPr'))
                    if ap is None or bp is None: valid=False; break
                    aw=ap.find(q('w:tcW'));bw=bp.find(q('w:tcW'))
                    if aw is None or bw is None or _canonical(aw)!=_canonical(bw): valid=False; break
                    asp=ap.find(q('w:gridSpan'));bsp=bp.find(q('w:gridSpan'))
                    if any(s is not None and (set(s.attrib)!={q('w:val')} or len(s) or (s.text or '').strip() or (s.tail or '').strip()) for s in (asp,bsp)): valid=False; break
                    na=int(asp.get(q('w:val'))) if asp is not None else 1
                    nb=int(bsp.get(q('w:val'))) if bsp is not None else 1
                    if na<1 or nb<1 or ca+na>len(wa) or cb+nb>len(wb): valid=False; break
                    if na==1 and ca==index: valid=False; break
                    if abs(sum(wa[:ca])-sum(wb[:cb]))>1 or abs(sum(wa[:ca+na])-sum(wb[:cb+nb]))>1:
                        valid=False; break
                    ca+=na;cb+=nb
                if not valid or ca!=len(wa) or cb!=len(wb): valid=False; break
            if not valid: continue
            b.replace(gb,copy.deepcopy(ga))
            for x,y in zip(ar,br):
                for one,two in zip(x.findall(q('w:tc')),y.findall(q('w:tc'))):
                    ap=one.find(q('w:tcPr'));bp=two.find(q('w:tcPr'))
                    asp=ap.find(q('w:gridSpan'));bsp=bp.find(q('w:gridSpan'))
                    if bsp is not None: bp.remove(bsp)
                    if asp is not None: bp.insert(min(ap.index(asp),len(bp)),copy.deepcopy(asp))
            restored=True
        except (TypeError,ValueError): continue
    return restored

def _recover_checkbox_bookmarks(baseline,current,raw,records):
    """Recover only a single-glyph native checkbox with proven cell context."""
    before=_bookmarks(baseline); after=_bookmarks(current); recovered=set()
    for rec in records:
        name=rec['name']
        if (rec.get('kind')!='checkbox' or rec.get('check_positions')!=[0] or
                rec.get('text') not in ('☐','□','☑','☒') or name in after or len(before.get(name,[]))!=1):
            continue
        original=before[name][0]; path=baseline.getroottree().getelementpath(original)
        try: edited=current.find(path); raw_p=raw.find(path)
        except (SyntaxError,ValueError): continue
        if edited is None or raw_p is None or edited.tag!=q('w:p') or _text(edited)!=_text(raw_p): continue
        if _text(edited) not in ('☐','□','☑','☒') or _text(edited)==rec['text']: continue
        if any(c.tag not in (q('w:pPr'),q('w:r')) for c in edited): continue
        if any(c.tag not in (q('w:rPr'),q('w:t')) for r in edited.findall(q('w:r')) for c in r): continue
        if any(c.tag in (q('w:bookmarkStart'),q('w:bookmarkEnd')) for c in raw_p.iter()): continue
        oldcell=_nearest(original,q('w:tc')); newcell=_nearest(edited,q('w:tc'))
        oldrow=_nearest(original,q('w:tr')); newrow=_nearest(edited,q('w:tr'))
        oldtable=_nearest(original,q('w:tbl')); newtable=_nearest(edited,q('w:tbl'))
        if any(x is None for x in (oldcell,newcell,oldrow,newrow,oldtable,newtable)): continue
        if len(_row_anchors(oldrow))<2 or tuple(n for n in _row_anchors(oldrow) if n!=name)!=_row_anchors(newrow): continue
        oldcells=oldrow.findall(q('w:tc'));newcells=newrow.findall(q('w:tc'))
        if len(oldcells)!=len(newcells) or oldcells.index(oldcell)!=newcells.index(newcell): continue
        if any(tuple(n for n in _row_anchors(a) if n!=name)!=_row_anchors(b) for a,b in zip(oldcells,newcells)): continue
        for prop in ('tblPr','tblGrid'):
            a=oldtable.find(q('w:'+prop));b=newtable.find(q('w:'+prop))
            if a is None or b is None or _canonical(a)!=_canonical(b): break
        else:
            marks=[x for x in original if x.tag==q('w:bookmarkStart') and x.get(q('w:name'))==name]
            if len(marks)!=1: continue
            end=next((x for x in original if x.tag==q('w:bookmarkEnd') and x.get(q('w:id'))==marks[0].get(q('w:id'))),None)
            if end is None: continue
            for p in (edited,raw_p):
                p.insert(1 if len(p) and p[0].tag==q('w:pPr') else 0,copy.deepcopy(marks[0]))
                p.append(copy.deepcopy(end))
            recovered.add(name)
    return recovered

def _row_shape(row):
    node = copy.deepcopy(row)
    for el in list(node.iter()):
        if el.tag in (q("w:bookmarkStart"), q("w:bookmarkEnd")):
            el.getparent().remove(el)
        elif el.tag == q("w:t"):
            el.text = ""
            el.attrib.pop("{http://www.w3.org/XML/1998/namespace}space", None)
    for p in node.iter(q('w:p')):
        for child in list(p):
            if (child.tag == q('w:r') and not child.attrib and
                    all(c.tag == q('w:t') and not c.attrib and not len(c) and not (c.tail or '').strip() for c in child)):
                p.remove(child)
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

def _plain_insert_template(paragraph):
    """Do not turn an inserted string into a copy of a named form control."""
    # The caller removes equation objects after writing the source text slots.
    for child in paragraph:
        if child.tag == "{%s}linesegarray" % HP:
            continue
        if child.tag != "{%s}run" % HP:
            return False
        for item in child:
            if item.tag == "{%s}equation" % HP:
                continue
            if item.tag != "{%s}t" % HP or any(x.tag != "{%s}fwSpace" % HP for x in item):
                return False
    return True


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
            if not can_clone_row_paragraph(source_p): return None
            if not _replace_source_text(copy.deepcopy(source_p),by_name[names[0]],value): return None
            values.append((source_p,value))
        local.append(("insert_row",st,source_rows[candidate],source_rows[before] if before is not None else None,values,row))
        if _row_anchors(row): strip.append(row)
    for row in strip:
        for node in list(row.iter()):
            if node.tag in (q("w:bookmarkStart"),q("w:bookmarkEnd")):
                node.getparent().remove(node)
    return local

def _distinguish_plain_copies(bk, ck, formatted):
    # A rendered radio button and a newly typed plain copy can compare
    # equal after document_view removes formatting. Use the original XML
    # only to break ties when exactly one untouched occurrence survives.
    old, new = (doc.find(q("w:body")) for doc in formatted)
    if old is None or new is None or len(old) != len(bk) or len(new) != len(ck):
        return
    counts = Counter(ck)
    repeated = {k for k, n in Counter(bk).items() if k[0] == "raw" and n == 1 and counts[k] > 1}
    if not repeated:
        return
    originals = {k: _canonical(p) for k, p in zip(bk, old) if k in repeated}
    matches = Counter(k for k, p in zip(ck, new) if k in originals and _canonical(p) == originals[k])
    for i, (k, p) in enumerate(zip(ck, new)):
        if matches[k] == 1 and _canonical(p) != originals[k]:
            ck[i] = ("inserted", i)


def _beside_picture(bt, ct, root):
    """A single unchanged picture row can identify itself without text bookmarks."""
    h = lambda name: "{%s}%s" % (HP, name)
    if bt.getparent().tag != q("w:body") or ct.getparent().tag != q("w:body"):
        return None
    tables = list(root.iter(h("tbl")))
    if len(tables) != 1 or tables[0].get("rowCnt") != "1" or tables[0].get("colCnt") != "1":
        return None
    table = tables[0]
    if (table.find(h("cellzoneList")) is not None or
            table not in root.findall("/".join(map(h, ("p", "run", "tbl"))))):
        return None
    source_rows = table.findall(h("tr"))
    old, new = bt.findall(q("w:tr")), ct.findall(q("w:tr"))
    if len(source_rows) != 1 or len(old) != 1 or len(new) != 2:
        return None
    original = source_rows[0]
    cells = original.findall(h("tc"))
    if len(cells) != 1 or cells[0].get("protect", "0") != "0":
        return None
    span = cells[0].find(h("cellSpan"))
    paragraphs = cells[0].findall(h("subList") + "/" + h("p"))
    if (span is None or span.get("rowSpan") != "1" or span.get("colSpan") != "1"
            or len(paragraphs) != 1 or len(list(cells[0].iter(h("p")))) != 1):
        return None
    p = paragraphs[0]
    if (len(p.findall(h("run") + "/" + h("pic"))) != 1 or
            any(node.tag not in (h("run"), h("linesegarray")) for node in p) or
            any(node.tag != h("pic") and (node.tag != h("t") or len(node))
                for run in p.findall(h("run")) for node in run)):
        return None
    if len(list(old[0].iter(q("w:drawing")))) != 1:
        return None
    kept = [i for i, row in enumerate(new) if _canonical(row) == _canonical(old[0])]
    if len(kept) != 1:
        return None
    added = 1 - kept[0]
    check = copy.deepcopy(ct)
    check.remove(check.findall(q("w:tr"))[added])
    if _canonical(check) != _canonical(bt):
        return None
    # Only a plain, single-cell row with the same width and no new controls.
    row = new[added]
    if len(row) != 1 or row[0].tag != q("w:tc"):
        return None
    tc = row[0]
    if ([child.tag for child in tc] != [q("w:tcPr"), q("w:p")]
            or not _simple_inserted_para(tc[1])):
        return None
    old_pr = old[0].find(q("w:tc") + "/" + q("w:tcPr"))
    if old_pr is None or len(old[0].findall(q("w:tc"))) != 1:
        return None
    if _canonical(tc[0]) != _canonical(old_pr):
        width = old_pr.find(q("w:tcW"))
        if width is None or len(tc[0]) != 1 or _canonical(tc[0][0]) != _canonical(width):
            return None
    return ("insert_beside_picture", table, original, original if added == 0 else None,
            [(p, _text(tc[1]))], row)


def _structure_plan(baseline, current, records, source_roots, *, formatted=None, picture_root=None, heights=None, custom_minima=None):
    """Find operations that can be mapped unambiguously to source objects."""
    issues=[]; ops=[]; removed=set(); table_map={}; donor_rows={}
    by_name={r["name"]:r for r in records}
    if __package__:
        from .hwpx_anchor_index import source_paragraphs
    else:
        from hwpx_anchor_index import source_paragraphs
    source_by_name = source_paragraphs(source_roots, records)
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
            if picture_root is not None and not anchors and len(base_tables) == 1 and len(cr) > len(br):
                picture_op = _beside_picture(bt, ct, picture_root)
                if picture_op is not None:
                    ops.append(picture_op)
                    nt.getparent().replace(nt, copy.deepcopy(bt))
                    continue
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
            if len(br)==len(source_rows) and len(cr)>len(br):
                donor_rows.update(zip(source_rows,br))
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
                    if not can_clone_row_paragraph(source_p) or not _replace_source_text(copy.deepcopy(source_p),by_name[names[0]],value):
                        valid=False; break
                    values.append((source_p,value))
                if not valid: break
                local.append(("insert_row",st,source_rows[candidate],source_rows[before] if before is not None else None,values,row))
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
            if formatted is not None and len(ck)>len(bk):
                _distinguish_plain_copies(bk,ck,formatted)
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
                # A Word drawing paragraph may expose a bookmark from its
                # text box. A direct body insertion must stay in a section,
                # never in the box's subList or another nested text story.
                if (parent not in source_roots.values() or
                        (right is not None and right.getparent() is not parent) or
                        (left is not None and left.getparent() is not parent)):
                    issues.append({"reason":"PARAGRAPH_INSERT_LOCATION_AMBIGUOUS"}); continue
                template=right if right in source_records else left if left in source_records else None
                if template is None or not _plain_insert_template(template):
                    issues.append({"reason":"PARAGRAPH_INSERT_TEMPLATE_UNSAFE"}); continue
                if any(not _replace_source_text(copy.deepcopy(template),by_name[source_records[template]],_text(paragraph)) for paragraph in inserted):
                    issues.append({"reason":"PARAGRAPH_INSERT_STYLE_BOUNDARY_AMBIGUOUS"}); continue
                # A paragraph containing a drawing can lack a Word bookmark.
                # Keep the actual sibling after the known left boundary as the
                # insertion point, even for several consecutive new paragraphs.
                insert_before=right if right is not None else left.getnext()
                for paragraph in inserted:
                    ops.append(("insert_para",parent,insert_before,template,_text(paragraph)))
                    insertions.append(cblocks.index(paragraph))
            for index in reversed(insertions):
                nbody.remove(nbody[index])
    # Both strict insert planners can clone a compacted form row.
    if heights:
        for op in ops:
            if op[0] != "insert_row" or op[-1] not in heights:
                continue
            source_row, inserted = op[2], op[-1]
            donor = donor_rows.get(source_row)
            if inherited_form_height(heights, donor, inserted, source_row):
                del heights[inserted]
            elif custom_minima is not None and compacted_form_row(heights, donor, source_row):
                custom_minima.add(inserted)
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
            if value[pos] != original[pos]:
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

def _remove_cloned_row_controls(paragraph, value):
    """A new Word row supplies literal text, not the template's named controls."""
    runs = paragraph.findall("{%s}run" % HP)
    for run in runs:
        for child in list(run):
            if removable_row_control(child) or child.tag == "{%s}equation" % HP:
                run.remove(child)
    # The checkbox writer has validated the entire displayed label. Keep
    # the exact typed marks (including ☒) and any projected PUA captions.
    if any(run.find("{%s}checkBtn" % HP) is not None for run in runs):
        if any(node.tag not in ("{%s}t" % HP, "{%s}checkBtn" % HP) or
               (node.tag == "{%s}t" % HP and len(node)) for run in runs for node in run):
            raise ValueError("Unsupported control in inserted row")
        for run in runs:
            del run[:]
        ET.SubElement(runs[0], "{%s}t" % HP).text = value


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

def _equation_refusal(out, error):
    return _result("PARTIAL_APPLY_BLOCKED", "An equation edit could not be verified.", out,
                   [{"reason": "EQUATION_NOT_APPLIED", "kind": "object", "where": MAIN, "detail": str(error)}])


def _equation_result(report, plan):
    if plan and plan.replacements and report.get("published"):
        count = len(plan.replacements)
        report["changes"]["equations"] = count
        report["warnings"].append({"code": "EQUATION_LAYOUT_UNVERIFIED", "count": count,
                                   "message": "Equation scripts changed. Template box sizes were retained."})
    return report


def roundtrip(edited_docx, template_hwpx, output_path, *, verify=True, allow_partial=False, overwrite=False,
              recalculate_sum=False, apply_picture_edits=False, editable_equations=False, preserve_comment_threads=False,
              recover_detached_replies=False):
    warnings = [] if recalculate_sum else None
    report = _roundtrip(edited_docx, template_hwpx, output_path, verify=verify,
                        allow_partial=allow_partial, overwrite=overwrite, sum_warnings=warnings,
                        apply_picture_edits=apply_picture_edits, editable_equations=editable_equations,
                        preserve_comment_threads=preserve_comment_threads, recover_detached_replies=recover_detached_replies)
    if warnings:
        report.setdefault('warnings', []).extend(warnings)
    return report


def _roundtrip(edited_docx, template_hwpx, output_path, *, verify, allow_partial, overwrite, sum_warnings,
               apply_picture_edits=False, editable_equations=False, preserve_comment_threads=False,
               recover_detached_replies=False):
    """Apply proven text edits only; refuse unrepresented structural changes."""
    src, template = Path(edited_docx).resolve(strict=True), Path(template_hwpx).resolve(strict=True)
    out = Path(output_path)
    out = out.resolve() if overwrite else out.parent.resolve() / out.name
    with template.open("rb") as f:
        magic=f.read(8)
    if magic==bytes.fromhex("D0CF11E0A1B11AE1"):
        return _result("TEMPLATE_IS_HWP5","Save the template as HWPX in Hancom, or use docx-to-hwpx.",out)
    if same_path(out, src) or same_path(out, template):
        return _result("DESTINATION_COLLISION","Output must differ from both inputs.",out)
    if (out.exists() or out.is_symlink()) and not overwrite:
        return _result("OUTPUT_EXISTS","Output already exists.",out)
    budget=ConversionBudget(BudgetLimits())
    with ZipFile(src) as z:
        budget.zip_directory(z)
        budget.xml_parts(z)
        entries=z.namelist()
        if len(set(entries)) != len(entries):
            return _result('ANCHORS_LOST','Duplicate DOCX ZIP entries are not allowed.',out)
        parts=_ZipParts(z,entries)
        try:
            manifest_items = custom_roots(parts, '{%s}roundtrip' % MANIFEST)
            if len(custom_roots(parts, '{urn:hwp-free:source-fonts}sourceFonts')) > 1:
                raise ValueError('Ambiguous source font metadata')
        except (ValueError, OSError, ET.XMLSyntaxError) as exc:
            return _result('ANCHORS_LOST','Invalid roundtrip metadata: '+str(exc),out)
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
            if not isinstance(manifest['protected'], dict):
                raise ValueError('Invalid protected part digests')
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
            has_sums = False
            legacy_underline_color = legacy_form_position = False
            legacy_layout = layout_changed = False
            legacy_float_spacing = float_spacing_changed = False
            legacy_form_pagination = pagination_changed = False
            legacy_split_links = grouped_hyperlinks = False
            legacy_inline_rotation = inline_rotation_changed = False
            legacy_inline_cell_padding = inline_cell_padding_changed = False
            legacy_merged_spacing = merged_spacing_changed = False
            used_measured_line_metrics = False
            @guarded_conversion
            def project(legacy=False, source_fonts=True, old_projection=False, empty_stories=True,
                           legacy_page_origin=False, legacy_labels=False, fallback_line_metrics=False):
                nonlocal has_sums, pagination_changed, grouped_hyperlinks, inline_rotation_changed, layout_changed
                nonlocal used_measured_line_metrics, inline_cell_padding_changed, merged_spacing_changed
                nonlocal float_spacing_changed
                with ZipFile(io.BytesIO(raw_template)) as original:
                    budget.zip_directory(original)
                    budget.xml_parts(original)
                    names=original.namelist()
                    has_sums = ("META-INF/hwp-free-sums-v1.json" in names or
                                ("Contents/content.hpf" in names and
                                 b"hwp-free-static-sums-v1" in original.read("Contents/content.hpf")))
                    if len(set(names)) != len(names):
                        raise ValueError('Duplicate template ZIP entries are not allowed')
                    engine=Engine(Source(original),True,True,legacy_page_origin=legacy_page_origin,
                                  legacy_underline_color=legacy_underline_color,
                                  legacy_form_position=legacy_form_position,
                                  legacy_form_pagination=legacy_form_pagination,
                                  legacy_split_links=legacy_split_links,
                                  legacy_inline_rotation=legacy_inline_rotation,
                                  legacy_inline_cell_padding=legacy_inline_cell_padding,
                                  fallback_line_metrics=fallback_line_metrics)
                    engine.legacy_layout = legacy_layout
                    engine.legacy_float_spacing = legacy_float_spacing
                    engine.legacy_merged_spacing = legacy_merged_spacing
                    engine.convert()
                    layout_changed = engine.layout_changed
                    float_spacing_changed = getattr(engine, 'float_spacing_changed', False)
                    merged_spacing_changed |= getattr(engine, 'merged_spacing_changed', False)
                    if not fallback_line_metrics:
                        used_measured_line_metrics = engine.styles.used_measured_line_metrics
                        inline_rotation_changed = engine.inline_rotation_changed
                        inline_cell_padding_changed = engine.inline_cell_padding_changed
                        grouped_hyperlinks = engine.grouped_hyperlinks
                        pagination_changed = engine.form_pagination_changed
                    if source_fonts:
                        if __package__:
                            from .source_fonts import ITEM as font_item, add_to_package
                        else:
                            from source_fonts import ITEM as font_item, add_to_package
                        add_to_package(engine, expected_digest=manifest['protected'].get(font_item))
                    embed_anchors(engine,_hash(raw_template),legacy=legacy,old_projection=old_projection,
                                  empty_stories=empty_stories, legacy_labels=legacy_labels)
                    root=_parse(_part_bytes(engine.pkg,ITEM))
                    names=engine.pkg.parts.keys() | engine.pkg.trees.keys()
                    package={n:_part_bytes(engine.pkg,n) for n in names}
                    projection=json.loads(base64.b64decode(root.text or '',validate=True),object_pairs_hook=no_duplicates)
                    return projection, package, engine.has_page_origin
            canonical=lambda value: json.dumps(value,sort_keys=True,ensure_ascii=False,separators=(',',':'))
            def same_projection(candidate):
                # Namespace prefixes and declarations are serializer state,
                # not XML names. Every expanded-name node, attribute and text
                # must still match; all other manifest fields and hashes remain
                # exact. This prevents lxml's global prefix registry from
                # changing trust when another module registers a prefix.
                if canonical(manifest)==canonical(candidate): return True
                if canonical({k:v for k,v in manifest.items() if k!='baseline'}) != canonical({k:v for k,v in candidate.items() if k!='baseline'}): return False
                raw=base64.b64decode(candidate['baseline'],validate=True)
                decoder=zlib.decompressobj()
                data=decoder.decompress(raw,64*1024*1024+1)
                if len(data)>64*1024*1024 or not decoder.eof or decoder.unused_data or decoder.unconsumed_tail: return False
                return _projection_canonical(_parse(baseline_data))==_projection_canonical(_parse(data))
            def regenerate(**options):
                # The table layout policy is independent of older projection
                # flags. Try both for each historical export, never carrying
                # a failed fallback into the next candidate.
                nonlocal legacy_layout, legacy_float_spacing
                legacy_layout = False
                legacy_float_spacing = False
                current = project(**options)
                current_layout_changed = layout_changed
                if float_spacing_changed and not same_projection(current[0]):
                    legacy_float_spacing = True
                    intermediate = project(**options)
                    if same_projection(intermediate[0]):
                        return intermediate
                    legacy_float_spacing = False
                if current_layout_changed and not same_projection(current[0]):
                    legacy_layout = True
                    previous = project(**options)
                    if same_projection(previous[0]):
                        return previous
                    legacy_layout = False
                return current
            expected, expected_parts, has_page_origin = regenerate()
            # Rebuild legacy layouts from the template. Only a complete
            # matching projection can select any of these older behaviours.
            from itertools import product
            for old_grid, old_indent, unit_span in product(
                    (False, True) if merged_spacing_changed else (False,),
                    (False, True) if inline_cell_padding_changed else (False,),
                    (False, True) if used_measured_line_metrics else (False,)):
                if same_projection(expected):
                    break
                if not (old_grid or old_indent or unit_span):
                    continue
                legacy_merged_spacing = old_grid
                legacy_inline_cell_padding = old_indent
                candidate, package, origin = regenerate(fallback_line_metrics=unit_span)
                if same_projection(candidate):
                    expected, expected_parts, has_page_origin = candidate, package, origin
                    break
            if inline_rotation_changed and not same_projection(expected):
                # Rebuild the complete older projection without rotation padding.
                legacy_inline_rotation = True
                expected, expected_parts, has_page_origin = regenerate()
            if grouped_hyperlinks and not same_projection(expected):
                # Previous exports used one hyperlink per run. Reconstruct
                # those exact parts without normalizing the supplied manifest.
                legacy_split_links = True
                expected, expected_parts, has_page_origin = regenerate()
            if pagination_changed and not same_projection(expected):
                # Rebuild the previous page layout. Its entire projection must still match.
                legacy_form_pagination = True
                expected, expected_parts, has_page_origin = regenerate()
            if not same_projection(expected):
                # Earlier exports retained colours on disabled underlines and
                # flattened floating forms. These hints only select a generator:
                # every old manifest must still match its complete projection.
                old_body = _parse(baseline_data)
                legacy_underline_color = (
                    any(u.get(q("w:val")) == "none" and q("w:color") in u.attrib
                        for u in old_body.iter(q("w:u")))
                    or manifest["protected"].get("word/styles.xml") != expected["protected"].get("word/styles.xml"))
                legacy_form_position = (next(old_body.iter(q("w:tblpPr")), None) is None
                                        and b"tblpPr" in expected_parts[MAIN])
                # Earlier versions used paper coordinates for PAGE on both
                # sides of the change that made blank story hosts editable.
                versions = [(False, True, False, True)] if has_page_origin else []
                versions.extend((legacy, fonts, old, False) for legacy, fonts, old in (
                    (False, True, False), (True, True, False), (False, False, False),
                    (True, False, False), (False, True, True), (False, False, True)))
                # The immediately preceding version already used PAGE origins
                # but compared untranslated captions when generating bookmarks.
                versions = [(*version, True) for version in versions]
                if any(a.get('kind') == 'checkbox' for a in expected['anchors']):
                    versions.insert(0, (False, True, False, True, False))
                versions = [(*version, True) for version in versions]
                if legacy_underline_color or legacy_form_position:
                    versions.insert(0, (False, True, False, True, False, False))
                for legacy, fonts, old, empty_stories, old_page, old_labels in versions:
                    candidate, package, _=regenerate(legacy=legacy, source_fonts=fonts, old_projection=old,
                                                     empty_stories=empty_stories, legacy_page_origin=old_page,
                                                     legacy_labels=old_labels)
                    if same_projection(candidate):
                        expected_parts=package; break
                else:
                    raise ValueError('Manifest differs from the independently regenerated template projection')
            raw_current=_parse(z.read(MAIN))
            tracked=has_tracked_changes(raw_current)
            raw_current, selected_alternates=select_alternates(raw_current,return_count=True)
            raw_current, recovered_hyperlink_anchors, recovered_hyperlinks=_recover_unchanged_hyperlink_fields(_parse(baseline_data),raw_current,expected_parts)
            canonical_notes={}
            issues, formatting_changes, relmaps=compare(expected_parts,parts,item,recovered_hyperlinks,
                                                       canonical_notes=canonical_notes)
            if canonical_notes:
                parts=ChainMap(canonical_notes,parts)
                raw_current=select_alternates(_parse(parts[MAIN]))
            if tracked or any(x.get('reason')=='TRACKED_CHANGES_PRESENT' for x in issues):
                return _result("TRACKED_CHANGES_PRESENT","Accept or reject tracked changes before applying.",out)
            # The row planner and merge verifier both read the first vMerge.
            # A second marker can contradict it even when their shapes agree.
            for cell in raw_current.iter(q("w:tc")):
                if len(cell.findall(q("w:tcPr") + "/" + q("w:vMerge"))) > 1:
                    return _result("PARTIAL_APPLY_BLOCKED", "Duplicate vertical merge settings in one cell.", out,
                                   [{"reason": "VERTICAL_MERGE_STRUCTURE_MISMATCH", "kind": "table",
                                     "guidance": "Keep only one vertical merge setting per Word table cell."}])
            thread_update = None
            extension_changed = any(x.get('part') == 'word/commentsExtended.xml' and
                                    x.get('reason') == 'UNREPRESENTED_PART_CHANGE' for x in issues)
            if preserve_comment_threads or recover_detached_replies or extension_changed:
                if __package__:
                    from .comment_threads import plan_detached_recovery, plan_update
                else:
                    from comment_threads import plan_detached_recovery, plan_update
                try:
                    detached = plan_detached_recovery(raw_template, expected_parts, parts,
                                                      editable_equations=editable_equations)
                except (ValueError, TypeError, KeyError, IndexError, RecursionError, ET.XMLSyntaxError):
                    if recover_detached_replies:
                        return _result("PARTIAL_APPLY_BLOCKED", "The original Word comment threads could not be matched.",
                                       out, [{"reason": "COMMENT_THREAD_CHANGE_UNSAFE"}])
                    detached = None
                if detached and not recover_detached_replies:
                    return _result("DETACHED_REPLY_RECOVERY_REQUIRED", "The Word copy is missing detached replies. "
                                   "Use --recover-detached-replies to restore them from the original HWPX "
                                   "if you intended to keep them.", out,
                                   [{"reason": "DETACHED_REPLY_RECOVERY_REQUIRED", "count": detached["recovered_detached"]}])
                if detached:
                    thread_update = detached
                    allow_partial = False
                elif preserve_comment_threads:
                    try:
                        thread_update = plan_update(raw_template, expected_parts, parts,
                                                    editable_equations=editable_equations)
                    except (ValueError, TypeError, KeyError, IndexError, RecursionError, ET.XMLSyntaxError):
                        return _result("PARTIAL_APPLY_BLOCKED", "The original Word comment threads could not be matched.",
                                       out, [{"reason": "COMMENT_THREAD_CHANGE_UNSAFE"}])
                if thread_update:
                    checked = thread_update['overlay']
                    parts = ChainMap(checked, parts)
                    if MAIN in checked:
                        remapped_main = select_alternates(_parse(parts[MAIN]))
                        raw_current, recovered_hyperlink_anchors, recovered_hyperlinks = _recover_unchanged_hyperlink_fields(
                            _parse(baseline_data), remapped_main, expected_parts)
                    issues = [x for x in issues if not (
                        x.get('reason') == 'UNREPRESENTED_PART_CHANGE' and x.get('part') in checked)]
            if __package__:
                from .hwpx_rt_math import plan_equations, apply_equations
            else:
                from hwpx_rt_math import plan_equations, apply_equations
            equation_main = _parse(parts[MAIN])
            try:
                equation_plan = plan_equations(_parse(baseline_data), equation_main, editable_equations)
            except ValueError as exc:
                return _equation_refusal(out, exc)
            if thread_update is None and 'word/commentsExtended.xml' in expected_parts:
                # A body insertion or deletion can shift an otherwise unchanged
                # memo. Never accept edits to the Word comment parts by default.
                if __package__:
                    from .comment_threads import plan_update
                else:
                    from comment_threads import plan_update
                thread_update = plan_update(raw_template, expected_parts, expected_parts,
                                            editable_equations=bool(equation_plan and equation_plan.replacements))
            if equation_plan and equation_plan.replacements:
                parts = ChainMap({MAIN: ET.tostring(equation_main)}, parts)
                raw_current = select_alternates(equation_main)
                raw_current, recovered_hyperlink_anchors, recovered_hyperlinks = _recover_unchanged_hyperlink_fields(
                    _parse(baseline_data), raw_current, expected_parts)
            sum_plan = None
            if sum_warnings is not None or has_sums:
                if __package__:
                    from .word_sum_bindings import StaticSumEditError, prepare as prepare_sums, finish as finish_sums
                    from .word_sum import recalculate_table
                else:
                    from word_sum_bindings import StaticSumEditError, prepare as prepare_sums, finish as finish_sums
                    from word_sum import recalculate_table
                # Apply the same proven literal projection on both alignment
                # paths. Never replace the trusted template or its baseline.
                source_main = _parse(parts[MAIN])
                try:
                    sum_plan = prepare_sums(raw_template, _parse(baseline_data), source_main, sum_warnings)
                except StaticSumEditError as exc:
                    return _result("PARTIAL_APPLY_BLOCKED", str(exc), out, [{"reason": "SUM_STATIC_EDIT_UNSAFE"}])
                except (ValueError, TypeError, KeyError, IndexError, AttributeError, RecursionError, ET.XMLSyntaxError):
                    return _result("PARTIAL_APPLY_BLOCKED",
                                   "SUM metadata or fields do not match. Prepare again with --recalculate-sum.",
                                   out, [{"reason": "SUM_BINDING_UNSAFE"}])
                changed = sum_plan is not None and sum_warnings is not None
                if sum_plan is None and sum_warnings is not None:
                    for table in source_main.iter(q('w:tbl')):
                        changed |= recalculate_table(table, MAIN, sum_warnings)
                if changed:
                    parts = ChainMap({MAIN: ET.tostring(source_main)}, parts)
                    raw_current = select_alternates(source_main)
                    raw_current, recovered_hyperlink_anchors, recovered_hyperlinks = _recover_unchanged_hyperlink_fields(
                        _parse(baseline_data), raw_current, expected_parts)
                    # A partial edit might omit an operand but still write its sum.
                    allow_partial = False
            package_issues=[dict(x) for x in issues]
            current=normalize(raw_current,relmap=relmaps.get(MAIN,{}),
                              hyperlink_fragments=relmaps.get('__hyperlink_fragments__:'+MAIN))
            baseline=normalize(_parse(baseline_data),relmap=relmaps.get('__baseline__:'+MAIN,{}))
            anchor_names={r['name'] for r in manifest['anchors']}
            if _masked(current, anchor_names, picture_defaults=True) != _masked(baseline, anchor_names, picture_defaults=True):
                formatting_changes.append(MAIN)
            baseline_norm,current_norm=baseline,current
            inserted_heights={}
            current=document_view(current,row_heights=inserted_heights)
            baseline=document_view(baseline,row_heights=inserted_heights)
            inserted_runs=inserted_run_context(baseline_norm,current_norm,current)
            _split_coalesced_tables(baseline,current)
            _remove_terminal_word_paragraph(baseline,current)
            if _restore_phantom_grid(baseline,current) and MAIN not in formatting_changes:
                formatting_changes.append(MAIN)
            recovered_checkboxes=_recover_checkbox_bookmarks(baseline,current,raw_current,manifest['anchors'])
            format_edits=_format_edits(baseline_norm,current_norm,anchor_names,expected_parts,parts)
        except (ValueError, TypeError, KeyError, OSError, EOFError, zlib.error, ET.XMLSyntaxError) as exc:
            return _result('ANCHORS_LOST','Invalid or untrusted roundtrip manifest: '+str(exc),out)
        before=_bookmarks(baseline)
        records=manifest.get("anchors",[])
        known={r["name"] for r in records}
        if len(known)!=len(records):
            return _result("ANCHORS_LOST","Duplicate manifest anchors.",out)
        for name in set(_bookmarks(current))-known:
            issues.append({"reason":"UNKNOWN_ANCHOR","anchor":name})
            package_issues.append({"reason":"UNKNOWN_ANCHOR","anchor":name})
        main_bytes=parts[MAIN]
        def aligned_attempt():
            # The alignment path runs only after the strict path refused or
            # would apply partially. It reads fresh inputs, never `roots`.
            try:
                stories={n:parts[n] for n in parts if (n.startswith(('word/header','word/footer')) and n.endswith('.xml'))
                         or n in ('word/_rels/document.xml.rels','word/styles.xml')}
                stories['__names__']=frozenset(parts)
                stories['__docx__']=parts   # stage D/E: pictures, numbering and styles of the edited DOCX
                return _aligned(raw_template,baseline_data,main_bytes,expected_parts,relmaps,
                                manifest['anchors'],package_issues,allow_partial,stories,apply_picture_edits,
                                legacy_form_pagination=legacy_form_pagination, legacy_layout=legacy_layout,
                                legacy_float_spacing=legacy_float_spacing)
            except Exception as exc:
                return _aligned_failure(exc)
        def aligned_outcome(aligned,legacy_issues):
            if aligned.get("status")=="publish":
                if equation_plan:
                    try:
                        aligned["data"] = apply_equations(aligned["data"], equation_plan, _parse)
                    except Exception as exc:
                        return _equation_refusal(out, exc)
                if sum_plan:
                    try:
                        aligned["data"] = finish_sums(aligned["data"], sum_plan)
                    except (ValueError, KeyError, ET.XMLSyntaxError):
                        return _result("VERIFY_FAILED", "Reopened SUM table did not match.", out)
                try:
                    aligned["data"] = finish_native_sums(raw_template, aligned["data"], _parse, sum_warnings)
                except NativeSumError as exc:
                    return _result("PARTIAL_APPLY_BLOCKED", str(exc), out, [{"reason": "HWPX_SUM_EDIT_UNSAFE"}])
                report = _publish_aligned(aligned,out,overwrite,manifest,legacy_issues,selected_alternates,
                                        recovered_hyperlink_anchors,recovered_checkboxes, (src, template),
                                        thread_update=thread_update)
                return _equation_result(report, equation_plan)
            if aligned.get("status")=="refuse":
                return {**_result("PARTIAL_APPLY_BLOCKED","Document contains edits that cannot be applied safely.",out,aligned["unapplied"]),
                        "path":"aligned","strict_path_unapplied":legacy_issues,
                        "formatting_not_applied":aligned.get("formatting_not_applied",[]),"warnings":aligned.get("warnings",[])}
            return None
        with ZipFile(io.BytesIO(raw_template)) as source:
            budget.zip_directory(source)
            budget.xml_parts(source)
            if __package__:
                from .hwpx_xml import Source
                from .hwpx_rt_tables import _prepare_clone, reset_cloned_cell_identity
                from .hwpx_rt_apply import Additions
            else:
                from hwpx_xml import Source
                from hwpx_rt_tables import _prepare_clone, reset_cloned_cell_identity
                from hwpx_rt_apply import Additions
            additions=Additions(raw_template)
            valid_parts=set(Source(source).sections)
            roots={}
            for rec in records:
                name,part,path=rec.get("name"),rec.get("part"),rec.get("path")
                expected="Db"+base64.b32encode(hashlib.sha256((str(part)+"|"+str(path)).encode()).digest()[:12]).decode().rstrip("=")
                if part not in valid_parts or name!=expected or not isinstance(path,str):
                    return _result("ANCHORS_LOST","Invalid source anchor mapping.",out)
                if part not in roots: roots[part]=_parse(source.read(part))
            picture_root = None
            if (apply_picture_edits and len(valid_parts) == 1 and baseline.find(".//" + q("w:tbl")) is not None
                    and current.find(".//" + q("w:drawing")) is not None):
                part = next(iter(valid_parts))
                if part not in roots:
                    roots[part] = _parse(source.read(part))
                picture_root = roots[part]
            custom_minima=set()
            minima=row_height_bindings.existing(source,roots)
            ops,removed,struct_issues,normalized,source_by_name=_structure_plan(
                baseline,current,records,roots,formatted=(baseline_norm,current_norm),picture_root=picture_root,heights=inserted_heights,
                custom_minima=custom_minima)
            issues.extend(struct_issues)
            bm=_bookmarks(current)
            raw_bm=_bookmarks(raw_current)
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
                raw_edited=raw_bm.get(name,[])
                if len(raw_edited)!=1 or _text(raw_edited[0])!=_text(edited[0]):
                    issues.append({"reason":"EDIT_ANCHOR_CONTEXT_CHANGED","anchor":name})
                    continue
                old,new=_text(original[0]),_text(raw_edited[0])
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
            if format_edits and not issues:
                # Formatting the user changed (stage E) is applied only by the
                # alignment path. Without it the strict path keeps its result.
                aligned=aligned_attempt()
                if aligned is not None and aligned.get("status")=="publish":
                    result=aligned_outcome(aligned,issues)
                    if result is not None: return result
            if issues:
                aligned=aligned_attempt()
                if aligned is not None and (aligned.get("status")=="publish" or not allow_partial or
                                            any(x.get("reason") in _ALIGNED_HARD_REFUSALS for x in aligned.get("unapplied",[]))):
                    result=aligned_outcome(aligned,issues)
                    if result is not None: return result
                if not allow_partial:
                    blocked=_result("PARTIAL_APPLY_BLOCKED","Document contains edits that cannot be applied safely.",out,issues)
                    if aligned is not None and aligned.get("status")=="error": blocked["alignment_error"]=aligned["error"]
                    return blocked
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
            inserted_rows=deleted_rows=inserted_paras=exact_rows=0
            row_heights={}
            for op in ops:
                if op[0] in ("insert_row","insert_beside_picture","delete_row"):
                    table=op[1]
                    if table not in row_heights:
                        row_heights[table]=sum(max((int(sz.get("height","0")) for sz in row.iter("{%s}cellSz" % HP)),default=0)
                                               for row in table.findall("{%s}tr" % HP))
            for op in ops:
                kind=op[0]
                if kind=="delete_row":
                    _,table,row=op
                    table.remove(row); deleted_rows+=1
                elif kind in ("insert_row", "insert_beside_picture"):
                    _,table,base_row,before_row,values,word_row=op
                    clone=copy.deepcopy(base_row)
                    for tc in clone.findall("{%s}tc" % HP):
                        reset_cloned_cell_identity(tc)
                    if word_row in inserted_heights:
                        height,exact=inserted_heights[word_row]
                        exact_rows+=int(exact)
                        if word_row in custom_minima:
                            minima.add(clone)
                        for size in clone.findall("{%s}tc/{%s}cellSz" % (HP,HP)):
                            size.set("height",str(height))
                    for (original_p,value),word_p in zip(values,word_row.iter(q("w:p")),strict=True):
                        cp=_clone_relative(base_row,clone,original_p)
                        if kind == "insert_beside_picture":
                            # Use the source cell's appearance, never its picture or text.
                            if not _write_plain(cp, value):
                                raise ValueError("Cannot write the new cell beside a picture")
                        elif not _replace_source_text(cp,by_element[original_p],value):
                            raise ValueError("Inserted row source anchor mismatch")
                        _remove_cloned_row_controls(cp, value)
                        anchor=by_element[original_p]["name"] if kind=="insert_row" else None
                        prepare_inserted_cell_paragraph(cp, word_p, additions, context=inserted_runs, anchor=anchor)
                    _fresh_paragraph_ids(clone,next_id)
                    table.insert(table.index(before_row) if before_row is not None else len(table),clone)
                    inserted_rows+=1
                elif kind=="insert_para":
                    _,parent,right,base_p,value=op
                    clone=copy.deepcopy(base_p)
                    if not _replace_source_text(clone,by_element[base_p],value):
                        raise ValueError("Inserted paragraph source anchor mismatch")
                    # _simple_inserted_para admits only plain runs. The
                    # neighbouring paragraph supplies formatting, not math.
                    for formula in list(clone.iter("{%s}equation" % HP)):
                        formula.getparent().remove(formula)
                    # Plain inserts inherit style, not the neighbour’s explicit break.
                    _prepare_clone(clone)
                    additions.clear_inherited_page_break(clone)
                    _fresh_paragraph_ids(clone,next_id)
                    parent.insert(parent.index(right) if right is not None else len(parent),clone)
                    inserted_paras+=1
            for op in ops:
                if op[0] in ("insert_row","insert_beside_picture","delete_row"):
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
                aligned=aligned_attempt()
                result=aligned_outcome(aligned,issues) if aligned is not None else None
                if result is not None: return result
                return _result("PARTIAL_APPLY_BLOCKED","Source anchor could not be applied.",out,issues)
            if ops or applied:
                for part,root in roots.items():
                    # Only serialize roots actually changed by an operation.
                    if any((op[1] is root or root in op[1].iterancestors()) for op in ops) or part in updated_parts:
                        changed.add(part)
                if additions.used:
                    data=additions.package(roots,changed)
                else:
                    buf=io.BytesIO()
                    with ZipFile(buf,"w") as dest:
                        for info in source.infolist():
                            data0=(ET.tostring(roots[info.filename],encoding="UTF-8",xml_declaration=True)
                                   if info.filename in changed else source.read(info.filename))
                            dest.writestr(info,data0)
                    data=buf.getvalue()
                data=row_height_bindings.save(data,roots,minima)
            else:
                data=raw_template
    if equation_plan:
        try:
            data = apply_equations(data, equation_plan, _parse)
        except Exception as exc:
            return _equation_refusal(out, exc)

    verification={}
    def gate(path):
        nonlocal verification
        verification=verify_hwpx(path)
        return verification
    try:
        out.parent.mkdir(parents=True,exist_ok=True)
        if sum_plan:
            data = finish_sums(data, sum_plan)
        data = finish_native_sums(raw_template, data, _parse, sum_warnings)
        data = _finalize_thread_update(data, thread_update)
        publish_hwpx(data,out,verify=gate,overwrite=overwrite,protected=(src, template))
    except NativeSumError as exc:
        return _result("PARTIAL_APPLY_BLOCKED", str(exc), out, [{"reason": "HWPX_SUM_EDIT_UNSAFE"}])
    except Exception as exc:
        return {**_result("VERIFY_FAILED",str(exc),out,issues),"verification":verification}
    list_warning=[]
    try:
        if __package__:
            from .hwpx_align import formatting_kinds
        else:
            from hwpx_align import formatting_kinds
        if 'list' in formatting_kinds(baseline_norm,current_norm,known):
            list_warning=[{"code":"LIST_FORMAT_NOT_APPLIED","message":"Bullets or numbering added in Word are not applied; the text is applied with the form's own paragraph format."}]
    except Exception:
        list_warning=[]
    report = {"ok":True,"mode":"B","path":"strict","fidelity":"template_patched","published":True,"output_path":str(out),
            "template_sha256":manifest["template_sha256"],"changes":{**_report_thread_update(thread_update, list_warning),"patched":applied,"rows_inserted":inserted_rows,"rows_deleted":deleted_rows,"paragraphs_inserted":inserted_paras,"unapplied_structural":len(issues)},
            "unapplied":issues,"verification":verification,
            "warnings":([{"code":"LAYOUT_CACHE_UNVERIFIED","message":"Edited paragraphs retain source layout caches; rendering has not been verified."}] if layout_cache_unverified else []) + ([{"code":"FORMATTING_CHANGE_NOT_APPLIED","message":"Formatting changes are not applied to the template.","parts":formatting_changes}] if formatting_changes else []) + ([{"code":"DRAWING_FALLBACK_NOT_APPLIED","message":"Drawing Choice and fallback text and bookmarks were checked; fallback geometry and embedded fallback data are not applied or independently compared. Template drawings are retained.","count":selected_alternates}] if selected_alternates else []) + ([{"code":"UNCHANGED_HYPERLINK_ANCHOR_RECOVERED","message":"Word moved or removed a bookmark while converting an unchanged hyperlink into a field; its location, text and target were verified.","count":len(recovered_hyperlink_anchors)}] if recovered_hyperlink_anchors else []) + ([{"code":"CHECKBOX_ANCHOR_RECOVERED","message":"Word removed a bookmark around a single checkbox; its cell, neighboring anchors and geometry were verified.","count":len(recovered_checkboxes)}] if recovered_checkboxes else []) + list_warning + row_height_warnings(exact_rows)}
    return _equation_result(report, equation_plan)


def _format_edits(baseline_norm, current_norm, names, expected_parts, parts):
    """Anchored paragraphs whose formatting the user changed (names, sorted).

    Any failure means "not detected": the strict path then behaves as before.
    """
    if __package__:
        from .hwpx_align import formatting_edits
    else:
        from hwpx_align import formatting_edits
    try:
        def styles(data):
            return _parse(data) if data else None
        current_styles = parts["word/styles.xml"] if "word/styles.xml" in parts else None
        found = formatting_edits(baseline_norm, current_norm, names,
                                 styles(expected_parts.get("word/styles.xml")), styles(current_styles))
    except Exception:   # detection only: on any failure the strict path keeps its result
        return []
    return sorted(found)


def _aligned(raw_template, baseline_data, main_bytes, expected_parts, relmaps, records, package_issues,
             allow_partial, story_parts=None, apply_picture_edits=False, *, legacy_form_pagination=False, legacy_layout=False,
             legacy_float_spacing=False):
    if __package__:
        from .hwpx_align import run_aligned, AlignmentUnavailable
    else:
        from hwpx_align import run_aligned, AlignmentUnavailable
    try:
        return run_aligned(raw_template=raw_template, baseline_data=baseline_data, main_bytes=main_bytes,
                           expected_parts=expected_parts, relmaps=relmaps, records=records,
                           package_issues=package_issues, allow_partial=allow_partial, parse=_parse,
                           story_parts=story_parts, apply_picture_edits=apply_picture_edits,
                           legacy_form_pagination=legacy_form_pagination, legacy_layout=legacy_layout,
                           legacy_float_spacing=legacy_float_spacing)
    except AlignmentUnavailable as exc:
        if exc.reason and exc.items:
            # Content the alignment path cannot read: refuse in both modes rather
            # than fall back to a path that would also not see it.
            return {"status": "refuse", "unapplied": exc.items, "formatting_not_applied": [], "warnings": []}
        return None


# Refusals of the alignment path that --allow-partial must not bypass.
_ALIGNED_HARD_REFUSALS = {"TEXT_NOT_CONSERVED", "CONTENT_NOT_MODELLED", "ALIGNMENT_FAILED",
                          "VERTICAL_MERGE_STRUCTURE_MISMATCH"}


def _aligned_failure(exc):
    if __package__:
        from .hwpx_align import failure_item
    else:
        from hwpx_align import failure_item
    return {"status": "refuse", "unapplied": [failure_item(exc)], "formatting_not_applied": [], "warnings": []}


def _finalize_thread_update(data, plan):
    if not plan:
        return data
    if __package__:
        from .comment_threads import finish_update
    else:
        from comment_threads import finish_update
    return finish_update(data, plan)


def _report_thread_update(plan, warnings):
    if plan and plan.get('resave_warning'):
        risk = plan['resave_warning']
        warnings.append({'code': risk['code'], 'message': risk['detail']})
    if plan and plan.get('recovered_detached'):
        count = plan['recovered_detached']
        warnings.append({"code": "DETACHED_REPLIES_RECOVERED", "count": count,
                         "message": "The original HWPX supplied the missing detached Word replies."})
        return {"replies_recovered": count}
    if not plan or not plan['changes']:
        return {}
    warnings.append({"code": "COMMENT_THREADS_UPDATED",
                     "message": "Reply text and resolution state are auxiliary Word data in the HWPX package. "
                                "They are not native Hancom thread controls."})
    return plan['changes']


def _publish_aligned(aligned, out, overwrite, manifest, legacy_issues, selected_alternates,
                     recovered_hyperlink_anchors, recovered_checkboxes, protected, *, thread_update=None):
    verification = {}
    def gate(path):
        nonlocal verification
        verification = verify_hwpx(path)
        return verification
    unapplied = aligned["unapplied"]
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        data = _finalize_thread_update(aligned["data"], thread_update)
        publish_hwpx(data, out, verify=gate, overwrite=overwrite, protected=protected)
    except Exception as exc:
        return {**_result("VERIFY_FAILED", str(exc), out, unapplied), "verification": verification, "path": "aligned"}
    stats = aligned["stats"]
    warnings = list(aligned["warnings"])
    if selected_alternates:
        warnings.append({"code": "DRAWING_FALLBACK_NOT_APPLIED", "message": "Drawing Choice and fallback text and bookmarks were checked; fallback geometry and embedded fallback data are not applied or independently compared. Template drawings are retained.", "count": selected_alternates})
    if recovered_hyperlink_anchors:
        warnings.append({"code": "UNCHANGED_HYPERLINK_ANCHOR_RECOVERED", "message": "Word moved or removed a bookmark while converting an unchanged hyperlink into a field; its location, text and target were verified.", "count": len(recovered_hyperlink_anchors)})
    if recovered_checkboxes:
        warnings.append({"code": "CHECKBOX_ANCHOR_RECOVERED", "message": "Word removed a bookmark around a single checkbox; its cell, neighboring anchors and geometry were verified.", "count": len(recovered_checkboxes)})
    added = {}
    if aligned.get("formatting_applied"):
        added["formatting_applied"] = aligned["formatting_applied"]
    if stats.get("tables_inserted"):
        added["tables_inserted"] = stats["tables_inserted"]
    moved = {"rows_reordered": stats["rows_reordered"]} if stats.get("rows_reordered") else {}
    moved.update(_report_thread_update(thread_update, warnings))
    return {**added, "ok": True, "mode": "B", "path": "aligned",
            "fidelity": "template_patched_partial" if unapplied else "template_patched",
            "published": True, "output_path": str(out), "template_sha256": manifest["template_sha256"],
            "changes": {**moved, "patched": stats["text"], "rows_inserted": stats["rows_inserted"], "rows_deleted": stats["rows_deleted"],
                        "paragraphs_inserted": stats["paragraphs_inserted"], "unapplied_structural": len(unapplied)},
            "applied": {**moved, "text": stats["text"], "paragraphs_inserted": stats["paragraphs_inserted"],
                        "paragraphs_deleted": stats["paragraphs_deleted"], "rows_inserted": stats["rows_inserted"],
                        "rows_deleted": stats["rows_deleted"]},
            "unapplied": unapplied,
            "not_applied": [{"kind": x.get("kind"), "reason": x.get("reason"), "where": x.get("where"), "excerpt": x.get("excerpt", "")} for x in unapplied],
            "formatting_not_applied": aligned.get("formatting_not_applied", []),
            "strict_path_unapplied": legacy_issues, "verification": verification, "warnings": warnings,
            "conservation": aligned.get("gate", {})}
