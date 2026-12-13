"""Word-save normalization and conservative OPC package validation for Mode B.

Policy: metadata/settings/font tables/themes and unrelated custom XML are
ignored; styles and numbering are compared for advisory formatting warnings;
headers, footers, comments and notes are compared semantically and block on
changes. New notes are ignored only when they contain separators alone. Media
and all other non-metadata parts remain protected. Every declaration and
relationship is validated before any part is ignored.
"""
from __future__ import annotations

import copy
import hashlib
import posixpath
import re
from urllib.parse import unquote, urlsplit
from lxml import etree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
C = 'http://schemas.openxmlformats.org/package/2006/content-types'
XML = 'http://www.w3.org/XML/1998/namespace'
HYPERLINK = '{%s}hyperlink' % W
LINK_ANCHOR = '{%s}anchor' % W
REL_ID = '{%s}id' % R
EXTERNAL_HYPERLINK = R + '/hyperlink'
EXT = ('http://schemas.microsoft.com/office/word/2010/wordml',
       'http://schemas.microsoft.com/office/word/2012/wordml',
       'http://schemas.microsoft.com/office/word/2018/wordml',
       'http://schemas.microsoft.com/office/word/2016/wordml',
       'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing')


def parse(data):
    if len(data) > 64 * 1024 * 1024:
        raise ValueError('XML part exceeds 64 MiB')
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False))
    if root.getroottree().docinfo.doctype or any(isinstance(x, ET._Entity) for x in root.iter()):
        raise ValueError('DTD or entity in XML part')
    return root


def custom_roots(parts, tag):
    result = []
    for name in parts:
        if not name.startswith('customXml/') or '/_rels/' in name or not name.lower().endswith('.xml'):
            continue
        # Other arbitrary custom XML is not trusted or required to be well formed.
        data = parts[name]
        try:
            root = parse(data)
        except (ET.XMLSyntaxError, ValueError):
            continue
        if root.tag == tag:
            result.append(name)
    return result


def _safe_path(path):
    try:
        value = unquote(path, errors='strict')
    except (UnicodeError, ValueError):
        raise ValueError('Invalid encoded OPC path')
    if (not value or '\\' in value or '\x00' in value or '?' in value or '#' in value
            or any(p in ('', '.', '..') for p in value.split('/'))):
        raise ValueError('Invalid OPC path: ' + path)
    return value


def _target(source, target):
    if urlsplit(target).scheme or target.startswith('//') or '\\' in target:
        raise ValueError('Invalid internal relationship target')
    value = unquote(target, errors='strict')
    if '?' in value or '#' in value or '\x00' in value:
        raise ValueError('Invalid internal relationship target')
    base = [] if value.startswith('/') else source.split('/')[:-1]
    for part in value.lstrip('/').split('/'):
        if part == '..':
            if not base: raise ValueError('Relationship escapes package')
            base.pop()
        elif part and part != '.':
            base.append(part)
    return _safe_path('/'.join(base))


def _source(name):
    if name == '_rels/.rels': return ''
    if '/_rels/' not in name or not name.endswith('.rels'):
        raise ValueError('Invalid relationship part location')
    directory, filename = name.rsplit('/_rels/', 1)
    return directory + '/' + filename[:-5]


def validate(parts):
    names = set(parts)
    for name in names:
        _safe_path(name.rstrip('/'))
    ct = parse(parts['[Content_Types].xml'])
    if ct.tag != '{%s}Types' % C or ct.attrib: raise ValueError('Invalid content types root')
    defaults, overrides = {}, {}
    for n in ct:
        if n.tag == '{%s}Default' % C and set(n.attrib) == {'Extension', 'ContentType'} and not len(n):
            key = n.get('Extension').lower(); dest = defaults
        elif n.tag == '{%s}Override' % C and set(n.attrib) == {'PartName', 'ContentType'} and not len(n):
            path = n.get('PartName')
            if not path.startswith('/'): raise ValueError('Invalid content type path')
            key = _safe_path(path[1:]); dest = overrides
            if key not in names: raise ValueError('Dangling content type override')
        else: raise ValueError('Invalid content type declaration')
        if not key or not n.get('ContentType') or key in dest: raise ValueError('Duplicate content type declaration')
        dest[key] = n.get('ContentType')
    types = {}
    for name in names - {'[Content_Types].xml'}:
        if name.endswith('/'): continue
        ext = name.rsplit('.', 1)[-1].lower() if '.' in name else ''
        typ = overrides.get(name, defaults.get(ext))
        if not typ: raise ValueError('Missing content type: ' + name)
        types[name] = typ
    rels = {}
    for name in sorted(n for n in names if n.endswith('.rels')):
        source = _source(name)
        if source and source not in names: raise ValueError('Relationship source missing')
        root = parse(parts[name])
        if root.tag != '{%s}Relationships' % P or root.attrib: raise ValueError('Invalid relationships root')
        current = {}; seen_targets = set()
        for n in root:
            if n.tag != '{%s}Relationship' % P or len(n) or not {'Id','Type','Target'} <= set(n.attrib) or set(n.attrib)-{'Id','Type','Target','TargetMode'}:
                raise ValueError('Invalid relationship')
            ident, typ, target = n.get('Id'), n.get('Type'), n.get('Target')
            mode = n.get('TargetMode', 'Internal')
            if not ident or not typ or not target or ident in current or mode not in ('External','Internal'):
                raise ValueError('Invalid or duplicate relationship')
            if mode == 'Internal':
                target = _target(source, target)
                if target not in names: raise ValueError('Dangling relationship target: ' + target)
            if typ.rsplit('/',1)[-1] == 'customXml' and mode == 'External':
                raise ValueError('External custom XML relationship')
            signature = (typ,target,mode)
            # Word can emit several IDs for the same external hyperlink. They
            # mean the same target, unlike duplicated internal relationships.
            if signature in seen_targets and not (typ == R + '/hyperlink' and mode == 'External'):
                raise ValueError('Duplicate relationship target')
            seen_targets.add(signature)
            current[ident] = (typ, target, mode)
        rels[source] = current
    return types, rels


def ignored(name):
    return (name.startswith('docProps/') or name.startswith('customXml/') or
            name in {'word/settings.xml', 'word/webSettings.xml', 'word/fontTable.xml',
                     'word/stylesWithEffects.xml'} or name.startswith('word/theme/'))


def separators_only(data):
    root = parse(data)
    if root.tag not in ('{%s}footnotes' % W, '{%s}endnotes' % W): return False
    note = '{%s}%s' % (W, 'footnote' if root.tag.endswith('footnotes') else 'endnote')
    allowed = {'footnotes','endnotes','footnote','endnote','p','pPr','r','rPr','spacing','separator','continuationSeparator'}
    if not len(root): return False
    for child in root:
        if child.tag != note or child.get('{%s}type' % W) not in ('separator','continuationSeparator'):
            return False
        if not any(x.tag in ('{%s}separator' % W,'{%s}continuationSeparator' % W) for x in child.iter()): return False
    for x in root.iter():
        if not isinstance(x.tag, str) or not x.tag.startswith('{%s}' % W) or x.tag.split('}')[-1] not in allowed:
            return False
        if (x.text or '').strip() or (x.tail or '').strip(): return False
        if x.tag.endswith('}rPr') and len(x): return False
        if x.tag.endswith('}pPr') and any(c.tag != '{%s}spacing' % W or len(c) for c in x): return False
    return True


def normalize(root, *, formatting=False, relmap=None, hyperlink_fragments=None):
    """Normalize known Word serialization noise on a copy, never user content."""
    root = copy.deepcopy(root)
    for x in list(root.iter()):
        if not isinstance(x.tag, str): continue
        if hyperlink_fragments and x.tag == HYPERLINK:
            fragment = hyperlink_fragments.get(x.get(REL_ID))
            if fragment is not None and x.get(LINK_ANCHOR) == fragment:
                del x.attrib[LINK_ANCHOR]
        if x.tag in ('{%s}proofErr' % W, '{%s}lastRenderedPageBreak' % W) or (formatting and x.tag == '{%s}latentStyles' % W):
            parent = x.getparent()
            if parent is not None:
                parent.remove(x)
                if x.tag == '{%s}lastRenderedPageBreak' % W and parent.tag == '{%s}r' % W and not len(parent) and not parent.attrib and parent.getparent() is not None:
                    parent.getparent().remove(parent)
            continue
        for key in list(x.attrib):
            ns, local = (key[1:].split('}',1) if key.startswith('{') else ('',key))
            if (ns == W and local.startswith('rsid')) or ns in EXT or (ns == XML and local == 'space'):
                del x.attrib[key]
            elif ns == 'http://schemas.openxmlformats.org/markup-compatibility/2006' and local == 'Ignorable':
                del x.attrib[key]
            elif relmap is not None and ns == R and x.attrib[key] in relmap:
                x.attrib[key] = relmap[x.attrib[key]]
        if (x.text or '').strip() == '' and x.tag != '{%s}t' % W: x.text = None
        if (x.tail or '').strip() == '': x.tail = None
    if formatting:
        # Top-level style and numbering definitions are keyed, not positional.
        root[:] = sorted(root, key=lambda x: (x.tag, x.get('{%s}styleId'%W,''),
                                              x.get('{%s}abstractNumId'%W,''), x.get('{%s}numId'%W,'')))
    return root


def row_height_warnings(count):
    if not count:
        return []
    return [{"code": "ROW_HEIGHT_RULE_NOT_PRESERVED", "count": count,
             "message": "Inserted row heights were copied. Word's exact height rule becomes a minimum height on re-conversion."}]


def document_view(root, *, row_heights=None):
    """Ignore visual formatting, while retaining structural and content nodes.

    Word rewrites style inheritance and run formatting even on an untouched save.
    The template supplies formatting on output; page/section controls, table
    geometry, object references and all text remain in the comparison.
    """
    root = copy.deepcopy(root)
    t = lambda name: '{%s}%s' % (W,name)
    drawing='http://schemas.openxmlformats.org/drawingml/2006/main'
    wps='http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
    wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    for x in list(root.iter()):
        if x.getparent() is None: continue
        if x.tag == '{%s}xfrm' % drawing:
            for key in ('flipH','flipV'):
                if x.get(key)=='0': x.attrib.pop(key)
        elif x.tag in ('{%s}fillToRect' % drawing, '{%s}srcRect' % drawing):
            for key in ('l','t','r','b'):
                if x.get(key)=='0': x.attrib.pop(key)
        elif x.tag == '{%s}effectExtent' % wp and set(x.attrib) <= {'l','t','r','b'} and all(x.get(k,'0')=='0' for k in ('l','t','r','b')):
            x.getparent().remove(x)
        elif x.tag == '{%s}cNvPr' % wps and set(x.attrib)=={'id','name'} and x.get('name')=='Text Box '+x.get('id','') and not len(x):
            x.getparent().remove(x)
        elif x.tag == t('rPr'):
            if not any(c.tag == t('rPrChange') for c in x):
                x.getparent().remove(x)
        elif x.tag == t('pPr'):
            visual = {'pStyle','keepNext','keepLines','widowControl','numPr','suppressLineNumbers',
                      'pBdr','shd','tabs','suppressAutoHyphens','kinsoku','wordWrap','overflowPunct',
                      'topLinePunct','autoSpaceDE','autoSpaceDN','bidi','adjustRightInd','snapToGrid',
                      'spacing','ind','contextualSpacing','mirrorIndents','suppressOverlap','jc',
                      'textDirection','textAlignment','textboxTightWrap','outlineLvl','divId',
                      'cnfStyle','rPr','framePr'}
            for c in list(x):
                if c.tag.startswith('{%s}' % W) and c.tag.split('}')[-1] in visual:
                    x.remove(c)
                elif c.tag == t('pageBreakBefore'):
                    val = c.get(t('val'), '1')
                    if val in ('0','false','off'): x.remove(c)
                    else: c.attrib.clear()
            if not len(x) and not x.attrib: x.getparent().remove(x)
        elif x.tag == t('tblPr'):
            for c in list(x):
                if c.tag in (t('jc'),t('tblLook'),t('tblCellMar')): x.remove(c)
        elif x.tag == t('trPr'):
            # Keep the comparison unchanged. Only newly inserted rows use the
            # explicit height, keyed by the actual row before any alignment.
            if row_heights is not None and x.getparent().tag == t('tr'):
                heights = x.findall(t('trHeight'))
                if len(heights) == 1:
                    rule = heights[0].get(t('hRule'), 'atLeast')
                    value = heights[0].get(t('val'), '').strip()
                    if (rule in ('exact', 'atLeast') and len(value) <= 9 and value.isascii()
                            and value.isdigit() and 0 < int(value) <= 31680):
                        row_heights[x.getparent()] = (5 * int(value), rule == 'exact')
            for c in list(x):
                if c.tag in (t('jc'),t('trHeight')): x.remove(c)
            x[:] = sorted(x, key=lambda c:c.tag)
            if not len(x) and not x.attrib: x.getparent().remove(x)
        elif x.tag == t('tcMar'):
            x.getparent().remove(x)
        elif x.tag == t('trHeight') and x.get(t('hRule')) == 'atLeast':
            x.attrib.pop(t('hRule'))
        elif x.tag == t('vMerge') and x.get(t('val')) == 'continue':
            x.attrib.pop(t('val'))
        elif x.tag == t('vAlign') and x.get(t('val')) == 'top':
            x.getparent().remove(x)
        elif x.tag == t('shd') and x.get(t('color')) == 'auto':
            x.attrib.pop(t('color'))
        elif x.tag == t('pgSz') and x.get(t('orient')) == 'portrait':
            x.attrib.pop(t('orient'))
        elif x.tag == t('cols'):
            for attr, default in (('num','1'),('equalWidth','1')):
                if x.get(t(attr)) == default: x.attrib.pop(t(attr))
        elif x.tag in (t('top'),t('bottom'),t('left'),t('right'),t('insideH'),t('insideV'),t('tl2br'),t('tr2bl')):
            if x.get(t('space')) == '0': x.attrib.pop(t('space'))
    for table in root.iter(t('tbl')):
        _collapse_unused_grid_boundaries(table)
        rows=table.findall(t('tr')); grid=table.find(t('tblGrid'))
        if len(rows)!=1 or grid is None: continue
        cells=rows[0].findall(t('tc'))
        cols=grid.findall(t('gridCol'))
        if len(cols)!=len(grid) or any(set(c.attrib)!={t('w')} or len(c) or (c.text or '').strip() or (c.tail or '').strip() for c in cols): continue
        if len(cells)!=1 or len(cols)<2: continue
        props=cells[0].find(t('tcPr'))
        span=props.find(t('gridSpan')) if props is not None else None
        if span is None or span.get(t('val'))!=str(len(cols)) or any(not c.get(t('w'),'').isdigit() for c in cols): continue
        if set(span.attrib)!={t('val')} or len(span) or (span.text or '').strip() or (span.tail or '').strip(): continue
        if props.find(t('vMerge')) is not None: continue
        width=sum(int(c.get(t('w'))) for c in cols)
        cellwidth=props.find(t('tcW'))
        if cellwidth is None or cellwidth.get(t('type'))!='dxa' or cellwidth.get(t('w'))!=str(width): continue
        for col in list(grid): grid.remove(col)
        ET.SubElement(grid,t('gridCol'),{t('w'):str(width)})
        props.remove(span)
    # A Word-only visual property may have been the sole child of a property
    # container. Empty containers carry no remaining structure or attributes.
    for node in list(root.iter()):
        if (node.tag in (t('trPr'),t('tcPr'),t('tblPr')) and not len(node) and
                not node.attrib and not (node.text or '').strip() and node.getparent() is not None):
            node.getparent().remove(node)
    for p in root.iter(t('p')):
        # Word can move a break and neighboring text into a single run. Keep
        # each non-text node and its order while making run boundaries neutral.
        for run in list(p):
            if run.tag == t('r') and not run.attrib and len(run) > 1 and any(c.tag != t('t') for c in run):
                pos=p.index(run)
                for child in list(run):
                    run.remove(child); replacement=ET.Element(t('r')); replacement.append(child)
                    p.insert(pos,replacement); pos+=1
                p.remove(run)
        # A Word save renumbers bookmarks and may move their boundaries within
        # their own paragraph. Never move a bookmark to a different paragraph.
        starts = [m for m in p if m.tag == t('bookmarkStart') and m.get(t('name'),'').startswith('Db')]
        for mark in starts:
            ident = mark.get(t('id')); name = mark.get(t('name'))
            ends = [m for m in p if m.tag == t('bookmarkEnd') and m.get(t('id')) == ident]
            if len(ends) == 1:
                p.remove(mark); p.remove(ends[0]); mark.set(t('id'),name); ends[0].set(t('id'),name)
                pos = 1 if len(p) and p[0].tag == t('pPr') else 0
                p.insert(pos,mark); p.append(ends[0])
        previous = None
        for child in list(p):
            if (child.tag == t('r') and not child.attrib and
                    all(c.tag == t('t') and not c.attrib and not len(c) and not (c.tail or '').strip() for c in child)):
                value = ''.join(c.text or '' for c in child)
                if not value:
                    p.remove(child)
                    continue
                if previous is not None:
                    first=previous.find(t('t'))
                    first.text = (first.text or '') + value
                    p.remove(child)
                else:
                    for c in list(child): child.remove(c)
                    ET.SubElement(child,t('t')).text=value
                    previous=child
            else:
                previous=None
    return root


def _collapse_unused_grid_boundaries(table):
    """Canonicalize only grid boundaries used by no cell in any table row."""
    t=lambda name:'{%s}%s' % (W,name)
    grid=table.find(t('tblGrid')); rows=table.findall(t('tr'))
    if grid is None or not rows: return
    try:
        cols=grid.findall(t('gridCol'))
        if len(cols)!=len(grid) or any(set(c.attrib)!={t('w')} or len(c) or (c.text or '').strip() or (c.tail or '').strip() for c in cols): return
        widths=[int(c.get(t('w'))) for c in cols]
        if not widths or any(w<=0 for w in widths): return
        used={0,len(widths)}; descriptions=[]
        for row in rows:
            pr=row.find(t('trPr'))
            if pr is not None and any(pr.find(t(n)) is not None for n in ('gridBefore','gridAfter')): return
            cursor=0
            for cell in row.findall(t('tc')):
                props=cell.find(t('tcPr'))
                if props is None: return
                span=props.find(t('gridSpan'))
                if span is not None and (set(span.attrib)!={t('val')} or len(span) or (span.text or '').strip() or (span.tail or '').strip()): return
                n=int(span.get(t('val'))) if span is not None else 1
                if n<1 or cursor+n>len(widths): return
                used.update((cursor,cursor+n)); descriptions.append((props,span,cursor,cursor+n));cursor+=n
            if cursor!=len(widths): return
        keep=sorted(used)
        if len(keep)==len(widths)+1: return
        # The operation changes only representation: each old/new boundary is
        # identical, and existing tcW, vMerge and all other cell data survive.
        for c in list(grid): grid.remove(c)
        for start,end in zip(keep,keep[1:]):
            ET.SubElement(grid,t('gridCol'),{t('w'):str(sum(widths[start:end]))})
        for props,span,start,end in descriptions:
            n=keep.index(end)-keep.index(start)
            if span is not None: props.remove(span)
            if n>1:
                pos=0
                tcw=props.find(t('tcW'))
                if tcw is not None: pos=props.index(tcw)+1
                props.insert(pos,ET.Element(t('gridSpan'),{t('val'):str(n)}))
    except (TypeError,ValueError): return


def select_alternates(root, *, return_count=False):
    """Select a Word drawing choice only after checking its VML text fallback.

    Unsupported or divergent alternatives remain intact and therefore block.
    Both text and bookmark association are checked per textbox paragraph.
    """
    root=copy.deepcopy(root); selected=0
    mc='http://schemas.openxmlformats.org/markup-compatibility/2006'
    vml='urn:schemas-microsoft-com:vml'
    office='urn:schemas-microsoft-com:office:office'
    w10='urn:schemas-microsoft-com:office:word'
    t=lambda s:'{%s}%s' % (W,s)
    def paragraphs(branch):
        result=[]
        for p in branch.iter(t('p')):
            marks=[m.get(t('name')) for m in p.iter(t('bookmarkStart')) if m.get(t('name'),'').startswith('Db')]
            text=''.join(n.text or '' for n in p.iter(t('t')))
            controls=[(n.tag,tuple(sorted(n.attrib.items())),n.text or '') for n in p.iter()
                      if n.tag in (t('tab'),t('br'),t('fldChar'),t('instrText'),t('drawing'),t('object'),t('pict'))]
            result.append((tuple(marks),text,tuple(controls)))
        return result
    for alt in list(root.iter('{%s}AlternateContent' % mc)):
        if len(alt)!=2 or alt[0].tag!='{%s}Choice' % mc or alt[1].tag!='{%s}Fallback' % mc: continue
        choice, fallback=alt
        if len(choice)!=1 or choice[0].tag!=t('drawing') or len(fallback)!=1 or fallback[0].tag!=t('pict'): continue
        if paragraphs(choice)!=paragraphs(fallback): continue
        # Reject non-text objects in the VML fallback; shape display properties
        # are visual formatting, while image/OLE payloads must remain protected.
        safe_vml={'group','shape','shapetype','stroke','path','fill','textbox','shadow'}
        safe_w={ 'pict','txbxContent','p','pPr','rPr','r','t','bookmarkStart','bookmarkEnd',
                 'pStyle','spacing','jc','rFonts','b','i','color','sz','szCs','rStyle','u',
                 'ind','keepNext','keepLines','widowControl','strike','highlight','shd',
                 'vertAlign','position','kern','lang','noProof','caps','smallCaps','vanish',
                 'w','fitText','outline','shadow','effect','spacing','textDirection'}
        bad=False
        for n in fallback.iter():
            if not isinstance(n.tag,str): bad=True; break
            ns,local=n.tag[1:].split('}',1) if n.tag.startswith('{') else ('',n.tag)
            if ns==vml and local in safe_vml: continue
            if ns==W and local in safe_w: continue
            if ns==w10 and local=='anchorlock': continue
            if ns==mc and local=='Fallback': continue
            bad=True; break
        if bad: continue
        parent=alt.getparent()
        if parent is None: continue
        pos=parent.index(alt); parent.remove(alt)
        for node in list(choice):
            choice.remove(node); parent.insert(pos,node); pos+=1
        selected+=1
    return (root,selected) if return_count else root




def equivalent(a, b, formatting=False):
    return semantic(normalize(parse(a), formatting=formatting)) == semantic(normalize(parse(b), formatting=formatting))


def semantic(x):
    if not isinstance(x.tag, str):
        return ('processing-instruction',x.target,x.text or '') if isinstance(x, ET._ProcessingInstruction) else ('comment',x.text or '')
    value = x.text or ''
    if x.tag != '{%s}t' % W and not value.strip(): value = ''
    return (x.tag, tuple(sorted(x.attrib.items())), value,
            tuple((semantic(c), c.tail if (c.tail or '').strip() else '') for c in x))


def merge_text_runs(root):
    """Join adjacent identically formatted text runs without changing text."""
    r, pr, text = ('{%s}%s' % (W, s) for s in ('r','rPr','t'))
    for parent in root.iter():
        previous = None; previous_style = None
        for child in list(parent):
            if child.tag != r or any(c.tag not in (pr,text) for c in child):
                previous=None; previous_style=None; continue
            props=child.find(pr)
            style=(tuple(sorted(child.attrib.items())),semantic(props) if props is not None else None)
            nodes=child.findall(text)
            if not nodes or any(n.attrib or len(n) or (n.tail or '').strip() for n in nodes):
                previous=None; previous_style=None; continue
            value=''.join(n.text or '' for n in nodes)
            for n in nodes[1:]: child.remove(n)
            nodes[0].text=value
            if previous is not None and style == previous_style:
                first=previous.find(text); first.text=(first.text or '')+value
                parent.remove(child)
            else:
                previous,previous_style=child,style
    return root


def normalize_fields(root):
    """Unify a simple field with Word's equivalent five-run field syntax."""
    t=lambda s:'{%s}%s' % (W,s)
    for f in root.iter(t('fldSimple')):
        if f.get(t('instr')) is not None:
            f.set(t('instr'),' '.join(f.get(t('instr')).split()))
    def one(run, tag):
        if run.tag != t('r') or run.attrib: return None
        nodes=[c for c in run if c.tag != t('rPr')]
        if len(nodes)!=1 or nodes[0].tag != t(tag) or len(nodes[0]) or (nodes[0].tail or '').strip(): return None
        node=nodes[0]
        if tag == 'fldChar' and (set(node.attrib)!={t('fldCharType')} or (node.text or '').strip()): return None
        if tag == 'instrText' and node.attrib: return None
        return node
    for parent in root.iter():
        i=0
        while i < len(parent):
            begin=one(parent[i],'fldChar')
            if begin is None or begin.get(t('fldCharType'))!='begin':
                i+=1; continue
            j=i+1; instructions=[]
            while j<len(parent):
                node=one(parent[j],'instrText')
                if node is None: break
                instructions.append(node.text or ''); j+=1
            sep=one(parent[j],'fldChar') if j<len(parent) else None
            if not instructions or sep is None or sep.get(t('fldCharType'))!='separate':
                i+=1; continue
            result_start=j+1; j=result_start
            while j<len(parent):
                end=one(parent[j],'fldChar')
                if end is not None: break
                if (parent[j].tag!=t('r') or parent[j].attrib or
                        any(c.tag not in (t('rPr'),t('t')) or (c.tag==t('t') and (c.attrib or len(c))) for c in parent[j])): break
                j+=1
            end=one(parent[j],'fldChar') if j<len(parent) else None
            if end is None or end.get(t('fldCharType'))!='end':
                i+=1; continue
            f=ET.Element(t('fldSimple'),{t('instr'):' '.join(''.join(instructions).split())})
            for node in list(parent)[result_start:j]:
                parent.remove(node); f.append(node)
            for _ in range(3+len(instructions)):
                parent.remove(parent[i])
            parent.insert(i,f); i+=1
    return root


# Check raw stories before document_view removes paragraph marks and formatting.
# The trackRevisions setting alone does not mean any edit remains unresolved.
_REVISION_TAGS = frozenset('{%s}%s' % (W, local) for local in (
    'ins', 'del', 'delText', 'delInstrText', 'moveFrom', 'moveTo',
    'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
    'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd',
    'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd', 'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd',
    'rPrChange', 'pPrChange', 'sectPrChange', 'numberingChange',
    'tblPrChange', 'tblPrExChange', 'tblGridChange', 'trPrChange', 'tcPrChange',
    'cellIns', 'cellDel', 'cellMerge',
)) | frozenset('{http://schemas.microsoft.com/office/word/2010/wordml}' + local for local in (
    'conflictIns', 'conflictDel', 'customXmlConflictInsertionRangeStart', 'customXmlConflictInsertionRangeEnd',
    'customXmlConflictDeletionRangeStart', 'customXmlConflictDeletionRangeEnd',
))


def has_tracked_changes(root):
    return any(node.tag in _REVISION_TAGS for node in root.iter())


def _canonical_notes(expected, actual, er, ar, issues):
    """Prove a bijection using reference order, then compare the complete XML."""
    main = 'word/document.xml'
    kinds = {'word/' + k + 's.xml': k for k in ('footnote', 'endnote', 'comment')}
    if not issues or any(i['reason'] != 'UNREPRESENTED_PART_CHANGE' or i.get('part') not in kinds
                         for i in issues):
        return {}
    parts = {i['part'] for i in issues}
    if not parts <= expected.keys() or not parts <= actual.keys():
        return {}
    # Extended comments and references from other stories can own additional
    # identities. Do not infer a mapping outside the generated main story.
    if any(n.startswith(('word/comments', 'word/people')) and n != 'word/comments.xml' for n in actual):
        return {}
    for rels in (er, ar):
        links = [(src, typ, target, mode) for src, values in rels.items()
                 for typ, target, mode in values.values()]
        for part in parts:
            rel = R + '/' + kinds[part] + 's'
            if [v for v in links if v[1] == rel or v[2] == part] != [(main, rel, part, 'Internal')]:
                return {}
    w = '{%s}' % W
    ident = w + 'id'
    markers = [w + kinds[n] + 'Reference' for n in parts]
    if 'word/comments.xml' in parts:
        markers += [w + 'commentRangeStart', w + 'commentRangeEnd']
    for name in actual:
        if name in kinds or (name.startswith(('word/header', 'word/footer')) and name.endswith('.xml')):
            if next(parse(actual[name]).iter(*markers), None) is not None:
                return {}
    old, new = parse(expected[main]), parse(actual[main])
    for part in parts:
        kind = kinds[part]
        ref = w + kind + 'Reference'
        before = [n.get(ident) for n in old.iter(ref)]
        after = [n.get(ident) for n in new.iter(ref)]
        if (not before or len(before) != len(after) or len(set(before)) != len(before)
                or len(set(after)) != len(after)
                or any(not re.fullmatch('0|[1-9][0-9]*', i or '') for i in before + after)):
            return {}
        inverse = dict(zip(after, before))
        tags = [ref]
        if kind == 'comment':
            tags += [w + 'commentRangeStart', w + 'commentRangeEnd']
        for tag in tags:
            nodes = list(new.iter(tag))
            if len(nodes) != len(inverse) or {n.get(ident) for n in nodes} != inverse.keys():
                return {}
            for node in nodes:
                node.set(ident, inverse[node.get(ident)])
        original, edited = parse(expected[part]), parse(actual[part])
        def entries(root):
            return [n for n in root.findall(w + kind) if n.get(w + 'type', 'normal') == 'normal']
        previous, current = entries(original), entries(edited)
        if (len(previous) != len(before) or len(current) != len(after)
                or {n.get(ident) for n in previous} != set(before)
                or {n.get(ident) for n in current} != set(after)
                or len({n.get(ident) for n in edited}) != len(edited)):
            return {}
        indexed = {inverse[n.get(ident)]: n for n in current}
        # Reorder only normal entries. Separators keep their IDs and slots.
        ordered = iter(indexed[n.get(ident)] for n in previous)
        slots = set(current)
        for key, node in indexed.items():
            node.set(ident, key)
        edited[:] = [next(ordered) if n in slots else n for n in edited]
        if semantic(original) != semantic(edited):
            return {}
    # Other paragraphs may contain independent text edits. Leave the edited
    # text intact for the ordinary anchor checks, including protected objects.
    for a, b in zip(old.iter(w + 'p'), new.iter(w + 'p')):
        if next(a.iter(*markers), None) is None:
            for x, y in zip(a.iter(w + 't'), b.iter(w + 't')):
                x.text = y.text
    if semantic(old) != semantic(new):
        return {}
    return {main: ET.tostring(new, encoding='UTF-8'), **{p: expected[p] for p in parts}}


def _same_comments_extension(expected, actual):
    """Allow only XML declaration changes in the generated UTF-8 extension.

    normalize() strips Word extension attributes, including parent and done.
    Compare all remaining bytes instead, including comments and instructions.
    """
    declaration = br'\A<\?xml[ \t\r\n]+version[ \t\r\n]*=[^<>?]*\?>(?:\r\n?|\n)?'
    if re.sub(declaration, b'', expected, count=1) != re.sub(declaration, b'', actual, count=1):
        return False
    try:
        for data in (expected, actual):
            root = parse(data)
            info = root.getroottree().docinfo
            if (root.tag != '{http://schemas.microsoft.com/office/word/2012/wordml}commentsEx'
                    or info.xml_version != '1.0' or info.encoding.upper() != 'UTF-8'):
                return False
    except (ET.XMLSyntaxError, ValueError):
        return False
    return True


def _hyperlink_uses(root, ids):
    """Find every use of the IDs and locate plain hyperlinks by form bookmark."""
    w = '{%s}' % W
    marks = {}
    for mark in root.iter(w + 'bookmarkStart'):
        name = mark.get(w + 'name', '')
        if name.startswith('Db'):
            marks.setdefault(name, []).append(mark)
    uses = {ident: [] for ident in ids}
    for node in root.iter():
        for attr, ident in node.attrib.items():
            # A second consumer, including extension markup, defeats the proof.
            if ident not in uses:
                continue
            location = None
            paragraph = node.getparent()
            if (node.tag == HYPERLINK and attr == REL_ID and paragraph is not None and paragraph.tag == w + 'p'
                    and w + 'docLocation' not in node.attrib):
                bookmarks = [n for n in paragraph.findall(w + 'bookmarkStart')
                             if marks.get(n.get(w + 'name')) == [n]]
                if len(bookmarks) == 1:
                    mark = bookmarks[0]
                    ends = [n for n in paragraph.findall(w + 'bookmarkEnd')
                            if n.get(w + 'id') == mark.get(w + 'id')]
                    if (mark.get(w + 'id') and len(ends) == 1
                            and paragraph.index(mark) < paragraph.index(node) < paragraph.index(ends[0])):
                        preceding = []
                        controls = []
                        offset = 0
                        for child in paragraph.iter():
                            if child is node:
                                break
                            if child.tag == w + 't':
                                text = child.text or ''
                                preceding.append(text)
                                offset += len(text)
                            elif (child.getparent() is not None and child.getparent().tag == w + 'r'
                                  and child.tag != w + 'rPr' and isinstance(child.tag, str)):
                                controls.append((offset, semantic(child)))
                        text = ''.join(t.text or '' for t in node.iter(w + 't'))
                        if text:
                            props = tuple(sorted((k, v) for k, v in node.attrib.items()
                                                 if k not in (REL_ID, LINK_ANCHOR)))
                            location = (mark.get(w + 'name'), ''.join(preceding), tuple(controls), text, props)
            uses[ident].append((location, node.get(LINK_ANCHOR)))
    return uses


def _split_hyperlink_fragments(old_xml, new_xml, old, new):
    """Recognize Word moving a URL fragment from the relationship to w:anchor."""
    old_links = {ident: target for ident, (typ, target, mode) in old.items()
                 if typ == EXTERNAL_HYPERLINK and mode == 'External'}
    new_links = {ident: target for ident, (typ, target, mode) in new.items()
                 if typ == EXTERNAL_HYPERLINK and mode == 'External'}
    old_targets = set(old_links.values())
    absent = old_targets - set(new_links.values())
    lost = {ident: target for ident, target in old_links.items()
            if target in absent and target.count('#') == 1 and all(target.split('#'))}
    bases = {target.split('#', 1)[0] for target in lost.values()}
    gained = {ident: target for ident, target in new_links.items()
              if target in bases and target not in old_targets}
    if not gained:
        return {}
    before = _hyperlink_uses(parse(old_xml), lost)
    after = _hyperlink_uses(parse(new_xml), gained)
    result = {}
    for ident, references in after.items():
        if not references or any(location is None for location, _ in references):
            continue
        fragment = references[0][1]
        if not fragment or any(anchor != fragment for _, anchor in references):
            continue
        target = gained[ident] + '#' + fragment
        matching = [key for key, url in lost.items() if url == target]
        if len(matching) == 1 and before[matching[0]] == [(location, None) for location, _ in references]:
            result[ident] = (target, fragment)
    return result


def compare(expected, actual, manifest_name, recovered_hyperlinks=(), *, canonical_notes=None):
    """Return blocking issues, formatting changes and per-source rel ID maps."""
    if __package__:
        from .comment_threads import EXT_CONTENT_TYPE
    else:
        from comment_threads import EXT_CONTENT_TYPE
    et, er = validate(expected)
    at, ar = validate(actual)
    # Validate every relationship, including those belonging to ignored custom
    # XML or metadata parts. Only trusted generated types and the explicit
    # Word metadata/note additions below are accepted; a matching suffix is not
    # enough to make an arbitrary relationship URI safe.
    allowed_rel_types = {v[0] for rels in er.values() for v in rels.values()}
    allowed_rel_types.update({R + '/' + leaf for leaf in (
        'customXml', 'customXmlProps', 'extended-properties', 'custom-properties',
        'settings', 'webSettings', 'fontTable', 'theme', 'footnotes', 'endnotes',
        'styles', 'numbering')})
    allowed_rel_types.update({P + '/metadata/core-properties', P + '/metadata/thumbnail',
                              'http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects'})
    # Standard Word relationship types (comments, charts, SmartArt, headers,
    # pictures, links) are classified by their full URI. Only refused types
    # (macros, external custom XML, unknown URIs) make the package untrusted;
    # new objects become specific not-applied items instead.
    if __package__:
        from .hwpx_rt_objects import audit_word_relationships
    else:
        from hwpx_rt_objects import audit_word_relationships
    rel_audit = audit_word_relationships(ar, trusted_types=allowed_rel_types)
    if rel_audit['refuse']:
        raise ValueError('Unrecognized relationship type')
    issues, changes, maps = [], [], {}
    for x in rel_audit['itemize']:
        issues.append({'reason':'OBJECT_ADDED_NOT_APPLIED','part':x['source'],'relationship':x['leaf'],'target':x['target'],
                       'guidance':'Word added an object (chart, SmartArt, embedded file) that the fill-back cannot write into the form. Remove it, or use docx-to-hwpx (Mode A).'})
    # validate() already resolved internal targets to part names.
    annotation_parts = {x['target'] for x in rel_audit['warn'] if x['mode']=='Internal'}
    extras = set(actual) - set(expected)
    # Word renames media parts on save. Pair only unique byte-identical parts;
    # this cannot hide an image replacement or a swap to different image bytes.
    media_old = [n for n in expected if n.startswith('word/media/')]
    media_new = [n for n in actual if n.startswith('word/media/')]
    def fingerprints(parts, names):
        result = {}
        for n in names:
            result.setdefault(hashlib.sha256(parts[n]).digest(), []).append(n)
        return result
    eo, an = fingerprints(expected,media_old), fingerprints(actual,media_new)
    media_map = {new[0]:eo[digest][0] for digest,new in an.items()
                 if digest in eo and len(new)==1 and len(eo[digest])==1}
    harmless_notes = set()
    for name in extras:
        if name in ('word/footnotes.xml', 'word/endnotes.xml') and separators_only(actual[name]):
            harmless_notes.add(name)
    format_parts = {'word/styles.xml','word/numbering.xml'}
    def ign(name):
        return ignored(name) or name in harmless_notes or name in annotation_parts
    # A metadata part cannot disguise a package object with an arbitrary type.
    allowed_metadata_types = {v for k,v in et.items() if ignored(k)} | {
        'application/xml', 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
        'application/vnd.openxmlformats-package.relationships+xml',
        'application/vnd.openxmlformats-package.core-properties+xml',
        'application/vnd.openxmlformats-officedocument.extended-properties+xml',
        'application/vnd.openxmlformats-officedocument.custom-properties+xml',
        'image/jpeg', 'image/png',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
        EXT_CONTENT_TYPE,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml',
    }
    for name, typ in at.items():
        if ign(name) and typ not in allowed_metadata_types:
            raise ValueError('Invalid ignored part content type: ' + name)
        if name in et and not ign(name) and typ != et[name]:
            issues.append({'reason':'UNREPRESENTED_CONTENT_TYPE_CHANGE', 'part':name})
    # Ignore relationship IDs but never change their meaning.  The mapping is
    # applied to a comparison copy of document XML, not the edited user text.
    ignored_rel_types = {R + '/' + leaf for leaf in ('customXml','customXmlProps','extended-properties',
                         'custom-properties','settings','webSettings','fontTable','theme','footnotes','endnotes')}
    ignored_rel_types |= {P + '/metadata/core-properties', P + '/metadata/thumbnail',
                          'http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects'}
    ignored_rel_types |= rel_audit['ignore']
    for source in set(er) | set(ar):
        if source and ignored(source): continue
        old, new = er.get(source, {}), ar.get(source, {})
        def keep(v):
            typ, target, mode = v
            if mode == 'Internal' and target in format_parts and typ in (R+'/styles',R+'/numbering'):
                return False
            return not (mode == 'Internal' and ign(target) and typ in ignored_rel_types)
        old_kept = {k:v for k,v in old.items() if keep(v)}
        new_kept = {k:(v[0],media_map.get(v[1],v[1]),v[2]) for k,v in new.items() if keep(v)}
        if source == 'word/document.xml':
            if source in expected and source in actual:
                fragments = _split_hyperlink_fragments(expected[source], actual[source], old_kept, new_kept)
                if fragments:
                    maps['__hyperlink_fragments__:' + source] = {
                        ident: fragment for ident, (_, fragment) in fragments.items()}
                    for ident, (target, _) in fragments.items():
                        new_kept[ident] = (EXTERNAL_HYPERLINK, target, 'External')
            for value in recovered_hyperlinks:
                matches=[ident for ident,rel in old_kept.items() if rel == value]
                if len(matches)==1 and value not in new_kept.values():
                    del old_kept[matches[0]]
        mapping = {}
        baseline_mapping = {}
        for ident,value in old_kept.items():
            if value[0] == R+'/hyperlink' and value[2] == 'External':
                baseline_mapping[ident]=next(k for k,v in old_kept.items() if v==value)
        for ident, value in new_kept.items():
            matches = [key for key, val in old_kept.items() if val == value]
            if len(matches) == 1 or (matches and value[0]==R+'/hyperlink' and value[2]=='External'):
                mapping[ident] = matches[0]
        def signatures(values):
            hyperlinks={v for v in values if v[0]==R+'/hyperlink' and v[2]=='External'}
            return sorted([v for v in values if v not in hyperlinks] + list(hyperlinks))
        if signatures(old_kept.values()) != signatures(new_kept.values()):
            issues.append({'reason':'UNREPRESENTED_RELATIONSHIP_CHANGE','part':source or '/'})
        maps[source] = mapping
        maps['__baseline__:'+source] = baseline_mapping
    # Use validated internal targets, including renamed and newly added stories.
    story_types = {R + '/' + kind for kind in ('header', 'footer', 'footnotes', 'endnotes', 'comments')}
    stories = {target for typ, target, mode in ar.get('word/document.xml', {}).values()
               if mode == 'Internal' and typ in story_types}
    for name in sorted(set(expected) | set(actual)):
        story = None
        if name in stories:
            story = parse(actual[name])
            if has_tracked_changes(story):
                issues.append({'reason': 'TRACKED_CHANGES_PRESENT', 'part': name})
        if name in ('[Content_Types].xml','word/document.xml',manifest_name) or name.endswith('.rels') or ign(name):
            continue
        if name in format_parts and (name not in expected or name not in actual):
            changes.append(name); continue
        if name in media_old and name not in actual and name in media_map.values(): continue
        if name in media_new and name not in expected and name in media_map: continue
        if name not in expected:
            issues.append({'reason':'UNREPRESENTED_PART_ADDED','part':name}); continue
        if name not in actual:
            issues.append({'reason':'UNREPRESENTED_PART_CHANGE','part':name}); continue
        if name in ('word/styles.xml','word/numbering.xml'):
            if not equivalent(expected[name], actual[name], formatting=True): changes.append(name)
        elif name.startswith(('word/header','word/footer')) or name in ('word/footnotes.xml','word/endnotes.xml','word/comments.xml'):
            old = document_view(merge_text_runs(normalize_fields(normalize(parse(expected[name]), relmap=maps.get('__baseline__:'+name, {})))))
            if story is None:
                story = parse(actual[name])
            new = document_view(merge_text_runs(normalize_fields(normalize(story, relmap=maps.get(name, {})))))
            if semantic(old) != semantic(new):
                issues.append({'reason':'UNREPRESENTED_PART_CHANGE','part':name})
        elif expected[name] != actual[name]:
            if (name == 'word/commentsExtended.xml'
                    and et.get(name) == at.get(name) == EXT_CONTENT_TYPE
                    and _same_comments_extension(expected[name], actual[name])):
                continue
            issues.append({'reason':'UNREPRESENTED_PART_CHANGE','part':name})
    if canonical_notes is not None and not rel_audit['warn']:
        proven = _canonical_notes(expected, actual, er, ar, issues)
        if proven:
            canonical_notes.update(proven)
            issues = [i for i in issues if i.get('part') not in proven]
    return issues, changes, maps
