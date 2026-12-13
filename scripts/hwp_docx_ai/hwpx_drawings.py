"""Native DrawingML for pictures, groups, text boxes and OOXML charts."""
from functools import reduce
from io import BytesIO
from operator import xor
import struct
import math
import mimetypes
import posixpath
import re
from urllib.parse import unquote, urlsplit
from lxml import etree
from PIL import Image
import pymupdf

if __package__:
    from .hwpx_xml import CONTENT, CT, PKG, MAIN, NS, add, attr, children, elem, first, local, num, q, w, xml
    from .hwpx_styles import color
    from .picture_matrix import source_extent
else:
    from hwpx_xml import CONTENT, CT, PKG, MAIN, NS, add, attr, children, elem, first, local, num, q, w, xml
    from hwpx_styles import color
    from picture_matrix import source_extent

SHAPES={"pic","container","rect","polygon","ellipse","line","connectLine","arc","curve","chart","ole"}
EMU=127


def copy_chart_relationships(engine, source_chart, output_chart):
    """Copy chart-owned OPC relationships and their reachable internal parts.

    Relationship IDs stay unchanged so chart XML and cached series remain valid.
    Every copied part receives a unique name and an explicit content type.
    """
    source=engine.src
    package=engine.pkg
    names=source.paths
    copied={source_chart: output_chart}
    content_types=None
    ct_path=names.get("[content_types].xml")
    if ct_path:
        content_types=xml(source.z.read(ct_path))

    def content_type(path):
        if content_types is not None:
            for item in content_types:
                if local(item)=="Override" and unquote(item.get("PartName","")).lstrip("/").casefold()==path.casefold():
                    return item.get("ContentType")
            extension=posixpath.splitext(path)[1].lstrip(".").casefold()
            for item in content_types:
                if local(item)=="Default" and item.get("Extension","").casefold()==extension:
                    return item.get("ContentType")
        for href,typ in source.items.values():
            if typ and source.resolve(href)==path:return typ
        if path.lower().endswith(".xlsx"):
            return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        return mimetypes.guess_type(path)[0] or "application/octet-stream"

    def allocate(path):
        basename=posixpath.basename(path)
        folder="word/embeddings" if path.lower().endswith((".xlsx", ".xlsm", ".xls", ".bin")) else "word/charts/related"
        stem,ext=posixpath.splitext(basename)
        stem=re.sub(r"[^A-Za-z0-9_.-]","_",stem) or "resource"
        ext=re.sub(r"[^A-Za-z0-9.]","_",ext)
        basename=stem+ext
        candidate=posixpath.join(folder,basename)
        existing={x.casefold() for x in package.parts.keys() | package.trees.keys()}
        i=2
        while candidate.casefold() in existing:
            candidate=posixpath.join(folder,f"{stem}_{i}{ext}");i+=1
        return candidate

    def transfer_rels(src,dst):
        relpath=posixpath.join(posixpath.dirname(src),"_rels",posixpath.basename(src)+".rels")
        relpath=names.get(relpath.casefold())
        if not relpath:return
        rels=xml(source.z.read(relpath))
        for rel in rels:
            if rel.get("TargetMode","").lower()=="external":continue
            target=rel.get("Target","")
            uri=urlsplit(target)
            if not uri.path or uri.scheme or uri.netloc or uri.query:
                raise ValueError(f"Invalid chart relationship target {target!r} in {relpath}")
            decoded=unquote(uri.path).replace("\\","/")
            resolved=posixpath.normpath(decoded.lstrip("/") if decoded.startswith("/") else posixpath.join(posixpath.dirname(src),decoded))
            if resolved==".." or resolved.startswith("../"):
                raise ValueError(f"Chart relationship escapes package: {target!r}")
            found=names.get(resolved.casefold())
            if found is None:raise ValueError(f"Missing chart relationship target {target!r} in {relpath}")
            if found not in copied:
                new=allocate(found);copied[found]=new
                package.part(new,source.z.read(found),content_type(found))
                transfer_rels(found,new)
            relative=posixpath.relpath(copied[found],posixpath.dirname(dst))
            rel.set("Target",relative+("#"+uri.fragment if uri.fragment else ""))
        out_rels=posixpath.join(posixpath.dirname(dst),"_rels",posixpath.basename(dst)+".rels")
        package.trees[out_rels]=rels

    transfer_rels(source_chart,output_chart)
    chart=xml(package.parts[output_chart])
    referenced={value for node in chart.iter() for key,value in node.attrib.items() if key.startswith("{"+NS["r"]+"}")}
    relpath=posixpath.join(posixpath.dirname(output_chart),"_rels",posixpath.basename(output_chart)+".rels")
    available={rel.get("Id") for rel in package.trees.get(relpath,())}
    missing=referenced-available
    if missing:
        engine.notice("chart_missing_relationship",f"{source_chart}: unresolved relationship IDs {', '.join(sorted(missing))}","warning")


def signed(v):
    return v-2**32 if 2**31<=v<2**32 else v


def box(e):
    if local(e) == "pic" and num(first(e, "rotationInfo"), "angle") % 180:
        extent = source_extent(e)
        if extent:
            return extent
    def dim(key):
        return next((signed(num(first(e,tag),key)) for tag in ("sz","curSz","orgSz") if signed(num(first(e,tag),key))>0),1)
    return dim("width"),dim("height")


def vector_bitmap(data, width, height):
    if b"<svg" in data[:4096].lower():
        with pymupdf.open(stream=data,filetype="svg") as doc:
            page=doc[0]
            scale=min(6000/max(page.rect.width,page.rect.height),max(2.5,width*3/100/max(page.rect.width,1)))
            return page.get_pixmap(matrix=pymupdf.Matrix(scale,scale),alpha=True).tobytes("png")
    if data[:4] in (b"\x01\x00\x09\x00",b"\x02\x00\x09\x00"):
        # Classic Windows WMFs lack an Aldus placeable header. The map-mode
        # window extent supplies the frame; the HWP display size fixes the DPI.
        off=18;frame=None
        while off+6<=len(data):
            words,func=struct.unpack_from("<IH",data,off)
            if words<3 or off+words*2>len(data):break
            if func==0x20c and words>=5:
                y,x=struct.unpack_from("<hh",data,off+6)
                if x and y:frame=(abs(x),abs(y));break
            off+=words*2
        if frame is None:frame=(width,height)
        x,y=[max(1,min(32767,v)) for v in frame]
        inch=max(1,min(65535,round(x*7200/max(1,width))))
        hdr=struct.pack("<IHhhhhHI",0x9ac6cdd7,0,0,0,x,y,inch,0)
        data=hdr+struct.pack("<H",reduce(xor,struct.unpack("<10H",hdr)))+data
    with Image.open(BytesIO(data)) as im:
        if im.format=="WMF":
            dpi=max(72,min(300,round(6000*72/max(im.size))))
            im.load(dpi=dpi)
        out=BytesIO();im.save(out,"PNG");return out.getvalue()


def media(engine, key, width, height, owner=None):
    path=engine.src.lookup(key)
    if not path:
        engine.stats["images_missing_in_source"]+=1
        engine.notice("missing_bindata_stream",f"Missing BinData reference {key}","warning")
        return None
    if path not in engine.media:
        data=engine.src.z.read(path)
        if data.startswith(b"\x89PNG"):ext="png"
        elif data.startswith(b"\xff\xd8\xff"):ext="jpeg"
        else:
            data=vector_bitmap(data,width,height)
            ext="png"
            if path.lower().endswith((".emf",".wmf",".svg")):engine.stats["vector_resources_rasterized"]+=1
        target=f"word/media/hImage{len(engine.media)+1}.{ext}"
        engine.pkg.part(target,data,"image/"+ext)
        engine.media[path]=target
    return engine.pkg.rel(owner or engine.owner,engine.media[path],"image")


def drawing(engine, e, paragraph, story, depth):
    width,height=box(e)
    kind=local(e)
    if kind=="ole":
        src=engine.src.lookup(e.get("binaryItemIDRef"))
        if not src:
            engine.notice("missing_bindata_stream","OLE object absent","warning");return
        i=engine.stats["ole_objects"]+1
        target=f"word/embeddings/oleObject{i}.bin"
        raw=engine.src.z.read(src)
        if raw[4:12]==bytes.fromhex("D0 CF 11 E0 A1 B1 1A E1"):
            raw=raw[4:]
        engine.pkg.part(target,raw,CONTENT+"oleObject")
        rid=engine.pkg.rel(engine.owner,target,"oleObject")
        obj=w(w(paragraph,"r"),"object")
        shape=add(obj,"v:shape",id=f"_HwpOLE{i}",style=f"width:{width/100}pt;height:{height/100}pt")
        preview=e.find(".//{*}img")
        img=None
        if preview is not None:
            img=media(engine,preview.get("binaryItemIDRef"),width,height)
        else:
            if __package__:
                from .hwpx_ole_preview import extract_preview
            else:
                from hwpx_ole_preview import extract_preview
            try:
                blob,kind=extract_preview(raw,width)
                png=blob if kind=="png" else vector_bitmap(blob,width,height)
                thumb=f"word/media/hOlePreview{i}.png"
                engine.pkg.part(thumb,png,"image/png")
                img=engine.pkg.rel(engine.owner,thumb,"image")
            except (ValueError,OSError,struct.error) as exc:
                engine.notice("ole_preview_unavailable",str(exc),"warning")
        if img:
            add(shape,"v:imagedata",**{"r:id":img})
            engine.stats["ole_previews_emitted"]+=1
        add(obj,"o:OLEObject",Type="Embed",ShapeID=shape.get("id"),DrawAspect="Content",**{"r:id":rid})
        engine.stats["ole_objects"]=i
        return
    part=graphic(engine,e,story,depth,(0,0))
    if part is None:return
    data,uri=part
    engine.drawing_id+=1
    pos=first(e,"pos")
    # Word can repaginate indefinitely when an anchored shape inside a
    # textbox wraps its own containing text. Inline frames retain its content
    # and extents within the enclosing shape.
    anchored=not story.in_textbox and pos is not None and pos.get("treatAsChar")=="0"
    if story.in_textbox and pos is not None and pos.get("treatAsChar")=="0":
        engine.notice("textbox_inline_picture","Nested floating picture uses an inline frame inside its original textbox")
    max_w=engine.available
    scale=min(1,max_w/max(1,width),engine.text_height/max(1,height))
    if kind=="pic" and scale<1:
        width,height=max(1,int(width*scale)),max(1,int(height*scale))
        ext=data.find("./{*}spPr/{*}xfrm/{*}ext")
        if ext is not None:ext.set("cx",str(width*EMU));ext.set("cy",str(height*EMU))
    wrap=e.get("textWrap","TOP_AND_BOTTOM")
    host=w(w(paragraph,"r"),"drawing")
    opts={k:0 for k in ("distT","distB","distL","distR")}
    angle = num(first(e, "rotationInfo"), "angle")
    flip = first(e, "flip")
    positioned_transform = (
        anchored and kind == "pic" and not depth and angle % 90 == 0
        and (angle or any(num(flip, side) for side in ("horizontal", "vertical")))
        and wrap in ("IN_FRONT_OF_TEXT", "BEHIND_TEXT")
        and all(attr(pos, axis + "RelTo") in ("PAGE", "PAPER") and attr(pos, axis + "Align") == align
                for axis, align in (("horz", "LEFT"), ("vert", "TOP")))
        and source_extent(e) is not None
    )
    if anchored:
        # The source stacks objects placed in front of or behind text by position
        # even with its overlap flag off, so Word must be told they may overlap.
        # An object that takes up space keeps the source flag: pictures left to be
        # arranged side by side would otherwise pile up on one spot and hide each other.
        overlap=1 if wrap in ("IN_FRONT_OF_TEXT","BEHIND_TEXT") else int(attr(pos,"allowOverlap")=="1")
        opts.update(simplePos=0,relativeHeight=max(0,num(e,"zOrder")),behindDoc=int(wrap=="BEHIND_TEXT"),locked=0,
                    layoutInCell=0 if depth and kind=="pic" else 1,allowOverlap=overlap)
        if positioned_transform:
            opts.update(locked=num(e, "lock"), allowOverlap=num(pos, "allowOverlap", 1))
            margins = first(e, "outMargin")
            for side in ("top", "bottom", "left", "right"):
                opts["dist" + side[0].upper()] = num(margins, side) * EMU
    frame=add(host,"wp:anchor" if anchored else "wp:inline",**opts)
    if anchored:
        add(frame,"wp:simplePos",x=0,y=0)
        for axis,pre in (("H","horz"),("V","vert")):
            origin=attr(pos,pre+"RelTo")
            if origin=="PAGE":
                engine.has_page_origin=True
            # PAGE offsets are signed distances from the text margins, not
            # paper coordinates or cell-local positions. Older prepared DOCX
            # files used the paper origin and clamped these distances.
            margin_origin=origin=="PAGE" and not engine.legacy_page_origin
            rel={"PAGE":"margin" if margin_origin else "page","PAPER":"page",
                 "COLUMN":"column" if axis=="H" else "margin",
                 "PARA":"column" if axis=="H" else "paragraph"}.get(origin,"margin")
            offset=signed(num(pos,pre+"Offset"))
            if kind=="pic" and not margin_origin and not positioned_transform:
                # Word can move a paragraph anchor after repagination. Use a bounded
                # page coordinate for nonzero paragraph-relative vertical offsets.
                if axis=="V" and rel=="paragraph" and offset and not depth:
                    host=next((p for p in e.iterancestors() if local(p)=="p"),None)
                    seg=None if host is None else host.find("{*}linesegarray/{*}lineseg")
                    offset+=num(seg,"vertpos")
                    rel="margin"
                if axis=="V" and rel=="paragraph" and depth and wrap in ("IN_FRONT_OF_TEXT","BEHIND_TEXT"):
                    # Word measures this offset from the top of the table row once the
                    # picture is laid out outside its cell, so a picture anchored lower
                    # in the cell would jump up onto the pictures at the top. Add the
                    # anchor paragraph's own position in the cell.
                    para=next((p for p in e.iterancestors() if local(p)=="p"),None)
                    line=None if para is None else para.find("{*}linesegarray/{*}lineseg")
                    offset+=num(line,"vertpos")
                if depth and axis=="H" and rel in ("column","margin"):
                    # Word positions a column anchor at the line left after wrap
                    # exclusion, which can count a neighboring picture's width twice.
                    anchor=attr(pos,"horzAlign","LEFT")
                    if not offset and anchor in ("CENTER","RIGHT"):
                        offset=(max_w-width)//(2 if anchor=="CENTER" else 1)
                    offset=engine.cell_left+min(max(0,offset),max(0,max_w-width))
                    rel="page"
                span=(engine.page_width if axis=="H" else engine.page_height) if rel=="page" else (max_w if axis=="H" else engine.text_height)
                offset=max(0,min(offset,max(0,span-(width if axis=="H" else height))))
            side=add(frame,"wp:position"+axis,relativeFrom=rel)
            if positioned_transform:
                # Word rotates around the unrotated frame center. Reverse the
                # HWPX rendered-box offset, preserving odd unit differences.
                extent_change = width - height if angle % 180 else 0
                if axis == "V":
                    extent_change = -extent_change
                add(side, "wp:posOffset").text = str(((2 * offset - extent_change) * EMU + 1) // 2)
            elif offset:
                add(side, "wp:posOffset").text = str(offset * EMU)
            else:
                add(side, "wp:align").text = attr(pos, pre + "Align", "LEFT" if axis == "H" else "TOP").lower()
    add(frame,"wp:extent",cx=width*EMU,cy=height*EMU)
    if not anchored and kind=="pic" and not engine.legacy_inline_rotation:
        # Word clips inline drawings to their line box. Reserve only the
        # rotated rectangle's overhang, keeping the unrotated image size.
        angle=num(first(e,"rotationInfo"),"angle")%180
        if angle:
            radians=math.radians(min(angle,180-angle))
            c,s=(0,1) if angle==90 else (math.cos(radians),math.sin(radians))
            dx=max(0,math.ceil((width*c+height*s-width)*EMU/2))
            dy=max(0,math.ceil((width*s+height*c-height)*EMU/2))
            if dx or dy:
                add(frame,"wp:effectExtent",l=dx,t=dy,r=dx,b=dy)
                engine.inline_rotation_changed=True
    if anchored:
        if wrap in ("IN_FRONT_OF_TEXT","BEHIND_TEXT"):add(frame,"wp:wrapNone")
        elif wrap in ("TIGHT","SQUARE","THROUGH"):add(frame,"wp:wrapSquare",wrapText="bothSides")
        else:add(frame,"wp:wrapTopAndBottom")
    add(frame,"wp:docPr",id=engine.drawing_id,name=f"{kind} {engine.drawing_id}",
        descr=attr(first(e,"shapeComment"),"value") or (first(e,"shapeComment").text if first(e,"shapeComment") is not None else None))
    add(frame,"wp:cNvGraphicFramePr")
    add(add(frame,"a:graphic"),"a:graphicData",uri=uri).append(data)


def reserve_inline_picture_left(paragraph, available):
    """Move a picture-only line away from Word's clipping boundary in a cell."""
    props = paragraph.find(q('w:pPr'))
    indent = first(props, 'ind')
    bidi = first(props, 'bidi')
    if (indent is None or bidi is not None and bidi.get(q('w:val'), '1') not in ('0', 'false', 'off')
            or attr(first(props, 'jc'), q('w:val'), 'left') != 'left'):
        return False
    if not all(node.tag in (q('w:pPr'), q('w:r')) for node in paragraph):
        return False
    content = [node for run in paragraph.findall(q('w:r')) for node in run if node.tag != q('w:rPr')]
    if not content or content[-1].tag != q('w:drawing'):
        return False
    preceding = content[:-1]
    if preceding and (preceding[-1].tag != q('w:br') or any(
            node.tag not in (q('w:t'), q('w:br')) or node.get(q('w:type'), 'textWrapping') != 'textWrapping'
            for node in preceding)):
        return False
    inline = content[-1].find(q('wp:inline'))
    effect = first(inline, 'effectExtent')
    if effect is None:
        return False
    extent = first(inline, 'extent')
    width, height = num(extent, 'cx'), num(extent, 'cy')
    overhang = num(effect, 'l')
    transform = inline.find('./{*}graphic/{*}graphicData/{*}pic/{*}spPr/{*}xfrm')
    angle = num(transform, 'rot') % (180 * 60000) / 60000
    if 45 <= angle < 135:
        # Word uses the portrait axis near vertical. Allow the extra left
        # overhang measured from that axis when the original cell has room.
        cosine, sine = (0, 1) if angle == 90 else (abs(math.cos(math.radians(angle))), math.sin(math.radians(angle)))
        rotated_width = width * cosine + height * sine
        overhang = max(overhang, math.ceil((rotated_width - height) / 2))
    if not overhang:
        return False
    emu_per_twip = 5 * EMU
    needed = (overhang + emu_per_twip - 1) // emu_per_twip
    left = num(indent, q('w:left'))
    first_line = num(indent, q('w:firstLine')) - num(indent, q('w:hanging'))
    picture_left = left if preceding else left + first_line
    right = (needed + num(indent, q('w:right'))) * emu_per_twip + width + num(effect, 'r')
    if picture_left >= needed or right > available * EMU:
        return False
    indent.set(q('w:left'), str(left + needed - picture_left))
    if preceding:
        # Keep the text on the first line at its original position.
        first_line -= needed - picture_left
        indent.attrib.pop(q('w:firstLine'), None)
        indent.attrib.pop(q('w:hanging'), None)
        indent.set(q('w:hanging') if first_line < 0 else q('w:firstLine'), str(abs(first_line)))
    return True


def child_frame(child):
    off=first(child,"offset")
    xy=tuple(signed(num(off,k)) for k in ("x","y"))
    matrices=first(child,"renderingInfo")
    original=first(child,"orgSz")
    if matrices is None or original is None:return xy,box(child)
    # A saved group child has one scale per hierarchy level. curSz
    # incorporates the ancestor scale only. Compose the translation and
    # scale matrices right-to-left on the original rectangle.
    sx=sy=1.
    dx=dy=0.
    for m in matrices:
        if local(m) not in ("transMatrix","scaMatrix"):continue
        a,b,c,d,f,g=(float(m.get("e"+str(i),default)) for i,default in enumerate((1,0,0,0,1,0),1))
        if b or d or not all(map(math.isfinite,(a,c,f,g))):return xy,box(child)
        dx+=sx*c
        dy+=sy*g
        sx*=a
        sy*=f
    width,height=num(original,"width")*sx,num(original,"height")*sy
    if width<=0 or height<=0:return xy,box(child)
    return (round(dx),round(dy)),(max(1,round(width)),max(1,round(height)))


def shape_fill(sp,e):
    brush=first(e,"fillBrush")
    flat=color(attr(first(brush,"winBrush"),"faceColor"))
    grad=first(brush,"gradBrush")
    if grad is None:grad=first(brush,"gradation")
    stops=[] if grad is None else [color(c.get("value") or c.get("color") or c.text or "") for c in grad.findall("{*}color")]
    stops=[s for s in stops if s]
    if len(set(stops))<2:
        value=stops[0] if stops else flat
        if value:add(add(sp,"a:solidFill"),"a:srgbClr",val=value)
        else:add(sp,"a:noFill")
        return
    fill=add(sp,"a:gradFill",rotWithShape=1)
    colors=add(fill,"a:gsLst")
    for i,value in enumerate(stops):
        add(add(colors,"a:gs",pos=round(i*100000/(len(stops)-1))),"a:srgbClr",val=value)
    if grad.get("type") in ("RADIAL","SQUARE"):
        path=add(fill,"a:path",path="circle" if grad.get("type")=="RADIAL" else "rect")
        x,y=(min(100,max(0,num(grad,k)))*1000 for k in ("centerX","centerY"))
        add(path,"a:fillToRect",l=x,t=y,r=100000-x,b=100000-y)
    else:
        add(fill,"a:lin",ang=(num(grad,"angle")%360)*60000,scaled=1)


def transform(pr,e,origin,extent=None):
    x,y=origin
    width,height=extent or box(e)
    rot=num(first(e,"rotationInfo"),"angle")
    flip=first(e,"flip")
    xf=add(pr,"a:xfrm",rot=rot*60000 if rot else None,flipH=attr(flip,"horizontal") or None,flipV=attr(flip,"vertical") or None)
    add(xf,"a:off",x=x*EMU,y=y*EMU);add(xf,"a:ext",cx=width*EMU,cy=height*EMU)
    return xf


def graphic(engine,e,story,depth,origin,extent=None,picture_frame=False):
    kind=local(e);width,height=box(e)
    if kind=="chart":
        path=engine.src.lookup(e.get("chartIDRef"))
        if not path:raise ValueError("Missing chart "+str(e.get("chartIDRef")))
        if __package__:
            from .hwpx_charts import normalize_chart
        else:
            from hwpx_charts import normalize_chart
        raw=engine.src.z.read(path)
        data=normalize_chart(raw)
        if data!=raw and b'val="outEnd"' in raw and data.count(b'val="outEnd"')<raw.count(b'val="outEnd"'):
            engine.notice("stacked_chart_label_position",f"{path}: placed outside-end labels inside the stacked bars for Word")

        engine.stats["charts"]+=1;target=f"word/charts/chart{engine.stats['charts']}.xml"
        engine.pkg.part(target,data,CONTENT+"drawingml.chart+xml")
        copy_chart_relationships(engine,path,target)
        rid=engine.pkg.rel(engine.owner,target,"chart")
        return elem("c:chart",**{"r:id":rid}),NS["c"]
    if kind=="pic":
        item=first(e,"img")
        rid=media(engine,attr(item,"binaryItemIDRef"),width,height)
        if not rid:return None
        engine.stats["images_emitted"]+=1
        p=elem("pic:pic");nv=add(p,"pic:nvPicPr")
        add(nv,"pic:cNvPr",id=engine.stats["images_emitted"],name=attr(item,"binaryItemIDRef"));add(nv,"pic:cNvPicPr")
        bf=add(p,"pic:blipFill");add(bf,"a:blip",**{"r:embed":rid})
        clip=first(e,"imgClip");dim=first(e,"imgDim")
        dw=num(dim,"dimwidth");dh=num(dim,"dimheight")
        if dw>0 and dh>0 and clip is not None:
            vals=[num(clip,"left")/dw,num(clip,"top")/dh,1-num(clip,"right",dw)/dw,1-num(clip,"bottom",dh)/dh]
            if any(vals):add(bf,"a:srcRect",**{k:round(v*100000) for k,v in zip("ltrb",vals)})
        add(add(bf,"a:stretch"),"a:fillRect")
        sp=add(p,"pic:spPr");transform(sp,e,origin,extent);add(add(sp,"a:prstGeom",prst="rect"),"a:avLst")
        return p,NS["pic"]
    engine.stats["shapes_or_textboxes"]+=1
    if kind=="container":
        engine.stats["group_containers"]+=1
        group=elem("wpg:wgp" if e.get("groupLevel","0")=="0" else "wpg:grpSp")
        add(group,"wpg:cNvGrpSpPr");gp=add(group,"wpg:grpSpPr");xf=transform(gp,e,origin,extent)
        parts=[]
        # Photo composites carry an image rectangle and a saved display frame.
        # Their crop/scale history also appears in renderingInfo. Replaying it
        # on those frames moves the photos relative to their neighboring masks
        # and changes the source's deliberate overlaps. All siblings and
        # descendants of such a composite share its display coordinate space.
        picture_frame=picture_frame or e.find(".//{*}pic/{*}imgRect") is not None
        for child in children(e):
            if local(child) not in SHAPES:continue
            if picture_frame:
                off=first(child,"offset")
                xy=tuple(signed(num(off,k)) for k in ("x","y"))
                size=box(child)
            else:
                xy,size=child_frame(child)
            item=graphic(engine,child,story,depth,xy,size,picture_frame)
            if item:parts.append((xy,size,item[0]))
        if parts:
            x0,y0=map(min,zip(*(v[0] for v in parts)))
            x1=max(x[0]+sz[0] for x,sz,_ in parts);y1=max(x[1]+sz[1] for x,sz,_ in parts)
        else:x0,y0,x1,y1=0,0,width,height
        add(xf,"a:chOff",x=x0*EMU,y=y0*EMU);add(xf,"a:chExt",cx=max(1,x1-x0)*EMU,cy=max(1,y1-y0)*EMU)
        for _,_,item in parts:group.append(item)
        return group,NS["wpg"]
    shape=elem("wps:wsp")
    tx=first(e,"drawText")
    add(shape,"wps:cNvSpPr",txBox="1" if tx is not None else None)
    sp=add(shape,"wps:spPr");transform(sp,e,origin,extent)
    points=e.findall("{*}pt")
    if kind in ("polygon","curve") and points:
        geom=add(sp,"a:custGeom")
        for name in ("avLst","gdLst","ahLst","cxnLst"):add(geom,"a:"+name)
        path=add(add(geom,"a:pathLst"),"a:path",w=max(1,num(first(e,"orgSz"),"width",width)),h=max(1,num(first(e,"orgSz"),"height",height)))
        for i,pt in enumerate(points):add(add(path,"a:moveTo" if i==0 else "a:lnTo"),"a:pt",x=signed(num(pt,"x")),y=signed(num(pt,"y")))
        if kind=="polygon":add(path,"a:close")
    else:add(add(sp,"a:prstGeom",prst={"ellipse":"ellipse","line":"line","connectLine":"line","arc":"arc"}.get(kind,"rect")),"a:avLst")
    shape_fill(sp,e)
    line=first(e,"lineShape")
    ln=add(sp,"a:ln",w=max(0,num(line,"width"))*EMU)
    if attr(line,"style","NONE")=="NONE":add(ln,"a:noFill")
    else:add(add(ln,"a:solidFill"),"a:srgbClr",val=color(attr(line,"color")) or "000000")
    if tx is not None:
        engine.stats["draw_texts"]+=1
        text=w(add(shape,"wps:txbx"),"txbxContent")
        sub=first(tx,"subList")
        if sub is not None:
            if any(sub.get(key,"").strip().lstrip("0") for key in ("linkListIDRef","linkListNextIDRef")):
                engine.notice("textbox_link_reference_not_preserved",
                              "HWPX text box link references are not represented in the independent Word text boxes.",
                              "warning")
            engine.blocks(sub,text,story.nested(),depth)
        if not len(text):w(text,"p")
    mar=first(tx,"textMargin")
    props=add(shape,"wps:bodyPr",**{k:num(mar,s)*EMU for k,s in zip(("lIns","tIns","rIns","bIns"),("left","top","right","bottom"))})
    if engine.owner==MAIN and tx is not None and any(n.text and n.text.strip() for n in text.iter(q("w:t"))):
        # Main-story text boxes only, as in HWP5: header and footer frames keep their source height.
        lines=tx.findall("{*}subList/{*}p/{*}linesegarray/{*}lineseg")
        occupied=max((num(n,"vertpos")+max(num(n,"vertsize"),round(1.2*num(n,"textheight")))
                      for n in lines),default=height)
        stored=max((num(n,"vertpos")+num(n,"vertsize") for n in lines),default=height)
        margins=num(mar,"top")+num(mar,"bottom")
        first_line=num(lines[0],"vertpos") if lines else 0
        if not lines or (occupied-first_line+margins>=height and (stored-first_line+margins>height or len(lines)>1)):
            add(props,"a:spAutoFit")
    return shape,NS["wps"]

