"""Convert drawing trees at their paragraph anchors. VML groups share a HWPUNIT coordinate plane."""
import math
import struct
from itertools import pairwise

import numpy as np
from docx.oxml.shape import CT_Inline
from docx.image.exceptions import UnrecognizedImageError,UnexpectedEndOfFileError

if __package__:
    from .hwpx_xml import fit_form_height
    from .hwp5_ooxml import add,el,q,rgb,REL
    from .hwp5_ole import image_stream,extract_preview
    from .hwp5_records import paragraphs,read,u16,u32
else:
    from hwpx_xml import fit_form_height
    from hwp5_ooxml import add,el,q,rgb,REL
    from hwp5_ole import image_stream,extract_preview
    from hwp5_records import paragraphs,read,u16,u32


def matrix(d,offset):
    a,b,c,e,f,g=read("6d",d,offset)
    return np.array([[a,b,c],[e,f,g],[0.,0.,1.]])


def crop(d,initial):
    x,y,right,bottom=read("4i",d,44)
    width,height=initial
    # In the zero-effect layout the verified image dimensions follow the effect mask.
    pos=82
    mask=u32(d,78) if len(d)>=82 else 0
    if mask&~15:
        pos=len(d)
    else:
        for bit,size,colored in ((1,40,True),(2,8,True),(4,4,False),(8,56,False)):
            if mask&bit:
                pos+=size
                if colored:
                    if pos+12>len(d) or u32(d,pos)!=0:
                        pos=len(d)
                        break
                    pos+=12+8*u32(d,pos+8)
    if len(d)>=pos+8:
        w,h=read("2I",d,pos)
        if w and h:
            width,height=w,h
    if not width or not height or right<=x or bottom<=y:
        return {}
    values=(x/width,y/height,1-right/width,1-bottom/height)
    return {k:round(v*100000) for k,v in zip("ltrb",values) if abs(v)>.000005}


def insert_image(engine,p,part,stream,width,height,clip=None):
    image=engine.doc.part.package.get_or_add_image_part(stream)
    rid=part.relate_to(image,REL+"image")
    engine.drawing_id+=1
    inline=CT_Inline.new_pic_inline(engine.drawing_id,rid,image.filename,max(1,round(width*127)),max(1,round(height*127)))
    if clip:
        fill=inline.find(".//"+q("pic:blipFill"))
        fill.insert(1,el("a:srcRect",**clip))
    add(add(p,"w:r"),"w:drawing").append(inline)
    engine.stats["images_emitted"]+=1
    return inline


def background_stream(data,ext,width,bright,contrast,effect):
    stream=image_stream(data,ext,max(1,width))
    if bright or contrast or effect in (1,2):
        from PIL import Image,ImageEnhance,ImageOps
        import io
        with Image.open(stream) as image:
            bitmap=image.convert("RGB")
            bitmap=ImageEnhance.Brightness(bitmap).enhance(max(0,1+bright/100))
            bitmap=ImageEnhance.Contrast(bitmap).enhance(max(0,1+contrast/100))
            if effect in (1,2):
                bitmap=ImageOps.grayscale(bitmap)
                if effect==2:
                    bitmap=bitmap.point(lambda value:255 if value>=128 else 0)
            stream=io.BytesIO()
            bitmap.save(stream,"PNG")
            stream.seek(0)
    return stream


def cell_background(engine,p,part,bf,cell,node):
    """Word has no cell picture-fill property. Anchor a background within the cell."""
    mode,bright,contrast,effect,bid=bf["image"]
    data,ext=engine.source.binary(bid)
    if data is None:
        engine.stats["images_missing_in_source"]+=1
        engine.issue("warning","missing_bindata_stream",node,f"Cell background BinData {bid}")
        return
    stream=background_stream(data,ext,cell["w"],bright,contrast,effect)
    inline=insert_image(engine,p,part,stream,max(1,cell["w"]),max(1,cell["h"]))
    inline.find(q("wp:docPr")).set("name","HWP cell background "+str(engine.drawing_id))
    host=inline.getparent()
    anchor=el("wp:anchor",simplePos=0,relativeHeight=0,behindDoc=1,locked=0,layoutInCell=1,allowOverlap=1,
              distT=0,distB=0,distL=0,distR=0)
    add(anchor,"wp:simplePos",x=0,y=0)
    for axis,rel,offset in (("H","column",cell["mar"][0]),("V","paragraph",cell["mar"][2])):
        pos=add(anchor,"wp:position"+axis,relativeFrom=rel)
        add(pos,"wp:posOffset").text=str(-127*offset)
    for child in list(inline):
        if child.tag==q("wp:docPr"):
            add(anchor,"wp:wrapNone")
        anchor.append(child)
    host.replace(inline,anchor)
    if mode!=5:
        engine.issue("info","cell_image_placement",node,f"Cell image mode {mode} fitted to cell extent")


def table_overlay(node, items, section):
    """Conservatively locate a paper-positioned textbox over its host table."""
    if len(items)!=2 or any(kind!='ctrl' for kind,_,_ in items):
        return None
    drawing,table=(items[0][1],items[1][1])
    if drawing.id!='gso ' or table.id!='tbl ' or len(drawing.data)<24 or len(table.data)<24:
        return None
    flags=u32(drawing.data,4)
    # Only an unaligned foreground shape with a paper-relative origin.
    if flags&1 or (flags>>21)&7!=3 or (flags>>3)&3 or (flags>>8)&3 or (flags>>5)&7 or (flags>>10)&7:
        return None
    if not u32(table.data,4)&1:
        return None
    roots=[c for c in drawing.children if c.tag==0x4c]
    if (len(roots)!=1 or roots[0].id!='$rec' or not paragraphs(roots[0])
            or any(c.tag==0x48 for c in drawing.children)
            or any(c.tag in (0x4c,0x54,0x55) for c in roots[0].children)):
        return None
    segs=[c.data for c in node.children if c.tag==0x45]
    margins=section.find(q('w:pgMar'))
    if len(segs)!=1 or len(segs[0])!=36 or margins is None:
        return None
    top,left=(margins.get(q('w:'+name)) for name in ('top','left'))
    if top is None or left is None:
        return None
    top,left=int(top)*5,int(left)*5
    line_y=read('i',segs[0],4)[0]
    y,x=read('2i',drawing.data,8)
    w,h=read('2I',drawing.data,16)
    tw,th=read('2I',table.data,16)
    table_y=top+line_y
    if not(w and h and tw and th and line_y>=0 and x>=0 and y>=0):
        return None
    if not (x<left+tw and x+w>left and y<table_y+th and y+h>table_y):
        return None
    return x,y-table_y


def shape(engine,p,node,part,width,depth,overlay=None):
    gw,gh=read("2I",node.data,16)
    roots=[n for n in node.children if n.tag==0x4c]
    group=any(n.id=="$con" for n in roots)
    container=None
    if group:
        container=add(add(add(p,"w:r"),"w:pict"),"v:group",coordorigin="0,0",coordsize=f"{max(1,gw)},{max(1,gh)}",
                      style=f"width:{max(1,min(gw,width))/100:.3f}pt;height:{max(1,gh)/100:.3f}pt")
    def visit(component,parent_matrix,nested):
        d=component.data
        offset=4 if nested else 8
        initial=read("2i",d,offset+12)
        current=read("2i",d,offset+20)
        count=u16(d,offset+42)
        transform=parent_matrix @ matrix(d,offset+44)
        for k in range(2*count):
            transform=transform @ matrix(d,offset+92+48*k)
        tail=offset+92+96*count
        def point(x,y):
            xx,yy,_=transform@[x,y,1.]
            return (round(xx),round(yy))
        corner=[point(x,y) for x,y in ((0,0),(initial[0],0),(0,initial[1]),initial)]
        left=min(x for x,y in corner)
        top=min(y for x,y in corner)
        w=max(1,max(x for x,y in corner)-left)
        h=max(1,max(y for x,y in corner)-top)
        if not nested:
            w,h=max(1,gw or current[0]),max(1,gh or current[1])
        style=(f"position:absolute;left:{left};top:{top};width:{w};height:{h}" if container is not None else
               f"width:{max(12,w)/100:.3f}pt;height:{max(12,h)/100:.3f}pt")
        if overlay is not None and container is None:
            x,y=overlay
            style+=(f";position:absolute;margin-left:{x/100:.3f}pt;margin-top:{y/100:.3f}pt;"
                    "z-index:1;mso-wrap-style:none;mso-position-horizontal:absolute;"
                    "mso-position-horizontal-relative:page;mso-position-vertical:absolute;"
                    "mso-position-vertical-relative:line")
        if component.id=="$con":
            engine.stats["shapes_or_textboxes"]+=1
            children=[child for child in component.children if child.tag==0x4c]
            # Resized HWP groups can store their scale in every child's own
            # matrix as well. The children's translation already places them
            # in the resized group's coordinate plane.
            if (not nested and count==1 and children
                    and np.allclose(transform,np.diag(transform.diagonal()))
                    and not np.allclose(transform,np.eye(3))
                    and all(u16(ch.data,46) and np.allclose(matrix(ch.data,96)[:2,:2],transform[:2,:2])
                            for ch in children)):
                transform=np.eye(3)
            for child in children:
                visit(child,transform,True)
            return
        pic=next((n for n in component.children if n.tag in (0x55,0x54)),None)
        if pic:
            ole=pic.tag==0x54
            bid=u16(pic.data,12 if ole else 71)
            data,ext=engine.source.binary(bid)
            if ole:
                engine.stats["ole_objects"]+=1
            if data is None:
                engine.stats["images_missing_in_source"]+=1
                engine.issue("warning","missing_bindata_stream",pic,f"BinData item {bid} ({ext}) has no embedded stream")
                return
            try:
                if ole:
                    ew,eh=read("2i",pic.data,4)
                    w,h=ew or w,eh or h
                    stream,stream_name,kind=extract_preview(data,w)
                    clip={}
                else:
                    stream=image_stream(data,ext,w)
                    clip=crop(pic.data,initial)
                if container is None:
                    target=max(1,width//100*100) if w>width else width
                    scale=min(1,target/max(1,w),engine.page_text_height/max(1,h))
                    insert_image(engine,p,part,stream,max(1,int(w*scale)),max(1,int(h*scale)),clip)
                else:
                    ip=engine.doc.part.package.get_or_add_image_part(stream)
                    rid=part.relate_to(ip,REL+"image")
                    frame=add(container,"v:rect",style=style,stroked="f")
                    attrs={"r:id":rid}
                    for key,value in clip.items():
                        attrs[{"l":"cropleft","t":"croptop","r":"cropright","b":"cropbottom"}[key]]=str(value/100000)
                    add(frame,"v:imagedata",**attrs)
                    engine.stats["images_emitted"]+=1
                if ole and kind=="placeholder":
                    engine.issue("warning","ole_preview_unavailable",pic,f"BinData {bid}: {stream_name}; placeholder emitted")
                elif ole:
                    engine.stats["ole_previews_emitted"]+=1
                    engine.issue("info","ole_preview_emitted",pic,f"BinData {bid}, {stream_name}, {kind}, extent {w} x {h}")
            except (ValueError,OSError,SyntaxError,struct.error,ZeroDivisionError,UnrecognizedImageError,UnexpectedEndOfFileError) as exc:
                engine.issue("warning","ole_preview_unavailable" if ole else "image_decode_failed",pic,str(exc))
            return
        subtype=component.id
        if subtype not in ("$rec","$ell","$lin","$arc","$pol","$cur"):
            engine.issue("warning","unsupported_shape",component,subtype)
            return
        host=container if container is not None else add(add(p,"w:r"),"w:pict")
        stroke="#"+rgb(u32(d,tail)) if len(d)>=tail+4 else "#000000"
        weight=max(.25,read("i",d,tail+4)[0]/100) if len(d)>=tail+8 else .5
        solid=len(d)>=tail+21 and u32(d,tail+13)&1
        fill="#"+rgb(u32(d,tail+17)) if solid else "#ffffff"
        attrs=dict(style=style,strokecolor=stroke,strokeweight=f"{weight:.3f}pt",fillcolor=fill,filled="t" if solid else "f")
        geometry=next((n.data for n in component.children if 0x4e<=n.tag<=0x53),b"")
        shape_tag={"$rec":"rect","$ell":"oval"}.get(subtype,"shape")
        # Use transformed native path coordinates, including rotated/reflected group children.
        pts=[]
        if subtype=="$lin" and len(geometry)>=16:
            pts=[read("2i",geometry,i) for i in (0,8)]
        elif subtype in ("$pol","$cur") and len(geometry)>=4:
            pts=[read("2i",geometry,4+8*i) for i in range(u32(geometry,0))]
        elif subtype=="$arc" and len(geometry)>=25:
            center,a,b=[np.array(read("2i",geometry,i)) for i in (1,9,17)]
            pts=[center+(a-center)*math.cos(t)+(b-center)*math.sin(t) for t in np.linspace(0,math.pi/2,32)]
        elif subtype=="$rec" and len(geometry)>=33 and not paragraphs(component):
            pts=[read("2i",geometry,i) for i in (1,9,17,25)]
        if pts:
            shape_tag="shape"
            coords=[(x-left,y-top) for x,y in (point(*pt) for pt in pts)]
            seq=lambda xy:f"{round(xy[0])},{round(xy[1])}"
            command="m "+seq(coords[0])
            if subtype=="$cur" and len(coords)>=3:
                kinds=geometry[4+8*len(coords):]
                for i,(a,b) in enumerate(pairwise(coords)):
                    if i<len(kinds) and kinds[i]:
                        prev=np.array(coords[max(0,i-1)])
                        nxt=np.array(coords[min(len(coords)-1,i+2)])
                        c1=np.array(a)+(np.array(b)-prev)/6
                        c2=np.array(b)-(nxt-np.array(a))/6
                        command+=" c "+",".join(map(seq,(c1,c2,b)))
                    else:
                        command+=" l "+seq(b)
            else:
                command+=" l "+" ".join(map(seq,coords[1:]))
            attrs.update(coordorigin="0,0",coordsize=f"{w},{h}",path=command+(" x" if subtype in ("$rec","$pol") else "")+" e")
        frame=add(host,"v:"+shape_tag,**attrs)
        engine.stats["shapes_or_textboxes"]+=1
        paras=paragraphs(component)
        if paras:
            header=next((c.data for c in component.children if c.tag==0x48),b"")
            margins=read("4H",header,8) if len(header)>=16 else (0,0,0,0)
            text=add(frame,"v:textbox",inset=",".join(f"{margins[i]/100:.2f}pt" for i in (0,2,1,3)))
            content=add(text,"w:txbxContent")
            engine.paras(content,paras,part,w,depth)
            lines=[read("6i",seg.data,pos) for para in paras for seg in para.children if seg.tag==0x45
                   for pos in range(0,len(seg.data)-35,36)]
            if part is engine.doc.part and lines and any(n.text and n.text.strip() for n in content.iter(q("w:t"))):
                # Main-story text boxes only: header and footer frames keep their
                # source height so Word's header band and page count stay fixed.
                extent=max(y+max(box,round(1.2*glyph)) for _,y,box,glyph,_,_ in lines)-lines[0][1]
                required=extent+margins[2]+margins[3]
                stored=max(y+box for _,y,box,_,_,_ in lines)-lines[0][1]+margins[2]+margins[3]
                # A single stored line that exactly fills its frame (a heading
                # badge) prints unclipped; grow only boxes whose stored text
                # already overflows or whose several lines accumulate Word's taller line pitch.
                if required>=h and (stored>h or len(lines)>1):
                    if container is None and required>h:
                        # Reserve the known height in the main story as well as
                        # enabling VML overflow. Word can otherwise discover
                        # the extra lines only during fixed-format export.
                        frame.set("style",frame.get("style").replace(f"height:{max(12,h)/100:.3f}pt",f"height:{required/100:.3f}pt"))
                    if content.find(".//"+q("w:tbl")) is not None:
                        fit_form_height(content)
                    text.set("style","mso-fit-shape-to-text:t")
        for child in component.children:
            if child.tag==0x4c:
                visit(child,transform,True)
    for comp in roots:
        visit(comp,np.eye(3),False)
