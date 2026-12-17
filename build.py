"""Rebuild into genuine target masters, without flattening editable source data."""
from copy import deepcopy
from io import BytesIO
from math import ceil, sqrt
import os
from pathlib import Path
from tempfile import NamedTemporaryFile
from uuid import NAMESPACE_OID, uuid5
import unicodedata
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.parts.chart import ChartPart
from pptx.parts.image import Image
from pptx.util import Pt

_TITLES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
_CONTENT = {"BODY", "OBJECT", "SUBTITLE", "VERTICAL_BODY", "VERTICAL_OBJECT"}
_VISUAL = {"PICTURE", "CHART", "TABLE", "BITMAP"}
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_CAP = 240_000_000


def _presentation(path):
    with ZipFile(path) as z:
        items = z.infolist()
        if len(items) > 8000 or sum(x.file_size for x in items) > _CAP:
            raise ValueError("source or template package exceeds the reading limit")
        if any("vbaproject" in x.filename.casefold() for x in items):
            raise ValueError("macro-enabled decks are not supported")
        ct = z.read("[Content_Types].xml")
        if b"macroEnabled" in ct or b"digital-signature" in ct:
            raise ValueError("macro-enabled and signed templates are not supported")
        if path.suffix.lower() == ".pptx":
            return Presentation(str(path))
        if path.suffix.lower() != ".potx":
            raise ValueError("use a genuine .pptx or .potx package")
        amended = ct.replace(b"presentationml.template.main+xml",
                             b"presentationml.presentation.main+xml")
        if ct == amended:
            raise ValueError("POTX lacks a supported native template main part")
        buf = BytesIO()
        with ZipFile(buf, "w", ZIP_DEFLATED) as dest:
            for item in items:
                dest.writestr(item.filename, amended if item.filename ==
                              "[Content_Types].xml" else z.read(item))
        buf.seek(0)
        return Presentation(buf)


def _ph(shape):
    return shape.placeholder_format.type.name if shape.is_placeholder else ""


def _bounds(shape):
    fields = shape.left,shape.top,shape.width,shape.height
    return fields if None not in fields and min(fields[2:]) > 0 else None


def _layout(prs, selector, role, need_body, needed_visuals, optional_fields):
    options = [x for m in prs.slide_masters for x in m.slide_layouts]
    if not options:
        raise ValueError("target template has no usable slide layouts")
    if selector is not None:
        if type(selector) is int and 0 <= selector < len(options):
            return selector, options[selector]
        hits = [(i,x) for i,x in enumerate(options) if isinstance(selector,str) and x.name==selector]
        if len(hits) != 1:
            raise ValueError("layout must be a valid zero-based index or a unique exact target name")
        return hits[0]

    def rating(pair):
        i, x = pair
        kinds = [_ph(s) for s in x.placeholders]
        title = bool(set(kinds) & _TITLES)
        body = sum(k in _CONTENT and k != "SUBTITLE" for k in kinds)
        subtitle = "SUBTITLE" in kinds
        visual = sum(k in _VISUAL for k in kinds)
        name = x.name.casefold()
        cover = role in {"cover", "title"}
        divider = role in {"section", "divider", "section_header"}
        score = 12*title + 8*bool(body or (cover and subtitle) or not need_body)
        if cover:
            score += 12*subtitle + 5*("title slide" in name)
        elif divider:
            score += 12*("section" in name) + 5*("CENTER_TITLE" in kinds)
        else:
            score += 8*bool(body) - 5*subtitle - 3*max(0,body-1)
        if needed_visuals:
            score += 10*min(visual, needed_visuals)
            score += 6*bool(body>int(need_body))
        else:
            score -= 2*visual
        score += 12*sum(k in kinds for k in optional_fields)
        return score, -i

    return max(enumerate(options), key=rating)


def _remove_samples(prs):
    # Sample slides are not part of the generated talk. Drop their references
    # without touching the target masters, layouts, theme or canvas.
    root = prs._element
    for show in root.findall(qn("p:custShowLst")):
        root.remove(show)
    for ext in list(root.iter()):
        tag = ext.tag
        if isinstance(tag,str) and tag.endswith("}sectionLst"):
            ext.getparent().remove(ext)
    refs = list(prs.slides._sldIdLst)
    for ref in refs:
        rid = ref.rId
        prs.slides._sldIdLst.remove(ref)
        prs.part.drop_rel(rid)
    return len(refs)


def _set_text(slide, shape, lines, bounds, size):
    if shape is None:
        shape = slide.shapes.add_textbox(*(int(x) for x in bounds))
        shape.text_frame.word_wrap = True
        fallback = True
    else:
        fallback = False
    tf = shape.text_frame
    tf.clear()
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.text = line
        if fallback:
            p.font.size = Pt(size)
    return shape


def _chunks(lines):
    return [s for line in lines for s in line.replace("\v","\n").split("\n")]


def _possible_overflow(shape, lines, points):
    box = _bounds(shape)
    if not box or not lines:
        return False
    tf = shape.text_frame
    w = (box[2] - (tf.margin_left or 0) - (tf.margin_right or 0))/12700
    h = (box[3] - (tf.margin_top or 0) - (tf.margin_bottom or 0))/12700
    if min(w,h) <= 0:
        return True
    counts = [sum(1 if unicodedata.east_asian_width(c) in "WF" else .55
                  for c in row) for row in _chunks(lines)]
    return sum(max(1,ceil(n*points/w))*1.2*points for n in counts) > h


def _source(slide):
    title = slide.shapes.title
    paragraphs, visuals, unsupported = [], [], []
    for shape in slide.shapes:
        if title is not None and shape.shape_id == title.shape_id:
            continue
        if shape.has_chart:
            visuals.append(("native_chart",shape))
        elif shape.has_table:
            visuals.append(("native_table",shape))
        elif shape._element.tag == qn("p:pic"):
            visuals.append(("native_picture",shape))
        elif shape.has_text_frame and shape.text.strip():
            paragraphs.extend(p.text for p in shape.text_frame.paragraphs if p.text)
            if shape._element.tag != qn("p:sp"):
                unsupported.append(shape.name + " (only native text recoverable)")
        elif not shape.is_placeholder:
            unsupported.append(shape.name)
    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return (title.text if title is not None else "", paragraphs,
            notes.text if notes is not None else "", visuals, unsupported)


def _overlap(a,b):
    if not a or not b:
        return False
    x,y,w,h=a
    xx,yy,ww,hh=b
    return min(x+w,xx+ww)-max(x,xx)>12700 and min(y+h,yy+hh)-max(y,yy)>12700


def _compatible(kind, shape):
    ph=_ph(shape)
    if ph in {"OBJECT","VERTICAL_OBJECT"}:
        return True
    return ph in {"native_chart":{"CHART"}, "native_table":{"TABLE"},
                  "native_picture":{"PICTURE","BITMAP"},
                  "declared_picture":{"PICTURE","BITMAP"}}.get(kind,set())


def _boxes(slide, content, title, items, has_bullets, W, H):
    count=len(items)
    if not count:
        return []
    protected=[x for x in (title,content if has_bullets else None) if x is not None]
    occupied=[_bounds(x) for x in protected]
    excluded={x.shape_id for x in protected}
    places=sorted((s for s in slide.placeholders if s.shape_id not in excluded and
                   _ph(s) in _VISUAL | _CONTENT and _bounds(s) and
                   not any(_overlap(_bounds(s),bb) for bb in occupied)),
                  key=lambda s: (_ph(s) not in _VISUAL,s.left,s.top))
    chosen=[]
    remaining=list(places)
    for kind,_ in items:
        choices=[s for s in remaining if _compatible(kind,s) and
                 all(not _overlap(_bounds(s),_bounds(z)) for z in chosen)]
        if not choices:
            break
        # Prefer an actual Picture/Chart/Table slot to generic content.
        q=choices[0]
        chosen.append(q)
        remaining.remove(q)
    if len(chosen)==count:
        return [(_bounds(s),s) for s in chosen]
    if len(places)>=count and all(not _overlap(_bounds(a),_bounds(b))
                                  for i,a in enumerate(places[:count])
                                  for b in places[:i]):
        return [(_bounds(s),s if _compatible(item[0],s) else None)
                for item,s in zip(items,places)]
    base=_bounds(places[0]) if places else None
    if base is None and content is not None and has_bullets:
        b=_bounds(content)
        if b and b[2]>=.55*W:
            x,y,w,h=b
            content.width=int(.49*w)
            base=(x+.53*w,y,.47*w,h)
        elif b and b[0]+b[2]<.55*W:
            base=(.57*W,b[1],.37*W,b[3])
        else:
            return []
    if base is None:
        base=(.07*W,.23*H,.86*W,.64*H)
    x,y,w,h=base
    chart=any(k=="native_chart" for k,_ in items)
    cols=1 if chart and (has_bullets or w<380*12700) else min(ceil(sqrt(count)),2)
    rows=ceil(count/cols)
    return [((x+w*(i%cols)/cols,y+h*(i//cols)/rows,
              .96*w/cols,.94*h/rows),None) for i in range(count)]

def _contain(pw, ph, box):
    x,y,w,h = box
    if min(pw,ph,w,h) <= 0:
        raise ValueError("visual bounds are not usable")
    k=min(w/pw,h/ph)
    ww,hh=int(k*pw),int(k*ph)
    return int(x+(w-ww)/2),int(y+(h-hh)/2),max(1,ww),max(1,hh)


def _embed_image(slide, data, box, from_shape=None):
    image = Image.from_file(BytesIO(data))
    w,h = image.size
    crop = (0,0,0,0)
    if from_shape is not None:
        crop = (from_shape.crop_left,from_shape.crop_top,
                from_shape.crop_right,from_shape.crop_bottom)
        if from_shape.rotation % 360 != 0:
            raise ValueError("rotated source picture needs explicit placement review")
    l,t,r,b = crop
    pic = slide.shapes.add_picture(BytesIO(data),*_contain(w*(1-l-r),h*(1-t-b),box))
    pic.crop_left,pic.crop_top,pic.crop_right,pic.crop_bottom = crop
    if from_shape is not None:
        current = from_shape._element.find(".//"+qn("p:cNvPr"))
        target = pic._element.find(".//"+qn("p:cNvPr"))
        for name in ("title","descr"):
            if current.get(name):
                target.set(name,current.get(name))
    return pic


def _relation_attrs(root):
    return [(n,k,v) for n in root.iter() for k,v in n.attrib.items() if k.startswith(_R)]


def _embed_table(slide, source, box):
    payload = deepcopy(source.table._tbl)
    if _relation_attrs(payload):
        raise ValueError("table with relationship-bearing content needs manual transfer")
    grid = payload.find(qn("a:tblGrid"))
    cols = list(grid.findall(qn("a:gridCol")))
    rows = list(payload.findall(qn("a:tr")))
    if not rows or not cols or len(rows)*len(cols)>900:
        raise ValueError("table dimensions are unsupported")

    def scale(nodes, attr, extent):
        sizes = [int(n.get(attr)) for n in nodes]
        old = sum(sizes)
        if old <= 0:
            raise ValueError("source table geometry is invalid")
        bounds = [0]
        acc = 0
        for s in sizes:
            acc += s
            bounds.append(round(extent*acc/old))
        for i,node in enumerate(nodes):
            node.set(attr,str(max(1,bounds[i+1]-bounds[i])))

    scale(cols,"w",int(box[2]))
    scale(rows,"h",int(box[3]))
    frame = slide.shapes.add_table(len(rows),len(cols),*(int(v) for v in box))
    dest = frame.table._tbl
    dest.getparent().replace(dest,payload)
    return frame


def _new_partname(package, pattern, reserved):
    taken = {str(x.partname) for x in package.iter_parts()} | reserved
    for i in range(1,5000):
        name = pattern%i
        if name not in taken:
            reserved.add(name)
            return PackURI(name)
    raise ValueError("part name allocation exhausted")


def _embed_chart(slide, source, box):
    # Transfer the actual native chart OOXML and its editable workbook, not
    # a redraw or screenshot. Unsupported/unbound relationships fail closed.
    src_part = source.chart.part
    package = slide.part.package
    taken = set()
    cloned = deepcopy(source._element)
    chart_ref = cloned.find(".//"+qn("c:chart"))
    if chart_ref is None or len(_relation_attrs(cloned)) != 1:
        raise ValueError("compound chart-frame links require manual handling")
    new_chart = ChartPart.load(_new_partname(package,"/ppt/charts/chart%d.xml",taken),
                               src_part.content_type,package,src_part.blob)
    remap = {}
    for rel in src_part.rels.values():
        if rel.is_external or rel.target_part.rels:
            raise ValueError("external or nested chart dependency not copied")
        dep = rel.target_part
        tail = rel.reltype.rsplit("/",1)[-1]
        payload = dep.blob
        if len(payload) > 20_000_000:
            raise ValueError("chart dependency exceeds transfer limit")
        if tail=="package" and str(dep.partname).lower().endswith(".xlsx"):
            with ZipFile(BytesIO(payload)) as wb:
                if any("vbaproject" in s.casefold() for s in wb.namelist()):
                    raise ValueError("macro-enabled embedded chart data not copied")
            pattern = "/ppt/embeddings/chart-data-%d.xlsx"
        elif tail in {"chartStyle","chartColorStyle"} and str(dep.partname).endswith(".xml"):
            pattern = "/ppt/charts/"+tail+"%d.xml"
        else:
            raise ValueError("unsupported chart relationship: "+tail)
        new_dep = Part(_new_partname(package,pattern,taken),dep.content_type,package,payload)
        remap[rel.rId] = new_chart.relate_to(new_dep,rel.reltype)
    for node, attr, rid in _relation_attrs(new_chart._element):
        if rid not in remap:
            raise ValueError("chart refers to unavailable source evidence")
        node.set(attr,remap[rid])
    cnv = cloned.find(".//"+qn("p:cNvPr"))
    new_id = slide.shapes._next_shape_id
    cnv.set("id",str(new_id))
    cnv.set("name","Adapted Chart "+str(new_id))
    xfrm = cloned.find(qn("p:xfrm"))
    off,ext = xfrm.find(qn("a:off")),xfrm.find(qn("a:ext"))
    x,y,w,h = (int(i) for i in box)  # Native chart reflows inside the actual target slot.
    off.set("x",str(x)); off.set("y",str(y))
    ext.set("cx",str(w)); ext.set("cy",str(h))
    chart_ref.set(qn("r:id"),slide.part.relate_to(new_chart,RT.CHART))
    slide.shapes._spTree.insert_element_before(cloned,"p:extLst")
    return next(x for x in slide.shapes if x.shape_id==new_id)


def _keep_identity(slide, placed, placeholder):
    # Keep real layout/placeholder binding while retaining the explicit fitted
    # drawing transform. Commit only after the new graphic is a real object.
    old_props=placeholder._element.find(".//"+qn("p:ph"))
    new_nv=placed._element.find(".//"+qn("p:nvPr"))
    if old_props is None or new_nv is None or new_nv.find(qn("p:ph")) is not None:
        return None
    idx=placeholder.placeholder_format.idx
    new_nv.insert(0,deepcopy(old_props))
    slide.shapes._spTree.remove(placeholder._element)
    return idx


def _visuals(slide,items,boxes,issue):
    transfers=[]; placements=[]
    for i,(kind,item) in enumerate(items):
        if i>=len(boxes):
            issue("no_visual_slot",f"{kind} has no non-overlapping target slot",True)
            continue
        (x,y,w,h),placeholder=boxes[i]
        caption=item.get("caption","") if kind=="declared_picture" else ""
        if not isinstance(caption,str):
            issue("invalid_caption","visual caption must be text",True)
            continue
        reserve=min(.2*h,410000) if caption else 0
        where=(x,y,w,h-reserve)
        try:
            if kind=="native_chart":
                if where[2]<180*12700 or where[3]<120*12700:
                    issue("chart_slot_too_small",
                          "Native chart is editable but slot is smaller than 180 by 120 pt; inspect axes and labels.",
                          True)
                placed=_embed_chart(slide,item,where)
            elif kind=="native_table":
                placed=_embed_table(slide,item,where)
                if item.table.rows and h/len(item.table.rows)<180000:
                    issue("dense_table","native table may be too dense at target size",False)
            elif kind=="native_picture":
                placed=_embed_image(slide,item.image.blob,where,item)
            elif kind=="declared_picture":
                path=Path(item["path"]).resolve(strict=True)
                if not path.is_file() or path.stat().st_size>40_000_000:
                    raise ValueError("figure is not a bounded raster file")
                placed=_embed_image(slide,path.read_bytes(),where)
            else:
                raise ValueError("unsupported visual")
        except (ValueError,TypeError,KeyError,AttributeError,OSError,BadZipFile) as e:
            issue("unsupported_visual",f"{kind} not transferred: {e}",True)
            continue
        idx=_keep_identity(slide,placed,placeholder) if placeholder is not None else None
        if idx is None:
            issue("visual_promoted","Visual uses an editable shape, not a dedicated target placeholder.",False)
        transfer={"kind":kind,"placeholder_idx":idx,"shape_id":placed.shape_id,
                  "bounds_emu":list(_bounds(placed) or where)}
        if kind in {"native_picture","declared_picture"}:
            crop=[placed.crop_left,placed.crop_top,placed.crop_right,placed.crop_bottom]
            transfer["crop_ltrb"]=crop
            transfer["fit"]="contain_without_additional_crop"
            if kind=="native_picture":
                actual=[item.crop_left,item.crop_top,item.crop_right,item.crop_bottom]
                if any(abs(a-b)>1e-5 for a,b in zip(actual,crop)):
                    issue("picture_crop_changed","Source figure crop changed unexpectedly.",True)
        if caption:
            cap=_set_text(slide,None,[caption],(x,y+h-reserve,w,reserve),11)
            if _possible_overflow(cap,[caption],11):
                issue("caption_overflow","check caption in actual rendered preview",False)
        transfers.append(kind)
        placements.append(transfer)
    return transfers,placements

_FOOTER_TYPES={"footer_text":"FOOTER","date_text":"DATE","slide_number":"SLIDE_NUMBER"}


def _footer_requests(spec):
    requested={}
    for key in ("footer_text","date_text"):
        if key in spec and spec[key] is not None:
            if not isinstance(spec[key],str):
                raise ValueError(key+" must be explicit text")
            requested[key]=spec[key]
    numbered=spec.get("slide_number",False)
    if type(numbered) is not bool:
        raise ValueError("slide_number must be true or false")
    if numbered:
        requested["slide_number"]=True
    return requested


def _footer(slide, layout, requested, number, issue, *, native_number=True):
    """Populate only explicitly requested genuine target placeholders."""
    report=[]
    for field,value in requested.items():
        kind=_FOOTER_TYPES[field]
        matches=[s for s in layout.placeholders if _ph(s)==kind and s.has_text_frame]
        if len(matches)!=1:
            issue("footer_placeholder_missing",
                  f"Target layout has no unique native {kind} slot for {field}.",True)
            continue
        desired=matches[0]
        idx=desired.placeholder_format.idx
        slot=next((s for s in slide.placeholders if s.placeholder_format.idx==idx),None)
        if slot is None:
            slide.shapes.clone_placeholder(desired)
            slot=next((s for s in slide.placeholders if s.placeholder_format.idx==idx),None)
        if slot is None or not slot.has_text_frame or _ph(slot)!=kind:
            issue("footer_placeholder_conflict",f"Could not preserve native {kind} slot.",True)
            continue
        tf=slot.text_frame
        if field=="slide_number":
            text=str(number)
            try:
                if not native_number:
                    # LibreOffice ignores the PPTX firstSlideNum offset for
                    # dynamic fields. Keep the known number and native slot.
                    tf.text=text
                    mode="editable_number"
                    issue("slide_number_offset_static",
                          "Nondefault template start number stored as editable text in its native slot for rendering compatibility.",False)
                    report.append({"field":field,"placeholder_idx":idx,"kind":kind,
                                   "value":text,"mode":mode})
                    continue
                tf.clear()
                fld=OxmlElement("a:fld")
                field_id=uuid5(NAMESPACE_OID,f"{slide.part.partname}:{idx}:slidenum")
                fld.set("id","{"+str(field_id).upper()+"}")
                fld.set("type","slidenum")
                old=desired._element.find(".//"+qn("a:fld"))
                style=old.find(qn("a:rPr")) if old is not None else None
                if style is not None:
                    fld.append(deepcopy(style))
                t=OxmlElement("a:t")
                t.text=text
                fld.append(t)
                tf.paragraphs[0]._p.insert_element_before(fld,"a:endParaRPr")
                mode="native_slide_number"
            except (AttributeError,TypeError,ValueError):
                tf.text=text
                mode="editable_number"
                issue("slide_number_static","Native field unavailable; editable current number placed.",False)
        else:
            tf.text=value
            text=value
            mode="editable_text"
        report.append({"field":field,"placeholder_idx":idx,"kind":kind,"value":text,"mode":mode})
    return report


def build(template_path, specs, output_path, *, starting_path=None):
    """Build a new deck on actual target layouts; preserve editable evidence.

    A spec may give title, bullets, notes, role, layout, a local image visual,
    and a 1-based source_slide. Omitted text comes from that source slide.
    Exact requested wording changes are recorded; originals stay in notes.
    """
    tp=Path(template_path).resolve(strict=True)
    sp=Path(starting_path).resolve(strict=True) if starting_path is not None else None
    out=Path(output_path).resolve()
    if out==tp or out==sp or out.suffix.lower()!=".pptx":
        raise ValueError("output must be a separate PPTX")
    if not isinstance(specs,list) or not 1<=len(specs)<=100 or not all(isinstance(x,dict) for x in specs):
        raise ValueError("provide 1–100 explicit slide specifications")
    target=_presentation(tp)
    start=_presentation(sp) if sp is not None else None
    W,H=target.slide_width,target.slide_height
    if not W or not H:
        raise ValueError("target template has no valid canvas")
    removed=_remove_samples(target)
    auto=start is not None and len(start.slides)==len(specs) and not any("source_slide" in x for x in specs)
    exceptions=[]; report=[]; used=set()
    for j,spec in enumerate(specs,1):
        def issue(code,msg,partial):
            exceptions.append({"slide":j,"code":code,"message":msg,
                               "severity":"partial" if partial else "warning"})

        src=spec.get("source_slide",j if auto else None)
        old_title,old_bullets,old_notes,owned="",[],"",[]
        if src is not None:
            if start is None or type(src) is not int or not 1<=src<=len(start.slides):
                raise ValueError("source_slide must name an actual one-based slide in the starting deck")
            used.add(src)
            source_slide=start.slides[src-1]
            old_title,old_bullets,old_notes,owned,unsupported=_source(source_slide)
            if any("comment" in r.reltype.rsplit("/",1)[-1].casefold()
                   for r in source_slide.part.rels.values()):
                issue("review_comments_not_copied",
                      "Only speaker notes are transferred; author/review comments stay in source.",False)
            for name in unsupported:
                issue("unsupported_source_shape",f"Source slide {src}: {name} not copied natively",True)
        title=spec.get("title",old_title)
        bullets=spec.get("bullets",old_bullets)
        notes=spec.get("notes",old_notes)
        if (not isinstance(title,str) or not isinstance(notes,str) or not isinstance(bullets,list)
                or any(not isinstance(x,str) for x in bullets)):
            raise ValueError("title and notes must be text and bullets a list of text")
        history=[]
        if src is not None and title!=old_title and old_title:
            history.append("Original source title: "+old_title)
        if src is not None and bullets!=old_bullets and old_bullets:
            history += ["Original source body:",*old_bullets]
        if src is not None and notes!=old_notes and old_notes:
            history += ["Original source notes:",old_notes]
        if history:
            notes="\n\n".join(x for x in [notes,"\n".join(history)] if x)
            issue("source_reworded","Changed source text remains in speaker notes",False)
        visuals=[]
        if "visual" in spec:
            visuals.append(spec["visual"])
        if "visuals" in spec:
            if not isinstance(spec["visuals"],list):
                raise ValueError("visuals must be a list of local raster specifications")
            visuals.extend(spec["visuals"])
        for visual in visuals:
            if not isinstance(visual,dict) or visual.get("type","image") not in {"image","picture","figure","raster"}:
                issue("unhandled_declared_visual","visual requires an explicit local raster image",True)
            else:
                owned.append(("declared_picture",visual))
        role=spec.get("role","body")
        if not isinstance(role,str):
            raise ValueError("role must be text")
        requested=_footer_requests(spec)
        li,layout=_layout(target,spec.get("layout"),role,bool(bullets),len(owned),
                          {_FOOTER_TYPES[field] for field in requested})
        slide=target.slides.add_slide(layout)
        t=slide.shapes.title
        b_candidates=[x for x in slide.placeholders if x.has_text_frame and _ph(x) in _CONTENT]
        b_candidates.sort(key=lambda x: (_ph(x)=="SUBTITLE" and role not in
                                        {"cover","title"},x.left or 0))
        b=b_candidates[0] if b_candidates else None
        if t is None and title:
            issue("title_slot","No title placeholder; added editable text within template canvas",False)
        if b is None and bullets:
            issue("body_slot","No body placeholder; added editable text within template canvas",False)
        if title:
            t=_set_text(slide,t,_chunks([title]),(.065*W,.05*H,.87*W,.14*H),30)
        if bullets:
            b=_set_text(slide,b,_chunks(bullets),(.08*W,.22*H,.84*W,.67*H),20)
        boxes=_boxes(slide,b,t,owned,bool(bullets),W,H)
        transfers,placements=_visuals(slide,owned,boxes,issue)
        if t is not None and _possible_overflow(t,[title],30):
            issue("title_overflow","title may overflow; visual render required",False)
        if b is not None and _possible_overflow(b,bullets,20):
            issue("body_overflow","body may overflow; visual render required",False)
        if notes:
            notes_frame=slide.notes_slide.notes_text_frame
            if notes_frame is None:
                issue("notes_slot","Target notes master has no editable notes body",True)
            else:
                notes_frame.text=notes
        first=int(target._element.get("firstSlideNum","1")) if "slide_number" in requested else 1
        fields=_footer(slide,layout,requested,first+j-1,issue,native_number=first==1)
        report.append({"slide":j,"id":spec.get("id",str(j)),"source_slide":src,
                       "role":role,"layout":layout.name,"layout_index":li,
                       "layout_part":str(layout.part.partname),
                       "visuals":transfers,"visual_placements":placements,
                       "footer_fields":fields,
                       "native_title":bool(title and t and t.is_placeholder),
                       "native_body":bool(bullets and b and b.is_placeholder),
                       "layout_optional_fields":[_ph(x) for x in layout.placeholders
                                                 if _ph(x) in {"DATE","FOOTER","SLIDE_NUMBER"}]})
    unmapped=[] if start is None else sorted(set(range(1,len(start.slides)+1))-used)
    if unmapped:
        exceptions.append({"slide":None,"code":"unmapped_source_slides",
                           "message":"Starting slide positions not mapped: "+str(unmapped),
                           "severity":"partial"})
    out.parent.mkdir(parents=True,exist_ok=True)
    with NamedTemporaryFile(dir=out.parent, suffix=".pptx",delete=False) as fh:
        staged=Path(fh.name)
    try:
        target.save(str(staged))
        reopened=Presentation(str(staged))
        if (len(reopened.slides)!=len(specs) or
                (reopened.slide_width,reopened.slide_height)!=(W,H) or
                [str(slide.slide_layout.part.partname) for slide in reopened.slides]!=
                [x["layout_part"] for x in report]):
            raise RuntimeError("reopened deck did not retain target slide-layout mapping")
        for actual,row in zip(reopened.slides,report):
            for field in row["footer_fields"]:
                ph=actual.placeholders[field["placeholder_idx"]]
                if _ph(ph)!=field["kind"] or ph.text_frame.text!=field["value"]:
                    raise RuntimeError("reopened deck lost an explicitly requested footer value")
                if field["mode"]=="native_slide_number":
                    node=ph._element.find(".//"+qn("a:fld"))
                    if node is None or node.get("type")!="slidenum":
                        raise RuntimeError("reopened slide number is not a genuine native field")
        os.replace(staged,out)
    finally:
        staged.unlink(missing_ok=True)
    return {"status":"partial" if any(x["severity"]=="partial" for x in exceptions) else "complete",
            "output":str(out),"path":str(out),"slide_count":len(report),
            "canvas_emu":[W,H],"template_samples_removed":removed,
            "unmapped_source_slides":unmapped,"slides":report,"exceptions":exceptions,
            "warnings":[x["message"] for x in exceptions]}
