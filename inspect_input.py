"""Read-only, provenance-bearing inspection for local slide authoring inputs.

Read exact files, not their filenames or advertised contents. Inspection records
locations and cached/native contents; it does not certify scientific conclusions,
font fidelity, rendered layouts, or the truth of statements in a source.
"""

import argparse
from hashlib import sha256
from io import BytesIO
import json
import math
import posixpath
from pathlib import Path, PureWindowsPath
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile

_DECK = {".pptx", ".potx"}
_TEXT = {".md", ".txt", ".json", ".csv", ".tsv", ".yaml", ".yml"}
_IMAGE = {".png", ".jpg", ".jpeg", ".gif", ".tif", ".tiff", ".bmp", ".webp"}
_ROLES = {
    "template": {"template", "template_file", "template_path", "pptx_template",
                 "potx", "layout_template", "provided_template", "master_template",
                 "target_template", "style_template"},
    "starting_deck": {"starting_deck", "starting_pptx", "existing_deck", "existing_pptx",
                      "existing_presentation", "draft_deck", "draft_pptx", "base_deck",
                      "edit_target", "presentation_to_edit", "original_pptx"},
    "source_deck": {"source_deck", "source_pptx", "source_presentation", "reference_deck"},
    "source_document": {"source_document", "source_pdf", "paper", "paper_pdf",
                        "manuscript", "source_text"},
}
_PROTECTED = {"case.json", "task.md", "environment/resources.yaml"}
_WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _label(value):
    return getattr(value, "name", str(value)) if value is not None else None


def _expr_name(value):
    return re.sub(r"[-\s]+", "_", value.casefold()) if isinstance(value, str) else ""


def _geo(shape):
    return [None if v is None else int(v)
            for v in (shape.left, shape.top, shape.width, shape.height)]


def _placeholder(shape):
    if not shape.is_placeholder:
        return None
    ph = shape.placeholder_format
    return {"idx": ph.idx, "type": _label(ph.type)}


def _pres(data, ext):
    from pptx import Presentation
    from zipfile import ZIP_DEFLATED

    stream = BytesIO(data)
    with ZipFile(stream) as source:
        if len(source.infolist()) > 15_000 or sum(x.file_size for x in source.infolist()) > 512*1024**2:
            raise ValueError("PowerPoint package exceeds inspection safety limits")
        if ext == ".potx":
            # Change only the main content type for the local in-memory reader.
            # A filename such as 'template.potx' is not sufficient evidence.
            mime = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
            manifest = source.read("[Content_Types].xml")
            if mime not in manifest:
                raise ValueError("POTX is not declared as an OOXML template")
            stream = BytesIO()
            with ZipFile(stream, "w", compression=ZIP_DEFLATED) as dest:
                for item in source.infolist():
                    payload = source.read(item)
                    if item.filename == "[Content_Types].xml":
                        payload = payload.replace(mime, mime.replace(b".template.", b".presentation."), 1)
                    dest.writestr(item.filename, payload)
    stream.seek(0)
    return Presentation(stream)


def _series_cache(series, axis):
    """Typed OOXML point cache; for linked data it may be stale."""
    nodes = series._element.xpath(f"./c:{axis}//c:pt")
    return [{"index": int(node.get("idx")), "value": "".join(node.xpath("./c:v/text()"))}
            for node in nodes]


def _chart(shape):
    ch = shape.chart
    title = None
    if ch.has_title and ch.chart_title.has_text_frame:
        title = ch.chart_title.text_frame.text
    plots = []
    for plot in ch.plots:
        items = []
        for s in plot.series:
            items.append({"name": s.name, "cache": {
                key: rows for key in ("cat", "val", "xVal", "yVal", "bubbleSize")
                if (rows := _series_cache(s, key))}})
        plots.append({"series": items})
    return {"kind": _label(ch.chart_type), "title": title, "plots": plots,
            "basis": "native chart cached points, not a refreshed embedded/external workbook"}


def _shape(shape, where, detailed=True):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    result = {"locator": where, "id": shape.shape_id, "name": shape.name,
              "type": _label(shape.shape_type), "bounds_emu": _geo(shape),
              "placeholder": _placeholder(shape)}
    if shape.has_text_frame:
        text = shape.text_frame
        result["text"] = text.text
        if detailed:
            result["paragraphs"] = [{"text": p.text, "level": p.level}
                                    for p in text.paragraphs]
    if not detailed:
        return result
    if shape.has_table:
        table = shape.table
        result["table"] = {"row_count": len(table.rows), "column_count": len(table.columns),
                           "cells": [[{"row": j, "column": k,
                                       "locator": f"{where}/cell[{j},{k}]",
                                       "text": cell.text, "is_spanned": cell.is_spanned,
                                       "merge_origin": cell.is_merge_origin,
                                       "span_rows": cell.span_height, "span_cols": cell.span_width}
                                      for k, cell in enumerate(row.cells, 1)]
                                     for j, row in enumerate(table.rows, 1)]}
    if shape.has_chart:
        try:
            result["chart"] = _chart(shape)
        except (AttributeError, ValueError, TypeError, NotImplementedError, KeyError) as e:
            result["chart"] = {"status": "not_extracted", "reason": type(e).__name__}
    if (shape.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE)
            or shape._element.tag.endswith("}pic")):
        nv = shape._element.xpath(".//p:cNvPr")
        result["visual"] = {"alt_text": nv[0].get("descr") if nv else None}
        try:
            image = shape.image
            result["visual"].update(sha256=sha256(image.blob).hexdigest(),
                                    size_px=list(image.size), content_type=image.content_type,
                                    crop_fraction=[shape.crop_left, shape.crop_top,
                                                   shape.crop_right, shape.crop_bottom],
                                    basis="embedded image bytes")
        except (AttributeError, ValueError, TypeError, KeyError):
            result["visual"]["basis"] = "embedded image unavailable; no linked asset fetched"
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        result["children"] = [_shape(s, f"{where}/shape[{k}]:{s.shape_id}")
                              for k, s in enumerate(shape.shapes, 1)]
    return result


def _original_slide_parts(data):
    # The reader can re-number its in-memory slide parts. Keep source package
    # relationship targets, not those rewritten names, as the evidence anchor.
    pns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    rns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    with ZipFile(BytesIO(data)) as archive:
        doc = ET.fromstring(archive.read("ppt/presentation.xml"))
        rels = ET.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
    targets = {node.get("Id"): node.get("Target") for node in rels
               if node.get("TargetMode") != "External"}
    result = {}
    for s in doc.findall(f"./{pns}sldIdLst/{pns}sldId"):
        target = targets.get(s.get(rns + "id"))
        if target:
            result[int(s.get("id"))] = posixpath.normpath(
                target if target.startswith("/") else "/ppt/" + target)
    return result


def _deck(data, ext):
    p = _pres(data, ext)
    original_parts = _original_slide_parts(data)
    masters, layout_ref = [], {}
    for mi, m in enumerate(p.slide_masters):
        mrec = {"index": mi, "part": str(m.part.partname), "layouts": []}
        mrec["shapes"] = [_shape(s, f"master[{mi}]/shape[{k}]:{s.shape_id}", False)
                          for k,s in enumerate(m.shapes,1)]
        for li, lay in enumerate(m.slide_layouts):
            part = str(lay.part.partname)
            layout_ref[part] = {"master": mi, "layout_index": li, "name": lay.name, "part": part}
            shapes = [_shape(s, f"master[{mi}]/layout[{li}]/shape[{k}]:{s.shape_id}", False)
                      for k,s in enumerate(lay.shapes,1)]
            mrec["layouts"].append({**layout_ref[part], "shapes": shapes,
                                     "placeholders": [s for s in shapes if s["placeholder"] is not None]})
        masters.append(mrec)
    slides = []
    for i, s in enumerate(p.slides, 1):
        where = f"slide[{i}]"
        notes = None
        if s.has_notes_slide:
            nf = s.notes_slide.notes_text_frame
            if nf is not None:
                notes = {"locator": where + "/speaker_notes", "text": nf.text}
        lp = str(s.slide_layout.part.partname)
        slides.append({"index": i, "slide_id": s.slide_id, "locator": where,
                        "part": original_parts.get(s.slide_id), "reader_part": str(s.part.partname),
                       "layout": layout_ref.get(lp, {"part": lp}),
                       "shapes": [_shape(sh, f"{where}/shape[{k}]:{sh.shape_id}")
                                  for k, sh in enumerate(s.shapes, 1)], "notes": notes})
    return {"kind": "powerpoint", "declared_template": ext == ".potx",
            "size_emu": [int(p.slide_width), int(p.slide_height)],
            "slide_count": len(slides), "masters": masters, "slides": slides,
            "locations": "slides/shapes are one-based ordinals, ids/part names are separate; master/layout indexes zero-based",
            "style_limit": "reported native declarations, not measured visual appearance or substituted fonts"}


def _pdf(data):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    if not hasattr(fitz, "Rect"):
        raise ValueError("PyMuPDF is unavailable")
    with fitz.open(stream=data,filetype="pdf") as doc:
        if doc.needs_pass:
            raise ValueError("encrypted PDF has no inspectable text without its password")
        pages = []
        for i, page in enumerate(doc,1):
            text = page.get_text("text", sort=False)
            pages.append({"page": i, "locator": f"physical_page[{i}]",
                          "text": text, "page_label": page.get_label() or None,
                          "rotation": page.rotation, "size_pt": [page.rect.width,page.rect.height],
                          "ocr_needed": not bool(text.strip())})
        return {"kind":"pdf","page_count":len(pages),"pages":pages,
                "text_basis":"native PDF text extraction; no OCR or inferred reading order"}


def _word_text(node):
    pieces = []
    for child in node.iter():
        if child.tag in {f"{{{_WORD}}}t", f"{{{_MATH}}}t"}:
            pieces.append(child.text or "")
        elif child.tag == f"{{{_WORD}}}tab":
            pieces.append("\t")
        elif child.tag in {f"{{{_WORD}}}br", f"{{{_WORD}}}cr"}:
            pieces.append("\n")
    return "".join(pieces)


def _docx(data):
    ns = {"w": _WORD}
    with ZipFile(BytesIO(data)) as archive:
        info = archive.getinfo("word/document.xml")
        if info.file_size > 32*1024**2:
            raise ValueError("Word main document XML exceeds safety limit")
        root = ET.fromstring(archive.read(info))
    body = root.find("w:body", ns)
    if body is None:
        raise ValueError("empty Word main document body")
    items = []
    for i, item in enumerate(body, 1):
        where = f"body[{i}]"
        if item.tag == f"{{{_WORD}}}p":
            items.append({"locator":where, "kind":"paragraph","text":_word_text(item)})
        elif item.tag == f"{{{_WORD}}}tbl":
            cells = [[{"locator":f"{where}/row[{r}]/cell[{c}]", "text":_word_text(cell)}
                      for c,cell in enumerate(row.findall("w:tc",ns),1)]
                     for r,row in enumerate(item.findall("w:tr",ns),1)]
            items.append({"locator":where,"kind":"table","rows":cells})
        else:
            text = _word_text(item)
            if text:
                items.append({"locator":where,"kind":"other_native_block","text":text})
    return {"kind":"word","blocks":items,
            "limit":"main body only; no pagination, OCR, formula evaluation, or headers/footnotes claimed"}


def _inspect_file(data, ext):
    if ext in _DECK:
        return _deck(data,ext)
    if ext == ".pdf":
        return _pdf(data)
    if ext == ".docx":
        return _docx(data)
    if ext in _TEXT:
        exact = data.decode("utf-8-sig")
        return {"kind":"text","encoding":"UTF-8","text":exact,
                "bom":data.startswith(b"\xef\xbb\xbf"),"line_count":len(exact.splitlines())}
    if ext in _IMAGE:
        from PIL import Image
        with Image.open(BytesIO(data)) as im:
            return {"kind":"image","format":im.format,"size_px":list(im.size),
                    "limit":"dimensions only; image has not been OCR'd"}
    return {"kind":"other","status":"not_extracted"}


def _source_path(value, root, names):
    if not isinstance(value,str) or not value.strip():
        return None
    value = value.replace("\\", "/")
    path = Path(value)
    if value.startswith("/input/"):
        value = value[len("/input/"):]
    elif path.is_absolute():
        try:
            value = path.relative_to(root).as_posix()
        except ValueError:
            return None
    if PureWindowsPath(value).drive or any(part in {"..",""} for part in value.split("/")):
        return None
    if value.startswith("./"):
        value = value[2:]
    return value if value in names else None


def _roles(value, trail=()):
    if isinstance(value,list):
        for i,x in enumerate(value):
            yield from _roles(x,(*trail,str(i)))
    elif isinstance(value,dict):
        def files(x):
            if isinstance(x,str):
                yield x
            elif isinstance(x,list):
                for item in x:
                    yield from files(item)
            elif isinstance(x,dict):
                for k in ("path", "file", "filename", "relative_path"):
                    if k in x and isinstance(x[k],str):
                        yield x[k]
        declarations = {_expr_name(value.get(key)) for key in ("role","kind","type")}
        pointer = "/" + "/".join(k.replace("~","~0").replace("/","~1") for k in trail)
        for role, aliases in _ROLES.items():
            if declarations & aliases:
                for ref in files(value):
                    yield role,ref,pointer
        for k, v in value.items():
            for role, aliases in _ROLES.items():
                if _expr_name(k) in aliases:
                    esc = k.replace("~","~0").replace("/","~1")
                    for ref in files(v):
                        yield role,ref,(pointer.rstrip("/") + "/" + esc)
            yield from _roles(v,(*trail,k))


def _possible(kind, entry):
    if entry.get("status") != "ok":
        return False
    suffix = Path(entry["path"]).suffix.lower()
    if kind == "template":
        return suffix in _DECK
    if kind in {"starting_deck", "source_deck"}:
        return suffix == ".pptx"
    return suffix in ({".pdf", ".docx"} | _TEXT) and entry["path"] not in _PROTECTED


def _selection(case, root, inspected, issues, overrides):
    candidates = {role:[name for name, e in inspected.items() if _possible(role, e)]
                  for role in _ROLES}
    declarations = {role:{} for role in _ROLES}
    unresolved = {role:[] for role in _ROLES}
    for role, ref, pointer in _roles(case):
        path = _source_path(ref,root,inspected)
        if path in candidates[role]:
            declarations[role].setdefault(path,[]).append(pointer)
        elif Path(ref).suffix.lower() in _DECK | {".pdf", ".docx"} | _TEXT:
            unresolved[role].append(pointer)
    selected, basis = {}, {}
    for role in _ROLES:
        if role in overrides:
            path = _source_path(overrides[role],root,inspected)
            if path not in candidates[role]:
                raise ValueError(f"explicit {role} selection is not a compatible actual input file")
            selected[role], basis[role] = path, {"source":"runtime_override"}
        elif unresolved[role]:
            selected[role] = None
            issues.append({"kind":"unresolved_case_role","role":role,
                           "pointers":sorted(set(unresolved[role])),
                           "resolution":"verify the actual file or select an existing candidate"})
        elif len(declarations[role]) == 1:
            path, pointers = next(iter(declarations[role].items()))
            selected[role], basis[role] = path, {"source":"case_path","pointers":sorted(set(pointers))}
        elif len(declarations[role]) > 1:
            selected[role] = None
            issues.append({"kind":"ambiguous_case_role","role":role,
                           "candidates":sorted(declarations[role]),
                           "resolution":"provide an explicit runtime selection"})
        else:
            certain = ([x for x in candidates[role] if inspected[x].get("declared_template")]
                       if role == "template" else
                       [x for x in candidates[role] if inspected[x]["kind"] in {"word","pdf"}]
                       if role == "source_document" else [])
            selected[role] = certain[0] if len(certain)==1 else None
            if selected[role] is not None:
                basis[role] = {"source":"sole_declared_POTX" if role == "template"
                               else "sole_readable_PDF_or_Word_candidate_not_authoritative"}
    return candidates,selected,basis


def inspect(root, *, selection=None):
    """Return actual input inventory, contents, locators, contract and role candidates."""
    r = Path(root).resolve(strict=True)
    if not r.is_dir():
        raise ValueError("input must be the runtime input directory")
    override = selection or {}
    if not isinstance(override,dict) or set(override)-_ROLES.keys():
        raise ValueError("unknown runtime input role")
    files, issues, contents = [], [], {}
    for f in sorted(r.rglob("*"),key=lambda p:p.relative_to(r).as_posix()):
        name = f.relative_to(r).as_posix()
        if f.is_symlink():
            issues.append({"kind":"symlink_skipped","path":name})
        elif f.is_file() and f.resolve().is_relative_to(r):
            files.append((name,f))
    used_bytes = 0
    for name, f in files:
        entry = {"path":name,"bytes":f.stat().st_size}
        contents[name] = entry
        if entry["bytes"] > 128*1024**2 or used_bytes+entry["bytes"] > 384*1024**2:
            entry.update(status="not_extracted",reason="inspection byte limit")
        else:
            try:
                data = f.read_bytes()
                used_bytes += len(data)
                entry.update(bytes=len(data),sha256=sha256(data).hexdigest())
                entry.update(status="ok")
                entry.update(_inspect_file(data,f.suffix.lower()))
            except Exception as exc:
                entry.update(status="not_extracted",reason=f"{type(exc).__name__}: {exc}")
        if entry["status"] != "ok":
            issues.append({"kind":"source_not_extracted","path":name,"detail":entry.get("reason","unsupported type")})

    case = None
    if "case.json" in contents and contents["case.json"].get("status") == "ok":
        try:
            def invalid(s):
                raise ValueError(f"non-finite JSON constant {s}")
            def finite(s):
                v = float(s)
                if not math.isfinite(v):
                    raise ValueError(f"JSON number exceeds finite float range: {s}")
                return v
            def unique(fields):
                obj = {}
                for k,v in fields:
                    if k in obj:
                        raise ValueError("duplicate JSON object key")
                    obj[k] = v
                return obj
            case = json.loads(contents["case.json"]["text"],parse_constant=invalid,
                              parse_float=finite,object_pairs_hook=unique)
            if not isinstance(case,dict):
                raise ValueError("case.json root is not an object")
        except (ValueError,TypeError) as e:
            case = None
            issues.append({"kind":"invalid_case_json","detail":str(e)})
    else:
        issues.append({"kind":"missing_case_json"})
    candidates, choices, basis = _selection(case,r,contents,issues,override)
    constraints = ({k:v for k,v in case.items() if k in {
        "output_contract","constraints","requirements","instructions","task","deliverables","acceptance"}
                    } if case is not None else {})
    inventory = [{k:e[k] for k in ("path","bytes","sha256","kind","status") if k in e}
                 for e in contents.values()]
    return {"case":case,"constraints":constraints,"task_text":contents.get("task.md",{}).get("text"),
            "inventory":inventory,"documents":contents,"candidates":candidates,
            "selection":choices,"selection_basis":basis,"issues":issues}


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--input", type=Path, required=True)
    p.add_argument("--out", type=Path, required=True)
    p.add_argument("--select",action="append",default=[],metavar="ROLE=RELATIVE_PATH")
    a = p.parse_args(argv)
    overrides={}
    for term in a.select:
        role, sep, path = term.partition("=")
        if not sep or role not in _ROLES or role in overrides or not path:
            p.error("each --select requires one distinct known ROLE=RELATIVE_PATH")
        overrides[role]=path
    if a.out.resolve().is_relative_to(a.input.resolve()):
        p.error("inspection output must not be inside the immutable input directory")
    info=inspect(a.input,selection=overrides)
    a.out.parent.mkdir(parents=True,exist_ok=True)
    a.out.write_text(json.dumps(info,ensure_ascii=False,indent=2,allow_nan=False)+"\n",encoding="utf-8")
    print(json.dumps({"files":len(info["inventory"]),"selection":info["selection"],
                      "issues":len(info["issues"]),"output":str(a.out)},ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
