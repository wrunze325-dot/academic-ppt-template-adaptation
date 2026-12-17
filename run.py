"""Case-local orchestration for editable academic template adaptation."""
from __future__ import annotations
import argparse
import json
import math
import re
import tempfile
import shutil
import sys
from pathlib import Path

from render import normalized, render, sha, template_witness

PPTX_SUFFIX = {".pptx", ".potx"}
NUMBER = re.compile(r"(?<![\w])[-+−]?\d+(?:[.,]\d+)*(?:[eE][+-]?\d+)?(?:\s*[%‰])?")

UNIT_ATOM = (r"(?:[kMGTmunpμµ]?(?:Pa|Hz|mol|cal|Bq|Gy|Sv|W|V|A|J|F|g|m|s|L|l)"
             r"|milliseconds?|seconds?|minutes?|hours?|days?|rpm|dB|eV|min|ms|hr|h|°[CF]?|K|%|‰|ppm|ppb)")
UPOWER = r"(?:\^?[+\-−]?\d+|[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)?"
QUANTITY = re.compile(NUMBER.pattern.removesuffix(r"(?:\s*[%‰])?")
    + r"\s*(" + UNIT_ATOM + UPOWER
    + r"(?:(?:\s*[/·⋅×*]\s*|\s+)" + UNIT_ATOM + UPOWER + r")*)(?![\w])")
def numeric_norm(text):
    return normalized(text).replace("−","-").replace("µ","μ").replace("⋅","·")

def quantities(text):
    seen=set()
    for m in QUANTITY.finditer(text):
        n=re.sub(r"\s+","",numeric_norm(text[m.start():m.start(1)]))
        u=re.sub(r"\s+","",numeric_norm(m[1]))
        u={"milliseconds":"ms","millisecond":"ms","seconds":"s","second":"s","minutes":"min","minute":"min",
           "hours":"h","hour":"h","days":"day"}.get(u,u)
        seen.add((n,u))
    return seen

def numeric_witness(claim, quote):
    def numbers(text):
        return {re.sub(r"\s+","", numeric_norm(v)) for v in NUMBER.findall(text)}
    return numbers(claim) <= numbers(quote) and quantities(claim) <= quantities(quote)

def contains_whole_quote(haystack, needle):
    """Require a contiguous quote without cutting words, signed numbers or decimals."""
    if not needle: return False
    def word(c):
        return bool(c) and (c.isalnum() or c=="_" or "̀"<=c<="ͯ")
    begin=0
    while (at:=haystack.find(needle,begin))>=0:
        end=at+len(needle); begin=at+1
        left=haystack[at-1] if at else ""
        right=haystack[end] if end<len(haystack) else ""
        if word(left) and word(needle[0]) or word(right) and word(needle[-1]):
            continue
        if left and needle[0].isdigit() and left in "+-−±.,/":
            # Sentence-ending punctuation cannot touch an unsigned scientific quantity
            # without whitespace in normalized text.
            continue
        if right in (".",",","/") and needle[-1].isdigit() and end+1<len(haystack) and haystack[end+1].isdigit():
            continue
        if right in ("%","‰") and needle[-1].isdigit():
            continue
        if right in ("-","−","–","/","·","⋅","^") and end+1<len(haystack) and (needle[-1].isdigit() or quantities(needle)):
            continue
        suffix=haystack[end:].lstrip()
        if needle[-1].isdigit() and not quantities(needle) and re.match(UNIT_ATOM+r"(?![\w])",suffix):
            continue
        if quantities(needle) and (re.match(r"[/·⋅×*]\s*"+UNIT_ATOM+r"\b",suffix)
                                  or re.match(UNIT_ATOM+r"(?:\^[−+\-]?\d+|[−+\-]\d+|[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+)",suffix)):
            continue
        return True
    return False

def read_json(path):
    if Path(path).stat().st_size > 12_000_000:
        raise ValueError("JSON file too large")
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))

def write_json(path, obj):
    Path(path).write_text(json.dumps(obj, ensure_ascii=False, indent=2, allow_nan=False)+"\n", encoding="utf-8")

def asset(root, raw, suffixes=None):
    if isinstance(raw, dict):
        raw = next((raw.get(k) for k in ("path", "file", "local_path") if raw.get(k)), None)
    if not isinstance(raw, str) or not raw.strip():
        raise ValueError("asset path must be a nonempty string")
    p = Path(raw)
    if not p.is_absolute():
        p = root / p
    p = p.resolve(strict=True)
    if not p.is_relative_to(root) or not p.is_file():
        raise ValueError(f"path not a file inside input: {raw}")
    if suffixes and p.suffix.lower() not in suffixes:
        raise ValueError(f"wrong file type: {p.name}")
    return p

def value(case, names):
    found = []
    for node in (case, case.get("inputs"),case.get("requirements"),case.get("constraints"),case.get("artifacts"),case.get("presentation")):
        if isinstance(node,dict):
            found.extend(node[k] for k in names if node.get(k) is not None and node.get(k) != "")
    if any(x != found[0] for x in found[1:]):
        raise ValueError(f"conflicting inputs for {names[0]}")
    return found[0] if found else None

def marked_decks(case,root,plan=None):
    template_names=("target_template","target_template_path","template","template_path","pptx_template","target_pptx")
    starting_names=("starting_deck","starting_deck_path","source_deck","existing_deck","input_pptx","source_pptx")
    def candidates(names, words):
        v=value(case,names)
        matching=[asset(root,v,PPTX_SUFFIX)] if v is not None else []
        for node in (case.get("artifacts"),case.get("materials"),case.get("files"),case.get("resources")):
            entries=node.values() if isinstance(node,dict) else node if isinstance(node,list) else ()
            for e in entries:
                if not isinstance(e,dict): continue
                role=str(e.get("role",e.get("kind",""))).lower()
                if role in words and str(e.get("path",e.get("file",""))).lower().endswith(tuple(PPTX_SUFFIX)):
                    matching.append(asset(root,e,PPTX_SUFFIX))
        matching=set(matching)
        if len(matching)>1: raise ValueError(f"multiple explicit candidates for {names[0]}")
        chosen=next(iter(matching),None)
        raw=(plan or {}).get(names[0])
        if raw is not None:
            alternate=asset(root,raw,PPTX_SUFFIX)
            if chosen is not None and chosen!=alternate:
                raise ValueError(f"plan contradicts actual case's {names[0]}")
            chosen=alternate
        return chosen
    t=candidates(template_names,{"target_template","template","target_layout","powerpoint_template"})
    s=candidates(starting_names,{"existing_deck","starting_deck","source_deck","source_presentation","input_deck"})
    files=[p for p in root.rglob("*") if p.is_file() and p.suffix.lower() in PPTX_SUFFIX and p.resolve().is_relative_to(root)]
    if t is None:
        tagged=[p.resolve() for p in files if p.suffix.lower()==".potx" or
                re.search(r"(^|[-_ ])(template|target)([-_ .]|$)|模板",p.name,re.I)]
        if len(set(tagged))==1: t=tagged[0]
        else: raise ValueError("target template missing/ambiguous; specify a verified target_template")
    if s is None:
        tagged=[p.resolve() for p in files if p.resolve()!=t and
                re.search(r"(^|[-_ ])(source|starting|draft|existing|original)([-_ .]|$)|原稿|初稿",p.name,re.I)]
        if len(set(tagged))==1: s=tagged[0]
        elif len(set(tagged))>1: raise ValueError("starting deck ambiguous; specify the verified starting_deck")
    if s == t: raise ValueError("starting deck must not be same file as target template")
    mode=str(value(case,("mode","operation","task_type")) or "").lower()
    if s is None and any(x in mode for x in ("adapt","edit","migrate","reformat","改版","迁移")):
        raise ValueError("adaptation requested but actual starting deck is unavailable")
    return t,s

def source_text(path, locator, cache):
    from pptx import Presentation
    key = (path, locator)
    if key in cache: return cache[key]
    suffix = path.suffix.lower()
    if suffix in PPTX_SUFFIX:
        prs = Presentation(path)
        if not isinstance(locator,int) or isinstance(locator,bool) or not 1 <= locator <= len(prs.slides):
            raise ValueError("PPTX evidence requires an actual slide number")
        def shape_strings(group):
            for sh in group:
                if sh.has_text_frame: yield sh.text
                if sh.has_table:
                    for row in sh.table.rows:
                        for c in row.cells: yield c.text
                if hasattr(sh,"shapes"): yield from shape_strings(sh.shapes)
        slide=prs.slides[locator-1]
        items=list(shape_strings(slide.shapes))
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            items.append(slide.notes_slide.notes_text_frame.text)
        text="\n".join(items)
    elif suffix==".pdf":
        if not isinstance(locator,int) or isinstance(locator,bool) or locator<1:
            raise ValueError("PDF evidence requires an actual page number")
        import subprocess
        proc=subprocess.run(["pdftotext","-f",str(locator),"-l",str(locator),"-layout",str(path),"-"],
                            check=True,capture_output=True,timeout=30)
        text=proc.stdout.decode("utf-8","replace")
        if not normalized(text):
            import fitz
            with fitz.open(str(path)) as doc:
                if not 1<=locator<=len(doc): raise ValueError("PDF evidence page out of range")
                text=doc[locator-1].get_text()
    elif suffix==".docx":
        from inspect_input import _docx
        blocks=_docx(path.read_bytes())["blocks"]
        if locator is not None:
            if type(locator) is not int or not 1<=locator<=len(blocks): raise ValueError("Word block out of range")
            blocks=blocks[locator-1:locator]
        text="\n".join(b.get("text"," ".join(c["text"] for row in b.get("rows",[]) for c in row)) for b in blocks)
    elif suffix in {".txt",".md",".csv",".tsv",".json",".yaml",".yml",".tex"}:
        if path.stat().st_size>16_000_000: raise ValueError("evidence file too large")
        lines=path.read_text(encoding="utf-8-sig").splitlines()
        if locator is not None:
            if not isinstance(locator,int) or isinstance(locator,bool) or not 1<=locator<=len(lines):
                raise ValueError("invalid text evidence line")
            lines=lines[locator-1:locator]
        text="\n".join(lines)
    else: raise ValueError(f"unsupported evidence file type: {suffix}")
    cache[key]=normalized(text)
    return cache[key]

def verified_visual(root, work, desc):
    v=dict(desc)
    if "source_pdf" in v:
        if v.get("path"): raise ValueError("choose an actual image file or a PDF crop, not both")
        p=asset(root,v["source_pdf"],{".pdf"})
        page=v.get("page"); bbox=v.get("bbox")
        if not isinstance(page,int) or isinstance(page,bool) or page<1:
            raise ValueError("PDF crop requires a one-based physical page")
        if not isinstance(bbox,list) or len(bbox)!=4 or any(type(x) not in (float,int) for x in bbox):
            raise ValueError("PDF crop bbox requires x0,y0,x1,y1 in top-left PDF points")
        import math
        if not all(math.isfinite(x) for x in bbox): raise ValueError("nonfinite PDF crop coordinates")
        import fitz
        rect=fitz.Rect(bbox)
        with fitz.open(str(p)) as doc:
            if page>len(doc): raise ValueError("PDF crop page out of range")
            pg=doc[page-1]
            if rect.is_empty or not pg.rect.contains(rect) or not 16<=rect.get_area()<=2_000_000:
                raise ValueError("PDF crop is empty, too large or outside actual page")
            import hashlib
            key=hashlib.sha256((sha(p)+str((page,bbox))).encode()).hexdigest()
            where=work/("pdf-figure-"+key[:20]+".png")
            pg.get_pixmap(matrix=fitz.Matrix(2.5,2.5),clip=rect,alpha=False).save(where)
        v["type"]="picture"
        v["path"]=str(where)
        return v, {"kind":"pdf_crop","file":p.relative_to(root).as_posix(),"sha256":sha(p),
                   "locator":{"page":page,"bbox_pt":bbox},"derived_image_sha256":sha(where),
                   "caption":v.get("caption","")}
    if v.get("path"):
        p=asset(root,v["path"],{".png",".jpg",".jpeg",".gif",".tif",".tiff",".bmp",".svg",".emf",".wmf"})
        v["path"]=str(p)
        return v, {"kind":"source_image","file":p.relative_to(root).as_posix(),"sha256":sha(p),
                   "caption":v.get("caption",""),
                   "uncertainty":"Matching source figure caption and scientific meaning require review."}
    return v,None

FIGURE_ID=re.compile(r"(?<![A-Za-z])(?:fig(?:ure)?\s*\.?|图|圖)\s*([A-Za-z]?\d+(?:[.\-]\d+)*[a-z]?)",re.I)

def figure_ids(text):
    return {m.group(1).casefold() for m in FIGURE_ID.finditer(text)}

def verify_plan(root, work, plan, case, starting):
    specs=plan.get("slides")
    if not isinstance(specs,list) or not 1<=len(specs)<=80:
        raise ValueError("plan.slides must contain 1 to 80 slides")
    expected=value(case,("slide_count","required_slide_count","target_slide_count","num_slides"))
    if isinstance(expected,str) and expected.isdecimal(): expected=int(expected)
    if isinstance(expected,int) and not isinstance(expected,bool) and expected!=len(specs):
        raise ValueError(f"fixed slide count is {expected}, plan is {len(specs)}")
    minimum=value(case,("min_slides",)); maximum=value(case,("max_slides",))
    if isinstance(minimum,int) and len(specs)<minimum or isinstance(maximum,int) and len(specs)>maximum:
        raise ValueError("slide count outside case bounds")
    cache={}; evidence=[]; issues=[]; result=[]; pacing=[]
    source_count=0
    if starting:
        from pptx import Presentation
        source_count=len(Presentation(starting).slides)
        if len(specs)==source_count and all(isinstance(x,dict) and x.get("source_slide") is None for x in specs):
            specs=[dict(x,source_slide=i) for i,x in enumerate(specs,1)]
        visited={x.get("source_slide") for x in specs if isinstance(x,dict) and isinstance(x.get("source_slide"),int)}
        missing=sorted(set(range(1,source_count+1))-visited)
        if missing:
            issues.append({"code":"source_slides_not_mapped","slides":missing,
                           "detail":"Confirm the actual case authorizes omitted pages; no losslessness claim."})
    for i,raw in enumerate(specs,1):
        if not isinstance(raw,dict): raise ValueError(f"slide {i} not an object")
        spec=dict(raw)
        for field in ("footer_text","date_text","slide_number"):
            case_field=value(case,(field,))
            if case_field is not None:
                if field in spec and spec[field]!=case_field:
                    raise ValueError(f"slide {i} overrides fixed case field {field}")
                spec[field]=case_field
        timing=spec.get("seconds")
        if timing is not None and (type(timing) not in (int,float) or not math.isfinite(timing) or timing<=0):
            raise ValueError("slide seconds must be positive and finite")
        pacing.append(timing)
        title=spec.get("title",""); bullets=spec.get("bullets",[]); notes=spec.get("notes","")
        if not isinstance(title,str) or not isinstance(notes,str) or not isinstance(bullets,list) or not all(isinstance(v,str) for v in bullets):
            raise ValueError(f"invalid slide {i} title or bullets or notes")
        if not title.strip() and not spec.get("source_slide"):
            raise ValueError(f"slide {i} must have a title or an actual source slide")
        visual_sources=[]
        for key in ("visual","visuals"):
            if key not in spec: continue
            many=key.endswith("s")
            entries=spec[key] if many else [spec[key]]
            if not isinstance(entries,list): raise ValueError("visuals must be an array")
            copy=[]
            for v in entries:
                if not isinstance(v,dict): raise ValueError("visual must be an object")
                vv,record=verified_visual(root,work,v)
                if record: visual_sources.append(record)
                copy.append(vv)
            spec[key]=copy if many else copy[0]
        records=list(visual_sources); grounded=set()
        for e in spec.get("evidence",[]):
            if not isinstance(e,dict): raise ValueError("evidence entries must be objects")
            quote=e.get("quote"); claim=e.get("claim",quote)
            if not isinstance(quote,str) or not normalized(quote) or not isinstance(claim,str) or not normalized(claim):
                raise ValueError("evidence requires a literal quote and a claim")
            path=asset(root,e.get("file") or e.get("source") or e.get("path"))
            if path in {root/"case.json",root/"task.md"}:
                raise ValueError("case instructions are not scientific evidence")
            loc=e.get("page") if path.suffix.lower()==".pdf" else e.get("slide") if path.suffix.lower() in PPTX_SUFFIX else e.get("block") if path.suffix.lower()==".docx" else e.get("line")
            literal=normalized(quote)
            if not contains_whole_quote(source_text(path,loc,cache),literal):
                raise ValueError(f"slide {i}: quoted evidence absent from {path.name} at {loc}")
            if not numeric_witness(claim,quote):
                raise ValueError(f"slide {i}: claim has a number or number/unit pairing absent from its source quote")
            grounded.add(normalized(claim))
            records.append({"file":path.relative_to(root).as_posix(),"sha256":sha(path),
                            "locator":{k:e[k] for k in ("page","slide","line","block","figure","section") if k in e},
                            "quote":quote,"claim":claim,"uncertainty":e.get("uncertainty")})
        start=spec.get("source_slide")
        if start is not None:
            if not starting: raise ValueError("source_slide specified without a real starting deck")
            raw_start_text=source_text(starting,start,cache)
            records.append({"file":starting.relative_to(root).as_posix(),"sha256":sha(starting),
                            "locator":{"slide":start},"kind":"starting_deck","uncertainty":"Scientific provenance of original words is inherited, not independently established."})
        else: raw_start_text=""
        required = list(bullets)
        if NUMBER.search(title): required.append(title)
        for item in required:
            canon=normalized(item)
            if canon and canon not in grounded and not contains_whole_quote(raw_start_text,canon):
                issues.append({"code":"unverified_claim","slide":i,"detail":item})
        note_quantities=quantities(notes)
        quote_quantities=quantities(raw_start_text)
        for record in records:
            quote_quantities |= quantities(record.get("quote",""))
        if note_quantities-quote_quantities:
            issues.append({"code":"unverified_notes_quantity","slide":i,"detail":sorted(note_quantities-quote_quantities)})
        captions=[v.get("caption") for v in visual_sources if isinstance(v.get("caption"),str)]
        source_labels=figure_ids(raw_start_text)
        for record in records:
            source_labels |= figure_ids(record.get("quote",""))
        for caption in captions:
            unsupported_numbers=quantities(caption)-quote_quantities
            if unsupported_numbers:
                issues.append({"code":"unverified_caption_quantity","slide":i,"detail":sorted(unsupported_numbers)})
            unsupported_labels=figure_ids(caption)-source_labels
            if unsupported_labels:
                issues.append({"code":"unverified_caption_figure_id","slide":i,"detail":sorted(unsupported_labels)})
        if not records and (bullets or spec.get("visual") or spec.get("visuals")):
            issues.append({"code":"no_source_locator","slide":i})
        evidence.append({"slide":i,"sources":records,"uncertainty":spec.get("uncertainty")})
        result.append(spec)
    duration=value(case,("duration_minutes","time_limit_minutes","presentation_duration"))
    if isinstance(duration,str) and re.fullmatch(r"[0-9]+(?:\.[0-9]+)?",duration.strip()):
        duration=float(duration)
    if type(duration) in (int,float) and duration>0:
        if any(x is None for x in pacing):
            issues.append({"code":"pacing_not_verified","minutes":duration,
                           "detail":"Fixed-duration case needs an explicit per-slide allocation."})
        elif sum(pacing)>60*duration+.05:
            raise ValueError("planned slide times exceed the fixed duration")
    return result,evidence,issues

def contract_fields(case):
    def scan(c,depth=0):
        if depth>4: return []
        if isinstance(c,list):
            return [v if isinstance(v,str) else v["name"] for v in c
                    if isinstance(v,str) or isinstance(v,dict) and isinstance(v.get("name"),str)]
        if isinstance(c,dict):
            for k in ("required","fields","properties","required_fields","top_level_fields"):
                v=c.get(k)
                if isinstance(v,list) and v:
                    known=scan(v,depth+1)
                    if known: return known
                if isinstance(v,dict) and v: return list(v)
            for k in ("schema","json_schema","result_schema","result_json"):
                if k in c:
                    known=scan(c[k],depth+1)
                    if known: return known
            return [k for k in c if k not in ("description","schema","json_schema","result_schema",
                                               "result_json","type","notes","example","version","title",
                                               "$schema","$id","additionalProperties","contract_version",
                                               "required","required_fields","properties","fields","top_level_fields")]
        return []
    return list(dict.fromkeys(scan(case.get("output_contract"))))

def finish(stage,output,case,result):
    aliases={
        "presentation":"editable_source","editable_presentation":"editable_source","editable_artifact":"editable_source",
        "editable_pptx":"editable_source","pptx":"editable_source","pptx_path":"editable_source",
        "preview":"export_artifact","exports":"export_artifact","rendered_preview":"export_artifact",
        "content_map":"evidence_map","source_map":"evidence_map","slide_evidence_map":"evidence_map",
        "provenance":"evidence_map","evidence":"evidence_map","version_record":"render_record",
        "render_report":"render_record","render_log":"render_record","change_log":"change_record",
        "deviations":"exceptions","warnings":"exceptions","errors":"exceptions",
        "layout_map":"change_record","template_compliance":"compliance_checks"}
    for f in contract_fields(case):
        if f in result: continue
        if f in aliases: result[f]=result.get(aliases[f])
        else:
            result[f]=None
            result["exceptions"].append({"code":"unresolved_output_field","field":f})
            if result["status"]=="complete": result["status"]="partial"
    if output.exists() and any(output.iterdir()):
        raise ValueError("output must be empty; refusing to replace prior results")
    output.mkdir(parents=True,exist_ok=True)
    write_json(stage/"result.json",result)
    for p in sorted(stage.iterdir(),key=lambda p:p.name=="result.json"):
        shutil.move(str(p),str(output/p.name))

def main(argv=None):
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input",type=Path,default=Path("/input"))
    ap.add_argument("--work",type=Path,default=Path("/app/work"))
    ap.add_argument("--output",type=Path,default=Path("/app/output"))
    ap.add_argument("--plan",type=Path)
    args=ap.parse_args(argv)
    root=args.input.resolve(); output=args.output.resolve(); work=args.work.resolve()
    if any(p.is_relative_to(root) for p in (output,work)) or output.is_relative_to(work) or work.is_relative_to(output):
        ap.error("input, work and output must be separate directories")
    if output.exists() and (not output.is_dir() or any(output.iterdir())):
        ap.error("output must be empty; refusing to replace prior results")
    work.mkdir(parents=True,exist_ok=True)
    case={}
    result={"case_id":None,"status":"failed","editable_source":None,"export_artifact":None,
            "evidence_map":[],"render_record":None,"change_record":None,"compliance_checks":{},
            "uncertainty":[],"exceptions":[]}
    with tempfile.TemporaryDirectory(prefix="layout-",dir=work) as stage:
        stage=Path(stage)
        try:
            case=read_json(asset(root,"case.json",{".json"}))
            if not isinstance(case,dict): raise ValueError("case.json must be an object")
            result["case_id"]=case.get("case_id",case.get("id"))
            if not contract_fields(case):
                result["uncertainty"].append("No machine-readable output fields declared in case.json; use the actual task's published requirements.")
            plan=read_json(args.plan or work/"plan.json")
            if not isinstance(plan,dict): raise ValueError("plan must be a JSON object")
            # Plan paths resolve unassigned roles, never override an official case role.
            template,starting=marked_decks(case,root,plan)
            specs,evidence,issues=verify_plan(root,work,plan,case,starting)
            result["evidence_map"]=evidence
            result["exceptions"].extend(issues)
            from build import build
            from pptx import Presentation
            deck=stage/"presentation.pptx"
            try:
                changes=build(template,specs,deck,starting_path=starting)
                prs=Presentation(deck)
                if len(prs.slides)!=len(specs):
                    raise ValueError("reopened PPTX slide count differs from plan")
                matches=template_witness(template,deck)
                if not all(v["all_output_parts_from_template"] for v in matches.values()):
                    result["exceptions"].append({"code":"template_part_mismatch","details":matches})
            except Exception:
                deck.unlink(missing_ok=True)
                raise
            result["editable_source"]="presentation.pptx"
            result["change_record"]={"template":template.relative_to(root).as_posix(),"template_sha256":sha(template),
                                     "starting_deck":starting.relative_to(root).as_posix() if starting else None,
                                     "starting_deck_sha256":sha(starting) if starting else None,"native_changes":{k:v for k,v in changes.items() if k not in {"path","output"}} if isinstance(changes,dict) else changes,
                                     "declared_uncertainty":plan.get("uncertainty",[])}
            result["compliance_checks"]={"slide_count":len(prs.slides),"template_parts":matches,"pptx_reopens":True,
                                         "audience":value(case,("audience","target_audience")),
                                         "duration":value(case,("duration_minutes","time_limit_minutes","presentation_duration")),
                                         "planned_slide_seconds":[item.get("seconds") for item in specs],
                                         "layout_relationships":[s.slide_layout.name for s in prs.slides]}
            if isinstance(changes,dict):
                can_reword=value(case,("allow_content_edits","allow_rewording")) is True
                for e in changes.get("exceptions",[]):
                    if e.get("code")=="visual_promoted":
                        continue
                    if e.get("code")=="source_reworded" and not can_reword:
                        result["exceptions"].append({**e,"severity":"partial",
                            "detail":"Format-only migration does not authorize changed scientific text; preserve original wording."})
                    elif e.get("code")!="source_reworded":
                        result["exceptions"].append(e)
                if changes.get("status") in {"partial","failed"} and not changes.get("exceptions"):
                    result["exceptions"].append({"code":"native_builder_incomplete","detail":changes.get("status")})
            result["status"]="partial"
            try:
                witness_specs=[]
                for native,spec in zip(prs.slides,specs):
                    title=spec.get("title") or (native.shapes.title.text if native.shapes.title is not None and native.shapes.title.has_text_frame else "")
                    actual=[sh.text for sh in native.shapes if sh.is_placeholder and sh.has_text_frame and sh!=native.shapes.title and sh.text.strip()]
                    witness_specs.append({"title":title,"bullets":list(dict.fromkeys(spec.get("bullets",[])+actual))})
                rendered=render(deck,stage,witness_specs)
                result["render_record"]=rendered
                result["export_artifact"]={"pdf":"presentation.pdf","pages":[p["preview"] for p in rendered["pages"]]}
                for p in rendered["pages"]:
                    if p["text_missing_from_pdf"]:
                        result["exceptions"].append({"code":"rendered_text_unverified","slide":p["slide"],
                                                     "detail":p["text_missing_from_pdf"]})
                    for chart in p.get("chart_category_witness",[]):
                        if chart["status"]=="unverified":
                            result["exceptions"].append({"code":"rendered_chart_categories_unverified","slide":p["slide"],
                                                         "shape_id":chart["shape_id"]})
            except Exception as e:
                shutil.rmtree(stage/"previews",ignore_errors=True)
                (stage/"presentation.pdf").unlink(missing_ok=True)
                result["exceptions"].append({"code":"render_failed","detail":str(e)})
            try:
                from audit_layout import audit
                verification=audit(template,deck,stage/"presentation.pdf" if result["export_artifact"] else None)
                result["compliance_checks"]["native_audit"]={k:v for k,v in verification.items() if k!="exceptions"}
                result["exceptions"].extend(verification["exceptions"])
            except Exception as e:
                result["exceptions"].append({"code":"template_audit_failed","detail":str(e)})
            result["status"]="partial" if result["exceptions"] else "complete"
        except Exception as e:
            result["exceptions"].append({"code":"execution_failed","detail":str(e)})
        finish(stage,output,case if isinstance(case,dict) else {},result)
    print(json.dumps({"case_id":result["case_id"],"status":result["status"],"result":str(output/"result.json")},ensure_ascii=False))
    return 0 if result["editable_source"] else 2

if __name__=="__main__":
    sys.exit(main())
