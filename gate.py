"""Delivery gate: exit 2 for broken invariants, 1 for review, 0 for checked scope only."""

import json
from pathlib import Path

from deck import VERSION, digest, read


def same(a, b):
    if type(a) is not type(b):
        return False
    if isinstance(a, dict):
        return a.keys() == b.keys() and all(same(a[k], b[k]) for k in a)
    if isinstance(a, list):
        return len(a) == len(b) and all(same(x, y) for x, y in zip(a, b))
    return a == b


TYPES = {
    "string": (str,),
    "number": (float, int),
    "integer": (int,),
    "boolean": (bool,),
    "object": (dict,),
    "array": (list,),
    "null": (type(None),),
}


def simple_schema(value, schema, path, errors, review):
    """Offline fallback for constrained runners without jsonschema."""
    if isinstance(schema, str):
        schema = {"type": schema}
    if not isinstance(schema, dict):
        review.append(path + ": inspect schema manually")
        return
    types = schema.get("type", [])
    types = [types] if isinstance(types, str) else types
    if not isinstance(types, list) or not all(
        isinstance(x, str) and x in TYPES for x in types
    ):
        review.append(path + ": nonstandard type")
        return
    if types and not any(type(value) in TYPES[x] for x in types):
        errors.append(path + ": expected " + str(types))
        return
    if "enum" in schema and not any(same(value, item) for item in schema["enum"]):
        errors.append(path + ": not in enum")
    if "const" in schema and not same(value, schema["const"]):
        errors.append(path + ": constant differs")
    for k in ["minItems", "maxItems", "minLength", "maxLength", "minimum", "maximum"]:
        if k not in schema:
            continue
        if k.endswith("Items") and not isinstance(value, list):
            continue
        if k.endswith("Length") and not isinstance(value, str):
            continue
        if k in ["minimum", "maximum"] and type(value) not in [int, float]:
            continue
        x = len(value) if isinstance(value, (list, str)) else value
        if (k.startswith("min") and x < schema[k]) or (
            k.startswith("max") and x > schema[k]
        ):
            errors.append(path + ": " + k)
    if isinstance(value, dict):
        props = schema.get("properties", {})
        for k in schema.get("required", []):
            if isinstance(k, str) and k not in value:
                errors.append(path + "." + k + ": missing")
        for k, v in value.items():
            if k in props:
                simple_schema(v, props[k], path + "." + k, errors, review)
            elif schema.get("additionalProperties") is False:
                errors.append(path + "." + k + ": unexpected field")
            elif isinstance(schema.get("additionalProperties"), dict):
                simple_schema(
                    v, schema["additionalProperties"], path + "." + k, errors, review
                )
    if isinstance(value, list) and "items" in schema:
        for i, v in enumerate(value):
            simple_schema(v, schema["items"], f"{path}[{i}]", errors, review)
    rest = set(schema) - set(
        "required properties type enum const items minItems maxItems minLength maxLength minimum maximum additionalProperties description title examples default $schema".split()
    )
    if rest:
        review.append(path + ": manual constraints " + str(sorted(rest)))


def contract_check(contract, result, errors, review):
    if isinstance(contract, list):
        contract = {"required_fields": contract}
    if not isinstance(contract, dict) or not contract:
        review.append("read original output_contract manually")
        return
    required = contract.get("required_fields", [])
    if isinstance(required, dict):
        required = [
            {"name": k, "type": v}
            if isinstance(v, str)
            else {**v, "name": k}
            if isinstance(v, dict)
            else k
            for k, v in required.items()
        ]
    if not isinstance(required, list):
        review.append("required_fields: non-list contract")
        required = []
    for item in required:
        name = item.get("name", item.get("field")) if isinstance(item, dict) else item
        if not isinstance(name, str) or not name:
            review.append("unparsed required field: " + str(item)[:120])
            continue
        if name not in result:
            errors.append("missing field: " + name)
        elif isinstance(item, dict):
            simple_schema(
                result[name],
                {
                    k: v
                    for k, v in item.items()
                    if k not in ("name", "field", "required")
                    or k == "required"
                    and isinstance(v, list)
                },
                "$." + name,
                errors,
                review,
            )
    schema = contract.get("json_schema", contract.get("schema", contract))
    if not isinstance(schema, dict) or not any(
        k in schema
        for k in ("properties", "required", "oneOf", "anyOf", "allOf", "type", "$ref")
    ):
        if not required or set(contract) - {
            "required_fields",
            "description",
            "required_files",
        }:
            review.append("non-schema clauses: compare original contract manually")
        return
    schema = {
        k: v
        for k, v in schema.items()
        if k not in ["required_fields", "required_files"]
    }

    # Never dereference network URLs or arbitrary files from the input contract.
    def references(obj):
        if isinstance(obj, dict):
            return any(
                k in ("$ref", "$dynamicRef", "$recursiveRef") or references(v)
                for k, v in obj.items()
            )
        if isinstance(obj, list):
            return any(map(references, obj))
        return False

    try:
        if references(schema):
            raise ImportError
        from jsonschema.validators import validator_for

        cls = validator_for(schema)
        cls.check_schema(schema)
        for error in cls(schema).iter_errors(result):
            errors.append(error.json_path + ": " + error.message[:220])
        if isinstance(schema.get("properties"), dict) and not schema.get("required"):
            optional = set(schema["properties"]) - set(result)
            if optional:
                review.append("unfilled properties: " + str(sorted(optional)))
        if "format" in json.dumps(schema, ensure_ascii=False):
            review.append("verify any declared formats manually")
    except ImportError:
        simple_schema(result, schema, "$", errors, review)
    except Exception as exc:
        review.append("nonstandard contract: " + str(exc)[:160])
        simple_schema(result, schema, "$", errors, review)


def check_file(root, relative, errors, sha=None):
    if not isinstance(relative, str) or not relative.strip():
        errors.append("empty artifact path")
        return
    path = (root / relative).resolve()
    if not path.is_relative_to(root):
        errors.append("outside delivery directory: " + relative)
        return
    if not path.is_file() or not path.stat().st_size:
        errors.append("missing or empty artifact: " + relative)
    elif sha is not None and digest(path) != sha:
        errors.append("artifact hash mismatch: " + relative)


def validate(case, result, ppt, evidence=None, audit_root=None):
    blockers = []
    review = []
    try:
        _validate(case, result, ppt, evidence, blockers, review, audit_root)
    except (
        OSError,
        ValueError,
        TypeError,
        KeyError,
        AttributeError,
        IndexError,
    ) as exc:
        blockers.append("cannot validate delivery: " + str(exc)[:300])
    return {
        "version": VERSION,
        "state": "blocked"
        if blockers
        else "needs_review"
        if review
        else "machine_checks_passed",
        "blockers": list(dict.fromkeys(blockers)),
        "review": list(dict.fromkeys(review)),
    }


def _validate(case, result, ppt, evidence, errors, review, audit_root):
    c = read(case)
    r = read(result)
    p = Path(ppt).resolve()
    root = Path(result).resolve().parent
    if not isinstance(r, dict):
        errors.append("result must be an object")
        return
    json.dumps(r, allow_nan=False)
    if c.get("case_id") is None or not same(r.get("case_id"), c["case_id"]):
        errors.append("case_id value or type differs")
    if not p.is_relative_to(root):
        errors.append("deck outside result directory")
        return
    contract = c.get("output_contract")
    contract_check(contract, r, errors, review)
    if isinstance(contract, dict):
        files = contract.get("required_files", [])
        if isinstance(files, list):
            for f in files:
                if isinstance(f, str):
                    check_file(root, f, errors)
                elif isinstance(f, dict) and "path" in f:
                    check_file(root, f["path"], errors)
                else:
                    review.append("manual file requirement: " + str(f)[:100])
        else:
            review.append("manual required_files check")

    logppt = Path(audit_root) / p.name if audit_root else p
    a = read(logppt.with_suffix(".audit.json"))
    qa = read(logppt.with_suffix(".qa.json"))
    ev = read(evidence or p.parent / "evidence.json")
    rendered = (root / qa["pdf"]).resolve()
    previews = {(root / row["preview"]).resolve(): row["sha256"] for row in qa["pages"]}

    # Only explicit output path fields, not paper citations or generic text.
    def paths(v, key="", slide_page=None):
        if isinstance(v, dict):
            if key == "slides" and type(v.get("page")) is int:
                slide_page = v["page"]
            for k, s in v.items():
                if k == "pdf_path" and key in ("", "outputs", "deliverables", "artifacts"):
                    k = "rendered_pdf_path"
                paths(s, k, slide_page)
        elif isinstance(v, list):
            for s in v:
                paths(s, key, slide_page)
        elif key in (
            "pptx_path",
            "presentation_path",
            "preview_path",
            "rendered_pdf_path",
            "presentation_pdf_path",
            "png_path",
            "output_path",
            "artifact_path",
            "output_files",
        ):
            if not isinstance(v, str):
                if v is not None:
                    errors.append(key + " must name a file")
                return
            check_file(root, v, errors)
            target = (root / v).resolve()
            if key in ("pptx_path", "presentation_path") and target != p:
                errors.append("result references a different presentation")
            if key in ("rendered_pdf_path", "presentation_pdf_path") and target != rendered:
                errors.append(key + " does not point to the verified PDF")
            if key == "png_path" or (key == "preview_path" and target != rendered):
                if target not in previews:
                    errors.append(key + " does not point to a verified preview")
                else:
                    check_file(root, v, errors, previews[target])
                    if slide_page is not None and not any(
                        pg["page"] == slide_page and (root / pg["preview"]).resolve() == target
                        for pg in qa["pages"]
                    ):
                        errors.append(key + " references another slide's preview")

    paths(r)
    count = len(a["pages"])
    if a.get("target_count") is not None and a["target_count"] != count:
        errors.append("page count differs from plan target")
    if a.get("target_seconds") is not None and a["target_seconds"] != sum(
        x.get("seconds") or 0 for x in a["pages"]
    ):
        errors.append("total time differs from plan target")
    if isinstance(r.get("slides"), list):
        if len(r["slides"]) != count:
            review.append(
                "result.slides differs from deck length; verify contract scope"
            )
        for number, slide in enumerate(r["slides"], 1):
            if not isinstance(slide, dict) or number > count:
                continue
            if "page" in slide and not same(slide["page"], number):
                review.append("verify result page index " + str(number))
            if "claim" in slide and slide["claim"] != a["pages"][number - 1]["claim"]:
                review.append("result claim differs from deck plan p" + str(number))
    if not count:
        errors.append("empty deck")
    for name, record in [("deck", a), ("evidence", ev), ("render", qa)]:
        if not same(record.get("case_id"), c.get("case_id")):
            errors.append(name + ": case_id mismatch")
        if not a.get("plan_sha256") or record.get("plan_sha256") != a["plan_sha256"]:
            errors.append(name + ": stale plan")
        if [x["page"] for x in record["pages"]] != list(range(1, count + 1)):
            errors.append(name + ": page sequence/count mismatch")
        errors.extend(name + ": " + e for e in record.get("blockers", []))
        errors.extend(name + ": " + e for e in record.get("issues", []))
        for item in record["pages"]:
            prefix = f"{name} p{item['page']}: "
            errors.extend(prefix + e for e in item.get("blockers", []))
            review.extend(prefix + e for e in item.get("issues", []))
    if a["sha256"] != digest(p) or qa["pptx_sha256"] != a["sha256"]:
        errors.append("PPTX changed since build or export")
    if len({pg["preview"] for pg in qa["pages"]}) != count:
        errors.append("reused or missing preview path")
    check_file(p.parent, qa["pdf"], errors, qa["pdf_sha256"])
    for pg in qa["pages"]:
        check_file(logppt.parent, pg["preview"], errors, pg["sha256"])
    sources = (
        [(s["file"], s["sha256"]) for s in a["sources"]]
        + [(a["template"], a["template_sha256"])]
        + list(ev["source_hashes"].items())
    )
    for f, expected in sources:
        if not Path(f).is_file() or digest(f) != expected:
            errors.append("unavailable or changed source: " + str(f))
    for page, entry in zip(a["pages"], ev["pages"]):
        if page["evidence"] != entry["evidence"] or page["claim"] != entry["claim"]:
            errors.append("evidence/deck mismatch p" + str(page["page"]))
        for obj in page["objects"]:
            if "file" in obj and (
                not Path(obj["file"]).is_file() or digest(obj["file"]) != obj["sha256"]
            ):
                errors.append("image changed: " + str(obj["file"]))
    if ev.get("unreferenced_files"):
        review.append("explain unused inputs: " + str(ev["unreferenced_files"]))
