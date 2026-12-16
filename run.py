"""One bounded draft/export pass; independent re-read of the actual delivered objects."""

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import deck as d
import evidence as ev
import gate
from proof import hits, refs
from render_check import blank_preview


def scan(files):
    target, *sources = files
    outputs = {"template.json", "scan.json", "corpus.json"}
    for i in range(1, len(sources) + 1):
        outputs.update((f"source-{i}.json", f"source-{i}.txt", f"original-{i}.json"))
    if {Path(f).resolve() for f in files} & {Path(f).resolve() for f in outputs}:
        raise ValueError("scan would overwrite input; use a separate work directory")
    info = d.inspect(target)
    d.save("template.json", info)
    print(
        "size in points:", info["size_pt"], "; slides in template:", len(info["slides"])
    )
    print("Layout slots idx:type (? = no box); see template.json for exact coordinates.")
    for n, layout in list(info["layouts"].items())[:20]:
        slots = [f"{s['idx']}:{s['type']}" + ("" if s["box"] else "?")
                 for s in layout["slots"] if s["type"] not in ("dt", "ftr", "sldNum")]
        print(Path(n).stem, layout["name"], " ".join(slots))
    if len(info["layouts"]) > 20:
        print("More layouts in template.json:", len(info["layouts"]) - 20)
    corpus = {}
    inventory = []
    for i, src in enumerate(sources, 1):
        row = {"file": src}
        inventory.append(row)
        try:
            if Path(src).suffix.lower() in (".pptx", ".potx"):
                d.save("original-%d.json" % i, d.inspect(src))
                row["original"] = "original-%d.json" % i
            ev.index("source-%d.json" % i, [src])
            corpus.update(d.read("source-%d.json" % i))
            text = corpus[src]["pages"]
            Path("source-%d.txt" % i).write_text(
                "\n".join(
                    f"\n--- {src} | p.{j} ---\n{t}" for j, t in enumerate(text, 1)
                ),
                encoding="utf8",
            )
            row.update(text="source-%d.txt" % i, pages=len(text),
                       sparse=corpus[src]["sparse"], sha256=corpus[src]["sha256"])
        except Exception as ex:
            row["read_separately"] = str(ex)[:130]
            # Never leave a stale text/cache under the index of a failed source.
            d.save("source-%d.json" % i, {})
            if Path(src).suffix.lower() in (".pptx", ".potx") and "original" not in row:
                d.save("original-%d.json" % i, {"read_separately": src})
            Path("source-%d.txt" % i).write_text(
                "Index unavailable. Read the original separately: " + src, encoding="utf8")
            print("Read separately:", src, str(ex)[:130])
    d.save("corpus.json", corpus)
    d.save("scan.json", {"template": target, "template_sha256": info["sha256"],
                         "inputs": inventory})
    print("scan.json lists current inputs and sparse pages, not proof of reading.")


def export(ppt, engine, timeout):
    if engine == "auto":
        engine = (
            "powerpoint"
            if os.name == "nt"
            and not d.find_office()
            else "libreoffice"
        )
    if engine == "powerpoint":
        pdf = ppt.with_suffix(".pdf")
        if os.name != "nt":
            raise RuntimeError("PowerPoint requires Windows, Office and comtypes")
        out = subprocess.run(
            [
                sys.executable,
                "-B",
                str(Path(__file__).with_name("office.py")),
                str(ppt.resolve()),
                str(pdf.resolve()),
            ],
            capture_output=True,
            timeout=timeout,
        )
        if out.returncode or not pdf.is_file() or not pdf.stat().st_size:
            raise RuntimeError(out.stderr.decode("utf8", "replace")[:220])
        run = json.loads(out.stdout.decode("utf-8-sig"))
        run.update(pptx=d.digest(ppt), pdf=d.digest(pdf))
        d.save(ppt.with_suffix(".render.json"), run)
    else:
        pdf = d.render(ppt, timeout)
    return pdf


def verify_objects(plan, actual, corpus):
    """Map a short source span to actual XML object IDs, not just planned text."""
    deck = d.inspect(actual)
    parts = d.unpack(actual)
    pages = []
    errors = []
    review = []
    if len(deck["slides"]) != len(plan["slides"]):
        errors.append("slide count changed")
    for pg, s in zip(plan["slides"], deck["slides"]):
        n = s["page"]
        tag = f"p{n}: "
        objects = {o["name"]: o for o in s["objects"]}
        bindings = []
        if len(objects) != len(s["objects"]):
            errors.append(tag + "duplicate object names")
        if not str(pg.get("notes", "")).strip() or not "\n".join(s["notes"]).startswith(
            pg["notes"].strip()
        ):
            errors.append(tag + "notes missing or changed")
        names = []
        expected = {}
        for j, it in enumerate(pg["items"], 1):
            role = d.role_of(it)
            name = it.get("name", role + "-" + str(j))
            expected[name] = it
            if role not in ("footer", "number", "source"):
                names.append(name)
            obj = objects.get(name)
            if not obj:
                errors.append(tag + "object not found: " + name)
                continue
            if (
                "text" in it
                and role != "number"
                and "\n".join(obj["text"]) != it["text"]
            ):
                errors.append(tag + name + " text differs")
            if "rows" in it and obj["text"] != [
                line
                for row in it["rows"]
                for cell in row
                for line in str(cell).split("\n")
            ]:
                errors.append(tag + name + " table differs")
            if "image" in it and (
                not obj["media"]
                or d.sha(parts[obj["media"][0]]) != d.digest(it["image"])
            ):
                errors.append(tag + name + " image differs")
            if "chart" in it:
                spec = it["chart"]
                original = d.unpack(spec["deck"])[spec["part"]]
                if not obj["charts"] or parts[obj["charts"][0]] != original:
                    errors.append(tag + name + " chart differs")
        attached = set()
        for e in pg.get("evidence", []):
            if not isinstance(e, dict):
                review.append(tag + "needs a structured citation")
                continue
            targets = e.get("objects", names if len(pg["evidence"]) == 1 else [])
            if not targets:
                review.append(tag + "assign object names to each citation")
            src = e.get("file")
            k = e.get("page")
            quote = str(e.get("quote", ""))
            loc = e.get("loc", "")
            texts = corpus.get(src, {}).get("pages", [])
            valid = type(k) is int and 1 <= k <= len(texts)
            if not valid:
                errors.append(tag + "bad source page: " + str((src, k)))
            anchored = bool(
                valid and d.norm(quote) and d.norm(quote) in d.norm(texts[k - 1])
            )
            if not anchored:
                review.append(tag + "confirm visually: " + str(loc))
            for name in targets:
                if name not in objects or name not in expected:
                    errors.append(tag + "unknown evidence target: " + str(name))
                    continue
                attached.add(name)
                obj = objects[name]
                item = expected[name]
                ref = item.get("ref", "")
                if ref and refs(ref) - refs(str(loc) + " " + quote):
                    review.append(tag + name + " verify figure at " + str(loc))
                binding = dict(
                    name=name,
                    shape_id=obj["id"],
                    part=s["part"],
                    source=src,
                    page=k,
                    loc=loc,
                    quote=quote,
                    anchor_found=anchored,
                )
                if "image" in item:
                    side = Path(str(item["image"]) + ".json")
                    if side.exists():
                        crop = d.read(side)
                        binding["crop"] = crop
                        if (
                            crop.get("crop_sha256") != d.digest(item["image"])
                            or crop.get("source_sha256")
                            != corpus.get(src, {}).get("sha256")
                            or crop.get("page") != k
                        ):
                            errors.append(
                                tag + name + " crop does not match this source/page"
                            )
                bindings.append(binding)
            for fact in e.get("facts", []):
                if not fact.get("object"):
                    continue
                name = fact["object"]
                obj = objects.get(name)
                if not obj or name not in targets:
                    errors.append(tag + "unbound fact: " + name)
                    continue
                it = expected[name]
                text = "\n".join(obj["text"])
                if "rows" in it:
                    cells = iter(obj["text"])
                    text = "\n".join(
                        " | ".join(
                            " ".join(next(cells, "") for _ in str(c).split("\n"))
                            for c in row
                        )
                        for row in it["rows"]
                    )
                if not anchored or not hits(quote, fact) or not hits(text, fact, True):
                    review.append(
                        tag + name + " recheck fact " + str(fact.get("value"))
                    )
        if set(names) - attached:
            review.append(tag + "unassigned: " + str(sorted(set(names) - attached)))
        pages.append(
            dict(
                page=n,
                claim=pg.get("claim"),
                notes=pg.get("notes", "").strip(),
                seconds=pg.get("seconds"),
                layout=s["layout"],
                old=pg.get("old"),
                changes=pg.get("changes", []),
                uncertainty=pg.get("uncertainty", []),
                bindings=bindings,
            )
        )
    return pages, errors, review


def put(src, dst):
    dst.parent.mkdir(parents=True, exist_ok=True)
    temp = dst.with_name("." + dst.name + ".part")
    shutil.copyfile(src, temp)
    temp.replace(dst)
    if d.digest(dst) != d.digest(src):
        raise ValueError("copy mismatch: " + str(dst))


def expand(obj, fields):
    if isinstance(obj, dict):
        return {k: expand(v, fields) for k, v in obj.items()}
    if isinstance(obj, list):
        return [expand(x, fields) for x in obj]
    if isinstance(obj, str) and obj.startswith("$") and obj[1:] in fields:
        return fields[obj[1:]]
    return obj


def files(root):
    return {
        x.relative_to(root).as_posix(): d.digest(x)
        for x in sorted(root.rglob("*"))
        if x.is_file()
    }


def make(args):
    begin = time.monotonic()
    out = Path(args.out).resolve()
    # Even a malformed plan must not silently leave "check" on a previous deck.
    try:
        prior = d.read("last-run.json")
    except (FileNotFoundError, ValueError):
        prior = {}
    d.save("last-run.json", {**prior, "pending_make": str(out)})
    c = d.read(args.case)
    plan = d.read(args.plan)
    out.mkdir(parents=True, exist_ok=True)
    if "case_id" not in plan:
        plan["case_id"] = c["case_id"]
    if not gate.same(plan["case_id"], c["case_id"]):
        raise ValueError("case ID or type mismatch")
    name = plan.get("filename", "talk.pptx")
    if name != Path(name).name or not name.endswith(".pptx"):
        raise ValueError("filename must be a simple .pptx name")
    stage = Path(tempfile.mkdtemp(prefix="draft-", dir=Path.cwd())).resolve()
    ppt = stage / name
    pdf = ppt.with_suffix(".pdf")
    print("Run directory:", stage, flush=True)
    if stage.is_relative_to(out):
        raise ValueError("use different work/output directories")
    if any(out.iterdir()):
        raise ValueError("choose an empty output directory; previous draft retained")
    plan_hash = d.plan_id(plan)
    state = {
        "version": d.VERSION,
        "case_id": c["case_id"],
        "plan_sha256": plan_hash,
        "case_sha256": d.digest(args.case),
        "status": "partial",
        "files": {},
        "issues": [],
    }
    dest = out / "result.json"
    statefile = stage / "record.json"
    published = []
    errors = []
    review = []

    def checkpoint(reason):
        state["issues"] = [reason] + errors + review
        state["files"] = {x: d.digest(out / x) for x in published}
        d.save(statefile, state)
        d.save(
            dest,
            {
                "case_id": c["case_id"],
                "status": "partial",
                "artifacts": published,
                "limitations": state["issues"],
            },
        )

    checkpoint("building presentation")
    try:
        d.build(plan, ppt)
        put(ppt, out / name)
        published.append(name)
        checkpoint("presentation built; export pending")
    except Exception as exc:
        checkpoint("build failed: " + str(exc)[:400])
        raise
    audit = d.read(ppt.with_suffix(".audit.json"))
    qa = {}
    renderer = {}
    corpus = {}
    ep = stage / "evidence.json"
    try:
        export(ppt, args.engine, max(5, min(100, args.timeout)))
        renderer = d.read(ppt.with_suffix(".render.json"))
        if renderer["pptx"] != d.digest(out / name) or renderer["pdf"] != d.digest(pdf):
            raise ValueError("render pair changed")
        with pdf.open("rb") as exported:
            if exported.read(5) != b"%PDF-":
                raise ValueError("export did not produce a PDF")
        put(pdf, out / pdf.name)
        published.append(pdf.name)
        checkpoint("exported; verification pending")
        d.verify(ppt, pdf)
        qa = d.read(ppt.with_suffix(".qa.json"))
        for row in qa["pages"]:
            f = Path(row["preview"])
            if d.digest(stage / f) != row["sha256"]:
                raise ValueError("preview changed before delivery: " + str(f))
            if blank_preview(stage / f):
                errors.append("p%d: solid-color rendering; inspect missing content" % row["page"])
            if plan.get("deliver_png"):
                put(stage / f, out / f)
                published.append(f.as_posix())
    except Exception as exc:
        errors.append("render/verify: " + str(exc)[:300])
    # Never let a damaged optional source prevent opening the first deck.
    try:
        old = d.read("corpus.json") if Path("corpus.json").is_file() else {}
        needed = list(
            dict.fromkeys(
                e["file"]
                for pg in plan["slides"]
                for e in pg.get("evidence", [])
                if isinstance(e, dict) and "file" in e
            )
        )
        for f in needed:
            if f in old and Path(f).is_file() and old[f]["sha256"] == d.digest(f):
                corpus[f] = old[f]
                continue
            try:
                ev.index(stage / "item.json", [f])
                corpus.update(d.read(stage / "item.json"))
            except Exception as exc:
                errors.append("source unreadable " + f + ": " + str(exc)[:100])
        d.save(stage / "corpus.json", corpus)
        d.save(stage / "plan.json", plan)
        ev.audit(stage / "plan.json", stage / "corpus.json", ep)
    except Exception as exc:
        errors.append("evidence: " + str(exc)[:240])
    pages = []
    try:
        pages, err, rev = verify_objects(plan, out / name, corpus)
        errors.extend(err)
        review.extend(rev)
    except Exception as exc:
        errors.append("object verification: " + str(exc)[:240])
    for record in [audit, qa, d.read(ep) if ep.exists() else {}]:
        errors.extend(record.get("issues", []))
        for pg in record.get("pages", []):
            errors.extend(
                "p%d: %s" % (pg["page"], msg) for msg in pg.get("blockers", [])
            )
            review.extend("p%d: %s" % (pg["page"], msg) for msg in pg.get("issues", []))
    if not qa or len(qa.get("pages", [])) != len(plan["slides"]):
        errors.append("no complete preview check")
    if not ep.exists():
        errors.append("missing evidence report")
    for entry, sp in zip(pages, audit["pages"]):
        entry.update(
            master=sp["master"],
            theme=sp["theme"],
            recovery=sp["recovery"],
        )
    for entry, render in zip(pages, qa.get("pages", [])):
        entry.update(
            fonts=render["fonts"],
            preview_sha256=render["sha256"],
            render_issues=render["issues"],
        )
        if plan.get("deliver_png"):
            entry["preview"] = Path(render["preview"]).as_posix()
    # Separate all inputs to this build from materials actually cited as evidence.
    assets = set()
    sidecars = set()
    for pg in plan["slides"]:
        for it in pg["items"]:
            if "image" in it:
                assets.add(it["image"])
                side = it["image"] + ".json"
                if Path(side).is_file():
                    sidecars.add(side)
            if "chart" in it:
                assets.add(it["chart"]["deck"])
    facts = {k: v["sha256"] for k, v in corpus.items()}
    inputs = {x["file"]: x["sha256"] for x in audit["sources"]}
    inputs[plan["template"]] = audit["template_sha256"]
    inputs.update(facts)
    inputs.update({k: d.digest(k) for k in sorted(assets)})
    state.update(
        pages=pages,
        renderer={k: v for k, v in renderer.items() if k not in ("command", "stdout")},
        template_sha256=audit["template_sha256"],
        source_hashes=inputs,
        assets={k: d.digest(k) for k in sorted(sidecars)},
        changes=plan.get("changes", []),
        uncertainty=plan.get("uncertainty", []),
        seconds=round(time.monotonic() - begin, 2),
        files={x: d.digest(out / x) for x in published},
    )
    state.update(
        issues=list(dict.fromkeys(errors + review)),
        status="partial" if errors else "draft",
    )
    fields = dict(
        case_id=c["case_id"],
        slides=pages,
        pptx=name,
        pdf=pdf.name if pdf.name in published else None,
        files=state["files"],
        changes=state["changes"],
        uncertainty=state["uncertainty"],
        sources=state["source_hashes"],
        evidence_sources=facts,
        issues=state["issues"],
        renderer=state["renderer"],
        status="partial",
    )
    result = expand(
        plan.get(
            "result",
            {
                "status": "partial",
                "slides": "$slides",
                "files": "$files",
                "sources": "$sources",
                "uncertainty": "$uncertainty",
                "changes": "$changes",
                "issues": "$issues",
            },
        ),
        fields,
    )
    state["bound_fields"] = {
        k: v for k, v in fields.items() if k not in ("status", "issues")
    }
    state["bound_template"] = plan.get(
        "result",
        {
            "slides": "$slides",
            "files": "$files",
            "sources": "$sources",
            "changes": "$changes",
            "uncertainty": "$uncertainty",
        },
    )
    result["case_id"] = c["case_id"]
    if "status" in result and result["status"] in (
        "complete",
        "completed",
        "success",
        "ok",
    ):
        result["status"] = "partial"
    d.save(dest, result)
    state.update(artifact_errors=errors.copy(), artifact_review=review.copy())
    if qa and ep.exists():
        verdict = gate.validate(args.case, dest, out / name, ep, audit_root=stage)
        errors.extend(verdict["blockers"])
        review.extend(verdict["review"])
    state.update(
        blockers=list(dict.fromkeys(errors)),
        review=list(dict.fromkeys(review)),
        files=files(out),
    )
    state["sidecars"] = immutable_sidecars(stage)
    state["status"] = "partial" if errors else "draft"
    d.save(statefile, state)
    d.save(
        "last-run.json",
        dict(
            stage=str(stage),
            output=str(out),
            plan=str(Path(args.plan).resolve()),
            case=str(Path(args.case).resolve()),
            record_sha256=d.digest(statefile),
        ),
    )
    print(
        "Actual output:",
        out,
        "; edit result.json to contract and inspect previews before seal.",
    )
    print("BLOCK:", state["blockers"][:6], "REVIEW:", state["review"][:6])
    return 2 if errors else 0


def immutable_sidecars(stage):
    return {
        n: h
        for n, h in files(stage).items()
        if n not in {"seal.json", "latest-check.json", "record.json"}
    }


def check_bindings(template, value, fields, errors, loc="$"):
    # Only bind values expressly requested by the plan, never assume a hidden schema.
    if isinstance(template, dict):
        for key, spec in template.items():
            item = value.get(key, ...) if isinstance(value, dict) else ...
            check_bindings(spec, item, fields, errors, loc + "." + key)
    elif isinstance(template, list):
        for i, spec in enumerate(template):
            item = value[i] if isinstance(value, list) and i < len(value) else ...
            check_bindings(spec, item, fields, errors, f"{loc}[{i}]")
    elif (
        isinstance(template, str)
        and template.startswith("$")
        and template[1:] in fields
    ):
        if value is ...:
            errors.append(loc + ": omitted bound field " + template)
        elif not gate.same(value, fields[template[1:]]):
            errors.append(loc + ": stale binding " + template)


def seal(check=False, delivery=None):
    run = d.read("last-run.json")
    if run.get("pending_make") and (not delivery or "stage" not in run):
        raise ValueError("latest build incomplete: " + run["pending_make"])
    stage = Path(run["stage"])
    out = Path(delivery).resolve() if delivery else Path(run["output"])
    record = stage / "record.json"
    stamp = stage / "seal.json"
    key = os.path.normcase(str(out))
    accepted = d.read(stamp).get("deliveries", {}) if stamp.is_file() else {}
    if not check:
        # Invalidate before any read that might fail. A separate output remains
        # independently checkable; a failed B must never fall back to A.
        run["output"] = str(out)
        run.pop("pending_make", None)
        d.save("last-run.json", run)
        accepted.pop(key, None)
        d.save(stamp, {"deliveries": accepted})
        d.save(stage / "latest-check.json", {"state": "unverified", "output": str(out)})
    elif key not in accepted:
        raise ValueError("no valid seal for this output: " + str(out))
    if d.digest(record) != run["record_sha256"]:
        raise ValueError("run record changed")
    s = d.read(record)
    plan = d.read(run["plan"])
    c = d.read(run["case"])
    plan.setdefault("case_id", c["case_id"])
    observed = files(out)
    if immutable_sidecars(stage) != s["sidecars"]:
        raise ValueError("audit evidence or stored render changed")
    if any(not Path(k).is_file() or d.digest(k) != h for k, h in s["assets"].items()):
        raise ValueError("placed asset changed")
    if d.plan_id(plan) != s["plan_sha256"] or d.digest(run["case"]) != s["case_sha256"]:
        raise ValueError("plan or case changed; rerun")
    sources = s["source_hashes"]
    if any(not Path(f).is_file() or d.digest(f) != h for f, h in sources.items()):
        raise ValueError("source or template changed")
    if check:
        old = accepted[key]
        if old.get("files") != observed or old.get("record_sha256") != d.digest(record):
            raise ValueError(
                "prior review invalid: delivered files or review record changed"
            )
        print("Unchanged delivery:", out, old["state"])
        return 1 if old["review"] else 0
    err = []
    review = []
    for name, h in s["files"].items():
        if name != "result.json" and observed.get(name) != h:
            err.append("changed/missing output: " + name)
    if not s["renderer"] or not s["pages"]:
        err.append("incomplete delivery")
    result = d.read(out / "result.json")
    ppt = stage / plan.get("filename", "talk.pptx")
    # Validate the actual result and check named files against the final directory too.
    check_bindings(s["bound_template"], result, s["bound_fields"], err)
    if not gate.same(c["case_id"], result.get("case_id")):
        err.append("case ID mismatch")
    if not err:
        verdict = gate.validate(
            run["case"],
            out / "result.json",
            out / ppt.name,
            stage / "evidence.json",
            audit_root=stage,
        )
        err.extend(verdict["blockers"])
        review.extend(verdict["review"])
        pages, issues, notices = verify_objects(
            plan, out / ppt.name, d.read(stage / "corpus.json")
        )
        err.extend(issues)
        review.extend(notices)
    # Do not carry forward missing draft result fields after a corrected result.
    err.extend(s.get("artifact_errors", []))
    review.extend(s.get("artifact_review", []))
    if result.get("status") in ("partial", "failed", "incomplete", "draft"):
        review.append("result still reports partial; check case before final delivery")
    record_data = dict(
        output=str(out),
        state="blocked"
        if err
        else "needs_review"
        if review
        else "machine_checks_passed",
        files=observed,
        record_sha256=d.digest(record),
        blockers=list(dict.fromkeys(err)),
        review=list(dict.fromkeys(review)),
    )
    d.save(stage / "latest-check.json", record_data)
    print(record_data)
    if err:
        return 2
    accepted[key] = record_data
    d.save(stamp, {"deliveries": accepted})
    return 1 if review else 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    cmds = parser.add_subparsers(dest="cmd", required=True)
    cmds.add_parser("scan").add_argument("files", nargs="+")
    m = cmds.add_parser("make")
    m.add_argument("plan")
    m.add_argument("--case", default="/input/case.json")
    m.add_argument("--out", default="/app/output")
    m.add_argument(
        "--engine", choices=["auto", "powerpoint", "libreoffice"], default="auto"
    )
    m.add_argument("--timeout", type=int, default=90)
    cmds.add_parser("seal").add_argument("--out")
    cmds.add_parser("check").add_argument("--out", help="verify this exact sealed directory")
    a = parser.parse_args()
    try:
        if a.cmd == "scan":
            scan(a.files)
        elif a.cmd == "make":
            raise SystemExit(make(a))
        else:
            raise SystemExit(seal(a.cmd == "check", getattr(a, "out", None)))
    except Exception as exc:
        print("STOP:", type(exc).__name__, str(exc)[:400])
        raise SystemExit(2)
