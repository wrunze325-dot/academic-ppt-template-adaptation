"""Evidence-side checks. Never assign scientific correctness from textual matches."""

from decimal import Decimal, InvalidOperation

from deck import (
    E,
    Path,
    digest,
    inspect,
    norm,
    pdfmod,
    plan_id,
    q,
    re,
    read,
    role_of,
    save,
    subprocess,
    sys,
    unpack,
)
from proof import NUM, crosscheck, measurements, pairs


def pdfpages(f):
    lib = pdfmod()
    if lib:
        with lib.open(str(f)) as doc:
            return [p.get_text() for p in doc]
    txt = (
        subprocess.check_output(["pdftotext", "-layout", "-enc", "UTF-8", str(f), "-"])
        .decode("utf8")
        .split("\f")
    )
    if txt and not txt[-1].strip():
        txt.pop()
    return txt


def index(dest, files):
    result = {}
    for f in files:
        p = Path(f)
        ext = p.suffix.lower()
        o = {"sha256": digest(f)}
        result[f] = o
        if ext == ".pdf":
            pages = pdfpages(p)
        elif ext in (".pptx", ".potx"):
            pages = []
            d = unpack(f)
            for slide in inspect(f)["slides"]:
                seq = []
                for obj in slide["objects"]:
                    seq.extend(obj["text"])
                    for c in obj["charts"]:
                        if c in d:
                            seq.extend(
                                x.text or "" for x in E.fromstring(d[c]).iter(q("c:v"))
                            )
                pages.append("\n".join(seq + slide["notes"]))
        else:
            pages = [p.read_text(encoding="utf-8-sig")]
        o["pages"] = pages
        o["sparse"] = [i for i, text in enumerate(pages, 1) if len(norm(text)) < 60]
        print(f, len(pages), "pages; review sparse pages", o["sparse"])
        save(dest, result)


def crop(src, page, rect, dest, dpi="220"):
    x, y, w, h = map(float, rect.split(","))
    assert min(x, y) >= 0 and min(w, h) > 0 and x + w <= 1.00001 and y + h <= 1.00001, (
        "normalized x,y,w,h"
    )
    page = int(page)
    dpi = int(dpi)
    assert page > 0 and 72 <= dpi <= 600 and str(dest).endswith(".png")
    lib = pdfmod()
    if lib:
        with lib.open(src) as doc:
            p = doc[page - 1]
            W, H = p.rect.width, p.rect.height
            clip = lib.Rect(x * W, y * H, (x + w) * W, (y + h) * H)
            p.get_pixmap(
                matrix=lib.Matrix(dpi / 72, dpi / 72), clip=clip, alpha=False
            ).save(dest)
    else:
        import io

        from PIL import Image

        data = subprocess.check_output(
            [
                "pdftoppm",
                "-cropbox",
                "-f",
                str(page),
                "-l",
                str(page),
                "-singlefile",
                "-png",
                "-r",
                str(dpi),
                src,
            ]
        )
        im = Image.open(io.BytesIO(data))
        W, H = im.size
        im.crop(tuple(round(z) for z in (x * W, y * H, (x + w) * W, (y + h) * H))).save(
            dest
        )
    save(
        str(dest) + ".json",
        dict(
            file=src,
            page=page,
            box=[x, y, w, h],
            dpi=dpi,
            source_sha256=digest(src),
            crop_sha256=digest(dest),
        ),
    )


def numbers(s):
    text = measurements(s)
    return re.findall(
        r"[-+]?\d+(?:[.,]\d+)*(?:[eE][+-]?\d+)?[%‰]?",
        re.sub(r"(?<=\d)[ \t]+(?=[%‰])", "", text),
    )


def chart_check(spec, name, quotes):
    """Compare cached category/value indices with other, verified research text."""
    note = f"{name}: inspect chart cache, workbook, group labels and units"
    try:
        chart = E.fromstring(unpack(spec["deck"])[spec["part"]])
        series = list(chart.iter(q("c:ser")))
        if len(series) != 1:
            return [note + " (not a single categorical series)"]
        def points(tag):
            node = series[0].find(q(tag))
            result = {}
            if node is not None:
                for point in node.iter(q("c:pt")):
                    i = point.get("idx")
                    if not i or i in result:
                        return {}
                    result[i] = point.findtext(q("c:v"), "").strip()
            return result
        cats, vals = points("c:cat"), points("c:val")
        if not cats or cats.keys() != vals.keys():
            return [note + " (missing, duplicate or unpaired points)"]
        known = {}
        for text in quotes:
            for key, amount in pairs(text):
                known.setdefault(key, set()).add(amount)
        labels = " ".join(x.text or "" for x in chart.iter(q("a:t")))
        tx = series[0].find(q("c:tx"))
        if tx is not None:
            labels += " " + " ".join(tx.itertext())
        issues = []
        for i, category in cats.items():
            choices = known.get(norm(category), set())
            if len(choices) != 1:
                issues.append(note + " (no unique independent quote for " + category + ")")
                continue
            amount = next(iter(choices))
            value = re.match(NUM, amount).group()
            unit = amount[len(value):]
            if Decimal(vals[i]) != Decimal(value):
                issues.append(f"{name}: chart {category}={vals[i]} vs source {amount}; verify scale and assignment")
            if unit and not re.search(r"(?<![A-Za-zμ/])" + re.escape(unit) + r"(?![A-Za-zμ/])", labels):
                issues.append(note + " (confirm source unit " + unit + ")")
        return list(dict.fromkeys(issues))
    except (OSError, KeyError, ValueError, InvalidOperation, E.ParseError):
        return [note + " (unreadable cache)"]


def audit(plan, index_path, dest):
    p = read(plan)
    idx = read(index_path)
    results = []
    used = set()
    pages = set()
    global_issues = []
    for f, s in idx.items():
        if not Path(f).is_file() or digest(f) != s["sha256"]:
            global_issues.append("source missing or changed: " + f)
    for i, slide in enumerate(p["slides"], 1):
        ev = slide.get("evidence", [])
        issues = []
        pool = []
        visible = []
        blockers = []
        checks = []
        labels = []
        by_object = {}
        independent = []
        charts = {}
        for j, it in enumerate(slide["items"], 1):
            role = role_of(it)
            if role not in ("number", "footer"):
                content = [str(it.get("text", ""))]
                content.extend(" | ".join(map(str, row)) for row in it.get("rows", []))
                name = it.get("name", role + "-" + str(j))
                by_object[name] = "\n".join(content)
                if "chart" in it:
                    charts[name] = it["chart"]
                visible.extend(content)
            if "ref" in it:
                labels.append(it["ref"])
        if not ev:
            blockers.append("no evidence")
        for e in ev:
            if not isinstance(e, dict):
                issues.append("unstructured locator: verify by hand")
                continue
            f = e.get("file")
            n = e.get("page")
            quote = e.get("quote", "")
            loc = e.get("loc", "")
            if f not in idx or type(n) != int or not 1 <= n <= len(idx[f]["pages"]):
                blockers.append("missing material or invalid page: " + str((f, n)))
                continue
            used.add(f)
            pages.add((f, n))
            text = idx[f]["pages"][n - 1]
            pool.append(text)
            found = bool(norm(quote)) and norm(quote) in norm(text)
            checks.append(dict(file=f, page=n, loc=loc, quote=quote, matched=found))
            if found and Path(f).suffix.lower() not in (".pptx", ".potx"):
                independent.append((e.get("objects", list(charts) if len(ev) == 1 else []), quote))
            if not found:
                issues.append("visual or unmatched anchor: " + str((f, n, loc)))
            if not loc:
                issues.append("add section/panel/row locator")
        for name, spec in charts.items():
            issues.extend(chart_check(spec, name, [s for names, s in independent if name in names]))
        errors, review, facts = crosscheck(slide, idx, visible, labels, by_object)
        blockers.extend(errors)
        issues.extend(review)
        visible.extend([str(slide.get("claim", "")), str(slide.get("notes", ""))])
        pool_nums = set(numbers(" ".join(pool)))
        missing = sorted(set(numbers(" ".join(visible))) - pool_nums)
        if missing:
            issues.append(
                "check numeric tokens or document derivation: " + str(missing)
            )
        results.append(
            dict(
                page=i,
                claim=slide.get("claim"),
                old=slide.get("old"),
                evidence=ev,
                anchors=checks,
                facts=facts,
                blockers=blockers,
                uncertainty=slide.get("uncertainty", []),
                issues=issues,
            )
        )
        if issues or blockers:
            print(i, "blockers", blockers, "review", issues)
    save(
        dest,
        dict(
            case_id=p.get("case_id"),
            plan_sha256=plan_id(p),
            source_hashes={k: v["sha256"] for k, v in idx.items()},
            unreferenced_files=sorted(set(idx) - used),
            cited_pages=sorted(pages),
            issues=global_issues,
            pages=results,
        ),
    )
    print(
        "Check context, units, panels, uncertainty and coverage independently.",
        global_issues,
    )


def finish(case, result, ppt, evidence=None, report=None):
    from gate import validate

    verdict = validate(case, result, ppt, evidence)
    if report:
        save(report, verdict)
    print(verdict)
    if verdict["blockers"]:
        raise SystemExit(2)
    if verdict["review"]:
        raise SystemExit(1)


if __name__ == "__main__":
    cmd, *args = sys.argv[1:]
    if cmd == "index":
        index(args[0], args[1:])
    elif cmd == "crop":
        crop(*args)
    elif cmd == "check":
        audit(*args)
    elif cmd == "finish":
        finish(*args)
    else:
        raise SystemExit(
            "index corpus.json FILE... | crop FILE PAGE x,y,w,h OUT.png [dpi] | check PLAN CORPUS OUT | finish CASE RESULT PPTX [EVIDENCE [REPORT]]"
        )
