import hashlib
import json
import math
import posixpath as pos
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import unicodedata
import uuid
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as E
from zipfile import ZIP_DEFLATED, ZipFile

VERSION = "1.4.0"
NS = dict(
    p="http://schemas.openxmlformats.org/presentationml/2006/main",
    a="http://schemas.openxmlformats.org/drawingml/2006/main",
    r="http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    rel="http://schemas.openxmlformats.org/package/2006/relationships",
    ct="http://schemas.openxmlformats.org/package/2006/content-types",
    c="http://schemas.openxmlformats.org/drawingml/2006/chart",
)
for k, v in NS.items():
    E.register_namespace(k, v)


def q(tag):
    k, n = tag.split(":")
    return "{" + NS[k] + "}" + n


def add(parent, tag, **kw):
    return E.SubElement(parent, q(tag), {k: str(v) for k, v in kw.items()})


def xml(el):
    for key in ("rel", "ct"):
        if el.tag.startswith("{" + NS[key] + "}"):
            E.register_namespace("", NS[key])
    return E.tostring(el, encoding="utf-8", xml_declaration=True)


def read(p):
    return json.loads(Path(p).read_text(encoding="utf-8-sig"))


def save(p, x):
    p = Path(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_suffix(p.suffix + ".tmp")
    tmp.write_text(json.dumps(x, ensure_ascii=False, indent=2), encoding="utf8")
    tmp.replace(p)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def plan_id(plan):
    return sha(
        json.dumps(
            plan,
            sort_keys=True,
            separators=(",", ":"),
            ensure_ascii=False,
            allow_nan=False,
        ).encode("utf8")
    )


def digest(p):
    return sha(Path(p).read_bytes())


def relfile(part):
    return pos.join(pos.dirname(part), "_rels", pos.basename(part) + ".rels")


def target(part, v):
    return pos.normpath(pos.join(pos.dirname(part), unquote(v))).lstrip("/")


def rels(d, part):
    key = relfile(part)
    return E.fromstring(d[key]) if key in d else E.Element(q("rel:Relationships"))


def links(d, part, kind=None):
    return {
        r.get("Id"): target(part, r.get("Target"))
        for r in rels(d, part)
        if r.get("TargetMode") != "External"
        and (not kind or r.get("Type").endswith("/" + kind))
    }


def first(d, part, kind):
    return next(iter(links(d, part, kind).values()), None)


def relation(tree, part, name, dest):
    rid = "rId" + str(
        max(
            [0]
            + [
                int(x.get("Id")[3:])
                for x in tree
                if re.fullmatch("rId[0-9]+", x.get("Id"))
            ]
        )
        + 1
    )
    add(
        tree,
        "rel:Relationship",
        Id=rid,
        Type=NS["r"] + "/" + name,
        Target=pos.relpath(dest, pos.dirname(part) or "."),
    )
    return rid


def unpack(path):
    with ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


P = "ppt/presentation.xml"
CT = "[Content_Types].xml"
MIME = "application/vnd.openxmlformats-officedocument.presentationml."


def slides(d):
    refs = links(d, P, "slide")
    return [
        refs[x.get(q("r:id"))]
        for x in E.fromstring(d[P]).findall("p:sldIdLst/p:sldId", NS)
    ]


def dim(d):
    a = E.fromstring(d[P]).find("p:sldSz", NS)
    return [int(a.get(k)) / 12700 for k in ("cx", "cy")]


def box(sp):
    t = sp.find("p:spPr/a:xfrm", NS)
    if t is None:
        t = sp.find("p:xfrm", NS)
    if t is None:
        return None
    off = t.find("a:off", NS)
    ext = t.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return [
        round(int(e.get(a)) / 12700, 3)
        for e, a in [(off, "x"), (off, "y"), (ext, "cx"), (ext, "cy")]
    ]


def phs(d, n):
    if not n:
        return []
    root = E.fromstring(d[n])
    out = []
    for sp in root.findall("p:cSld/p:spTree/*", NS):
        ph = sp.find("./*/p:nvPr/p:ph", NS)
        if ph is None:
            continue
        nv = sp.find("./*/p:cNvPr", NS)
        out.append(
            dict(
                idx=int(ph.get("idx", "0")),
                type=ph.get("type", "obj"),
                name=nv.get("name"),
                box=box(sp),
                attrs=dict(ph.attrib),
            )
        )
    return out


def category(t):
    return (
        "title"
        if t in ("title", "ctrTitle")
        else (
            "body"
            if t in ("body", "obj", "subTitle", "pic", "tbl", "chart", "media")
            else t
        )
    )


def layouts(d):
    out = {}
    for m in links(d, P, "slideMaster").values():
        master = phs(d, m)
        theme = first(d, m, "theme")
        for n in links(d, m, "slideLayout").values():
            root = E.fromstring(d[n])
            slots = phs(d, n)
            for s in slots:
                if not s["box"]:
                    opts = [
                        x
                        for x in master
                        if category(x["type"]) == category(s["type"]) and x["box"]
                    ]
                    opts.sort(
                        key=lambda x: (x["type"] != s["type"], x["idx"] != s["idx"])
                    )
                    if opts:
                        s["box"] = opts[0]["box"]
                        s["master_idx"] = opts[0]["idx"]
            out[n] = dict(
                master=m,
                theme=theme,
                name=root.find("p:cSld", NS).get("name", ""),
                type=root.get("type", "custom"),
                slots=slots,
            )
    return out


def paragraphs(el):
    return ["".join(x.text or "" for x in p.iter(q("a:t"))) for p in el.iter(q("a:p"))]


def inspect(path):
    d = unpack(path)
    ls = layouts(d)
    info = dict(
        file=str(path),
        sha256=digest(path),
        size_pt=dim(d),
        layouts=ls,
        themes={},
        slides=[],
    )
    for t in sorted({v["theme"] for v in ls.values() if v["theme"]}):
        root = E.fromstring(d[t])
        palette = root.find(".//a:clrScheme", NS)
        info["themes"][t] = dict(
            fonts={
                kind: {
                    x.get("script", x.tag.split("}")[-1]): x.get("typeface")
                    for x in root.findall(".//a:" + kind + "Font/*", NS)
                    if x.get("script", "Hans") in ["Hans", "Hant", "Jpan", "Hang"]
                }
                for kind in ["major", "minor"]
            },
            colors={
                x.tag.split("}")[-1]: x[0].get("lastClr", x[0].get("val"))
                for x in palette
                if len(x)
            }
            if palette is not None
            else {},
        )
    for i, n in enumerate(slides(d), 1):
        root = E.fromstring(d[n])
        note = first(d, n, "notesSlide")
        objs = []
        rr = links(d, n)
        for sp in root.findall("p:cSld/p:spTree/*", NS):
            nv = sp.find("./*/p:cNvPr", NS)
            if nv is None:
                continue
            ph = sp.find("./*/p:nvPr/p:ph", NS)
            objs.append(
                dict(
                    name=nv.get("name"),
                    id=nv.get("id"),
                    box=box(sp),
                    ph=ph.attrib if ph is not None else None,
                    text=paragraphs(sp),
                    media=[rr.get(x.get(q("r:embed"))) for x in sp.iter(q("a:blip"))],
                    charts=[rr.get(x.get(q("r:id"))) for x in sp.iter(q("c:chart"))],
                )
            )
        info["slides"].append(
            dict(
                page=i,
                part=n,
                layout=first(d, n, "slideLayout"),
                objects=objs,
                notes=paragraphs(E.fromstring(d[note])) if note else [],
            )
        )
    return info


def tree(kind):
    root = E.Element(q("p:" + kind))
    t = add(add(root, "p:cSld"), "p:spTree")
    nv = add(t, "p:nvGrpSpPr")
    add(nv, "p:cNvPr", id=1, name="")
    add(nv, "p:cNvGrpSpPr")
    add(nv, "p:nvPr")
    add(t, "p:grpSpPr")
    return root, t


def nvshape(t, kind, name, ph=None, alt=""):
    obj = add(t, "p:" + kind)
    cap = kind[0].upper() + kind[1:]
    nv = add(obj, "p:nv" + cap + "Pr")
    add(nv, "p:cNvPr", id=len(t) - 1, name=name, descr=alt)
    prop = add(nv, "p:cNv" + cap + "Pr")
    meta = add(nv, "p:nvPr")
    if ph is not None:
        E.SubElement(meta, q("p:ph"), ph)
    if kind == "pic":
        add(prop, "a:picLocks", noChangeAspect=1)
    return obj


def transform(parent, b, tag="a:xfrm"):
    x, y, w, h = [round(f * 12700) for f in b]
    xf = add(parent, tag)
    add(xf, "a:off", x=x, y=y)
    add(xf, "a:ext", cx=w, cy=h)


def color(par, c):
    fill = add(par, "a:solidFill")
    add(
        fill, "a:srgbClr" if re.fullmatch("[a-fA-F0-9]{6}", c) else "a:schemeClr", val=c
    )


def textbody(sp, text, item, cell=False, field=False):
    body = add(sp, "a:txBody" if cell else "p:txBody")
    props = add(
        body,
        "a:bodyPr",
        wrap="square",
        anchor=item.get("anchor", "t"),
        lIns=38100,
        rIns=38100,
        tIns=12700,
        bIns=12700,
    )
    add(props, "a:noAutofit")
    add(body, "a:lstStyle")
    for line in str(text).split("\n"):
        p = add(body, "a:p")
        pp = add(p, "a:pPr", marL=0, indent=0)
        if "align" in item:
            pp.set("algn", item["align"])
        add(add(pp, "a:spcBef"), "a:spcPts", val=0)
        add(add(pp, "a:spcAft"), "a:spcPts", val=0)
        add(pp, "a:buNone")
        r = (
            add(
                p,
                "a:fld",
                id="{"
                + str(
                    uuid.uuid5(uuid.NAMESPACE_URL, "slide-number-" + str(text))
                ).upper()
                + "}",
                type="slidenum",
            )
            if field
            else add(p, "a:r")
        )
        rp = add(
            r,
            "a:rPr",
            lang=item.get(
                "lang", "zh-CN" if re.search("[\u3400-\u9fff]", line) else "en-US"
            ),
        )
        if item.get("pt"):
            rp.set("sz", str(round(item["pt"] * 100)))
        if "bold" in item:
            rp.set("b", str(int(item["bold"])))
        if item.get("color"):
            color(rp, item["color"])
        for k in ("latin", "ea"):
            if item.get(k):
                add(rp, "a:" + k, typeface=item[k])
        add(r, "a:t").text = line


def write_text(t, name, ph, b, it):
    s = nvshape(t, "sp", name, ph)
    pr = add(s, "p:spPr")
    if b:
        transform(pr, b)
    textbody(s, it["text"], it, field=it.get("role") == "number")


def imgsize(data):
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png", *struct.unpack(">II", data[16:24])
    if data[:2] == b"\xff\xd8":
        p = 2
        while p < len(data) - 8:
            if data[p] != 255:
                break
            k = data[p + 1]
            p += 2
            if k in (192, 193, 194, 195, 197, 198, 199, 201, 202, 203, 205, 206, 207):
                h, w = struct.unpack(">HH", data[p + 3 : p + 7])
                return "jpg", w, h
            length = int.from_bytes(data[p : p + 2], "big")
            if length < 2:
                break
            p += length
    raise ValueError("Use real PNG/JPEG; render vector source at target size first")


def picture(t, name, ph, b, rid, it):
    s = nvshape(t, "pic", name, ph, it.get("alt", ""))
    fill = add(s, "p:blipFill")
    add(fill, "a:blip").set(q("r:embed"), rid)
    add(add(fill, "a:stretch"), "a:fillRect")
    pr = add(s, "p:spPr")
    transform(pr, b)
    add(add(pr, "a:prstGeom", prst="rect"), "a:avLst")


def copychart(d, ct, t, sr, sn, name, ph, b, spec):
    src = unpack(spec["deck"])
    n = spec["part"]
    assert n.startswith("ppt/charts/") and n.endswith(".xml")
    assert E.fromstring(src[n]).tag == q("c:chartSpace"), "not a chart"
    sc = E.fromstring(src[CT])
    types = {x.get("PartName"): x.get("ContentType") for x in sc if x.get("PartName")}
    defaults = {
        x.get("Extension"): x.get("ContentType") for x in sc if x.get("Extension")
    }
    seen = {}

    def clone(part):
        if part in seen:
            return seen[part]
        if not part.startswith(
            ("ppt/charts/", "ppt/media/", "ppt/embeddings/", "ppt/theme/")
        ) or part.lower().endswith((".bin", ".xlsm", ".exe")):
            raise ValueError("Unsupported dependency: " + part)
        ext = part.rsplit(".", 1)[1]
        ctype = types.get("/" + part) or defaults[ext]
        new = pos.join(
            pos.dirname(part), "source_" + str(len(d)) + "_" + pos.basename(part)
        )
        seen[part] = new
        d[new] = src[part]
        add(ct, "ct:Override", PartName="/" + new, ContentType=ctype)
        if relfile(part) in src:
            refs = rels(src, part)
            for r in refs:
                if r.get("TargetMode") == "External":
                    raise ValueError(
                        "External chart link: supply embedded data or use verified snapshot"
                    )
                r.set(
                    "Target",
                    pos.relpath(clone(target(part, r.get("Target"))), pos.dirname(new)),
                )
            d[relfile(new)] = xml(refs)
        return new

    copied = clone(n)
    s = nvshape(t, "graphicFrame", name, ph)
    transform(s, b, "p:xfrm")
    gd = add(add(s, "a:graphic"), "a:graphicData", uri=NS["c"])
    add(gd, "c:chart").set(q("r:id"), relation(sr, sn, "chart", copied))
    return {"part": copied, "sha256": sha(d[copied]), "dependencies": seen}


def table(t, name, ph, b, it):
    rows = it["rows"]
    cols = len(rows[0])
    weights = it.get("widths", [1] * cols)
    assert (
        len(weights) == cols
        and min(weights) > 0
        and all(len(row) == cols for row in rows)
    ), "ragged table"
    s = nvshape(t, "graphicFrame", name, ph)
    transform(s, b, "p:xfrm")
    gd = add(
        add(s, "a:graphic"), "a:graphicData", uri=NS["a"].rsplit("/", 1)[0] + "/table"
    )
    tbl = add(gd, "a:tbl")
    add(tbl, "a:tblPr", firstRow=1, bandRow=1)
    grid = add(tbl, "a:tblGrid")
    for w in weights:
        add(grid, "a:gridCol", w=round(12700 * b[2] * w / sum(weights)))
    for i, row in enumerate(rows):
        tr = add(tbl, "a:tr", h=round(12700 * b[3] / len(rows)))
        for val in row:
            tc = add(tr, "a:tc")
            style = dict(
                it,
                anchor="ctr",
                bold=i == 0,
                color=it.get("color", "tx1") if i else it.get("header_text", "bg1"),
            )
            textbody(tc, val, style, True)
            pr = add(tc, "a:tcPr", marL=38100, marR=38100, marT=12700, marB=12700)
            color(pr, it.get("header", "tx1") if i == 0 else it.get("fill", "bg1"))


def estimate(text, w, pt):
    total = 0
    for line in str(text).split("\n"):
        width = sum(
            1.03
            if unicodedata.east_asian_width(c) in "WF"
            else 0.32
            if c.isspace()
            else 0.59
            for c in line
        )
        total += max(1, math.ceil(width * pt / max(1, w - 6)))
    return total * pt * 1.22 + 2


def pick(ls, pg):
    key = pg.get("layout")
    if isinstance(key, int):
        key = "ppt/slideLayouts/slideLayout%d.xml" % key
    if key:
        if key in ls:
            return key
        hits = [n for n, v in ls.items() if v["name"] == key]
        if len(hits) != 1:
            raise ValueError(
                "Unknown/ambiguous layout " + str(key) + "; use inspect part path"
            )
        return hits[0]

    def score(n):
        v = ls[n]
        types = [x["type"] for x in v["slots"]]
        cover = pg.get("kind") == "cover"
        count = sum(category(x) == "body" for x in types)
        wanted = sum(
            x.get("role", "body")
            not in ("title", "number", "footer", "caption", "source")
            for x in pg["items"]
        )
        return (
            5 * any(category(x) == "title" for x in types)
            + 6 * (cover == ("ctrTitle" in types or "subTitle" in types))
            - 3 * abs(count - wanted)
            + 2 * ("pic" in types and any("image" in x for x in pg["items"]))
        )

    return max(ls, key=score)


ROLE = {
    "title": ["title", "ctrTitle"],
    "subtitle": ["subTitle", "body", "obj"],
    "body": ["body", "obj", "subTitle"],
    "image": ["pic", "obj"],
    "table": ["tbl", "obj"],
    "chart": ["chart", "obj"],
    "footer": ["ftr"],
    "number": ["sldNum"],
}


def bind(slots, it, used):
    idx = it.get("idx", "auto")
    role = it["role"]
    opts = ROLE.get(role, [])
    if idx is None:
        return None
    if idx != "auto":
        hit = [x for x in slots if x["idx"] == idx and x["idx"] not in used]
        if len(hit) != 1:
            raise ValueError("Missing/duplicate idx " + str(idx) + " for " + role)
        return hit[0]
    for typ in opts:
        for x in slots:
            if x["type"] == typ and x["idx"] not in used and x["box"]:
                return x
    return None


def role_of(raw):
    return raw.get(
        "role",
        next(
            (
                role
                for key, role in [
                    ("chart", "chart"),
                    ("image", "image"),
                    ("rows", "table"),
                ]
                if key in raw
            ),
            "body",
        ),
    )


def panel_boxes(container, text):
    """Divide the usable frame, never the image. Keep text editable at its own size."""
    x, y, w, h = container
    gap = round(min(16, w * 0.02), 2)
    pt = text.get("pt") or 24
    if w >= 360 and h >= 80:
        vw = 0.62 * (w - gap)
        while vw > 0.48 * (w - gap) and estimate(text["text"], w - gap - vw, pt) > h - 8:
            vw -= 0.04 * (w - gap)
        return [x, y, vw, h], [x + vw + gap, y, w - vw - gap, h]
    # A portrait slot can still host a figure over a short interpretation.
    th = estimate(text["text"], w, pt) + 8
    if w < 120 or h - gap - th < 80:
        raise ValueError("shared content frame too small: shorten text or select another layout")
    return [x, y, w, h - gap - th], [x, y + h - th, w, th]


def flow_items(pg, slots, items):
    # Reserve one real content slot for a visual plus a separate editable interpretation.
    idx = pg.get("flow_idx")
    visual = [it for it in items if it["role"] in ("image", "chart", "table")]
    body = [it for it in items if it["role"] == "body"]
    cap = [it for it in items if it["role"] in ("caption", "source")]
    inferred = False
    if "flow_idx" not in pg and len(visual) == len(body) == 1 and len(cap) <= 1:
        content = [s for s in slots if s["type"] in ("obj", "pic", "body", "chart", "tbl") and s["box"]]
        if len(content) == 1 and not any(
            "box" in it or "idx" in it or it.get("fallback_idx") or it.get("allow_overlap")
            for it in visual + body + cap
        ):
            idx, inferred = content[0]["idx"], True
    if idx is None:
        return []
    slots = [
        s
        for s in slots
        if s["idx"] == idx
        and s["box"]
        and s["type"] in ("obj", "pic", "body", "chart", "tbl")
    ]
    if len(slots) != 1:
        raise ValueError("flow_idx must identify one content slot")
    slot = slots[0]
    x, y, w, h = slot["box"]
    if len(visual) != 1 or len(body) > 1 or len(cap) > 1:
        raise ValueError("flow_idx needs 1 visual, at most 1 body and 1 caption")
    if any("box" in it or "idx" in it for it in visual + body + cap):
        raise ValueError("do not combine flow_idx and explicit content coordinates")
    gap = round(min(16, w * 0.02), 2)
    if cap:
        item = cap[0]
        pt = item.setdefault("pt", 15)
        height = max(24, estimate(item["text"], w, pt) + 5)
        item.update(idx=None, box=[x, y + h - height, w, height])
        h -= height + gap / 2
    if h < 80 or w < 120:
        raise ValueError("insufficient content space for flow")
    vis = visual[0]
    vis["box"] = [x, y, w, h]
    if body:
        item = body[0]
        item.setdefault("pt", 19)
        vis["box"], item["box"] = panel_boxes(vis["box"], item)
        item["idx"] = None
        item.setdefault("anchor", "ctr")
    if slot["type"] in ROLE[vis["role"]]:
        vis.update(idx=idx)
    elif slot["type"] == "body" and body:
        body[0]["idx"] = idx
        vis.update(idx=None)
    else:
        raise ValueError("flow visual incompatible with slot")
    return [dict(flow_idx=idx, inferred=inferred, container=slot["box"], visual=vis["box"])]


def separate_inherited(bindings, slots, events):
    """Distinct layout idx values can resolve to one master body frame."""
    groups = {}
    for i, (it, slot) in enumerate(bindings):
        if (slot and slot.get("box") and "master_idx" in slot and not it.get("box")
                and it["role"] in ("body", "image", "table", "chart")):
            groups.setdefault(tuple(slot["box"]), []).append(i)
    for frame, group in groups.items():
        if len(group) != 2 or any(bindings[i][0].get("allow_overlap") for i in group):
            continue
        a, b = sorted(group, key=lambda i: bindings[i][0]["role"] != "body")
        txt, left = bindings[a]
        vis, right = bindings[b]
        if txt["role"] != "body" or vis["role"] == "body":
            continue
        # Prefer a spare compatible placeholder; never move an explicit idx or a free box.
        used = {s["idx"] for it, s in bindings if s}
        for i in (a, b):
            it, old = bindings[i]
            if it.get("idx", "auto") != "auto":
                continue
            occupied = [o.get("box") or (s and s.get("box"))
                        for j, (o, s) in enumerate(bindings) if i != j]
            if not all(occupied):
                raise ValueError("cannot resolve an occupied frame; provide a positive box")
            free = []
            for s in slots:
                if s["idx"] in used or not s["box"]:
                    continue
                x, y, w, h = s["box"]
                if min(w, h) > 0 and all(x+w <= u or u+r <= x or y+h <= v or v+t <= y
                                          for u, v, r, t in occupied):
                    free.append(s)
            alt = bind(free, it, used)
            if alt:
                bindings[i] = (it, alt)
                events.append(dict(reason="avoid shared master frame", requested=old["idx"], chosen=alt["idx"]))
                break
        else:
            vis["box"], txt["box"] = panel_boxes(frame, txt)
            events.append(dict(reason="split shared master frame", container=list(frame),
                               visual_idx=right["idx"], body_idx=left["idx"]))


def resolve(ls, pg, styles):
    """Try only declared fallbacks. Reserve explicit indices before auto assignment."""
    tries = []
    primary = pg.get("layout")
    options = [primary] + pg.get("fallback_layouts", [])
    for key in options:
        try:
            layout = pick(ls, {**pg, "layout": key})
            slots = ls[layout]["slots"]
            used = set()
            chosen = {}
            events = []
            items = []
            for i, raw in enumerate(pg["items"]):
                role = role_of(raw)
                items.append({**styles.get(role, {}), **raw, "role": role})
            events.extend(flow_items(pg, slots, items))
            # No implicit index substitution on a fixed template.
            order = sorted(
                range(len(items)),
                key=lambda i: (
                    items[i].get("idx", "auto") == "auto",
                    bool(items[i].get("fallback_idx")),
                    len(ROLE.get(items[i]["role"], [])),
                ),
            )
            for i in order:
                it = items[i]
                idx = it.get("idx", "auto")
                name = it.get("name", it["role"] + "-" + str(i + 1))
                reason = []
                for alt in [idx] + it.get("fallback_idx", []):
                    try:
                        slot = bind(slots, {**it, "idx": alt}, used)
                    except ValueError as e:
                        reason.append(str(e))
                        continue
                    if (
                        alt is not None
                        and slot is None
                        and (it.get("fallback_idx") or len(options) > 1)
                    ):
                        reason.append("no matching placeholder")
                        continue
                    if (
                        slot
                        and (alt != idx or key != primary)
                        and slot["type"] not in ROLE.get(it["role"], [])
                    ):
                        reason.append("incompatible fallback type")
                        continue
                    b = it.get("box") or (slot and slot["box"])
                    if not b or len(b) != 4 or min(b[2:]) <= 0:
                        reason.append("no positive box")
                        continue
                    if slot:
                        used.add(slot["idx"])
                    if alt != idx:
                        events.append(
                            dict(object=name, requested=idx, chosen=alt, reasons=reason)
                        )
                    chosen[i] = (it, slot)
                    break
                else:
                    raise ValueError(name + ": " + "; ".join(reason))
            bindings = [chosen[j] for j in range(len(items))]
            separate_inherited(bindings, slots, events)
            return layout, bindings, tries + events
        except ValueError as exc:
            tries.append(dict(layout=key, error=str(exc)))
    raise ValueError("No usable approved layout/idx: " + str(tries))


def keep_graph(d):
    seen = {CT}
    pending = [""]
    while pending:
        part = pending.pop()
        if part in seen:
            continue
        if part and part not in d:
            raise ValueError("Broken internal relationship: " + part)
        seen.add(part)
        rn = relfile(part)
        if rn in d:
            seen.add(rn)
            pending.extend(links(d, part).values())
    ct = E.fromstring(d[CT])
    for node in list(ct):
        if node.get("PartName") and node.get("PartName").lstrip("/") not in seen:
            ct.remove(node)
    d[CT] = xml(ct)
    return {k: v for k, v in d.items() if k in seen}


def build(plan, dest):
    started = time.monotonic()
    out = Path(dest)
    out.parent.mkdir(parents=True, exist_ok=True)
    d = unpack(plan["template"])
    ls = layouts(d)
    W, H = dim(d)
    pages = plan["slides"]
    assert pages and ls
    log = dict(
        version=VERSION,
        plan_sha256=plan_id(plan),
        target_count=plan.get("count"),
        target_seconds=plan.get("seconds"),
        case_id=plan.get("case_id"),
        template=str(plan["template"]),
        template_sha256=digest(plan["template"]),
        size_pt=[W, H],
        pages=[],
        issues=[],
        changes=plan.get("changes", []),
        sources=[],
        uncertainty=plan.get("uncertainty", []),
    )
    if plan.get("count", len(pages)) != len(pages):
        log["issues"].append("slide count differs from target")
    if "seconds" in plan and sum(x.get("seconds", 0) for x in pages) != plan["seconds"]:
        log["issues"].append("timing does not sum to target")
    if "seconds" in plan and any(
        type(x.get("seconds")) not in (int, float) or x["seconds"] <= 0 for x in pages
    ):
        log["issues"].append("missing or invalid page duration")
    for f in plan.get("sources", []):
        if Path(f).is_file():
            log["sources"].append(dict(file=f, sha256=digest(f)))
        else:
            log["issues"].append("missing source " + str(f))
    ct = E.fromstring(d[CT])
    pre = E.fromstring(d[P])
    rr = rels(d, P)
    rootrels = rels(d, "")
    for r in list(rootrels):
        if r.get("Type").split("/")[-1] in [
            "thumbnail",
            "extended-properties",
            "core-properties",
            "custom-properties",
        ]:
            rootrels.remove(r)
    d[relfile("")] = xml(rootrels)
    for r in list(rr):
        if r.get("Type").split("/")[-1] in [
            "slide",
            "commentAuthors",
            "tags",
            "person",
            "presProps",
            "viewProps",
        ]:
            rr.remove(r)
    for el in list(pre):
        if el.tag in [q("p:custShowLst"), q("p:extLst"), q("p:photoAlbum")]:
            pre.remove(el)

    def override(n, typ):
        for el in list(ct):
            if el.get("PartName") == "/" + n:
                ct.remove(el)
        add(ct, "ct:Override", PartName="/" + n, ContentType=MIME + typ + "+xml")

    override(P, "presentation.main")
    nm = first(d, P, "notesMaster")
    if not nm:
        nm = "ppt/notesMasters/notesMaster1.xml"
        master, nt = tree("notesMaster")
        write_text(
            nt,
            "Speaker notes",
            {"type": "body", "idx": "1"},
            [36, 320, 468, 340],
            {"text": "", "pt": 12},
        )
        add(
            master,
            "p:clrMap",
            **{
                k: k
                for k in [
                    "accent1",
                    "accent2",
                    "accent3",
                    "accent4",
                    "accent5",
                    "accent6",
                    "hlink",
                    "folHlink",
                ]
            },
            bg1="lt1",
            bg2="lt2",
            tx1="dk1",
            tx2="dk2",
        )
        d[nm] = xml(master)
        override(nm, "notesMaster")
        mr = E.Element(q("rel:Relationships"))
        theme = next(iter(ls.values()))["theme"]
        if theme:
            # Office needs a separate theme part for a freshly created notes master.
            k = 1
            while "ppt/theme/theme%d.xml" % k in d:
                k += 1
            ntarget = "ppt/theme/theme%d.xml" % k
            d[ntarget] = d[theme]
            if relfile(theme) in d:
                d[relfile(ntarget)] = d[relfile(theme)]
            add(
                ct,
                "ct:Override",
                PartName="/" + ntarget,
                ContentType="application/vnd.openxmlformats-officedocument.theme+xml",
            )
            relation(mr, nm, "theme", ntarget)
        d[relfile(nm)] = xml(mr)
        ids = pre.find("p:notesMasterIdLst", NS)
        if ids is None:
            ids = E.Element(q("p:notesMasterIdLst"))
            pre.insert(1, ids)
        ids.clear()
        add(ids, "p:notesMasterId").set(q("r:id"), relation(rr, P, "notesMaster", nm))
    noteph = next(
        (s["attrs"] for s in phs(d, nm) if s["type"] == "body"),
        {"type": "body", "idx": "1"},
    )
    ids = pre.find("p:sldIdLst", NS)
    if ids is None:
        ids = E.Element(q("p:sldIdLst"))
        pre.insert(list(pre).index(pre.find("p:sldSz", NS)), ids)
    ids.clear()
    protected = {
        x: sha(d[x]) for n, v in ls.items() for x in (n, v["master"], v["theme"]) if x
    }
    for i, pg in enumerate(pages, 1):
        try:
            layout, bindings, recovery = resolve(ls, pg, plan.get("styles", {}))
        except ValueError as e:
            raise ValueError(f"page {i}: {e}") from e
        L = ls[layout]
        sn = "ppt/slides/slide%d.xml" % i
        nn = "ppt/notesSlides/notesSlide%d.xml" % i
        page = dict(
            page=i,
            layout=layout,
            recovery=recovery,
            blockers=[],
            master=L["master"],
            theme=L["theme"],
            kind=pg.get("kind"),
            claim=pg.get("claim"),
            evidence=pg.get("evidence", []),
            uncertainty=pg.get("uncertainty", []),
            old=pg.get("old"),
            seconds=pg.get("seconds"),
            changes=pg.get("changes", []),
            objects=[],
            issues=[],
        )
        log["pages"].append(page)
        warn = page["issues"].append
        block = page["blockers"].append
        if not page["evidence"]:
            block("missing evidence")
        if not page["claim"]:
            block("missing claim")
        if not any(x.get("role") == "title" for x in pg["items"]):
            warn("no title slot requested")
        root, t = tree("sld")
        sr = E.Element(q("rel:Relationships"))
        relation(sr, sn, "slideLayout", layout)
        relation(sr, sn, "notesSlide", nn)
        override(sn, "slide")
        override(nn, "notesSlide")
        add(ids, "p:sldId", id=255 + i).set(q("r:id"), relation(rr, P, "slide", sn))
        for j, (it, slot) in enumerate(bindings, 1):
            role = it["role"]
            raw = pg["items"][j - 1]
            ph = slot["attrs"] if slot else None
            if slot:
                if role in ROLE and slot["type"] not in ROLE[role]:
                    warn(raw.get("name", role) + " atypical slot " + slot["type"])
            b = it.get("box") or (slot and slot["box"])
            name = it.get("name", role + "-" + str(j))
            if not b or len(b) != 4 or min(b[2:]) <= 0:
                raise ValueError(
                    "slide %d %s needs positive box [x,y,w,h] in pt; inspect layout"
                    % (i, name)
                )
            if slot is None and "idx" not in it and role in ROLE:
                warn(name + " free box: no compatible slot")
            if role == "number":
                it["text"] = str(i)
            sz = it.get("pt")
            record = dict(
                name=name,
                role=role,
                idx=slot["idx"] if slot else None,
                mode="free"
                if not slot
                else "override"
                if it.get("box") or "image" in it or "rows" in it or "chart" in it
                else "inherit",
                box=b,
                pt=sz,
                latin=it.get("latin"),
                ea=it.get("ea"),
                min_pt=plan.get("min_pt", {}).get(role),
                ref=it.get("ref"),
            )
            if sz and sz < plan.get("min_pt", {}).get(role, 0):
                block(name + " below minimum")
            if "image" in it:
                data = Path(it["image"]).read_bytes()
                fmt, w, h = imgsize(data)
                key = "ppt/media/evidence_" + sha(data)[:24] + "." + fmt
                d[key] = data
                if not any(el.get("Extension") == fmt for el in ct):
                    add(
                        ct,
                        "ct:Default",
                        Extension=fmt,
                        ContentType="image/" + ("jpeg" if fmt == "jpg" else fmt),
                    )
                x, y, bw, bh = b
                scale = min(bw / w, bh / h)
                b = [
                    x + (bw - w * scale) / 2,
                    y + (bh - h * scale) / 2,
                    w * scale,
                    h * scale,
                ]
                record.update(
                    box=b,
                    sha256=sha(data),
                    ppi=round(72 / scale),
                    file=it["image"],
                    alt=it.get("alt"),
                )
                if 72 / scale < 110:
                    warn(name + " check raster labels: <110 ppi")
                if not it.get("ref"):
                    warn(name + " lacks source figure ID")
                picture(t, name, ph, b, relation(sr, sn, "image", key), it)
            elif "chart" in it:
                record.update(
                    chart=it["chart"],
                    **copychart(d, ct, t, sr, sn, name, ph, b, it["chart"]),
                )
                if not it.get("ref"):
                    warn(name + " lacks original chart ID")
            elif "rows" in it:
                table(t, name, ph, b, it)
                record["rows"] = it["rows"]
                weights = it.get("widths", [1] * len(it["rows"][0]))
                if any(
                    estimate(v, b[2] * weights[k] / sum(weights), sz or 16)
                    > b[3] / len(it["rows"])
                    for row in it["rows"]
                    for k, v in enumerate(row)
                ):
                    warn(name + " check cell height")
            else:
                if not isinstance(it.get("text"), str):
                    raise ValueError("text must be string on page " + str(i))
                write_text(t, name, ph, it.get("box"), it)
                record["text"] = it["text"]
                if sz and estimate(it["text"], b[2], sz) > b[3] + 2:
                    warn(name + " estimated overflow; inspect render")
            x, y, w, h = b
            if min(x, y, W - x - w, H - y - h) < -0.5:
                block(name + " out of slide")
            for o in page["objects"]:
                u, v, a, c = o["box"]
                dx = min(u + a, x + w) - max(u, x)
                dy = min(v + c, y + h) - max(v, y)
                if dx > 1 and dy > 1:
                    warn(
                        "overlap "
                        + name
                        + " / "
                        + o["name"]
                        + " %.1fx%.1f pt" % (dx, dy)
                    )
            page["objects"].append(record)
        note = pg.get("notes", "").strip()
        if not note:
            block("missing speaker notes")

        def flat(v):
            if isinstance(v, dict):
                return " · ".join(
                    str(z)
                    for z in (
                        Path(str(v.get("file", ""))).name,
                        "p." + str(v["page"]) if v.get("page") else "",
                        v.get("loc"),
                        v.get("quote"),
                    )
                    if z
                )
            return str(v)

        if pg.get("evidence"):
            note += (
                "\n"
                + plan.get("source_label", "Source: ")
                + " | ".join(map(flat, pg["evidence"]))
            )
        notes, nt = tree("notes")
        imageph = next((s["attrs"] for s in phs(d, nm) if s["type"] == "sldImg"), None)
        if imageph is not None:
            add(nvshape(nt, "sp", "Slide image", imageph), "p:spPr")
        write_text(nt, "Speaker notes", noteph, None, {"text": note, "pt": 12})
        nr = E.Element(q("rel:Relationships"))
        relation(nr, nn, "notesMaster", nm)
        relation(nr, nn, "slide", sn)
        d[nn] = xml(notes)
        d[relfile(nn)] = xml(nr)
        d[sn] = xml(root)
        d[relfile(sn)] = xml(sr)
        page["notes"] = note
    d[P] = xml(pre)
    d[relfile(P)] = xml(rr)
    d[CT] = xml(ct)
    d = keep_graph(d)
    if out.resolve() == Path(plan["template"]).resolve():
        raise ValueError("Never overwrite template")
    temp = out.with_suffix(".tmp")
    with ZipFile(temp, "w", ZIP_DEFLATED) as z:
        for n in sorted(d):
            z.writestr(n, d[n])
    actual = unpack(temp)
    assert len(slides(actual)) == len(pages)
    assert all(sha(actual[k]) == v for k, v in protected.items())
    log["template_parts_sha256"] = protected
    positions = {}
    for pg in log["pages"]:
        for item in pg["objects"]:
            if item["role"] not in ("title", "number", "footer"):
                continue
            k = (pg["layout"], item["role"])
            sig = ([round(x, 1) for x in item["box"]], item["pt"])
            if positions.setdefault(k, sig) != sig:
                pg["issues"].append("same layout position/size drift: " + item["role"])
    for page, n in zip(log["pages"], slides(actual)):
        lay = first(actual, n, "slideLayout")
        assert (
            lay == page["layout"]
            and first(actual, lay, "slideMaster") == page["master"]
        )
        note = first(actual, n, "notesSlide")
        assert (
            first(actual, note, "slide") == n
            and "\n".join(paragraphs(E.fromstring(actual[note]))) == page["notes"]
        )
        assert [x["idx"] for x in phs(actual, n)] == [
            x["idx"] for x in page["objects"] if x["idx"] is not None
        ]
        assert first(actual, page["master"], "theme") == page["theme"]
        media = links(actual, n, "image")
        assert [sha(actual[v]) for v in media.values()] == [
            x["sha256"] for x in page["objects"] if "file" in x
        ]
    temp.replace(out)
    log.update(
        file=out.name,
        sha256=digest(out),
        build_seconds=round(time.monotonic() - started, 3),
    )
    save(out.with_suffix(".audit.json"), log)
    print(out, len(pages), "pages;", log["issues"])
    for pg in log["pages"]:
        if pg["issues"] or pg["blockers"] or pg["recovery"]:
            print(
                pg["page"],
                "blockers:",
                pg["blockers"],
                "review:",
                pg["issues"],
                "fallbacks:",
                pg["recovery"],
            )


def find_office():
    """Return an executable, not just a known installation directory."""
    candidates = ["libreoffice", "soffice"]
    if sys.platform.startswith("linux"):
        candidates.extend((
            "/usr/bin/libreoffice", "/usr/bin/soffice",
            "/usr/lib/libreoffice/program/soffice",
            "/opt/libreoffice/program/soffice",
        ))
    return next((path for name in candidates if (path := shutil.which(name))), None)


def render(ppt, timeout=95):
    ppt = Path(ppt).resolve()
    exe = find_office()
    if not exe:
        raise RuntimeError("no LibreOffice: use real Office export, then verify")
    with tempfile.TemporaryDirectory() as tmp:
        cmd = [
            exe,
            "-env:UserInstallation=" + (Path(tmp) / "profile").as_uri(),
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            tmp,
            str(ppt),
        ]
        r = subprocess.run(cmd, timeout=timeout, capture_output=True, text=True, errors="replace")
        pdf = Path(tmp) / (ppt.stem + ".pdf")
        if r.returncode or not pdf.is_file() or pdf.stat().st_size == 0:
            raise RuntimeError(f"LibreOffice: no usable PDF ({r.returncode}): " + (r.stderr + r.stdout)[:300])
        with pdf.open("rb") as stream:
            if b"%PDF-" not in stream.read(1024):
                raise RuntimeError("LibreOffice returned a non-PDF artifact")
        dest = ppt.with_suffix(".pdf")
        shutil.copyfile(pdf, dest)
        try:
            engine = (
                subprocess.run(
                    [exe, "--version"], capture_output=True, text=True, timeout=6
                ).stdout.strip()
                or exe
            )
        except Exception:
            engine = exe
        save(
            ppt.with_suffix(".render.json"),
            dict(
                command=cmd,
                renderer=engine,
                stdout=r.stdout,
                pptx=digest(ppt),
                pdf=digest(dest),
            ),
        )
    return dest


def norm(s):
    return (
        re.sub(r"\s+", "", unicodedata.normalize("NFKC", s))
        .casefold()
        .replace("−", "-")
        .replace("\xad", "")
    )


def pdfmod():
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            return None
    return fitz if hasattr(fitz, "open") else None


def verify(ppt, pdf):
    ppt = Path(ppt)
    pdf = Path(pdf)
    a = read(ppt.with_suffix(".audit.json"))
    assert a["sha256"] == digest(ppt), "PPTX changed; regenerate audit"
    out = ppt.parent / (ppt.stem + "-pages")
    out.mkdir(exist_ok=True)
    fitz = pdfmod()
    report = dict(
        case_id=a["case_id"],
        plan_sha256=a["plan_sha256"],
        pdf=str(pdf.resolve().relative_to(ppt.resolve().parent)),
        pdf_sha256=digest(pdf),
        pptx_sha256=digest(ppt),
        pages=[],
        issues=[],
    )
    if fitz:
        doc = fitz.open(pdf)
        count = len(doc)
    else:
        info = subprocess.check_output(["pdfinfo", str(pdf)], text=True)
        count = int(re.search(r"Pages:\s*(\d+)", info)[1])
        subprocess.run(
            ["pdftoppm", "-scale-to", "1440", "-png", str(pdf), str(out / "slide")],
            check=True,
            timeout=120,
        )
    if len(a["pages"]) != count:
        report["issues"].append(
            "PDF has %d pages vs %d slides" % (count, len(a["pages"]))
        )
    for i in range(count):
        obj = a["pages"][i]["objects"] if i < len(a["pages"]) else []
        issues = []
        fonts = []
        image_count = None
        dims = None
        locations = []
        if fitz:
            p = doc[i]
            from render_check import geometry

            try:
                locations, flags = geometry(p, obj)
                issues.extend(flags)
            except Exception as e:
                issues.append("geometry not available: " + str(e)[:120])
            text = p.get_text()
            fonts = sorted({f[3] for f in p.get_fonts()})
            image_count = (
                len(p.get_image_info())
                if hasattr(p, "get_image_info")
                else len(p.get_images())
            )
            dims = [p.rect.width, p.rect.height]
            f = out / ("slide-%03d.png" % (i + 1))
            p.get_pixmap(
                matrix=fitz.Matrix(1440 / p.rect.width, 1440 / p.rect.width),
                alpha=False,
            ).save(str(f))
            if any(abs(x - y) > 1.5 for x, y in zip(dims, a["size_pt"])):
                issues.append("PDF page size differs")
            if image_count < sum("file" in x for x in obj):
                issues.append("fewer PDF image objects than placed figures")
        else:
            issues.append("Poppler fallback: manually check font and object positions")
            f = out / ("slide-%0*d.png" % (len(str(count)), i + 1))
            text = subprocess.check_output(
                [
                    "pdftotext",
                    "-enc",
                    "UTF-8",
                    "-f",
                    str(i + 1),
                    "-l",
                    str(i + 1),
                    str(pdf),
                    "-",
                ]
            ).decode("utf8", "replace")
            if shutil.which("pdffonts"):
                fonts = subprocess.check_output(
                    ["pdffonts", "-f", str(i + 1), "-l", str(i + 1), str(pdf)],
                    text=True,
                ).splitlines()[2:]
        for x in obj:
            strings = (
                x["text"].splitlines()
                if "text" in x
                else [str(c) for row in x.get("rows", []) for c in row]
            )
            for s in strings:
                if norm(s) and norm(s) not in norm(text):
                    issues.append("verify PDF text " + x["name"] + ": " + s[:100])
        if "\ufffd" in text or "\u25a1" in text:
            issues.append("possible missing glyph")
        report["pages"].append(
            dict(
                page=i + 1,
                preview=str(f.relative_to(ppt.parent)),
                sha256=digest(f),
                size_pt=dims,
                fonts=fonts,
                image_objects=image_count,
                locations=locations,
                issues=issues,
            )
        )
        if issues:
            print(i + 1, issues)
    if fitz:
        doc.close()
    save(ppt.with_suffix(".qa.json"), report)
    print(
        "PDF:",
        count,
        "pages",
        report["issues"],
        "Inspect PNGs; text matching does not prove visual fidelity.",
    )


if __name__ == "__main__":
    cmd, *args = sys.argv[1:]
    if cmd == "inspect":
        save(args[1], inspect(args[0]))
    elif cmd == "build":
        build(read(args[0]), args[1])
    elif cmd == "render":
        verify(args[0], render(*args))
    elif cmd == "verify":
        verify(*args)
    else:
        raise SystemExit(
            "inspect input.pptx map.json | build plan.json out.pptx | render out.pptx | verify out.pptx out.pdf"
        )
