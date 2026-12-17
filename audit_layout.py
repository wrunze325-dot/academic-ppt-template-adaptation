"""Read-only audit of actual PPTX template inheritance and optional rendered PDF.

The native comparison ignores package names/relationship IDs, not formatting:
the installed slide must resolve to a layout, master and theme from the same
target-template chain. Geometry flags are intentionally conservative.
"""
from __future__ import annotations

from collections import defaultdict
from contextlib import ExitStack
from hashlib import sha256
from itertools import combinations
from pathlib import Path
from urllib.parse import unquote
from zipfile import BadZipFile, ZipFile
import json
import posixpath as pp
import re
import shutil
import subprocess
import unicodedata
import xml.etree.ElementTree as ET

EMU_PER_PT = 12700
FURNITURE = {"ftr", "dt", "sldNum", "hdr"}
DRAWABLE = {"sp", "pic", "graphicFrame"}
XML_LIMIT = 16 * 1024 * 1024
AUDIT_ERRORS = (OSError, RuntimeError, ValueError, KeyError, ET.ParseError, BadZipFile)


def local(name):
    return name.rsplit("}", 1)[-1]


def child(node, name):
    return next((n for n in node if local(n.tag) == name), None) if node is not None else None


def each(node, name):
    return (n for n in node if local(n.tag) == name) if node is not None else ()


def rid(node):
    return next((v for k, v in node.attrib.items() if k.startswith("{") and local(k) == "id"), None)


def true_value(value):
    return value in ("1", "true", "on")


def norm(text):
    return " ".join(unicodedata.normalize("NFKC", text or "").replace("\u00ad", "").split())


def tokens(text):
    return "".join(c.casefold() for c in norm(text) if c.isalnum())


class Deck:
    def __init__(self, z):
        self.z = z
        self.names = set(z.namelist())
        if len(self.names) != len(z.namelist()):
            raise ValueError("duplicate ZIP part names")
        self.xmls, self.rel_maps, self.sigs, self.digests = {}, {}, {}, {}
        self.presentation = self.one_rel("", "officeDocument")
        self.root = self.xml(self.presentation)
        if local(self.root.tag) != "presentation":
            raise ValueError("office document is not a presentation XML part")
        sz = child(self.root, "sldSz")
        if sz is None:
            raise ValueError("presentation has no slide size")
        self.size = (int(sz.attrib["cx"]), int(sz.attrib["cy"]))
        if min(self.size) <= 0:
            raise ValueError("invalid slide size")
        self.masters = set(self.registered(self.presentation, "sldMasterIdLst", "slideMaster"))
        self.slides = self.registered(self.presentation, "sldIdLst", "slide", optional=True)

    def xml(self, part):
        if part not in self.xmls:
            if self.z.getinfo(part).file_size > XML_LIMIT:
                raise ValueError(f"XML size exceeds audit limit: {part}")
            payload = self.z.read(part)
            if b"<!DOCTYPE" in payload.upper():
                raise ValueError(f"unexpected XML doctype: {part}")
            self.xmls[part] = ET.fromstring(payload)
        return self.xmls[part]

    def rels(self, part):
        if part not in self.rel_maps:
            name = pp.join(pp.dirname(part), "_rels", pp.basename(part) + ".rels")
            found = {}
            if name in self.names:
                for node in each(self.xml(name), "Relationship"):
                    attrs = node.attrib
                    typ = attrs["Type"].rsplit("/", 1)[-1]
                    dst = unquote(attrs["Target"])
                    external = attrs.get("TargetMode", "").lower() == "external"
                    if not external:
                        if "\\" in dst or "://" in dst:
                            raise ValueError(f"invalid internal relationship in {part}")
                        dst = pp.normpath(dst[1:] if dst.startswith("/") else pp.join(pp.dirname(part), dst))
                        if dst == ".." or dst.startswith("../"):
                            raise ValueError(f"relationship escapes package in {part}")
                    if attrs["Id"] in found:
                        raise ValueError(f"duplicate relationship ID in {part}")
                    found[attrs["Id"]] = (typ, dst, external)
            self.rel_maps[part] = found
        return self.rel_maps[part]

    def checked(self, part, key, kind):
        link = self.rels(part).get(key)
        if not link or link[0] != kind or link[2] or link[1] not in self.names:
            raise ValueError(f"missing or invalid {kind} relationship from {part}")
        return link[1]

    def one_rel(self, part, kind):
        matches = [key for key, link in self.rels(part).items() if link[0] == kind]
        if len(matches) != 1:
            raise ValueError(f"expected one {kind} relationship from {part or '/'}; found {len(matches)}")
        return self.checked(part, matches[0], kind)

    def registered(self, part, container, kind, optional=False):
        root = child(self.xml(part), container)
        if root is None and optional:
            return []
        if root is None:
            raise ValueError(f"{part} has no {container}")
        return [self.checked(part, rid(node), kind) for node in root]

    def digest(self, part):
        if part not in self.digests:
            h = sha256()
            with self.z.open(part) as f:
                for data in iter(lambda: f.read(65536), b""):
                    h.update(data)
            self.digests[part] = h.hexdigest()
        return self.digests[part]

    def signature(self, part, master=False):
        key = (part, master)
        if key not in self.sigs:
            rels = self.rels(part)

            def tree(node):
                attrs = []
                for attr, value in sorted(node.attrib.items()):
                    if attr.startswith("{") and "relationships" in attr and local(attr) in {"id", "embed", "link"}:
                        typ, dst, external = rels.get(value, ("missing", "", False))
                        if typ == "missing" or (not external and dst not in self.names):
                            raise ValueError(f"dangling {local(attr)} relationship in {part}")
                        value = (typ, sha256(dst.encode()).hexdigest() if external else self.digest(dst))
                    attrs.append((attr, value))
                text = node.text or ""
                if local(node.tag) != "t" and not text.strip():
                    text = ""
                return (node.tag, attrs, text, [tree(n) for n in node
                        if not (master and local(n.tag) == "sldLayoutIdLst")])

            # Layout registries are validated separately; allow their IDs to
            # be remapped or unused layouts to be pruned on a native copy.
            # A real theme override is not equivalent to its absence.
            overrides = sorted(
                self.digest(dst) for typ, dst, external in rels.values()
                if typ == "themeOverride" and not external and dst in self.names
            )
            raw = json.dumps((tree(self.xml(part)), overrides), ensure_ascii=False, separators=(",", ":"))
            self.sigs[key] = sha256(raw.encode("utf-8")).hexdigest()
        return self.sigs[key]

    def chain(self, layout):
        master = self.one_rel(layout, "slideMaster")
        if master not in self.masters:
            raise ValueError("slide layout refers to a master not registered in the presentation")
        if layout not in self.registered(master, "sldLayoutIdLst", "slideLayout"):
            raise ValueError("used layout is not registered by its master")
        theme = self.one_rel(master, "theme")
        for part, tag in ((layout, "sldLayout"), (master, "sldMaster"), (theme, "theme")):
            if local(self.xml(part).tag) != tag:
                raise ValueError(f"{part} is not a {tag} XML part")
        return master, theme, (self.signature(layout), self.signature(master, master=True), self.signature(theme))

    def layout_name(self, layout):
        node = self.xml(layout)
        c = child(node, "cSld")
        return (c.get("name") if c is not None else None) or node.get("matchingName") or node.get("type") or layout

    def index_layouts(self):
        index = defaultdict(list)
        for master in sorted(self.masters):
            for layout in self.registered(master, "sldLayoutIdLst", "slideLayout"):
                actual_master, theme, sig = self.chain(layout)
                if actual_master != master:
                    raise ValueError(f"template layout {layout} points to a different master")
                index[sig].append({"layout": layout, "name": self.layout_name(layout), "master": master, "theme": theme})
        if not index:
            raise ValueError("no usable native layouts in target template")
        return index


def shape_meta(node):
    container = next((n for n in node if local(n.tag).startswith("nv")), None)
    name_node = child(container, "cNvPr")
    ph = child(child(container, "nvPr"), "ph")
    body = child(node, "txBody")
    paragraphs = ["".join(t.text or "" for t in para.iter() if local(t.tag) == "t")
                  for para in each(body, "p")]
    return ((name_node.get("name", "") if name_node is not None else ""), ph, norm(" ".join(paragraphs)), body)


def xfrm(node):
    return (child(node, "xfrm") if local(node.tag) == "graphicFrame"
            else child(child(node, "grpSpPr" if local(node.tag) == "grpSp" else "spPr"), "xfrm"))


def coords(t):
    off, ext = child(t, "off"), child(t, "ext")
    if off is None or ext is None:
        return None
    x, y, w, h = (int(off.get("x", 0)), int(off.get("y", 0)), int(ext.get("cx", 0)), int(ext.get("cy", 0)))
    return (x, y, x+w, y+h) if min(w, h) > 0 else None


def transforms(t):
    return t is not None and ((int(t.get("rot", 0)) % 21600000) != 0
                              or true_value(t.get("flipH")) or true_value(t.get("flipV")))


def shape_tree(root):
    return child(child(root, "cSld"), "spTree")


def placeholders(root):
    out = defaultdict(list)
    for node in each(shape_tree(root), "sp"):
        _, ph, _, _ = shape_meta(node)
        if ph is not None and (b := coords(xfrm(node))) is not None:
            out[(ph.get("idx", "0"), ph.get("type", "obj"))].append(b)
    return out


def inherited_box(ph, layout, master):
    idx, tp = ph.get("idx", "0"), ph.get("type", "obj")
    for pool in (layout, master):
        exact = pool.get((idx, tp), [])
        unique_idx = [box for (i, _), boxes in pool.items() for box in boxes if i == idx]
        if len(exact) == 1:
            return exact[0]
        if len(unique_idx) == 1 and pool is layout:
            return unique_idx[0]
    return None


def points(box):
    return [round(v / EMU_PER_PT, 2) for v in box]


def placeholder_parts(node):
    out = defaultdict(list)
    for n in each(shape_tree(node), "sp"):
        _, ph, _, _ = shape_meta(n)
        if ph is not None:
            out[(ph.get("idx", "0"), ph.get("type", "obj"))].append(n)
    return out


def placeholder_part(pool, ph, master=False):
    if ph is None:
        return None
    idx, kind = ph.get("idx", "0"), ph.get("type", "obj")
    exact = pool.get((idx, kind), [])
    if len(exact) == 1:
        return exact[0]
    if master:
        related = {"ctrTitle": "title", "obj": "body"}.get(kind, kind)
        by_kind = [n for (_, k), nodes in pool.items() if k == related for n in nodes]
        if len(by_kind) == 1:
            return by_kind[0]
    return None


def level_props(style, level):
    return (child(child(style, f"lvl{level+1}pPr"), "defRPr"),
            child(child(style, "defPPr"), "defRPr"))


def placeholder_props(node, level):
    body = child(node, "txBody")
    yield from level_props(child(body, "lstStyle"), level)
    levels = [props for p in each(body, "p")
              if (props := child(p, "pPr")) is not None and props.get("lvl", "0") == str(level)]
    if len(levels) == 1:
        yield child(levels[0], "defRPr")


def theme_families(deck, slide, layout, master, theme):
    if not theme or not layout or not master:
        return None
    # A nearer theme override may change typefaces. Use its actual fontScheme
    # if declared; otherwise continue to the complete effective master theme.
    for owner in (slide, layout, master):
        overrides = [k for k, v in deck.rels(owner).items() if v[0] == "themeOverride"]
        if len(overrides) > 1:
            return None
        if overrides:
            tree = deck.xml(deck.checked(owner, overrides[0], "themeOverride"))
            fonts = child(tree, "fontScheme")
            if fonts is not None:
                return fonts
    return child(child(deck.xml(theme), "themeElements"), "fontScheme")


def resolve_typeface(value, fonts, lang):
    if not value.startswith("+"):
        return value
    m = re.fullmatch(r"\+(mj|mn)-(lt|ea|cs)", value)
    if not m:
        return ""
    pack = child(fonts, "majorFont" if m[1] == "mj" else "minorFont")
    lane = {"lt": "latin", "ea": "ea", "cs": "cs"}[m[2]]
    node = child(pack, lane)
    family = node.get("typeface", "") if node is not None else ""
    if not family and lane == "ea":
        variant = (lang or "").casefold().replace("_", "-")
        script = {"zh-cn": "Hans", "zh-sg": "Hans", "zh-hans": "Hans",
                  "zh-tw": "Hant", "zh-hk": "Hant", "zh-mo": "Hant", "zh-hant": "Hant"}.get(variant)
        if variant.startswith("ja"):
            script = "Jpan"
        if variant.startswith("ko"):
            script = "Hang"
        if script:
            family = next((n.get("typeface", "") for n in each(pack, "font") if n.get("script") == script), "")
    return family


def text_fonts(node, body, ph, layout_placeholders, master_placeholders, styles, theme):
    layout_node = placeholder_part(layout_placeholders, ph)
    master_node = placeholder_part(master_placeholders, ph, master=True)
    ph_type = ph.get("type", "obj") if ph is not None else None
    master_style = child(styles, {"title": "titleStyle", "ctrTitle": "titleStyle",
                                 "body": "bodyStyle", "obj": "bodyStyle"}.get(ph_type, ""))
    sfs = child(child(node, "style"), "fontRef")
    for para in each(body, "p"):
        pp = child(para, "pPr")
        level_raw = pp.get("lvl", "0") if pp is not None else "0"
        if level_raw not in tuple(str(i) for i in range(9)):
            continue
        level = int(level_raw)
        possible = [
            ("paragraph", child(pp, "defRPr")),
            *(("shape_text_style", r) for r in level_props(child(body, "lstStyle"), level)),
            *(("layout_placeholder", r) for r in placeholder_props(layout_node, level)),
            *(("master_placeholder", r) for r in placeholder_props(master_node, level)),
            ("shape_theme_ref", None),
            *(("master_text_style", r) for r in level_props(master_style, level)),
        ]
        for r in each(para, "r"):
            t = child(r, "t")
            text = norm(t.text if t is not None else "")
            if len(tokens(text)) < 5:
                continue
            cjk = sum(0x3000 <= ord(c) <= 0x9FFF or 0xAC00 <= ord(c) <= 0xD7AF for c in text)
            latin = sum(bool(re.fullmatch(r"[A-Za-z]", c)) for c in text)
            if cjk and latin or not (cjk or latin):
                continue
            lane = "ea" if cjk else "latin"
            run = child(r, "rPr")
            origin, value, family = "", "", ""
            lang = run.get("lang") if run is not None else None
            props = [("run", run), *possible]
            for source, prop in props:
                font = child(prop, lane)
                if font is not None and (value := font.get("typeface", "")):
                    origin = source
                    family = resolve_typeface(value, theme, lang or prop.get("lang"))
                    break
                # A shape's explicit theme font overrides the default master
                # text style, but not a concrete slide/placeholder text style.
                if source == "shape_theme_ref" and sfs is not None and sfs.get("idx") in {"major", "minor"}:
                    origin = "shape_theme_ref"
                    value = ("+mj-" if sfs.get("idx") == "major" else "+mn-") + ("ea" if cjk else "lt")
                    family = resolve_typeface(value, theme, lang)
                    break
            if family:
                yield text, family, origin, value



def geometry(deck, slide, layout, master, theme, issue):
    lp = placeholders(deck.xml(layout)) if layout else {}
    master_xml = deck.xml(master) if master else None
    mp = placeholders(master_xml) if master_xml is not None else {}
    layout_parts = placeholder_parts(deck.xml(layout)) if layout else {}
    master_parts = placeholder_parts(master_xml) if master_xml is not None else {}
    styles = child(master_xml, "txStyles")
    fonts = theme_families(deck, slide, layout, master, theme)
    W, H = deck.size
    out, explicit_fonts = [], []
    skipped = 0

    def walk(container, scale_x=1, scale_y=1, dx=0, dy=0, grouped=False):
        nonlocal skipped
        if container is None:
            return
        for node in container:
            tag = local(node.tag)
            if tag == "grpSp":
                t = xfrm(node)
                b, co, ce = coords(t), child(t, "chOff"), child(t, "chExt")
                if not b or co is None or ce is None or transforms(t):
                    skipped += 1
                    continue
                cw, ch = int(ce.get("cx", 0)), int(ce.get("cy", 0))
                if min(cw, ch) <= 0:
                    skipped += 1
                    continue
                sx, sy = (b[2]-b[0])/cw, (b[3]-b[1])/ch
                walk(node, scale_x*sx, scale_y*sy,
                     dx+scale_x*(b[0]-sx*int(co.get("x", 0))),
                     dy+scale_y*(b[1]-sy*int(co.get("y", 0))), True)
                continue
            if tag not in DRAWABLE:
                continue
            name, ph, text, body = shape_meta(node)
            ph_type = ph.get("type", "obj") if ph is not None else None
            if ph_type in FURNITURE or re.search(r"\b(background|watermark)\b", name, re.I):
                continue
            explicit_fonts.extend((name, text, family, origin, declared)
                                  for text, family, origin, declared in
                                  text_fonts(node, body, ph, layout_parts, master_parts, styles, fonts))
            t = xfrm(node)
            if transforms(t):
                skipped += 1
                continue
            box = coords(t)
            inherited = box is None and ph is not None and not grouped
            if inherited:
                box = inherited_box(ph, lp, mp)
            if box is None or (tag == "sp" and not text):
                continue
            x, y, right, bottom = (dx+scale_x*box[0], dy+scale_y*box[1],
                                   dx+scale_x*box[2], dy+scale_y*box[3])
            is_bleed = tag == "pic" and (right-x) > .94*W and (bottom-y) > .94*H and x < .04*W and y < .04*H and right > .96*W and bottom > .96*H
            if is_bleed:
                continue
            shape = {"name": name, "kind": tag, "box": (x, y, right, bottom),
                     "text": text, "placeholder": ph_type, "inherited_box": inherited}
            out.append(shape)
            d = max(-x, -y, right-W, bottom-H)
            tolerance = max(4*EMU_PER_PT, .006*min(W, H))
            if d > tolerance and not inherited:
                issue("object_off_canvas", severity="review", shape=name, bounds_pt=points(shape["box"]),
                      overflow_pt=round(d / EMU_PER_PT, 2))

    walk(shape_tree(deck.xml(slide)))
    # Independently placed text boxes with a substantial two-way intersection.
    # Intentional placeholder, decorative, image and container layering are excluded.
    items = [o for o in out if o["text"] and o["placeholder"] is None and len(tokens(o["text"])) >= 5]
    for a, b in combinations(items, 2):
        ax, ay, ar, ab = a["box"]
        bx, by, br, bb = b["box"]
        iw, ih = min(ar, br)-max(ax, bx), min(ab, bb)-max(ay, by)
        if iw < 10*EMU_PER_PT or ih < 7*EMU_PER_PT or tokens(a["text"]) == tokens(b["text"]):
            continue
        f1, f2 = iw*ih/((ar-ax)*(ab-ay)), iw*ih/((br-bx)*(bb-by))
        if min(f1, f2) >= .23 and max(f1, f2) < .97:
            issue("overlapping_independent_text_boxes", severity="review", shapes=[a["name"], b["name"]],
                  overlap_fractions=[round(f1, 3), round(f2, 3)])
    return out, explicit_fonts, skipped


def pdf_pages(path):
    """Return observed dimensions/visible text without producing a new artifact."""
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            fitz = None
    if fitz is not None and hasattr(fitz, "open"):
        pages = []
        with fitz.open(str(path)) as d:
            if not d.is_pdf or d.needs_pass:
                raise ValueError("render is not a readable PDF")
            flags = getattr(fitz, "TEXTFLAGS_DICT", 0) & ~getattr(fitz, "TEXT_PRESERVE_IMAGES", 0)
            for p in d:
                lines, spans = [], []
                for block in p.get_text("dict", flags=flags).get("blocks", []):
                    for line in block.get("lines", []):
                        ss = [s for s in line.get("spans", []) if norm(s.get("text"))]
                        if ss:
                            lines.append((norm(" ".join(s["text"] for s in ss)), line["bbox"]))
                            spans.extend((norm(s["text"]), s.get("font", ""), s["bbox"]) for s in ss)
                pages.append({"size": (p.rect.width, p.rect.height), "lines": lines, "spans": spans})
        return "PyMuPDF", pages
    tool = shutil.which("pdftotext")
    if not tool:
        raise RuntimeError("neither PyMuPDF nor Poppler pdftotext is available")
    result = subprocess.run([tool, "-bbox-layout", "-enc", "UTF-8", str(Path(path).resolve()), "-"],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=45)
    pages = []
    for p in ET.fromstring(result.stdout).iter():
        if local(p.tag) == "page":
            lines = []
            for line in (n for n in p.iter() if local(n.tag) == "line"):
                text = norm(" ".join(w.text or "" for w in each(line, "word")))
                if text:
                    lines.append((text, tuple(float(line.attrib[k]) for k in ("xMin", "yMin", "xMax", "yMax"))))
            pages.append({"size": (float(p.attrib["width"]), float(p.attrib["height"])), "lines": lines, "spans": []})
    if not pages:
        raise ValueError("PDF has no observable pages")
    return "Poppler bbox", pages


def font_key(name):
    name = re.sub(r"^[A-Z]{6}\+", "", name)
    key = re.sub(r"[^a-z0-9]", "", name.casefold())
    return re.sub(r"(?:postscript|psmt|mt|regular|semibold|demibold|bold|italic|oblique|roman|medium|light|black)+$", "", key)


def installed_font_keys():
    tool = shutil.which("fc-list")
    if tool:
        try:
            r = subprocess.run([tool, "-f", "%{family}\\n"], stdout=subprocess.PIPE,
                               stderr=subprocess.PIPE, timeout=5, check=True)
            names = {font_key(n) for line in r.stdout.decode("utf-8", "replace").splitlines()
                     for n in line.split(",")}
            return {n for n in names if n} or None
        except (OSError, subprocess.SubprocessError):
            pass
    return None


def render_evidence(report, pdf, internals, add):
    engine, pages = pdf_pages(pdf)
    expected_w, expected_h = [x / EMU_PER_PT for x in report["slide_size_emu"]]
    states = report["slides"]
    visible = [s for s in states if s["visible"]]
    paired = states if len(pages) == len(states) else visible if len(pages) == len(visible) else None
    render = {"state": "inspected", "reader": engine, "page_count": len(pages),
              "font_span_matching_available": engine == "PyMuPDF",
              "visible_slide_count": len(visible), "footer_signals": []}
    if paired is None:
        add("rendered_page_count_mismatch", expected=len(visible), found=len(pages))
    font_inventory = installed_font_keys() if engine == "PyMuPDF" else None
    lower_signals = defaultdict(set)
    layout_groups = defaultdict(set)
    for index, page in enumerate(pages, 1):
        w, h = page["size"]
        state = paired[index-1] if paired else None
        if abs(w-expected_w) > max(1.5, .005*expected_w) or abs(h-expected_h) > max(1.5, .005*expected_h):
            add("rendered_page_size_mismatch", pdf_page=index, expected_pt=[expected_w, expected_h],
                found_pt=[round(w, 2), round(h, 2)])
        if state is None:
            continue
        slide = state["slide"]
        group = state.get("template_layout_fingerprint") or state.get("layout_part")
        if group:
            layout_groups[group].add(slide)
        objects, explicit_fonts = internals.get(slide, ([], []))
        raw = tokens(" ".join(line for line, _ in page["lines"]))
        info = {"page": index, "size_pt": [round(w, 2), round(h, 2)], "text_line_count": len(page["lines"]),
                "font_families_observed": sorted({f for _, f, _ in page["spans"] if f}),
                "explicit_font_matches_checked": 0, "inherited_font_matches_checked": 0,
                "observed_font_differences": [], "bottom_edge_text_count": 0}
        state["pdf"] = info
        for text, (x0, y0, x1, y1) in page["lines"]:
            if y0 >= .88*h and y1 <= h+.5:
                footer = re.sub(r"\d+", "#", norm(text)).casefold()
                if group and footer:
                    lower_signals[(group, footer)].add(slide)
            if y0 > .75*h and y1 > h+.5 and len(tokens(text)) >= 4:
                info["bottom_edge_text_count"] += 1
                add("pdf_text_extends_below_page", severity="review", slide=slide, pdf_page=index,
                    bottom_pt=round(y1, 2), page_height_pt=round(h, 2), text=norm(text)[:90])
        for o in objects:
            if not o["text"] or o["placeholder"] in FURNITURE or not raw:
                continue
            _, top, _, bottom = [x / EMU_PER_PT for x in o["box"]]
            # Geometry plus independent evidence of a surviving leading fragment
            # and absent trailing text; do not claim missing text from PDF alone.
            words = norm(o["text"]).split()
            if bottom > expected_h-2 and top > .56*expected_h and len(words) >= 5:
                lead, tail = tokens(" ".join(words[:4])), tokens(" ".join(words[-3:]))
                full = tokens(o["text"])
                if len(lead) >= 12 and len(tail) >= 8 and lead in raw and tail not in raw and full not in raw:
                    add("possible_bottom_text_cutoff", severity="review", slide=slide, pdf_page=index,
                        shape=o["name"], box_bottom_pt=round(bottom, 2), missing_tail=" ".join(words[-3:])[:90])
        span_map = defaultdict(list)
        for t, f, _ in page["spans"]:
            if f:
                span_map[tokens(t)].append(f)
        counts = defaultdict(int)
        for _, t, _, _, _ in explicit_fonts:
            counts[tokens(t)] += 1
        for name, t, family, origin, declared in explicit_fonts:
            key = tokens(t)
            matches = span_map[key]
            if counts[key] != 1 or len(matches) != 1:
                continue
            actual = matches[0]
            if font_key(family) and font_key(actual):
                inherited = origin not in {"run", "paragraph", "shape_text_style"}
                info["inherited_font_matches_checked" if inherited else "explicit_font_matches_checked"] += 1
                if font_key(family) != font_key(actual):
                    evidence = {"shape": name, "requested": family, "observed": actual,
                                "requested_font_available": font_key(family) in font_inventory if font_inventory is not None else None,
                                "declared_font_reference": declared, "font_source": origin}
                    info["observed_font_differences"].append(evidence)
                    # Master/default substitutions are evidence for human review;
                    # don't turn every common font fallback into a failed slide.
                    if origin not in {"master_text_style", "shape_theme_ref"}:
                        add("rendered_font_differs", severity="review", slide=slide, pdf_page=index, **evidence)
    for (group, text), present in sorted(lower_signals.items()):
        all_slides = layout_groups[group]
        if len(present) >= 2 and len(present)*4 >= len(all_slides)*3:
            render["footer_signals"].append({"normalized_text": text[:100],
                 "observed_on_slides": sorted(present), "not_observed_on_same_layout": sorted(all_slides-present)})
    return render


def audit(template, pptx, pdf_or_none=None):
    """Audit a generated deck against a target template and an optional real PDF.

    Return JSON-ready evidence and exceptions; never modify any input file.
    A passing native audit does not certify all typography or scientific facts.
    """
    report = {"slides": [], "exceptions": [], "render": {"state": "not_provided"},
              "scope": "native relationship chain, conservative geometry, and observed PDF evidence where available",
              "font_scope": ("unique reconstructed PDF span matched to a declared run or confidently inferred template/style font; "
                             "generic master substitutions are observations, not proof of a layout error")}
    internals = {}

    def add(code, severity="error", **items):
        report["exceptions"].append({"code": code, "severity": severity, **items})

    with ExitStack() as stack:
        template_index, source_size = None, None
        if template is not None:
            try:
                source = Deck(stack.enter_context(ZipFile(template)))
                source_size = source.size
                template_index = source.index_layouts()
                report["target_template_layout_count"] = sum(map(len, template_index.values()))
            except AUDIT_ERRORS as e:
                add("template_native_audit_unavailable", detail=str(e))
        try:
            output = Deck(stack.enter_context(ZipFile(pptx)))
        except AUDIT_ERRORS as e:
            add("pptx_native_audit_failed", detail=str(e))
            return report
        report["slide_size_emu"] = list(output.size)
        report["target_slide_size_emu"] = list(source_size) if source_size else None
        if source_size and output.size != source_size:
            add("target_slide_size_mismatch", expected_emu=list(source_size), found_emu=list(output.size))
        for i, part in enumerate(output.slides, 1):
            record = {"slide": i, "slide_part": part, "visible": True, "native_template_match": None}
            report["slides"].append(record)
            layout, master, theme = None, None, None

            def issue(code, severity="error", **kw):
                add(code, severity=severity, slide=i, **kw)

            try:
                node = output.xml(part)
                if local(node.tag) != "sld":
                    raise ValueError(f"{part} is not a slide XML part")
                record["visible"] = node.get("show", "1") not in ("0", "false", "off")
                record["show_master_shapes"] = node.get("showMasterSp", "1") not in ("0", "false", "off")
                layout = output.one_rel(part, "slideLayout")
                master, theme, sig = output.chain(layout)
                record.update(layout_part=layout, layout_name=output.layout_name(layout),
                              master_part=master, theme_part=theme,
                              template_layout_fingerprint=sig[0], native_chain_verified=True)
                if template_index is not None:
                    targets = template_index.get(sig, [])
                    record["native_template_match"] = bool(targets)
                    record["matching_template_layouts"] = targets
                    if not targets:
                        issue("used_layout_chain_not_in_target_template", layout=record["layout_name"])
            except AUDIT_ERRORS as e:
                record["native_chain_verified"] = False
                issue("invalid_used_layout_chain", detail=str(e))
            try:
                objects, fonts, skipped = geometry(output, part, layout, master, theme, issue)
                internals[i] = (objects, fonts)
                record["geometry"] = {"foreground_objects_checked": len(objects),
                                      "transformed_groups_or_shapes_not_checked": skipped}
            except AUDIT_ERRORS as e:
                issue("geometry_audit_incomplete", severity="review", detail=str(e))
    if pdf_or_none is not None:
        try:
            report["render"] = render_evidence(report, pdf_or_none, internals, add)
        except Exception as e:
            report["render"] = {"state": "unverified", "detail": str(e)}
            add("render_audit_unavailable", severity="review", detail=str(e))
    return report


if __name__ == "__main__":
    import argparse
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("template")
    p.add_argument("pptx")
    p.add_argument("--pdf")
    args = p.parse_args()
    print(json.dumps(audit(args.template, args.pptx, args.pdf), ensure_ascii=False, indent=2))

