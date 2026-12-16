"""Compare render coordinates with placed objects. Warnings need visual review."""

import re

from deck import norm, pdfmod


def blank_preview(path):
    """Reject a uniform raster even if an invisible PDF text layer matches."""
    fitz = pdfmod()
    if fitz and hasattr(fitz, "Pixmap"):
        pix = fitz.Pixmap(str(path))
        if pix.stride == pix.width * pix.n:
            # Check whole pixels, not individual channels (e.g. solid blue).
            data = pix.samples
            return data.count(data[:pix.n]) == pix.width * pix.height
    try:
        from PIL import Image
    except ImportError:
        return None
    with Image.open(path) as im:
        return all(lo == hi for lo, hi in im.convert("RGB").getextrema())


def family(s):
    s = re.sub("^[A-Z]{6}\\+", "", s)
    return re.sub(r"(regular|bold|italic|medium|psmt|mt$|[^\w])", "", s.lower())


def image_overlap(box, other):
    x, y, w, h = box
    u, v, r, b = other
    intersection = max(0, min(x + w, r) - max(x, u)) * max(0, min(y + h, b) - max(y, v))
    return intersection / max(1, w * h + (r - u) * (b - v) - intersection)


def geometry(page, objects):
    issues = []
    matches = []
    # TEXTFLAGS_DICT without image streams. Compare centres separately from ink bounds.
    spans = [
        s
        for b in page.get_text("dict", flags=0)["blocks"]
        for line in b.get("lines", [])
        for s in line["spans"]
        if s["text"].strip()
    ]
    images = [i["bbox"] for i in page.get_image_info()]
    for obj in objects:
        x, y, w, h = obj["box"]
        name = obj["name"]
        if "file" in obj:
            best = max(
                ((image_overlap(obj["box"], bb), i) for i, bb in enumerate(images)),
                default=(0, -1),
            )
            matches.append({"object": name, "image_iou": round(best[0], 3)})
            if best[0] < 0.75:
                issues.append(
                    name + ": image missing or displaced; compare with source"
                )
            else:
                images.pop(best[1])
            continue
        if "text" not in obj and "rows" not in obj:
            continue
        expected = (
            obj["text"].splitlines()
            if "text" in obj
            else [str(v) for r in obj["rows"] for v in r]
        )
        local = []
        outside = []
        for s in spans:
            l, t, r, b = s["bbox"]
            cx = (l + r) / 2
            cy = (t + b) / 2
            if not (x - 2 <= cx <= x + w + 2 and y - 2 <= cy <= y + h + 2):
                continue
            local.append(s)
            if min(l - x, t - y, x + w - r, y + h - b) < -max(3, s["size"] * 0.25):
                outside.append(s["text"][:40])
        text = norm(" ".join(s["text"] for s in local))
        if any(norm(t) and norm(t) not in text for t in expected):
            issues.append(name + ": text not located inside expected box")
        if outside:
            issues.append(name + ": check ink beyond box: " + str(outside[:2]))
        families = sorted({s["font"] for s in local})
        sizes = [s["size"] for s in local]
        for k, pat in [("latin", "[A-Za-z]"), ("ea", "[一-鿿ぁ-ヿ가-힣]")]:
            face = obj.get(k)
            actual = {family(s["font"]) for s in local if re.search(pat, s["text"])}
            if (
                face
                and not face.startswith("+")
                and actual
                and all(family(face) != a for a in actual)
            ):
                issues.append(
                    name + ": check font substitution " + face + " vs " + str(families)
                )
        if sizes and obj.get("min_pt") and min(sizes) < obj["min_pt"] - 0.5:
            issues.append(name + ": rendered size below minimum")
        if sizes and obj.get("pt") and max(sizes) < obj["pt"] - 1:
            issues.append(name + ": rendered text smaller than requested")
        matches.append(
            dict(
                object=name,
                fonts=families,
                min_pt=round(min(sizes), 2) if sizes else None,
            )
        )
    return matches, issues
