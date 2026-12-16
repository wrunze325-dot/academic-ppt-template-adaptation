"""Conservative checks over source spans, not a substitute for scientific review."""

import re
import unicodedata
from collections import defaultdict

from deck import norm

# Recognise the complete identifier before comparing. Never strip secondary panels.
REF = re.compile(
    r"(?<![A-Za-z])(?P<kind>fig(?:ure)?|tab(?:le)?|图|表)\.?\s*(?P<id>[sS]?\d+(?:[.\-]\d+)*)(?:\s*\(([a-z])\)|([a-z]))?(?![A-Za-z0-9])",
    re.I,
)
NUM = r"[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?"
UNIT = r"(?:%|‰|[mμun]?g/(?:d[lL]|[mμu]?[lL])|[mμun]?mol/[lL]|[mkμun]?s|[μnumk]?g|[mμu]?[lL]|mmHg|[kM]?Hz|°C|倍|秒|天|人)"
GROUP = r"(?:group|arm|cohort|组别)\s*[-A-Za-z0-9_]+|[A-Za-z0-9]+\s*组|实验组|干预组|对照组|治疗组|安慰剂组|[甲乙丙丁]组|control|treatment|[A-Za-z]"
LINK = r"(?:[=：:|,、]|为|是|was\b|is\b)"
PAIR = re.compile(
    rf"(?<![A-Za-z0-9])(?P<label>{GROUP})(?:\s*{LINK}\s*|\s+)"
    rf"(?P<val>{NUM})(?:\s*(?P<unit>{UNIT})(?![A-Za-z/]))?(?![\d.][0-9])",
    re.I,
)


def clean(text):
    return (
        unicodedata.normalize("NFKC", str(text)).replace("−", "-").replace("\xad", "")
    )


def refs(text):
    return {
        (
            "fig" if m[1].lower().startswith("fig") or m[1] == "图" else "table",
            m[2].lower(),
            (m[3] or m[4] or "").lower(),
        )
        for m in REF.finditer(clean(text))
    }


def measurements(text):
    # "percent" names a ratio; a percentage-point difference is a different unit.
    return re.sub(r"(?<=\d)[ \t]+(?:percent|per cent)\b(?!\s+points?\b)", "%", clean(text), flags=re.I)


def pairs(text):
    for row in measurements(text).splitlines():
        for m in PAIR.finditer(REF.sub(" ", row)):
            yield norm(m["label"]), m["val"] + (m["unit"] or "")


def label_rx(label):
    words = clean(label).strip().split()
    if not words:
        return re.compile(r"(?!)")
    left = (
        r"(?<![A-Za-z0-9])" if words[0][0].isascii() and words[0][0].isalnum() else ""
    )
    right = (
        r"(?![A-Za-z0-9])"
        if words[-1][-1].isascii() and words[-1][-1].isalnum()
        else ""
    )
    return re.compile(left + r"\s*".join(map(re.escape, words)) + right, re.I)


def hits(text, fact, display=False):
    """Bind adjacent labels and values, or an explicit, unique display column."""
    aliases = fact.get("display", {}) if display else {}
    group = label_rx(aliases.get("group", fact.get("group", "")))
    scope = [label_rx(aliases.get(k, fact[k])) for k in ("metric", "timepoint") if fact.get(k)]
    val, unit = clean(fact["value"]).strip(), clean(fact.get("unit", "")).strip()
    # Do not match 10 in 110, 10.5, 10e-3, or mg in mg/L. Unit case is significant.
    suffix = (r"\s*" + re.escape(unit) + r"(?![A-Za-zμ/%‰^])" if unit
              else rf"(?![A-Za-zμ/%‰]|\s*(?:{UNIT})(?![A-Za-z/]))")
    number = re.compile(r"(?<![\d.+\-])(?<!\d,)" + re.escape(val) + r"(?!\d|[.,]\d|[Ee][+\-]?\d)" + suffix)
    text = measurements(text)
    out = []
    # A real table flattened by the runtime preserves "|" cells and newline rows.
    # Only a unique header and a unique row key can authorize a column lookup.
    rows = [x.strip() for x in text.splitlines() if x.strip()]
    bound = set()
    if display and len(rows) > 1 and "|" in rows[0] and scope:
        head = [c.strip() for c in rows[0].split("|")]
        for row_label, column_label in ((group, scope[0]), (scope[0], group)):
            cols = [i for i, h in enumerate(head) if column_label.search(h)]
            if len(cols) != 1:
                continue
            col = cols[0]
            for raw in rows[1:]:
                cells = [c.strip() for c in raw.split("|")]
                if len(cells) != len(head) or not number.fullmatch(cells[col]):
                    continue
                keys = [i for i,c in enumerate(cells) if row_label.fullmatch(c)]
                if len(keys) != 1 or keys[0] == col:
                    continue
                if all(rx.search(head[col]) or rx.search(raw) for rx in scope[1:]):
                    out.append(raw)
                    bound.add(raw)
    for raw in re.split(r"[。\r\n]|(?<=\.)\s+(?=[A-Z])", text):
        if raw.strip() in bound:
            continue
        row = REF.sub(" ", raw)
        if not all(rx.search(row) for rx in scope):
            continue
        labels = list(group.finditer(row))
        if len(labels) != 1:
            continue
        g = labels[0]
        # Strip only declared metric/timepoint labels, never intervening values.
        def strip_scope(s):
            for rx in scope:
                s = rx.sub(" ", s)
            return s
        for v in number.finditer(row, g.end()):
            gap = strip_scope(row[g.end():v.start()])
            if not re.fullmatch(rf"(?:\s|{LINK})*", gap, re.I):
                continue
            other = row[:g.start()] + " ; " + row[v.end():]
            residual, count = PAIR.subn(" ", REF.sub(" ", other))
            residual = strip_scope(residual)
            # A second unbound value, competing metric, or ambiguous header needs review.
            if re.search(r"\d|(?:[A-Za-z甲乙丙丁]|实验|干预|对照|治疗)组", residual):
                continue
            if count and re.sub(r"[\s:|,、;。;.()\[\]]|\b(?:vs|and)\b|和|与|及", "", residual, flags=re.I):
                continue
            out.append(raw.strip())
            break
    return out


def crosscheck(slide, idx, visible, labels, by_object=None):
    errors = []
    review = []
    checked = []
    sources = []
    locations = []
    caption = "\n".join(visible)
    text = (
        caption
        + "\n"
        + str(slide.get("claim", ""))
        + "\n"
        + str(slide.get("notes", ""))
    )
    for ev in slide.get("evidence", []):
        if not isinstance(ev, dict):
            continue
        f = ev.get("file")
        n = ev.get("page")
        loc = str(ev.get("loc", ""))
        quote = str(ev.get("quote", ""))
        if f not in idx or type(n) is not int or not 1 <= n <= len(idx[f]["pages"]):
            continue
        source = idx[f]["pages"][n - 1]
        if source not in sources:
            sources.append(source)
        locations.append(loc + " " + quote)
        if refs(loc) - refs(source):
            review.append("reference not in extracted source; inspect original: " + loc)
        for fact in ev.get("facts", []):
            if (
                not isinstance(fact, dict)
                or not all(k in fact for k in ["metric", "group", "value", "unit"])
                or not fact.get("metric")
                or not str(fact["value"]).strip()
            ):
                errors.append("incomplete fact: metric/group/value/unit required")
                continue
            if not isinstance(fact.get("display", {}), dict):
                errors.append("fact.display must map translated labels")
                continue
            matched = bool(norm(quote)) and norm(quote) in norm(source)
            # A whitespace-normalized anchor alone can join two rows or truncate a value.
            spans = hits(quote, fact) if matched else []
            citation = [
                row for row in hits(source, fact)
                if any(norm(span) in norm(row) for span in spans)
            ] if spans else []
            target = fact.get("object")
            showing = caption
            if by_object is not None and target:
                showing = by_object.get(target, "")
                if target not in by_object or ("objects" in ev and target not in ev["objects"]):
                    errors.append("fact has no bound visible object: " + str(target))
            elif by_object is not None and ev.get("objects"):
                showing = "\n".join(by_object.get(key, "") for key in ev["objects"])
            displayed = hits(showing, fact, True)
            checked.append(
                dict(
                    file=f,
                    page=n,
                    loc=loc,
                    fact=fact,
                    source_matches=len(citation),
                    display_matches=len(displayed),
                )
            )
            if not citation:
                review.append(
                    "fact not bound to a verified source clause: " + str(fact)
                )
            if not displayed:
                review.append("fact not bound to a visible clause/row: " + str(fact))
            if len(citation) > 1 or len(displayed) > 1:
                review.append("ambiguous fact: " + str(fact))
    cited = refs("\n".join(locations))
    shown = refs(caption)
    for label in labels:
        ids = refs(label)
        if not ids:
            review.append("nonstandard reference: verify exact ID " + str(label))
            continue
        if ids - cited:
            errors.append("figure/table ID absent in evidence: " + str(label))
        if ids - shown:
            errors.append("figure/table ID absent in visible text: " + str(label))
    for ref in sorted(refs(text) - cited):
        review.append("uncited text reference: " + "".join(ref))
    observed = defaultdict(set)
    for source in sources:
        for k, v in pairs(source):
            observed[k].add(v)
    for k, v in sorted(set(pairs(text))):
        if k in observed and v not in observed[k]:
            review.append(
                f"group/value mismatch: {k}={v}; source candidates {sorted(observed[k])}"
            )
        elif len(observed[k]) > 1:
            review.append(
                "multiple source values for " + k + "; check metric and timepoint"
            )
    return errors, review, checked
