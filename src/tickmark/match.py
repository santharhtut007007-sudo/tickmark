"""Tie each deck number to a model cell, or explain why it doesn't tie.

Statuses
  ties       value matches a cell whose label and period fit
  mismatch   a cell with the right label and period exists, but the value differs
  unsure     the value exists in the model, but the label/period don't clearly fit,
             or several different cells fit equally well
  no_source  nothing in the model looks like this number
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from .deck import DeckFact
from .model import Model, ModelCell

SYN = {
    "sales": "revenue", "revenues": "revenue", "turnover": "revenue", "topline": "revenue",
    "grew": "growth", "grow": "growth", "grows": "growth", "growing": "growth", "increased": "growth",
    "earnings": "income", "profit": "profit", "margins": "margin",
    "adj": "adjusted", "multiples": "multiple", "ev": "enterprise value", "fcf": "free cash flow",
}
STOP = {
    "the", "of", "to", "in", "and", "a", "an", "for", "on", "at", "by", "vs", "with", "from", "as",
    "is", "was", "were", "be", "fy", "cy", "ltm", "ntm", "ttm", "e", "usd", "m", "mm", "mn", "bn",
    "b", "k", "millions", "million", "billion", "billions", "thousands", "x", "expanded", "reached",
    "total", "adjusted", "pro", "forma", "our", "its", "their", "we", "q", "h", "yoy", "approximately",
}


def tokens(text: str) -> list[str]:
    out = []
    for w in re.findall(r"[a-z]+", text.lower()):
        for part in SYN.get(w, w).split():
            if part not in STOP and len(part) > 1:
                out.append(part)
    return out


@dataclass
class Finding:
    fact: DeckFact
    status: str                    # ties | mismatch | unsure | no_source
    severity: str                  # ok | critical | review | info
    cell: ModelCell | None = None
    expected: float | None = None
    expected_display: str = ""
    message: str = ""
    check: str = "tie-out"         # tie-out | total | consistency


def _label_score(deck_words: list[str], cell: ModelCell, after: set[str] = frozenset(),
                 near: set[str] = frozenset()) -> float:
    """Share of the model row label's words found near the number.

    Words before the number (and the slide title / table headers) count fully;
    words just after it count half. Words in the row label (tables/charts) or the
    few words right before the number (prose) earn a bonus, so a slide title like
    "Revenue by segment" doesn't make every revenue row look equally good.
    """
    req = tokens(cell.row_label)
    if not req:
        return 0.0
    dset = set(deck_words)
    hit = [t for t in req if t in dset]
    weak = [t for t in req if t not in dset and t in after]
    frac = (len(hit) + 0.5 * len(weak)) / len(req)
    if not hit:
        return frac
    # Prefer labels whose words sit right before the number.
    dist = sum(len(deck_words) - 1 - max(i for i, w in enumerate(deck_words) if w == t) for t in hit) / len(hit)
    bonus = 0.25 * sum(1 for t in req if t in near) / len(req)
    return frac + bonus - min(dist, 20) * 0.005


def _period_score(fact: DeckFact, cell: ModelCell) -> float:
    if fact.period is None or cell.period is None:
        return 0.5
    return 1.0 if fact.period == cell.period else 0.0


def _display(fact: DeckFact, canonical: float) -> str:
    n = fact.num
    if n.kind == "percent":
        return f"{canonical * 100:,.{n.decimals}f}%"
    if n.kind == "bps":
        return f"{canonical * 10_000:,.{n.decimals}f}bps"
    if n.kind == "multiple":
        return f"{canonical:,.{n.decimals}f}x"
    s = n.scale or fact.scale or 1.0
    v = canonical / s
    txt = f"{abs(v):,.{n.decimals}f}"
    cur = next((c for c in ("US$", "$", "€", "£", "¥") if c in n.raw), "")
    suffix = ""
    if n.scale:
        m = re.search(r"(bn|BN|mm|MM|mn|tn|million|billion|thousand|trillion|[kKmMbBT])\)?$", n.raw)
        suffix = m.group(1) if m else ""
    body = f"{cur}{txt}{suffix}"
    return f"({body})" if v < 0 and "(" in n.raw else (f"-{body}" if v < 0 else body)


def _diagnose(fact: DeckFact, val: float, tol: float, exp: float, stale: ModelCell | None) -> str:
    if stale is not None:
        return f"matches the {stale.period} value ({stale.ref}) - stale period?"
    if exp != 0 and abs(val + exp) <= tol:
        return "sign is flipped"
    if exp != 0 and val != 0:
        r = abs(val / exp)
        for f, name in ((1e3, "x1,000"), (1e6, "x1,000,000"), (1e-3, "/1,000"), (1e-6, "/1,000,000")):
            if abs(r / f - 1) < 0.01:
                return f"scale/units error (deck is {name} the model)"
    if abs(val - exp) <= 3 * tol:
        return "off in the last digit - check rounding"
    shown = _display(fact, val).strip("()-")
    want = _display(fact, exp).strip("()-")
    if len(shown) == len(want) and sorted(shown) == sorted(want) and shown != want:
        return "digits transposed"
    return "value differs from the model"


def match_fact(fact: DeckFact, model: Model, pinned: ModelCell | None = None) -> Finding:
    val, tol = fact.canonical
    tol = tol * 1.0001 + 1e-12
    words = tokens(fact.label)
    after = set(tokens(fact.label_after))
    near = set(tokens(fact.row_label)) if fact.where in ("table", "chart") else set(words[-4:])
    kind = fact.num.kind

    if pinned is not None:
        vals = pinned.values_for(kind) or [pinned.value]
        exp = min(vals, key=lambda v: abs(v - val))
        if abs(exp - val) <= tol:
            return Finding(fact, "ties", "ok", pinned, exp, _display(fact, exp), "ties (confirmed link)")
        return Finding(fact, "mismatch", "critical", pinned, exp, _display(fact, exp),
                       _diagnose(fact, val, tol, exp, None) + " (confirmed link)")

    scored = []
    for cell in model.cells:
        vals = cell.values_for(kind)
        if not vals:
            continue
        v = min(vals, key=lambda x: abs(x - val))
        scored.append((cell, _label_score(words, cell, after, near), _period_score(fact, cell), abs(v - val), v))

    hits = [s for s in scored if s[3] <= tol]
    good = [s for s in hits if s[1] >= 0.45 and s[2] > 0]
    if good:
        good.sort(key=lambda s: (s[1] + 0.5 * s[2]), reverse=True)
        best = good[0]
        rivals = [s for s in good[1:]
                  if (best[1] + 0.5 * best[2]) - (s[1] + 0.5 * s[2]) < 0.05
                  and tokens(s[0].row_label) != tokens(best[0].row_label)]
        if rivals:
            alts = ", ".join(s[0].ref for s in rivals[:3])
            return Finding(fact, "unsure", "review", best[0], best[4], _display(fact, best[4]),
                           f"several cells fit: {best[0].ref}, {alts}")
        return Finding(fact, "ties", "ok", best[0], best[4], _display(fact, best[4]), "ties")

    semantic = [s for s in scored if s[1] >= 0.75 and s[2] == 1.0]
    if semantic:
        top = max(s[1] for s in semantic)
        semantic = [s for s in semantic if s[1] >= top - 0.02]
        best = min(semantic, key=lambda s: s[3])
        if len({round(s[4], 9) for s in semantic}) > 1 and len({tokens(s[0].row_label).__str__() for s in semantic}) > 1:
            return Finding(fact, "unsure", "review", best[0], best[4], _display(fact, best[4]),
                           "label fits several model rows with different values")
        stale = next((s[0] for s in hits
                      if tokens(s[0].row_label) == tokens(best[0].row_label) and s[0].period != best[0].period), None)
        msg = _diagnose(fact, val, tol, best[4], stale)
        return Finding(fact, "mismatch", "critical", best[0], best[4], _display(fact, best[4]), msg)

    if hits:
        hits.sort(key=lambda s: (s[1], s[2]), reverse=True)
        c = hits[0][0]
        return Finding(fact, "unsure", "review", c, hits[0][4], _display(fact, hits[0][4]),
                       f"value found at {c.ref} ('{c.row_label}' {c.col_header}) but label/period don't clearly fit")

    return Finding(fact, "no_source", "info", None, None, "", "no matching cell in the model")


def match_all(facts: list[DeckFact], model: Model, links: dict[str, str] | None = None) -> list[Finding]:
    by_ref = {c.ref: c for c in model.cells}
    out = []
    for f in facts:
        pinned = by_ref.get((links or {}).get(f.key, ""))
        out.append(match_fact(f, model, pinned))
    return out
