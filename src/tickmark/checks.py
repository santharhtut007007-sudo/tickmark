"""Checks that need no model: table totals and the same metric shown differently on different slides."""

from __future__ import annotations

import re
from collections import defaultdict

from .deck import DeckFact
from .match import Finding, SYN

METRICS = [
    "free cash flow", "gross margin", "ebitda margin", "ebit margin", "net margin", "gross profit",
    "net income", "net debt", "operating income", "revenue growth", "ebitda", "ebit", "revenue",
    "eps", "capex",
]


def _norm(text: str) -> str:
    words = re.findall(r"[a-z]+", text.lower())
    return " ".join(SYN.get(w, w) if SYN.get(w) == "revenue" else w for w in words)


def metric_of(fact: DeckFact) -> str | None:
    """The metric named closest before the number (text) or in the row label (tables/charts)."""
    if fact.where in ("table", "chart"):
        src = _norm(fact.row_label)
        for m in METRICS:
            if re.search(rf"\b{m}\b", src):
                return m
        return None
    before = fact.context[: fact.num.start] if fact.num.start <= len(fact.context) else fact.context
    src = " ".join(_norm(before).split()[-6:])
    best, best_end = None, -1
    for m in METRICS:
        for mm in re.finditer(rf"\b{m}\b", src):
            if mm.end() > best_end or (mm.end() == best_end and len(m) > len(best or "")):
                best, best_end = m, mm.end()
    return best


def table_totals(facts: list[DeckFact]) -> list[Finding]:
    tables: dict[tuple[int, int], dict[tuple[int, int], DeckFact]] = defaultdict(dict)
    labels: dict[tuple[int, int], dict[int, str]] = defaultdict(dict)
    for f in facts:
        if f.where == "table" and f.cell:
            tables[(f.slide, f.shape_id)][f.cell] = f
            labels[(f.slide, f.shape_id)][f.cell[0]] = f.row_label
    out = []
    for key, grid in tables.items():
        rows = sorted({r for r, _ in grid})
        cols = sorted({c for _, c in grid})
        block_start = rows[0] if rows else 0
        for r in rows:
            lab = labels[key].get(r, "").strip().lower()
            if not lab.startswith("total"):
                continue
            body = [rr for rr in rows if block_start <= rr < r]
            for c in cols:
                tot = grid.get((r, c))
                parts = [grid[(rr, c)] for rr in body if (rr, c) in grid]
                if tot is None or len(parts) < 2 or tot.num.kind in ("percent", "multiple", "bps"):
                    continue
                if any(p.num.kind in ("percent", "multiple", "bps") for p in parts):
                    continue
                s = sum(p.canonical[0] for p in parts)
                slack = sum(p.canonical[1] for p in parts) + tot.canonical[1]
                if abs(s - tot.canonical[0]) > slack * 1.0001:
                    shown_sum = s / (tot.num.scale or tot.scale or 1.0)
                    out.append(Finding(
                        tot, "mismatch", "critical", None, s, f"{shown_sum:,.{tot.num.decimals}f}",
                        f"total doesn't add up: rows above sum to {shown_sum:,.{tot.num.decimals}f}",
                        check="total",
                    ))
            block_start = r + 1
    return out


def cross_slide(facts: list[DeckFact]) -> list[Finding]:
    groups: dict[tuple[str, str, str], list[DeckFact]] = defaultdict(list)
    for f in facts:
        m = metric_of(f)
        if m and f.period:
            kind = "money" if f.num.kind in ("currency", "number") else f.num.kind
            groups[(m, f.period, kind)].append(f)
    out = []
    for (metric, period, _), fs in groups.items():
        if len({(f.slide, f.shape_id) for f in fs}) < 2:
            continue
        # Majority vote: the value most slides agree with is the reference;
        # ties go to the most precise (table) figure.
        def agrees(a, b):
            return abs(a.canonical[0] - b.canonical[0]) <= (a.canonical[1] + b.canonical[1]) * 1.0001
        ref = max(fs, key=lambda f: (sum(agrees(f, g) for g in fs), f.where == "table", f.num.decimals))
        for f in fs:
            if f is ref or agrees(f, ref):
                continue
            out.append(Finding(
                    f, "mismatch", "critical", None, ref.canonical[0], ref.num.raw,
                    f"{metric} {period} shows {f.num.raw} here but {ref.num.raw} on slide {ref.slide}",
                    check="consistency",
                ))
    return out
