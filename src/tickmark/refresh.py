"""tickmark refresh: push model changes into the deck, keeping formatting.

How a deck number knows which cell to follow:
  1. links.json from an earlier `check` (entries that tied then, or that you confirmed)
  2. otherwise, a cell with the right label and period that the number no longer matches

The plan is shown first; nothing is written without --apply. Scale/unit
mismatches are never auto-fixed (a "$4.2m" that should be "$4.2bn" needs a human).
Screenshots are skipped: rebuild them into native tables first.
"""

from __future__ import annotations

import json
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.shapes import MSO_SHAPE_TYPE

from .core import check
from .deck import DeckFact
from .match import _display
from .model import ModelCell


@dataclass
class Change:
    fact: DeckFact
    cell: ModelCell
    old: str
    new: str
    new_value: float
    via: str          # "link" | "label match"

    def to_dict(self) -> dict:
        return {"slide": self.fact.slide, "where": self.fact.where, "old": self.old, "new": self.new,
                "model_cell": self.cell.ref, "via": self.via, "context": self.fact.context}


@dataclass
class Plan:
    changes: list[Change]
    skipped: list[dict]

    def to_dict(self) -> dict:
        return {"changes": [c.to_dict() for c in self.changes], "skipped": self.skipped}


def load_links(path: str | Path | None) -> dict[str, str]:
    """Links usable for refresh: confirmed ones, and ones that tied when they were recorded."""
    if not path or not Path(path).exists():
        return {}
    raw = json.loads(Path(path).read_text())
    return {k: v["cell"] for k, v in raw.items()
            if isinstance(v, dict) and v.get("cell") and (v.get("confirmed") or v.get("status") == "ties")}


def plan_refresh(deck_path: str, model_path: str, links_path: str | None = None) -> Plan:
    res = check(deck_path, model_path, links_path)
    by_ref = {c.ref: c for c in res.model.cells}
    links = load_links(links_path)
    changes, skipped = [], []
    for f in res.findings:
        if f.check != "tie-out":
            continue
        fact = f.fact
        cell, via = None, ""
        if fact.key in links and links[fact.key] in by_ref:
            cell, via = by_ref[links[fact.key]], "link"
        elif f.status == "mismatch" and f.cell is not None:
            cell, via = f.cell, "label match"
        if cell is None:
            continue
        val, tol = fact.canonical
        cands = cell.values_for(fact.num.kind) or [cell.value * cell.scale]
        new = min(cands, key=lambda v: abs(v - val))
        if abs(new - val) <= tol * 1.0001:
            continue
        if fact.where == "picture":
            skipped.append({"slide": fact.slide, "shown": fact.num.raw, "reason": "inside a screenshot - run `tickmark rebuild` first"})
            continue
        if "scale" in f.message:
            skipped.append({"slide": fact.slide, "shown": fact.num.raw, "reason": f"{f.message} - fix by hand"})
            continue
        if fact.where == "chart":
            new_text = f"{new / (fact.scale or 1.0):.{fact.num.decimals}f}"
        else:
            new_text = _display(fact, new)
        changes.append(Change(fact, cell, fact.num.raw, new_text, new, via))
    return Plan(changes, skipped)


# ---- writing -----------------------------------------------------------------
def _iter_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(sh.shapes)
        else:
            yield sh


def _occurrence(text: str, needle: str, pos: int) -> int:
    """Which occurrence (0-based) of needle in text starts at or nearest to pos."""
    starts, i = [], text.find(needle)
    while i != -1:
        starts.append(i)
        i = text.find(needle, i + 1)
    if not starts:
        return -1
    return min(range(len(starts)), key=lambda k: abs(starts[k] - pos))


def _replace_in_paragraph(p, old: str, new: str, occurrence: int) -> bool:
    """Replace the n-th occurrence of `old` across the paragraph's runs, keeping run formatting."""
    runs = list(p.runs)
    full = "".join(r.text for r in runs)
    start, i = -1, -1
    for _ in range(occurrence + 1):
        start = full.find(old, i + 1)
        if start == -1:
            return False
        i = start
    end = start + len(old)
    pos = 0
    first = True
    for r in runs:
        rs, re_ = pos, pos + len(r.text)
        pos = re_
        if re_ <= start or rs >= end:
            continue
        a, b = max(start, rs) - rs, min(end, re_) - rs
        r.text = r.text[:a] + (new if first else "") + r.text[b:]
        first = False
    return True


def _apply_text(text_frame, items: list[Change], line_based: bool) -> int:
    done = 0
    # right-to-left so earlier offsets stay valid
    for ch in sorted(items, key=lambda c: c.fact.num.start, reverse=True):
        for p in text_frame.paragraphs:
            ptxt = "".join(r.text for r in p.runs)
            if line_based:
                ctx = ch.fact.context
                at = ptxt.find(ctx)
                if at == -1:
                    continue
                k = _occurrence(ptxt, ch.old, at + ch.fact.num.start)
            else:
                lead = len(ptxt) - len(ptxt.lstrip())
                k = _occurrence(ptxt, ch.old, lead + ch.fact.num.start)
            if k >= 0 and _replace_in_paragraph(p, ch.old, ch.new, k):
                done += 1
                break
    return done


def _apply_chart(chart, items: list[Change]) -> int:
    """Rewrite the chart's data with updated points; chart formatting is kept by replace_data.
    Series are indexed per plot, the same way deck.py reads them."""
    new_vals = {c.fact.cell: c.new_value / (c.fact.scale or 1.0) for c in items}
    data = CategoryChartData()
    data.categories = list(chart.plots[0].categories)
    for pl in chart.plots:
        for si, s in enumerate(pl.series):
            vals = [new_vals.get((si, pi), v) for pi, v in enumerate(s.values)]
            data.add_series(s.name, vals)
    chart.replace_data(data)
    return len(items)


def apply_refresh(deck_path: str, plan: Plan, out_path: str) -> int:
    prs = Presentation(deck_path)
    groups: dict[tuple[int, int], list[Change]] = defaultdict(list)
    for c in plan.changes:
        groups[(c.fact.slide, c.fact.shape_id)].append(c)
    done = 0
    for i, slide in enumerate(prs.slides, start=1):
        for sh in _iter_shapes(slide.shapes):
            items = groups.get((i, sh.shape_id))
            if not items:
                continue
            if getattr(sh, "has_chart", False) and sh.has_chart:
                done += _apply_chart(sh.chart, items)
            elif getattr(sh, "has_table", False) and sh.has_table:
                by_cell = defaultdict(list)
                for c in items:
                    by_cell[c.fact.cell].append(c)
                for (r, col), cs in by_cell.items():
                    done += _apply_text(sh.table.cell(r, col).text_frame, cs, line_based=False)
            elif sh.has_text_frame:
                done += _apply_text(sh.text_frame, items, line_based=True)
    prs.save(out_path)
    return done
