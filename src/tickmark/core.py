"""One call that runs the whole check. Used by the CLI, the skill and (later) the MCP server."""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path

from .checks import cross_slide, table_totals
from .deck import Deck, read_deck
from .match import Finding, match_all
from .model import Model, read_model


@dataclass
class Result:
    deck: Deck
    model: Model | None
    findings: list[Finding]
    previous_links: dict | None = None

    def counts(self) -> dict[str, int]:
        c = {"ties": 0, "mismatch": 0, "unsure": 0, "no_source": 0}
        for f in self.findings:
            if f.check == "tie-out":
                c[f.status] += 1
        c["total_errors"] = sum(1 for f in self.findings if f.check == "total")
        c["consistency_errors"] = sum(1 for f in self.findings if f.check == "consistency")
        c["critical"] = sum(1 for f in self.findings if f.severity == "critical")
        return c

    def links(self, previous: dict | None = None) -> dict[str, dict]:
        """Link map: deck number -> model cell. Auto links are suggestions; set
        "confirmed": true on an entry to pin it for future runs."""
        prev = previous or {}
        out = {}
        for f in self.findings:
            if f.check == "tie-out" and f.cell is not None and f.status in ("ties", "mismatch", "unsure"):
                old = prev.get(f.fact.key)
                if isinstance(old, dict) and old.get("confirmed"):
                    out[f.fact.key] = old
                else:
                    out[f.fact.key] = {"cell": f.cell.ref, "shown": f.fact.num.raw, "status": f.status, "confirmed": False}
        return out

    def to_dict(self) -> dict:
        cov = self.deck.coverage
        return {
            "deck": self.deck.path,
            "model": self.model.path if self.model else None,
            "counts": self.counts(),
            "coverage": {
                "numbers_read": len(self.deck.facts),
                "text_shapes": cov.text_shapes, "tables": cov.tables, "charts": cov.charts,
                "pictures_read_with_ocr": [{"slide": s, "shape": n} for s, n in cov.pictures_ocr],
                "ocr_note": cov.ocr_note or None,
                "unreadable_pictures": [{"slide": s, "shape": n} for s, n in cov.pictures],
                "unreadable_embedded": [{"slide": s, "shape": n} for s, n in cov.embedded],
                "model_formula_cells_without_values": self.model.skipped_formulas if self.model else 0,
            },
            "findings": [
                {
                    "slide": f.fact.slide, "where": f.fact.where, "shape": f.fact.shape_name,
                    "shown": f.fact.num.raw, "context": f.fact.context, "period": f.fact.period,
                    "check": f.check, "status": f.status, "severity": f.severity,
                    "model_cell": f.cell.ref if f.cell else None,
                    "model_label": f"{f.cell.row_label} {f.cell.col_header}".strip() if f.cell else None,
                    "expected": f.expected_display or None, "message": f.message, "key": f.fact.key,
                }
                for f in sorted(self.findings, key=lambda f: (f.fact.slide, f.fact.shape_id, f.fact.num.start))
            ],
        }


OCR_TRUST = 0.9   # below this OCR confidence, a screenshot mismatch is "review", not "critical"


def check(deck_path: str, model_path: str | None = None, links_path: str | None = None,
          *, ocr: bool = True) -> Result:
    deck = read_deck(deck_path, ocr=ocr)
    model = read_model(model_path) if model_path else None
    raw = json.loads(Path(links_path).read_text()) if links_path and Path(links_path).exists() else {}
    links = {k: v["cell"] for k, v in raw.items() if isinstance(v, dict) and v.get("confirmed") and v.get("cell")}
    findings: list[Finding] = []
    if model is not None:
        findings += match_all(deck.facts, model, links)
    findings += table_totals(deck.facts)
    consistency = cross_slide(deck.facts)
    if model is not None:
        # The model is the better referee: only keep cross-slide flags for numbers
        # the tie-out couldn't settle (no source / unsure).
        settled = {f.fact.key for f in findings if f.check == "tie-out" and f.status in ("ties", "mismatch")}
        consistency = [f for f in consistency if f.fact.key not in settled]
    findings += consistency
    for f in findings:
        if f.fact.where == "picture" and f.severity == "critical":
            if (f.fact.ocr_conf or 0) < OCR_TRUST:
                f.severity = "review"
                f.message += " (low-confidence screenshot OCR - check the image)"
            else:
                f.message += " (read from screenshot)"
    return Result(deck, model, findings, raw)
