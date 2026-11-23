"""Outputs: console summary, exceptions.xlsx, marked-up copy of the deck, link map."""

from __future__ import annotations

import json
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Emu, Pt

from .core import Result

SYMBOL = {"critical": "✗", "review": "?", "ok": "✓", "info": "∅"}
COLOR = {"critical": "C62828", "review": "E09A00", "ok": "2E7D32", "info": "8A8A8A"}
RANK = {"critical": 3, "review": 2, "ok": 1, "info": 0}


def summary_text(result: Result) -> str:
    c = result.counts()
    cov = result.deck.coverage
    lines = [f"tickmark  {Path(result.deck.path).name}" + (f"  vs  {Path(result.model.path).name}" if result.model else "  (no model: deck-only checks)")]
    lines.append(f"  numbers read: {len(result.deck.facts)}   text boxes {cov.text_shapes} · tables {cov.tables} · charts {cov.charts}")
    if cov.pictures_ocr:
        where = ", ".join(f"slide {s}" for s, _ in cov.pictures_ocr)
        lines.append(f"  screenshots read with OCR: {len(cov.pictures_ocr)} ({where})")
    if cov.unreadable:
        where = ", ".join(f"slide {s}" for s, _ in cov.pictures + cov.embedded)
        note = f" - {cov.ocr_note}" if cov.ocr_note else ""
        lines.append(f"  not readable: {cov.unreadable} picture/embedded object(s) ({where}){note}")
    if result.model:
        lines.append(f"  ✓ ties {c['ties']}   ✗ mismatch {c['mismatch']}   ? unsure {c['unsure']}   ∅ no source {c['no_source']}")
        if result.model.skipped_formulas:
            lines.append(f"  warning: {result.model.skipped_formulas} formula cells have no saved value - open and save the model in Excel")
    lines.append(f"  ✗ totals that don't add up {c['total_errors']}   ✗ same metric differs across slides {c['consistency_errors']}")
    crit = [f for f in result.findings if f.severity == "critical"]
    if crit:
        lines.append("")
        lines.append("  Critical")
        for f in sorted(crit, key=lambda f: f.fact.slide):
            exp = f"  (model: {f.expected_display} @ {f.cell.ref})" if f.cell else (f"  (expected {f.expected_display})" if f.expected_display else "")
            lines.append(f"   slide {f.fact.slide:>2}  {f.fact.num.raw:<12} {f.message}{exp}")
            lines.append(f"            ↳ {f.fact.context[:90]}")
    else:
        lines.append("  no critical issues found")
    rev = [f for f in result.findings if f.severity == "review"]
    if rev:
        lines.append("")
        lines.append(f"  To review ({len(rev)})")
        for f in sorted(rev, key=lambda f: f.fact.slide)[:15]:
            lines.append(f"   slide {f.fact.slide:>2}  {f.fact.num.raw:<12} {f.message}")
    return "\n".join(lines)


def write_excel(result: Result, path: str | Path) -> None:
    d = result.to_dict()
    wb = Workbook()
    ws = wb.active
    ws.title = "Exceptions"
    head = ["Severity", "Slide", "Where", "Shown", "Model cell", "Model value", "Check", "Issue", "Context"]
    ws.append(head)
    order = {"critical": 0, "review": 1, "info": 2, "ok": 3}
    rows = sorted((f for f in d["findings"] if f["severity"] != "ok"), key=lambda f: (order[f["severity"]], f["slide"]))
    for f in rows:
        ws.append([f["severity"], f["slide"], f["where"], f["shown"], f["model_cell"], f["expected"],
                   f["check"], f["message"], f["context"]])
        ws.cell(row=ws.max_row, column=1).fill = PatternFill("solid", fgColor={"critical": "FFD6D6", "review": "FFF1CC", "info": "EEEEEE"}[f["severity"]])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F2937")
    for col, w in zip("ABCDEFGHI", (10, 7, 8, 14, 18, 14, 12, 60, 70)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("All numbers")
    ws2.append(["Status", "Slide", "Where", "Shown", "Period", "Model cell", "Model label", "Model value", "Note", "Context"])
    for f in d["findings"]:
        if f["check"] == "tie-out":
            ws2.append([f["status"], f["slide"], f["where"], f["shown"], f["period"], f["model_cell"],
                        f["model_label"], f["expected"], f["message"], f["context"]])
    for c in ws2[1]:
        c.font = Font(bold=True)

    ws3 = wb.create_sheet("Summary")
    for k, v in d["counts"].items():
        ws3.append([k, v])
    ws3.append([])
    ws3.append(["numbers read", d["coverage"]["numbers_read"]])
    ws3.append(["unreadable pictures", len(d["coverage"]["unreadable_pictures"])])
    for row in ws3.iter_rows():
        for c in row:
            c.alignment = Alignment(horizontal="left")
    wb.save(path)


def _iter_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(sh.shapes)
        else:
            yield sh


def annotate_deck(result: Result, out_path: str | Path) -> None:
    prs = Presentation(result.deck.path)
    per_shape = defaultdict(list)
    for f in result.findings:
        per_shape[(f.fact.slide, f.fact.shape_id)].append(f)
    size = Emu(int(Pt(20)))
    for i, slide in enumerate(prs.slides, start=1):
        notes_lines = []
        for sh in list(_iter_shapes(slide.shapes)):
            fs = per_shape.get((i, sh.shape_id))
            if not fs:
                continue
            worst = max(fs, key=lambda f: RANK[f.severity]).severity
            n_bad = sum(1 for f in fs if f.severity == worst) if worst != "ok" else len(fs)
            left = max(0, sh.left + sh.width - size // 2)
            top = max(0, sh.top - size // 2)
            mark = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, size + Pt(6) * (len(str(n_bad)) - 1), size)
            mark.name = "tickmark marker"
            mark.fill.solid()
            mark.fill.fore_color.rgb = RGBColor.from_string(COLOR[worst])
            mark.line.fill.background()
            tf = mark.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.text = SYMBOL[worst] + (str(n_bad) if worst != "ok" else "")
            p.runs[0].font.size = Pt(9)
            p.runs[0].font.bold = True
            p.runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            if getattr(sh, "has_table", False) and sh.has_table:
                for f in fs:
                    if f.severity == "critical" and f.fact.cell:
                        r, c = f.fact.cell
                        cell = sh.table.cell(r, c)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = RGBColor(0xFF, 0xD6, 0xD6)
            for f in fs:
                if f.severity in ("critical", "review"):
                    ref = f" [model {f.cell.ref}: {f.expected_display}]" if f.cell else ""
                    notes_lines.append(f"{SYMBOL[f.severity]} {f.fact.num.raw}: {f.message}{ref}")
        if notes_lines:
            tf = slide.notes_slide.notes_text_frame
            existing = tf.text
            tf.text = (existing + "\n\n" if existing.strip() else "") + "tickmark:\n" + "\n".join(notes_lines)
    prs.save(out_path)


def write_links(result: Result, path: str | Path) -> None:
    Path(path).write_text(json.dumps(result.links(result.previous_links), indent=2, sort_keys=True))


def check_and_write(deck: str | Path, model: str | None = None, out: str | Path | None = None,
                    links: str | None = None, *, ocr: bool = True, write_files: bool = True):
    """Run a check and write the standard outputs. Shared by the CLI and the MCP server."""
    from .core import check
    deck = Path(deck)
    out = Path(out) if out else deck.with_name(deck.stem + "-tickmark")
    links = links or (str(out / "links.json") if (out / "links.json").exists() else None)
    res = check(str(deck), model, links, ocr=ocr)
    files: dict[str, str] = {}
    if write_files:
        out.mkdir(parents=True, exist_ok=True)
        files = {"marked_deck": str(out / f"{deck.stem}.tickmark.pptx"),
                 "exceptions": str(out / "exceptions.xlsx")}
        annotate_deck(res, files["marked_deck"])
        write_excel(res, files["exceptions"])
        if res.model is not None:
            files["links"] = str(out / "links.json")
            write_links(res, files["links"])
    return res, files
