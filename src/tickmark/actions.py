"""Deck-changing actions. Each writes a NEW file and returns a change log; the original is never touched."""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu, Inches

from .core import check
from .match import _display
from .tables import Style, add_table, apply_style, excel_format_info, fmt_number, restyle_text


@dataclass
class ChangeLog:
    out_path: str
    items: list[dict] = field(default_factory=list)
    links: dict[str, dict] = field(default_factory=dict)

    def add(self, **kw) -> None:
        self.items.append(kw)

    def to_dict(self) -> dict:
        return {"output": self.out_path, "changes": self.items, "links": self.links}


def _iter_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(sh.shapes)
        else:
            yield sh


def _remove(shape) -> None:
    el = shape._element
    el.getparent().remove(el)


# ---- rebuild: screenshot -> linked native table ----------------------------------------
def rebuild_pictures(deck_path: str, model_path: str | None, out_path: str, style: Style,
                     slides: set[int] | None = None) -> ChangeLog:
    """Replace screenshots of tables with native tables.

    With a model, each value comes from the model cell it ties to (so a misread
    or stale screenshot gets corrected, and every correction is logged). Values
    with no model cell keep the OCR text and are flagged.
    """
    res = check(deck_path, model_path)
    log = ChangeLog(out_path)
    by_key = {f.fact.key: f for f in res.findings if f.check == "tie-out"}
    facts_by_key = {f.key: f for f in res.deck.facts}
    prs = Presentation(deck_path)
    for i, slide in enumerate(prs.slides, start=1):
        if slides and i not in slides:
            continue
        for sh in list(_iter_shapes(slide.shapes)):
            grid = res.deck.grids.get((i, sh.shape_id))
            if grid is None:
                continue
            cols = list(range(grid.n_cols))
            header = [""] + [grid.header.get(c, "") for c in cols]
            rows, cell_refs = [], {}
            for ri, row in enumerate(grid.rows, start=1):
                out_row = [row.label]
                for ci in cols:
                    gc = row.cells.get(ci)
                    if gc is None:
                        out_row.append("")
                        continue
                    key = f"{i}:{sh.shape_id}:picture:{ri},{ci}"
                    fact, fnd = facts_by_key.get(key), by_key.get(key)
                    if fnd is not None and fnd.cell is not None and fnd.status in ("ties", "mismatch"):
                        if fact.num.kind in ("number", "currency"):
                            s = fact.num.scale or fact.scale or 1.0
                            txt = fmt_number(fnd.expected / s, fact.num.decimals, "number", style.negatives)
                        else:
                            txt = _display(fact, fnd.expected)
                        cell_refs[(ri, ci + 1)] = fnd.cell.ref
                        if fnd.status == "mismatch":
                            log.add(slide=i, action="corrected", row=row.label, column=grid.header.get(ci, ""),
                                    screenshot=gc.text, now=txt, model_cell=fnd.cell.ref, reason=fnd.message)
                    else:
                        txt = gc.text
                        log.add(slide=i, action="kept_ocr_text", row=row.label, column=grid.header.get(ci, ""),
                                value=gc.text, reason="no model cell found - check this value by hand")
                    out_row.append(txt)
                rows.append(out_row)
            left, top, width = sh.left, sh.top, sh.width
            gf = add_table(slide.shapes, left, top, width, header, rows, style)
            for (r, c), ref in cell_refs.items():
                log.links[f"{i}:{gf.shape_id}:table:{r},{c}"] = {"cell": ref, "confirmed": False, "source": "rebuild"}
            _remove(sh)
            log.add(slide=i, action="replaced_screenshot", shape=sh.name, rows=len(rows), columns=len(cols),
                    from_model=len(cell_refs))
    prs.save(out_path)
    return log


# ---- restyle: messy pasted table -> house style ----------------------------------------
def restyle_tables(deck_path: str, out_path: str, style: Style, slides: set[int] | None = None) -> ChangeLog:
    """Apply the house style to every native table: fonts, alignment, header, total rows, column widths,
    and consistent number formatting per row (decimals padded, never cut; one negative style)."""
    from .numbers import parse_numbers

    log = ChangeLog(out_path)
    prs = Presentation(deck_path)
    for i, slide in enumerate(prs.slides, start=1):
        if slides and i not in slides:
            continue
        for sh in _iter_shapes(slide.shapes):
            if not (getattr(sh, "has_table", False) and sh.has_table):
                continue
            t = sh.table
            changed = 0
            for ri, row in enumerate(list(t.rows)[1:], start=1):
                cells = list(row.cells)[1:]
                nums = [parse_numbers(c.text_frame.text, in_table=True) for c in cells]
                decs = [n[0].decimals for n in nums if len(n) == 1]
                if not decs:
                    continue
                target = max(decs)
                for c in cells:
                    old = c.text_frame.text.strip()
                    new = restyle_text(old, target, style.negatives)
                    if new != old:
                        c.text = new
                        changed += 1
            apply_style(t, style, sh.width)
            log.add(slide=i, action="restyled_table", shape=sh.name, cells_reformatted=changed)
    prs.save(out_path)
    return log


# ---- insert: Excel range -> linked native table ----------------------------------------
def _title_only_layout(prs):
    for lay in prs.slide_layouts:
        if lay.name.lower().replace(" ", "") in ("titleonly",):
            return lay
    return prs.slide_layouts[5] if len(prs.slide_layouts) > 5 else prs.slide_layouts[-1]


def insert_range(model_path: str, ref: str, deck_path: str, out_path: str, style: Style,
                 slide_no: int | None = None, title: str | None = None) -> ChangeLog:
    """Put an Excel range (e.g. "Summary!A4:G15") into the deck as a clean table.
    First row = header, first column = labels. Values are formatted from each cell's Excel number format."""
    if "!" not in ref:
        raise ValueError("range must look like Sheet!A1:G10")
    sheet, rng = ref.rsplit("!", 1)
    sheet = sheet.strip("'")
    wb = load_workbook(model_path, data_only=True)
    if sheet not in wb.sheetnames:
        raise ValueError(f"sheet '{sheet}' not in model ({', '.join(wb.sheetnames)})")
    ws = wb[sheet]
    c0, r0, c1, r1 = range_boundaries(rng)
    grid = [[ws.cell(row=r, column=c) for c in range(c0, c1 + 1)] for r in range(r0, r1 + 1)]

    def show(cell) -> str:
        v = cell.value
        if v is None:
            return ""
        if isinstance(v, bool) or not isinstance(v, (int, float)):
            return str(v)
        if float(v).is_integer() and 1990 <= v <= 2100:
            return str(int(v))
        kind, dec, _ = excel_format_info(cell.number_format)
        if dec < 0:
            dec = 0 if float(v).is_integer() else 1
        return fmt_number(float(v), dec, kind, style.negatives)

    header = [show(c) for c in grid[0]]
    # Carry the model's unit line ("$ in millions ...") into the table so the numbers mean something.
    if not header[0].strip():
        from .numbers import scale_hint
        for row in ws.iter_rows(min_row=1, max_row=min(8, ws.max_row)):
            for c in row:
                if isinstance(c.value, str) and scale_hint(c.value):
                    header[0] = c.value.strip().strip("()")
                    break
            if header[0]:
                break
    rows = [[show(c) for c in r] for r in grid[1:]]

    prs = Presentation(deck_path)
    if slide_no is None:
        slide = prs.slides.add_slide(_title_only_layout(prs))
        slide_no = len(prs.slides)
        if slide.shapes.title is not None:
            slide.shapes.title.text = title or ref
        top = Inches(1.5)
    else:
        slide = prs.slides[slide_no - 1]
        bottoms = [sh.top + sh.height for sh in slide.shapes]
        top = Emu(max(bottoms) + int(Inches(0.2))) if bottoms else Inches(1.5)
    left = Inches(0.5)
    width = Emu(prs.slide_width - int(Inches(1.0)))
    gf = add_table(slide.shapes, left, top, width, header, rows, style)
    log = ChangeLog(out_path)
    for i, r in enumerate(grid[1:], start=1):
        for j, cell in enumerate(r):
            if j > 0 and isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                log.links[f"{slide_no}:{gf.shape_id}:table:{i},{j}"] = {
                    "cell": f"{sheet}!{cell.coordinate}", "confirmed": True, "source": "insert"}
    log.add(slide=slide_no, action="inserted_range", range=ref, rows=len(rows), columns=len(header))
    prs.save(out_path)
    return log


def merge_links(path: Path, new: dict[str, dict]) -> None:
    old = json.loads(path.read_text()) if path.exists() else {}
    old.update(new)
    path.write_text(json.dumps(old, indent=2, sort_keys=True))
