"""Index an Excel model: every numeric cell with its row label, column header and period.

We read cached values (data_only=True). A workbook saved by Excel always has
them; a workbook written by a script with formulas may not, in which case
those cells are skipped and counted.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from openpyxl import load_workbook

from .numbers import normalize_period, scale_hint

_PER_SHARE = re.compile(r"\b(eps|per share|dps|share price)\b", re.I)
PCT_WORDS = ("%", "margin", "growth", "yield", "rate", "return", "irr", "cagr")


def _is_year(v) -> bool:
    return isinstance(v, (int, float)) and float(v).is_integer() and 1990 <= v <= 2100


@dataclass
class ModelCell:
    sheet: str
    coord: str
    row: int
    col: int
    value: float
    row_label: str
    col_header: str
    period: str | None
    scale: float
    is_percent: bool
    is_multiple: bool

    @property
    def ref(self) -> str:
        return f"{self.sheet}!{self.coord}"

    def values_for(self, kind: str) -> list[float]:
        """Candidate canonical values this cell can stand for, given the deck number's kind."""
        v = self.value
        lab = self.row_label.lower()
        if kind in ("percent", "bps"):
            if self.is_percent:
                return [v]
            if any(w in lab for w in PCT_WORDS):
                return [v / 100] + ([v] if abs(v) <= 1.5 else [])
            return []
        if kind == "multiple":
            looks_multiple = self.is_multiple or "(x)" in lab or "multiple" in lab or " / " in lab
            return [v] if looks_multiple and not self.is_percent else []
        if self.is_percent:
            return []
        return [v * self.scale]


@dataclass
class Model:
    path: str
    cells: list[ModelCell]
    skipped_formulas: int = 0
    sheets: list[str] = field(default_factory=list)


def _header_rows(rows: list[list]) -> set[int]:
    """Rows (0-based) that look like period headers: 2+ year-like or period-like cells."""
    hdr = set()
    for ri, row in enumerate(rows):
        n = sum(1 for v in row if _is_year(v) or (isinstance(v, str) and normalize_period(v)))
        if n >= 2:
            hdr.add(ri)
    return hdr


def read_model(path: str, *, default_scale: float = 1.0) -> Model:
    wb = load_workbook(path, data_only=True)
    try:
        wb_f = load_workbook(path, data_only=False)
    except Exception:  # pragma: no cover - same file, should not fail
        wb_f = None
    cells: list[ModelCell] = []
    skipped = 0
    for ws in wb.worksheets:
        rows = [[c.value for c in r] for r in ws.iter_rows()]
        fmts = [[c.number_format for c in r] for r in ws.iter_rows()]
        if not rows:
            continue
        top_text = " ".join(str(v) for r in rows[:8] for v in r if isinstance(v, str))
        sheet_scale = scale_hint(top_text) or default_scale
        hdr_rows = _header_rows(rows)
        ws_f = wb_f[ws.title] if wb_f is not None else None

        for ri, row in enumerate(rows):
            if ri in hdr_rows:
                continue
            texts_left: list[str] = []
            for ci, v in enumerate(row):
                if isinstance(v, str):
                    texts_left.append(v.strip())
                    continue
                if v is None and ws_f is not None:
                    fv = ws_f.cell(row=ri + 1, column=ci + 1).value
                    if isinstance(fv, str) and fv.startswith("="):
                        skipped += 1
                    continue
                if isinstance(v, bool) or not isinstance(v, (int, float)):
                    continue
                # Column header: nearest header-row cell above, else nearest text above.
                header = ""
                for rj in range(ri - 1, -1, -1):
                    hv = rows[rj][ci] if ci < len(rows[rj]) else None
                    if rj in hdr_rows and hv is not None:
                        header = str(int(hv)) if _is_year(hv) else str(hv)
                        break
                    if isinstance(hv, str) and hv.strip():
                        header = hv.strip()
                        break
                row_label = " ".join(t for t in texts_left if t)
                fmt = fmts[ri][ci] or ""
                period = normalize_period(header) or normalize_period(row_label)
                cells.append(ModelCell(
                    sheet=ws.title, coord=f"{_col_letter(ci + 1)}{ri + 1}", row=ri + 1, col=ci + 1,
                    value=float(v), row_label=row_label, col_header=header, period=period,
                    scale=scale_hint(row_label) or (1.0 if _PER_SHARE.search(row_label) else sheet_scale),
                    is_percent="%" in fmt, is_multiple="x" in fmt.lower(),
                ))
    return Model(path=path, cells=cells, skipped_formulas=skipped, sheets=wb.sheetnames)


def _col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s
