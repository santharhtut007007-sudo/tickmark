"""Read every number out of a .pptx: text boxes, tables, native charts, notes.

Each number becomes a DeckFact with enough context (labels, period, scale)
to find its source cell in the model. Pictures and embedded objects can't be
read yet; they are counted so the report can say how much of the deck was
actually checked.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from .numbers import Num, find_periods, normalize_period, parse_numbers, scale_hint


@dataclass
class DeckFact:
    slide: int                 # 1-based
    shape_id: int
    shape_name: str
    where: str                 # text | table | chart | notes
    num: Num
    label: str                 # words that describe the number
    period: str | None
    scale: float | None        # scale from context (header / title), used if num has none
    context: str               # human-readable snippet for the report
    cell: tuple[int, int] | None = None   # (row, col) for tables / (series, point) for charts
    row_label: str = ""                    # table row label / chart series name
    label_after: str = ""                  # words right after the number (weaker evidence)
    ocr_conf: float | None = None          # set for numbers read from a picture

    @property
    def key(self) -> str:
        """Stable id for the link map: slide:shape:where:position."""
        pos = f"{self.cell[0]},{self.cell[1]}" if self.cell else str(self.num.start)
        return f"{self.slide}:{self.shape_id}:{self.where}:{pos}"

    @property
    def canonical(self) -> tuple[float, float]:
        return self.num.canonical(self.scale)


@dataclass
class Coverage:
    text_shapes: int = 0
    tables: int = 0
    charts: int = 0
    pictures: list[tuple[int, str]] = field(default_factory=list)      # (slide, shape name) not read
    pictures_ocr: list[tuple[int, str]] = field(default_factory=list)  # read with OCR
    ocr_note: str = ""
    embedded: list[tuple[int, str]] = field(default_factory=list)

    @property
    def unreadable(self) -> int:
        return len(self.pictures) + len(self.embedded)


@dataclass
class Deck:
    path: str
    facts: list[DeckFact]
    coverage: Coverage
    slide_titles: dict[int, str]
    grids: dict = field(default_factory=dict)   # (slide, shape_id) -> ocr.Grid


def _iter_shapes(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(sh.shapes)
        else:
            yield sh


def _slide_title(slide) -> str:
    try:
        if slide.shapes.title is not None and slide.shapes.title.has_text_frame:
            return slide.shapes.title.text_frame.text.strip()
    except (AttributeError, KeyError):
        pass
    return ""


def _words_before(text: str, pos: int, n: int = 8) -> str:
    return " ".join(text[:pos].split()[-n:])


def _words_after(text: str, pos: int, n: int = 4) -> str:
    return " ".join(text[pos:].split()[:n])


_PER_SHARE = re.compile(r"\b(eps|per share|dps|share price)\b", re.I)


def _period_near(text: str, start: int, end: int) -> str | None:
    """The period mention closest to a number in the same line (prefer after/before by distance)."""
    best, best_d = None, None
    for s, e, p in find_periods(text):
        d = s - end if s >= end else start - e
        if best_d is None or d < best_d:
            best, best_d = p, d
    return best


def _text_facts(slide_no, shape, text, title, title_scale, where="text") -> list[DeckFact]:
    facts = []
    for line in text.splitlines():
        line = line.strip()
        # Prose numbers only take a scale from their own line; slide-level "$ in millions"
        # subtitles describe tables, not sentences.
        line_scale = scale_hint(line)
        for num in parse_numbers(line):
            before = _words_before(line, num.start)
            sc = 1.0 if _PER_SHARE.search(before) and num.scale is None else line_scale
            facts.append(DeckFact(
                slide=slide_no, shape_id=shape.shape_id, shape_name=shape.name, where=where,
                num=num,
                label=f"{title} {before}", label_after=_words_after(line, num.end),
                period=_period_near(line, num.start, num.end) or normalize_period(title),
                scale=sc, context=line,
            ))
    return facts


def _table_facts(slide_no, shape, title, title_scale) -> list[DeckFact]:
    tbl = shape.table
    rows = [[c.text_frame.text.strip() for c in r.cells] for r in tbl.rows]
    if not rows:
        return []
    header = rows[0]
    header_periods = [normalize_period(h) for h in header]
    table_scale = scale_hint(" ".join(header)) or title_scale
    facts = []
    for ri, row in enumerate(rows[1:], start=1):
        row_label = row[0] if row else ""
        row_scale = scale_hint(row_label) or (1.0 if _PER_SHARE.search(row_label) else table_scale)
        for ci, txt in enumerate(row[1:], start=1):
            for num in parse_numbers(txt, in_table=True):
                col = header[ci] if ci < len(header) else ""
                if num.kind in ("number", "currency") and num.scale is None:
                    hint = f"{row_label} {col}"
                    if "%" in hint:
                        num.kind = "percent"
                    elif "(x)" in hint.lower() or hint.rstrip().lower().endswith(" x"):
                        num.kind = "multiple"
                period = (header_periods[ci] if ci < len(header_periods) else None) or normalize_period(row_label) or normalize_period(title)
                facts.append(DeckFact(
                    slide=slide_no, shape_id=shape.shape_id, shape_name=shape.name, where="table",
                    num=num, label=f"{title} {col} {row_label}", period=period, scale=row_scale,
                    context=f"{row_label} | {col} | {txt}", cell=(ri, ci), row_label=row_label,
                ))
    return facts


def _decimals_from_format(fmt: str | None) -> int | None:
    if not fmt or fmt == "General":
        return None
    core = fmt.split(";")[0]
    if "." not in core:
        return 0
    return len([c for c in core.split(".")[1] if c in "0#"])


def _chart_facts(slide_no, shape, title, title_scale) -> list[DeckFact]:
    chart = shape.chart
    chart_title = ""
    try:
        if chart.has_title:
            chart_title = chart.chart_title.text_frame.text.strip()
    except (AttributeError, KeyError):
        pass
    scale = scale_hint(chart_title) or title_scale
    facts = []
    for plot in chart.plots:
        cats = [str(c) for c in plot.categories]
        for si, series in enumerate(plot.series):
            fmt_dec = None
            try:
                if plot.has_data_labels:
                    fmt_dec = _decimals_from_format(plot.data_labels.number_format)
            except (AttributeError, KeyError):
                pass
            for pi, v in enumerate(series.values):
                if v is None:
                    continue
                cat = cats[pi] if pi < len(cats) else ""
                if fmt_dec is None:
                    s = repr(float(v))
                    dec = min(len(s.split(".")[1].rstrip("0")), 6) if "." in s else 0
                else:
                    dec = fmt_dec
                kind = "percent" if "%" in (series.name or "") else "number"
                shown = float(v) * (100 if kind == "percent" and abs(v) <= 1.5 else 1)
                num = Num(raw=f"{v}", shown=shown, decimals=dec, kind=kind, scale=None)
                facts.append(DeckFact(
                    slide=slide_no, shape_id=shape.shape_id, shape_name=shape.name, where="chart",
                    num=num, label=f"{title} {chart_title} {series.name}",
                    period=normalize_period(cat) or normalize_period(chart_title),
                    scale=scale, context=f"chart '{chart_title or series.name}': {series.name} {cat} = {v}",
                    cell=(si, pi), row_label=series.name or "",
                ))
    return facts


def _picture_facts(slide_no, shape, grid, title, title_scale) -> list[DeckFact]:
    scale = scale_hint(grid.text) or title_scale
    facts = []
    for ri, row in enumerate(grid.rows, start=1):
        for ci, gc in sorted(row.cells.items()):
            head = grid.header.get(ci, "")
            num = gc.num
            hint = f"{row.label} {head}"
            if num.kind in ("number", "currency") and num.scale is None and "%" in hint:
                num.kind = "percent"
            facts.append(DeckFact(
                slide=slide_no, shape_id=shape.shape_id, shape_name=shape.name, where="picture",
                num=num, label=f"{title} {head} {row.label}",
                period=normalize_period(head) or normalize_period(row.label) or normalize_period(title),
                scale=scale_hint(row.label) or (1.0 if _PER_SHARE.search(row.label) else scale),
                context=f"[screenshot] {row.label} | {head} | {gc.text}", cell=(ri, ci),
                row_label=row.label, ocr_conf=gc.conf,
            ))
    return facts


def read_deck(path: str, *, include_notes: bool = False, ocr: bool = True) -> Deck:
    prs = Presentation(path)
    facts: list[DeckFact] = []
    cov = Coverage()
    titles: dict[int, str] = {}
    grids: dict = {}
    ocr_ok = False
    if ocr:
        from . import ocr as _ocr
        ocr_ok = _ocr.backend() is not None
        if not ocr_ok:
            cov.ocr_note = 'install an OCR engine to read screenshots: pip install "tickmark[ocr]"'
    else:
        cov.ocr_note = "OCR switched off"
    for i, slide in enumerate(prs.slides, start=1):
        title = _slide_title(slide)
        titles[i] = title
        title_scale = scale_hint(title)
        # A subtitle like "($ in millions)" often sits in its own text box.
        for sh in _iter_shapes(slide.shapes):
            if sh.has_text_frame and scale_hint(sh.text_frame.text) and len(sh.text_frame.text) < 40:
                title_scale = title_scale or scale_hint(sh.text_frame.text)
        for sh in _iter_shapes(slide.shapes):
            st = sh.shape_type
            if st == MSO_SHAPE_TYPE.PICTURE or (st == MSO_SHAPE_TYPE.PLACEHOLDER and getattr(sh, "image", None) is not None and not sh.has_text_frame):
                grid = None
                if ocr_ok:
                    from . import ocr as _ocr
                    try:
                        grid = _ocr.build_grid(_ocr.ocr_image(sh.image.blob))
                    except Exception as e:  # unreadable image format etc.
                        cov.ocr_note = f"OCR failed on slide {i}: {e}"
                if grid is not None:
                    cov.pictures_ocr.append((i, sh.name))
                    grids[(i, sh.shape_id)] = grid
                    facts += _picture_facts(i, sh, grid, title, title_scale)
                else:
                    cov.pictures.append((i, sh.name))
            elif st in (MSO_SHAPE_TYPE.EMBEDDED_OLE_OBJECT, MSO_SHAPE_TYPE.LINKED_OLE_OBJECT):
                cov.embedded.append((i, sh.name))
            elif getattr(sh, "has_table", False) and sh.has_table:
                cov.tables += 1
                facts += _table_facts(i, sh, title, title_scale)
            elif getattr(sh, "has_chart", False) and sh.has_chart:
                cov.charts += 1
                facts += _chart_facts(i, sh, title, title_scale)
            elif sh.has_text_frame:
                text = sh.text_frame.text
                if not text.strip():
                    continue
                cov.text_shapes += 1
                is_title = slide.shapes.title is not None and sh.shape_id == slide.shapes.title.shape_id
                facts += _text_facts(i, sh, text, "" if is_title else title, title_scale)
        if include_notes and slide.has_notes_slide:
            ph = slide.notes_slide.notes_placeholder
            if ph is not None and ph.text_frame.text.strip():
                facts += _text_facts(i, ph, ph.text_frame.text, title, title_scale, where="notes")
    return Deck(path=path, facts=facts, coverage=cov, slide_titles=titles, grids=grids)
