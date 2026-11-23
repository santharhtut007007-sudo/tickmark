"""Read numbers out of pictures (pasted screenshots of Excel ranges).

OCR engines (free, local, optional):
  - Apple Vision via `ocrmac` on macOS          pip install "tickmark[ocr]"
  - RapidOCR (ONNX) anywhere                     pip install rapidocr-onnxruntime

The OCR gives text boxes; `build_grid` turns them back into a table: rows by
vertical position, columns by the right edge of the numbers (Excel
right-aligns numbers), a header row of periods, and a label per row.
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field
from statistics import median

from .numbers import Num, find_periods, parse_numbers


class OCRUnavailable(RuntimeError):
    pass


@dataclass
class Box:
    text: str
    conf: float
    x0: float  # normalized 0..1, origin top-left
    y0: float
    x1: float
    y1: float

    @property
    def yc(self) -> float:
        return (self.y0 + self.y1) / 2

    @property
    def h(self) -> float:
        return self.y1 - self.y0


def backend() -> str | None:
    try:
        import ocrmac  # noqa: F401
        return "apple-vision"
    except Exception:
        pass
    try:
        import rapidocr_onnxruntime  # noqa: F401
        return "rapidocr"
    except Exception:
        return None


def ocr_image(blob: bytes) -> list[Box]:
    from PIL import Image

    img = Image.open(io.BytesIO(blob)).convert("RGB")
    b = backend()
    if b == "apple-vision":
        from ocrmac import ocrmac

        res = ocrmac.OCR(img, recognition_level="accurate", language_preference=["en-US"]).recognize()
        out = []
        for text, conf, (x, y, w, h) in res:  # normalized, origin bottom-left
            out.append(Box(text, float(conf), x, 1 - (y + h), x + w, 1 - y))
        return out
    if b == "rapidocr":
        import numpy as np
        from rapidocr_onnxruntime import RapidOCR

        W, H = img.size
        result, _ = RapidOCR()(np.array(img))
        out = []
        for quad, text, conf in result or []:
            xs = [p[0] for p in quad]
            ys = [p[1] for p in quad]
            out.append(Box(text, float(conf), min(xs) / W, min(ys) / H, max(xs) / W, max(ys) / H))
        return out
    raise OCRUnavailable('no OCR engine installed: pip install "tickmark[ocr]" (macOS) or rapidocr-onnxruntime')


@dataclass
class GridCell:
    num: Num
    text: str
    conf: float


@dataclass
class GridRow:
    label: str
    cells: dict[int, GridCell] = field(default_factory=dict)
    y: float = 0.0


@dataclass
class Grid:
    header: dict[int, str]        # column -> header text as shown (e.g. "FY2025A")
    rows: list[GridRow]
    col_right: list[float]        # right edge of each column, normalized
    text: str                     # all text, for scale hints like "$ in millions"

    @property
    def n_cols(self) -> int:
        return len(self.col_right)


def _pieces(box: Box):
    """Split one OCR box into numbers (with estimated right edges), periods and label text."""
    t = box.text
    n = max(len(t), 1)
    width = box.x1 - box.x0
    nums = [(num, box.x0 + width * num.end / n) for num in parse_numbers(t, in_table=True)]
    periods = [(t[s:e], box.x0 + width * e / n) for s, e, _ in find_periods(t)]
    label = t
    for num, _ in nums:
        label = label.replace(num.raw, " ")
    for s, e, _ in sorted(find_periods(t), reverse=True):
        label = label[:s] + " " + label[e:]
    return nums, periods, " ".join(label.split())


def _cluster(values: list[float], gap: float) -> list[float]:
    values = sorted(values)
    groups: list[list[float]] = []
    for v in values:
        if groups and v - groups[-1][-1] <= gap:
            groups[-1].append(v)
        else:
            groups.append([v])
    return [sum(g) / len(g) for g in groups]


def build_grid(boxes: list[Box]) -> Grid | None:
    if not boxes:
        return None
    mh = median(b.h for b in boxes) or 0.02
    rows: list[list[Box]] = []
    for b in sorted(boxes, key=lambda b: b.yc):
        if rows and abs(b.yc - sum(x.yc for x in rows[-1]) / len(rows[-1])) < 0.6 * mh:
            rows[-1].append(b)
        else:
            rows.append([b])

    parsed = []
    rights = []
    for row in rows:
        nums, periods, labels = [], [], []
        for b in sorted(row, key=lambda b: b.x0):
            ns, ps, lab = _pieces(b)
            nums += [(num, r, b) for num, r in ns]
            periods += [(p, r, b) for p, r in ps]
            if lab:
                labels.append(lab)
        parsed.append((row, nums, periods, labels))
        rights += [r for _, r, _ in nums]
    if len(rights) < 2:
        return None
    col_right = _cluster(rights, gap=0.03)
    if len(col_right) < 2 and len(rights) < 3:
        return None

    def col_of(x: float) -> int:
        return min(range(len(col_right)), key=lambda i: abs(col_right[i] - x))

    header: dict[int, str] = {}
    grid_rows: list[GridRow] = []
    for row, nums, periods, labels in parsed:
        if len(periods) >= 2 and len(periods) >= len(nums):
            for p, r, b in periods:
                header[col_of(r)] = p
            continue
        if not nums:
            continue
        gr = GridRow(label=" ".join(labels), y=sum(b.yc for b in row) / len(row))
        for num, r, b in nums:
            gr.cells[col_of(r)] = GridCell(num=num, text=num.raw, conf=b.conf)
        grid_rows.append(gr)
    if not grid_rows:
        return None
    return Grid(header=header, rows=grid_rows, col_right=col_right, text=" ".join(b.text for b in boxes))
