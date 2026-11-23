"""Clean, native PowerPoint tables in a house style.

Used three ways:
  rebuild   screenshot of Excel  -> native table, values from the linked model cells
  restyle   messy pasted table   -> same values, consistent fonts/alignment/number format
  insert    Excel range          -> native table, every cell linked to its source cell

Principle: restyling never changes a value. Decimals can be padded to make a
row consistent, never cut.
"""

from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, replace
from pathlib import Path

from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt
from lxml import etree

from .numbers import parse_numbers


@dataclass
class Style:
    name: str = "banking"
    font: str = "Arial"
    size: float = 10
    header_size: float = 10
    header_fill: str = "1F3864"
    header_color: str = "FFFFFF"
    header_bold: bool = True
    body_color: str = "000000"
    body_fill: str = "FFFFFF"
    zebra_fill: str | None = None
    rule_color: str = "BFBFBF"       # thin line under each body row
    total_bold: bool = True
    total_rule_color: str = "000000"  # line above "Total" rows
    negatives: str = "parens"         # parens | minus
    label_width: float = 0.30         # share of table width for the label column
    margin_pt: float = 4

    @classmethod
    def load(cls, name_or_path: str | None) -> "Style":
        if not name_or_path:
            return PRESETS["banking"]
        if name_or_path in PRESETS:
            return PRESETS[name_or_path]
        p = Path(name_or_path)
        if p.exists():
            data = json.loads(p.read_text())
            base = PRESETS.get(data.pop("base", "banking"), PRESETS["banking"])
            return replace(base, **data)
        raise ValueError(f"unknown style '{name_or_path}': use one of {', '.join(PRESETS)} or a .json file")

    def to_json(self) -> str:
        return json.dumps(asdict(self), indent=2)


PRESETS = {
    "banking": Style(),
    "consulting": Style(name="consulting", font="Calibri", size=11, header_size=11, header_fill="FFFFFF",
                        header_color="000000", rule_color="D9D9D9", zebra_fill="F2F2F2", total_rule_color="404040"),
    "minimal": Style(name="minimal", font="Helvetica", header_fill="FFFFFF", header_color="595959",
                     rule_color="FFFFFF", total_rule_color="7F7F7F", negatives="minus"),
}


# ---- number formatting ---------------------------------------------------------
def fmt_number(value: float, decimals: int, kind: str = "number", negatives: str = "parens",
               currency: str = "", suffix: str = "") -> str:
    if kind == "percent":
        body, v = f"{abs(value) * 100:,.{decimals}f}%", value
    elif kind == "multiple":
        body, v = f"{abs(value):,.{decimals}f}x", value
    elif kind == "bps":
        body, v = f"{abs(value) * 10_000:,.{decimals}f}bps", value
    else:
        body, v = f"{currency}{abs(value):,.{decimals}f}{suffix}", value
    if v < 0 and round(abs(v), decimals + (2 if kind == "percent" else 0)) != 0:
        return f"({body})" if negatives == "parens" else f"-{body}"
    return body


def excel_format_info(number_format: str) -> tuple[str, int, bool]:
    """(kind, decimals, thousands) from an Excel number format like '#,##0.0' or '0.0%'."""
    core = (number_format or "General").split(";")[0]
    kind = "percent" if "%" in core else ("multiple" if re.search(r'"?x"?\s*$', core) else "number")
    m = re.search(r"\.([0#]+)", core)
    dec = len(m.group(1)) if m else 0
    if core == "General":
        dec = -1
    return kind, dec, "," in core


def restyle_text(text: str, decimals: int, negatives: str) -> str:
    """Reformat one number cell to a target decimals/negative style, keeping units. Never rounds away digits."""
    nums = parse_numbers(text, in_table=True)
    if len(nums) != 1 or nums[0].decimals > decimals:
        return text
    n = nums[0]
    rest = text.replace(n.raw, "").strip()
    if rest:
        return text  # e.g. "4.2 (adj.)": leave alone
    cur = next((c for c in ("US$", "$", "€", "£", "¥") if c in n.raw), "")
    m = re.search(r"(bn|BN|mm|MM|mn|tn|[kKmMbBT])\)?$", n.raw) if n.scale else None
    suffix = m.group(1) if m else ""
    kind = n.kind if n.kind in ("percent", "multiple", "bps") else "number"
    v = n.shown / 100 if kind == "percent" else (n.shown / 10_000 if kind == "bps" else n.shown)
    return fmt_number(v, decimals, kind, negatives, cur, suffix)


# ---- rendering -----------------------------------------------------------------
def _rgb(hexstr: str) -> RGBColor:
    return RGBColor.from_string(hexstr)


def _border(cell, side: str, color: str | None, width_pt: float = 0.75) -> None:
    """Set one border (L/R/T/B) of a table cell; color None removes it."""
    tcPr = cell._tc.get_or_add_tcPr()
    tag = qn(f"a:ln{side}")
    for old in tcPr.findall(tag):
        tcPr.remove(old)
    ln = etree.SubElement(tcPr, tag, w=str(int(Pt(width_pt))) if color else "0")
    if color:
        fill = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(fill, qn("a:srgbClr"), val=color)
    else:
        etree.SubElement(ln, qn("a:noFill"))
    # keep the schema order: lnL, lnR, lnT, lnB, ..., then the cell fill
    order = {qn(f"a:{t}"): i for i, t in enumerate(
        ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill",
         "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst"])}
    kids = sorted(tcPr, key=lambda c: order.get(c.tag, 99))
    for c in kids:
        tcPr.remove(c)
        tcPr.append(c)


def _style_cell(cell, text: str | None, style: Style, *, header=False, bold=False, align=PP_ALIGN.LEFT,
                fill: str | None = None) -> None:
    if text is not None:
        cell.text = text
    cell.margin_left = cell.margin_right = Emu(int(Pt(style.margin_pt)))
    cell.margin_top = cell.margin_bottom = Emu(int(Pt(1.5)))
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.fill.solid()
    cell.fill.fore_color.rgb = _rgb(fill or (style.header_fill if header else style.body_fill))
    for p in cell.text_frame.paragraphs:
        p.alignment = align
        for r in p.runs:
            r.font.name = style.font
            r.font.size = Pt(style.header_size if header else style.size)
            r.font.bold = (style.header_bold if header else bold)
            r.font.color.rgb = _rgb(style.header_color if header else style.body_color)
    for side in ("L", "R"):
        _border(cell, side, None)


def is_total(label: str) -> bool:
    return label.strip().lower().startswith(("total", "net debt", "equity value"))


def apply_style(table, style: Style, width: int | None = None) -> None:
    """Apply the house style to an existing python-pptx table (header = first row, labels = first column)."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    for attr in ("bandRow", "bandCol", "firstCol", "lastRow", "lastCol"):
        tblPr.set(attr, "0")
    tblPr.set("firstRow", "1")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is not None:
        sid.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"  # "No Style, Table Grid": no theme fills
    n_rows, n_cols = len(table.rows), len(table.columns)
    for ri, row in enumerate(table.rows):
        label = row.cells[0].text_frame.text
        total = ri > 0 and style.total_bold and is_total(label)
        fill = style.zebra_fill if (style.zebra_fill and ri > 0 and ri % 2 == 0) else None
        for ci, cell in enumerate(row.cells):
            align = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.RIGHT
            _style_cell(cell, None, style, header=(ri == 0), bold=total, align=align, fill=fill)
            if ri == 0:
                _border(cell, "T", None)
                _border(cell, "B", None)
            else:
                _border(cell, "T", style.total_rule_color if total else None, 1.0)
                _border(cell, "B", style.rule_color if style.rule_color != "FFFFFF" else None, 0.5)
    w = width or sum(c.width for c in table.columns)
    if n_cols > 1:
        lw = int(w * style.label_width)
        table.columns[0].width = Emu(lw)
        for c in list(table.columns)[1:]:
            c.width = Emu(int((w - lw) / (n_cols - 1)))


def add_table(shapes, left, top, width, header: list[str], rows: list[list[str]], style: Style,
              row_height_pt: float | None = None):
    rh = Emu(int(Pt(row_height_pt or style.size * 2.0)))
    gf = shapes.add_table(len(rows) + 1, len(header), left, top, width, rh * (len(rows) + 1))
    t = gf.table
    for j, h in enumerate(header):
        t.cell(0, j).text = h
    for i, r in enumerate(rows, start=1):
        for j, v in enumerate(r):
            t.cell(i, j).text = v
    for row in t.rows:
        row.height = rh
    apply_style(t, style, width)
    return gf
