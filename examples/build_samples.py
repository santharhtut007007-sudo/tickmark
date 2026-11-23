"""Build the sample files: a fictional company's model, a clean deck, and a deck with planted errors.

    uv run python examples/build_samples.py

Writes into examples/northwind/:
    model.xlsx            the source model ($ in millions)
    deck_clean.pptx       every number ties
    deck_errors.pptx      same deck with planted errors
    planted_errors.json   answer key: what was changed and where
"""

from __future__ import annotations

import io
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.util import Inches, Pt

OUT = Path(__file__).parent / "northwind"
YEARS = [2023, 2024, 2025, 2026, 2027, 2028]
LBL = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]

# ---- the "model" -------------------------------------------------------------
SEG = {
    "Industrial": [1910.0, 2085.2, 2301.4, 2512.0, 2733.9, 2950.2],
    "Aerospace":  [ 902.6, 1011.8, 1172.3, 1323.8, 1474.0, 1622.7],
    "Services":   [ 599.4,  665.5,  739.8,  840.2,  935.7, 1033.6],
}
REV = [round(sum(s[i] for s in SEG.values()), 1) for i in range(6)]
GM = [0.382, 0.389, 0.396, 0.401, 0.404, 0.406]
EBM = [0.221, 0.228, 0.235, 0.241, 0.245, 0.248]
NIM = [0.118, 0.124, 0.131, 0.136, 0.139, 0.142]
SHARES = 250.0  # millions
GP = [round(r * g, 1) for r, g in zip(REV, GM)]
EBITDA = [round(r * m, 1) for r, m in zip(REV, EBM)]
NI = [round(r * m, 1) for r, m in zip(REV, NIM)]
EPS = [round(n / SHARES, 2) for n in NI]
FCF = [round(e * 0.52, 1) for e in EBITDA]
NETDEBT = [2105.0, 1902.4, 1785.6, 1540.0, 1260.3, 951.8]
LEV = [round(d / e, 1) for d, e in zip(NETDEBT, EBITDA)]
GROWTH = [None] + [REV[i] / REV[i - 1] - 1 for i in range(1, 6)]
MULT = 9.5
EV = round(MULT * EBITDA[3], 1)
EQ = round(EV - NETDEBT[2], 1)
PRICE = round(EQ / SHARES, 2)


def build_model(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Northwind Industrials - Financial summary"
    ws["A1"].font = Font(bold=True)
    ws["A2"] = "($ in millions, except per share data)"
    ws.append([])
    ws.append([""] + YEARS)
    rows = [
        ("Revenue", REV, "#,##0.0"), ("Revenue growth (%)", GROWTH, "0.0%"),
        ("Gross profit", GP, "#,##0.0"), ("Gross margin (%)", GM, "0.0%"),
        ("EBITDA", EBITDA, "#,##0.0"), ("EBITDA margin (%)", EBM, "0.0%"),
        ("Net income", NI, "#,##0.0"), ("EPS ($)", EPS, "0.00"),
        ("Free cash flow", FCF, "#,##0.0"), ("Net debt", NETDEBT, "#,##0.0"),
        ("Net debt / EBITDA (x)", LEV, '0.0"x"'),
    ]
    for label, vals, fmt in rows:
        ws.append([label] + vals)
        for c in ws[ws.max_row][1:]:
            c.number_format = fmt
    ws.column_dimensions["A"].width = 26

    s = wb.create_sheet("Segments")
    s["A1"] = "Revenue by segment ($ in millions)"
    s.append([])
    s.append(["Segment"] + YEARS)
    for name, vals in SEG.items():
        s.append([name] + vals)
    s.append(["Total revenue"] + REV)

    v = wb.create_sheet("Valuation")
    v["A1"] = "Valuation ($ in millions)"
    v.append([])
    v.append(["", "FY2026E"])
    v.append(["EV / EBITDA (x)", MULT])
    v["B4"].number_format = '0.0"x"'
    v.append(["Enterprise value", EV])
    v.append(["Less: net debt (FY2025A)", NETDEBT[2]])
    v.append(["Equity value", EQ])
    v.append(["Implied share price ($)", PRICE])
    wb.save(path)


# ---- the deck ------------------------------------------------------------------
def _title(slide, text):
    slide.shapes.title.text = text


def _textbox(slide, lines, left=0.6, top=1.5, width=8.8, height=4.5, size=18):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.font.size = Pt(size)
    return tb


def _table(slide, header, rows, top=1.6, height=3.8):
    shape = slide.shapes.add_table(len(rows) + 1, len(header), Inches(0.4), Inches(top), Inches(9.2), Inches(height))
    t = shape.table
    for j, h in enumerate(header):
        t.cell(0, j).text = h
    for i, r in enumerate(rows, start=1):
        for j, val in enumerate(r):
            t.cell(i, j).text = val
    for row in t.rows:
        for c in row.cells:
            for p in c.text_frame.paragraphs:
                p.font.size = Pt(12)
    return shape


def f1(x):
    return f"{x:,.1f}"


def pct(x):
    return f"{x * 100:.1f}%"


def excel_screenshot(header, rows) -> io.BytesIO:
    """Draw something that looks like a screenshot of an Excel range (gridlines, header fill)."""
    from PIL import Image, ImageDraw, ImageFont
    cw, lw, rh = 150, 200, 44
    w, h = lw + cw * len(header), rh * (len(rows) + 1)
    img = Image.new("RGB", (w + 2, h + 2), "white")
    d = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("Arial.ttf", 22)
    except OSError:
        font = ImageFont.load_default(size=22)
    d.rectangle([0, 0, w, rh], fill=(221, 235, 247))
    for j, txt in enumerate(header):
        x = lw + cw * (j + 1) - 12
        d.text((x, rh / 2), txt, fill="black", font=font, anchor="rm")
    for i, (lab, vals) in enumerate(rows, start=1):
        y = rh * i + rh / 2
        d.text((10, y), lab, fill="black", font=font, anchor="lm")
        for j, v in enumerate(vals):
            d.text((lw + cw * (j + 1) - 12, y), f"{v:,.1f}", fill="black", font=font, anchor="rm")
    for i in range(len(rows) + 2):
        d.line([0, rh * i, w, rh * i], fill=(208, 208, 208))
    for x in [0, lw] + [lw + cw * (j + 1) for j in range(len(header))]:
        d.line([x, 0, x, h], fill=(208, 208, 208))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    return buf


def build_deck(path: Path, errors: bool) -> list[dict]:
    """Build the deck. With errors=True, plant mistakes and return the answer key."""
    planted: list[dict] = []

    def plant(slide, shown, kind, note):
        planted.append({"slide": slide, "shown": shown, "type": kind, "note": note})

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(10), Inches(7.5)
    title_only = prs.slide_layouts[5]

    # 1 - cover
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Northwind Industrials"
    s.placeholders[1].text = "Discussion materials | November 2026"

    # 2 - key highlights (prose)
    s = prs.slides.add_slide(title_only)
    _title(s, "Key highlights")
    rev25 = "$4.2bn"
    ebm26 = pct(EBM[3])
    ni25 = f"${NI[2] / 1000:.2f}bn"
    lev25 = f"{LEV[2]:.1f}x"
    if errors:
        rev25 = "$4.2m"; plant(2, rev25, "scale", "FY2025 revenue $4.2bn written as $4.2m")
        ebm26 = pct(EBM[2]); plant(2, ebm26, "stale_period", "FY2026E EBITDA margin shows the FY2025 value")
    _textbox(s, [
        f"Revenue grew {pct(GROWTH[2])} to {rev25} in FY2025",
        f"EBITDA margin expanded to {ebm26} in FY2026E",
        f"Net income of {ni25} in FY2025, EPS of ${EPS[2]:.2f}",
        f"Net debt / EBITDA of {lev25} at FY2025",
    ])

    # 3 - financial summary table
    s = prs.slides.add_slide(title_only)
    _title(s, "Financial summary")
    _textbox(s, ["($ in millions, except per share data)"], top=1.1, height=0.4, size=11)
    rev = [f1(x) for x in REV]
    ebitda = [f1(x) for x in EBITDA]
    fcf = [f1(x) for x in FCF]
    ebm = [pct(x) for x in EBM]
    if errors:
        rev[3] = "4,667.0"; plant(3, "4,667.0", "transposed", "FY2026E revenue 4,676.0 -> 4,667.0")
        fcf[1] = f"({FCF[1]:,.1f})"; plant(3, fcf[1], "sign", "FY2024A free cash flow shown negative")
        ebm[4] = pct(EBM[4] - 0.001); plant(3, ebm[4], "rounding", "FY2027E EBITDA margin off by 0.1pt")
    _table(s, [""] + LBL, [
        ["Revenue"] + rev,
        ["Revenue growth (%)", "n.a."] + [pct(g) for g in GROWTH[1:]],
        ["EBITDA"] + ebitda,
        ["EBITDA margin (%)"] + ebm,
        ["Net income"] + [f1(x) for x in NI],
        ["EPS ($)"] + [f"{x:.2f}" for x in EPS],
        ["Free cash flow"] + fcf,
    ])

    # 4 - segment table with a total row
    s = prs.slides.add_slide(title_only)
    _title(s, "Revenue by segment ($m)")
    seg_rows = [[k] + [f1(x) for x in v] for k, v in SEG.items()]
    total = [f1(x) for x in REV]
    if errors:
        seg_rows[1][3] = f1(SEG["Aerospace"][2] + 50)
        plant(4, seg_rows[1][3], "broken_total", "Aerospace FY2025A bumped +50 so the total no longer adds up")
    _table(s, ["Segment"] + LBL, seg_rows + [["Total revenue"] + total], height=2.6)

    # 5 - revenue chart
    s = prs.slides.add_slide(title_only)
    _title(s, "Revenue trajectory")
    cd = CategoryChartData()
    cd.categories = LBL
    vals = list(REV)
    if errors:
        vals[4] = round(REV[4] * 1.06, 1); plant(5, f1(vals[4]), "chart_data", "FY2027E revenue bar inflated 6%")
    cd.add_series("Revenue", vals)
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(8.8), Inches(5), cd)
    ch = gf.chart
    ch.has_title = True
    ch.chart_title.text_frame.text = "Revenue ($ in millions)"
    plot = ch.plots[0]
    plot.has_data_labels = True
    plot.data_labels.number_format = "#,##0.0"
    plot.data_labels.number_format_is_linked = False
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END

    # 6 - valuation (prose)
    s = prs.slides.add_slide(title_only)
    _title(s, "Valuation overview")
    mult = f"{MULT:.1f}x"
    price = f"${PRICE:.2f}"
    if errors:
        mult = "8.5x"; plant(6, mult, "wrong_value", "multiple 9.5x shown as 8.5x")
    _textbox(s, [
        f"Implied enterprise value of ${EV / 1000:.1f}bn at {mult} FY2026E EBITDA",
        f"Implied share price of {price} after net debt of ${NETDEBT[2] / 1000:.2f}bn",
    ])
    if errors:
        # same metric, different slide, different number (no model needed to catch this)
        _textbox(s, [f"FY2025 revenue of $4.3bn"], top=4.2, height=0.8, size=14)
        plant(6, "$4.3bn", "cross_slide", "FY2025 revenue $4.3bn here vs 4,213.5 elsewhere")

    # 7 - a pasted screenshot of an Excel range: numbers only readable by OCR
    s = prs.slides.add_slide(title_only)
    _title(s, "Appendix: model extract ($ in millions)")
    shot_rows = [("Revenue", list(REV)), ("EBITDA", list(EBITDA)), ("Net income", list(NI))]
    if errors:
        shot_rows[1][1][2] = round(EBITDA[2] - 30.0, 1)
        plant(7, f1(shot_rows[1][1][2]), "screenshot", "FY2025A EBITDA in the pasted screenshot is 30 lower")
    s.shapes.add_picture(excel_screenshot(LBL, shot_rows), Inches(0.5), Inches(1.6), Inches(9))

    prs.save(path)
    return planted


def build_messy_paste(path: Path) -> None:
    """A table pasted from Excel the usual way: mixed decimals, minus signs, no thousands separators."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(10), Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[5])
    _title(s, "Financial summary ($ in millions)")
    rows = [
        ["Revenue", "3412", "3762.5", "4213.5", "4,676.0", "5143.6", "5606.5"],
        ["EBITDA margin (%)", "22.1%", "22.8%", "23.5%", "24.1%", "24.5%", "24.8%"],
        ["Free cash flow", "392.1", "446.1", "514.9", "586", "655.3", "723"],
        ["Net debt / EBITDA (x)", "2.8x", "2.2x", "1.8x", "1.4x", "1x", "0.7x"],
    ]
    shape = _table(s, [""] + LBL, rows, height=2.4)
    for i, row in enumerate(shape.table.rows):  # the inherited mess: random fonts and sizes
        for c in row.cells:
            for p in c.text_frame.paragraphs:
                p.font.size = Pt(9 + (i % 3) * 2)
                p.font.name = ["Calibri", "Times New Roman", "Arial"][i % 3]
    prs.save(path)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    build_model(OUT / "model.xlsx")
    build_deck(OUT / "deck_clean.pptx", errors=False)
    key = build_deck(OUT / "deck_errors.pptx", errors=True)
    (OUT / "planted_errors.json").write_text(json.dumps(key, indent=2))
    build_messy_paste(OUT / "deck_messy_paste.pptx")
    print(f"wrote {OUT}/ (model.xlsx, deck_clean.pptx, deck_errors.pptx, planted_errors.json: {len(key)} errors)")


if __name__ == "__main__":
    main()
