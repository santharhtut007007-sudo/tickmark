"""v0.2: house-style tables, restyle, insert range, screenshot rebuild."""

import importlib.util
from pathlib import Path

import pytest
from pptx import Presentation

from tickmark import check
from tickmark.actions import insert_range, rebuild_pictures, restyle_tables
from tickmark.ocr import Box, backend, build_grid
from tickmark.tables import Style, excel_format_info, fmt_number, restyle_text

ROOT = Path(__file__).resolve().parents[1]
HAS_OCR = backend() is not None


@pytest.fixture(scope="module")
def samples(tmp_path_factory):
    spec = importlib.util.spec_from_file_location("build_samples", ROOT / "examples" / "build_samples.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    out = tmp_path_factory.mktemp("nw2")
    mod.build_model(out / "model.xlsx")
    mod.build_deck(out / "deck_clean.pptx", errors=False)
    mod.build_deck(out / "deck_errors.pptx", errors=True)
    mod.build_messy_paste(out / "messy.pptx")
    return out


def _table_text(path, slide=0):
    t = [s for s in Presentation(path).slides[slide].shapes if getattr(s, "has_table", False) and s.has_table][-1].table
    return [[c.text for c in r.cells] for r in t.rows]


@pytest.mark.parametrize("v,d,kind,neg,want", [
    (-446.1, 1, "number", "parens", "(446.1)"), (-446.1, 1, "number", "minus", "-446.1"),
    (4213.5, 1, "number", "parens", "4,213.5"), (0.235, 1, "percent", "parens", "23.5%"),
    (9.5, 1, "multiple", "parens", "9.5x"), (-0.0001, 1, "number", "parens", "0.0"),
])
def test_fmt_number(v, d, kind, neg, want):
    assert fmt_number(v, d, kind, neg) == want


def test_restyle_text_pads_but_never_cuts_decimals():
    assert restyle_text("3412", 1, "parens") == "3,412.0"
    assert restyle_text("-446.1", 1, "parens") == "(446.1)"
    assert restyle_text("1x", 1, "parens") == "1.0x"
    assert restyle_text("4.25", 1, "parens") == "4.25"        # would lose a digit: untouched
    assert restyle_text("n.a.", 1, "parens") == "n.a."


def test_excel_format_info():
    assert excel_format_info("#,##0.0") == ("number", 1, True)
    assert excel_format_info("0.0%") == ("percent", 1, False)
    assert excel_format_info('0.0"x"') == ("multiple", 1, False)


def test_style_presets_and_custom(tmp_path):
    assert Style.load(None).name == "banking"
    assert Style.load("consulting").font == "Calibri"
    p = tmp_path / "s.json"
    p.write_text('{"base": "banking", "font": "Georgia", "negatives": "minus"}')
    s = Style.load(str(p))
    assert (s.font, s.negatives, s.header_fill) == ("Georgia", "minus", "1F3864")
    with pytest.raises(ValueError):
        Style.load("nope")


def test_restyle_keeps_every_value(samples, tmp_path):
    before = check(str(samples / "messy.pptx"), str(samples / "model.xlsx"), ocr=False)
    out = tmp_path / "fixed.pptx"
    log = restyle_tables(str(samples / "messy.pptx"), str(out), Style.load("banking"))
    after = check(str(out), str(samples / "model.xlsx"), ocr=False)
    assert before.counts()["ties"] == after.counts()["ties"] == len(after.deck.facts)
    assert log.items[0]["cells_reformatted"] >= 5
    rows = _table_text(out)
    assert rows[1][1] == "3,412.0" and rows[3][4] == "586.0" and rows[4][5] == "1.0x"
    run = Presentation(out).slides[0].shapes[-1].table.cell(1, 1).text_frame.paragraphs[0].runs[0]
    assert run.font.name == "Arial"


def test_insert_range_is_linked_and_ties(samples, tmp_path):
    out = tmp_path / "with_table.pptx"
    log = insert_range(str(samples / "model.xlsx"), "Summary!A4:G15", str(samples / "deck_clean.pptx"),
                       str(out), Style.load("banking"), title="From the model")
    assert log.links and all(v["confirmed"] for v in log.links.values())
    rows = _table_text(out, slide=len(Presentation(out).slides) - 1)
    assert "millions" in rows[0][0]                      # unit line carried over
    assert rows[1][:2] == ["Revenue", "3,412.0"] and rows[2][2] == "10.3%"
    res = check(str(out), str(samples / "model.xlsx"), ocr=False)
    assert res.counts()["critical"] == 0
    with pytest.raises(ValueError):
        insert_range(str(samples / "model.xlsx"), "Nope!A1:B2", str(samples / "deck_clean.pptx"), str(out), Style())


def test_build_grid_from_boxes():
    # header row + two data rows; one OCR box holds two numbers
    boxes = [
        Box("FY2024A", 0.9, 0.40, 0.05, 0.55, 0.15), Box("FY2025A", 0.9, 0.70, 0.05, 0.85, 0.15),
        Box("Revenue", 1.0, 0.02, 0.30, 0.15, 0.40), Box("3,762.5", 1.0, 0.45, 0.30, 0.55, 0.40),
        Box("4,213.5", 1.0, 0.75, 0.30, 0.85, 0.40),
        Box("EBITDA 857.9", 1.0, 0.02, 0.60, 0.55, 0.70), Box("990.2", 1.0, 0.78, 0.60, 0.85, 0.70),
    ]
    g = build_grid(boxes)
    assert g.n_cols == 2 and set(g.header.values()) == {"FY2024A", "FY2025A"}
    assert [r.label for r in g.rows] == ["Revenue", "EBITDA"]
    assert g.rows[1].cells[0].text == "857.9" and g.rows[1].cells[1].text == "990.2"


@pytest.mark.skipif(not HAS_OCR, reason="no OCR engine installed")
def test_screenshot_is_read_and_its_error_caught(samples):
    res = check(str(samples / "deck_errors.pptx"), str(samples / "model.xlsx"))
    pic = [f for f in res.findings if f.fact.where == "picture"]
    assert len(pic) == 18
    bad = [f for f in pic if f.status == "mismatch"]
    assert len(bad) == 1 and bad[0].cell.ref == "Summary!D9" and bad[0].severity == "critical"


@pytest.mark.skipif(not HAS_OCR, reason="no OCR engine installed")
def test_rebuild_replaces_screenshot_with_corrected_linked_table(samples, tmp_path):
    out = tmp_path / "rebuilt.pptx"
    log = rebuild_pictures(str(samples / "deck_errors.pptx"), str(samples / "model.xlsx"), str(out), Style())
    acts = [i["action"] for i in log.items]
    assert "replaced_screenshot" in acts and acts.count("corrected") == 1
    slide7 = Presentation(out).slides[6]
    assert not any(s.shape_type == 13 for s in slide7.shapes)          # picture gone
    rows = _table_text(out, slide=6)
    assert rows[0][1:3] == ["FY2023A", "FY2024A"] and rows[2][3] == "990.2"
    after = check(str(out), str(samples / "model.xlsx"))
    assert not [f for f in after.findings if f.fact.slide == 7 and f.severity == "critical"]
