"""v0.3: refresh (model -> deck) and the MCP server tools."""

import asyncio
import importlib.util
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook
from pptx import Presentation

from tickmark import check
from tickmark.refresh import apply_refresh, plan_refresh
from tickmark.report import check_and_write

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture()
def updated(tmp_path):
    spec = importlib.util.spec_from_file_location("build_samples", ROOT / "examples" / "build_samples.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    mod.build_model(tmp_path / "model.xlsx")
    mod.build_deck(tmp_path / "deck.pptx", errors=False)
    # a check against the original model records which cell each number follows
    _, files = check_and_write(tmp_path / "deck.pptx", str(tmp_path / "model.xlsx"), ocr=False)
    wb = load_workbook(tmp_path / "model.xlsx")
    wb["Summary"]["E5"].value = 4750.0      # FY2026E revenue
    wb["Summary"]["E9"].value = 1160.3      # FY2026E EBITDA
    wb["Summary"]["D10"].value = 0.236      # FY2025A EBITDA margin
    wb.save(tmp_path / "model_v2.xlsx")
    return tmp_path, files["links"]


def test_refresh_plan_and_apply(updated):
    d, links = updated
    plan = plan_refresh(str(d / "deck.pptx"), str(d / "model_v2.xlsx"), links)
    olds = sorted((c.fact.slide, c.old, c.new) for c in plan.changes)
    assert (3, "4,676.0", "4,750.0") in olds and (5, "4676.0", "4750.0") in olds
    assert (3, "1,126.9", "1,160.3") in olds and (3, "23.5%", "23.6%") in olds
    assert all(c.via == "link" for c in plan.changes)
    out = d / "deck.refreshed.pptx"
    assert apply_refresh(str(d / "deck.pptx"), plan, str(out)) == len(plan.changes)
    res = check(str(out), str(d / "model_v2.xlsx"), ocr=False)
    tie_crit = [f for f in res.findings if f.severity == "critical" and f.check == "tie-out"]
    assert tie_crit == []
    # the segment table's total now (correctly) disagrees with its unchanged segments
    assert any(f.check == "total" and f.fact.slide == 4 for f in res.findings)


def test_refresh_keeps_run_formatting(updated):
    d, links = updated
    plan = plan_refresh(str(d / "deck.pptx"), str(d / "model_v2.xlsx"), links)
    out = d / "r.pptx"
    apply_refresh(str(d / "deck.pptx"), plan, str(out))
    before = Presentation(d / "deck.pptx").slides[2].shapes[-1].table.cell(1, 4).text_frame.paragraphs[0].runs[0].font.size
    cell = Presentation(out).slides[2].shapes[-1].table.cell(1, 4)
    assert cell.text == "4,750.0"
    assert cell.text_frame.paragraphs[0].runs[0].font.size == before


def test_refresh_without_links_uses_label_match_and_skips_scale(tmp_path):
    spec = importlib.util.spec_from_file_location("build_samples", ROOT / "examples" / "build_samples.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    mod.build_model(tmp_path / "model.xlsx")
    mod.build_deck(tmp_path / "deck.pptx", errors=True)
    plan = plan_refresh(str(tmp_path / "deck.pptx"), str(tmp_path / "model.xlsx"))
    assert any(c.old == "4,667.0" and c.new == "4,676.0" and c.via == "label match" for c in plan.changes)
    assert any(s["shown"] == "$4.2m" and "scale" in s["reason"] for s in plan.skipped)


def test_nothing_to_refresh_when_model_unchanged(updated):
    d, links = updated
    assert plan_refresh(str(d / "deck.pptx"), str(d / "model.xlsx"), links).changes == []


mcp = pytest.importorskip("mcp")


def test_mcp_tools(updated, tmp_path):
    from tickmark import mcp_server as m

    d, links = updated
    tools = asyncio.run(m.server.list_tools())
    assert {t.name for t in tools} == {"check_deck", "refresh_deck", "rebuild_screenshots", "restyle_tables", "insert_excel_range"}
    r = m.check_deck(str(d / "deck.pptx"), str(d / "model_v2.xlsx"), read_screenshots=False, write_files=False)
    # 4,676.0 still ties to Segments "Total revenue", which this edit left unchanged
    assert r["counts"]["mismatch"] >= 2 and r["findings"][0]["severity"] == "critical"
    plan = m.refresh_deck(str(d / "deck.pptx"), str(d / "model_v2.xlsx"), links_path=links)
    assert plan["applied"] is False and plan["changes"]
    done = m.refresh_deck(str(d / "deck.pptx"), str(d / "model_v2.xlsx"), apply=True, links_path=links,
                          out_path=str(tmp_path / "x.pptx"))
    assert done["applied"] and Path(done["output"]).exists()
    with pytest.raises(FileNotFoundError):
        m.check_deck(str(d / "missing.pptx"))
