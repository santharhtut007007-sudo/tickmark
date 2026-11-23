"""End to end on the Northwind sample: clean deck ties fully, every planted error is caught."""

import importlib.util
import json
from pathlib import Path

import pytest

from tickmark import check
from tickmark.cli import main
from tickmark.ocr import backend
from tickmark.report import annotate_deck, write_excel

HAS_OCR = backend() is not None

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture(scope="session")
def samples(tmp_path_factory):
    spec = importlib.util.spec_from_file_location("build_samples", ROOT / "examples" / "build_samples.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    out = tmp_path_factory.mktemp("northwind")
    mod.build_model(out / "model.xlsx")
    mod.build_deck(out / "deck_clean.pptx", errors=False)
    key = mod.build_deck(out / "deck_errors.pptx", errors=True)
    mod.build_messy_paste(out / "deck_messy_paste.pptx")
    return out, key


def test_clean_deck_ties_completely(samples):
    out, _ = samples
    res = check(str(out / "deck_clean.pptx"), str(out / "model.xlsx"))
    c = res.counts()
    assert c["critical"] == 0
    assert c["unsure"] == 0
    assert c["ties"] == len(res.deck.facts) > 50
    assert res.deck.coverage.tables == 2 and res.deck.coverage.charts == 1
    cov = res.deck.coverage
    # the pasted screenshot is either read with OCR or reported as unreadable - never silently ignored
    assert len(cov.pictures) + len(cov.pictures_ocr) == 1
    assert len(cov.pictures_ocr) == (1 if HAS_OCR else 0)


def test_every_planted_error_is_caught(samples):
    out, key = samples
    res = check(str(out / "deck_errors.pptx"), str(out / "model.xlsx"))
    crit = [f for f in res.findings if f.severity == "critical"]

    def norm(s):
        return s.replace(",", "")

    for err in key:
        if err["type"] == "screenshot" and not HAS_OCR:
            continue
        hit = [f for f in crit if f.fact.slide == err["slide"] and norm(err["shown"]) in norm(f.fact.num.raw)
               or (f.fact.slide == err["slide"] and err["type"] == "broken_total" and f.check == "total")]
        assert hit, f"missed planted error: {err}"


def test_diagnoses(samples):
    out, _ = samples
    res = check(str(out / "deck_errors.pptx"), str(out / "model.xlsx"))
    by_raw = {f.fact.num.raw: f for f in res.findings if f.check == "tie-out" and f.status == "mismatch"}
    assert "scale" in by_raw["$4.2m"].message
    assert "stale" in by_raw["23.5%"].message
    assert "transposed" in by_raw["4,667.0"].message
    assert "sign" in by_raw["(446.1)"].message
    assert "rounding" in by_raw["24.4%"].message
    assert by_raw["8.5x"].cell.ref == "Valuation!B4"


def test_no_false_alarms_beyond_planted(samples):
    out, key = samples
    res = check(str(out / "deck_errors.pptx"), str(out / "model.xlsx"))
    planted_slides = {e["slide"] for e in key}
    crit = [f for f in res.findings if f.severity == "critical"]
    assert all(f.fact.slide in planted_slides for f in crit)
    assert len(crit) <= len(key) + 2   # one error may surface in two checks (e.g. cell + its total)


def test_deck_only_mode_catches_totals_and_cross_slide(samples):
    out, _ = samples
    res = check(str(out / "deck_errors.pptx"))
    checks = {f.check for f in res.findings}
    assert {"total", "consistency"} <= checks
    clean = check(str(out / "deck_clean.pptx"))
    assert clean.counts()["critical"] == 0


def test_confirmed_links_are_pinned_and_auto_links_are_not(samples, tmp_path):
    out, _ = samples
    res = check(str(out / "deck_clean.pptx"), str(out / "model.xlsx"), ocr=False)
    links = res.links()
    k = next(k for k, v in links.items() if v["shown"] == "$4.2bn")
    # A bogus *unconfirmed* link must be ignored ...
    bogus = {k: {"cell": "Summary!E5", "confirmed": False}}
    p = tmp_path / "links.json"
    p.write_text(json.dumps(bogus))
    assert check(str(out / "deck_clean.pptx"), str(out / "model.xlsx"), str(p)).counts()["critical"] == 0
    # ... while a confirmed one is honoured (and here, wrong, so it flags).
    bogus[k]["confirmed"] = True
    p.write_text(json.dumps(bogus))
    res2 = check(str(out / "deck_clean.pptx"), str(out / "model.xlsx"), str(p))
    f = next(f for f in res2.findings if f.fact.key == k)
    assert f.status == "mismatch" and "confirmed" in f.message


def test_outputs_and_cli_exit_codes(samples, tmp_path, capsys):
    out, _ = samples
    res = check(str(out / "deck_errors.pptx"), str(out / "model.xlsx"))
    annotate_deck(res, tmp_path / "marked.pptx")
    write_excel(res, tmp_path / "exceptions.xlsx")
    assert (tmp_path / "marked.pptx").stat().st_size > 0
    assert main(["check", str(out / "deck_clean.pptx"), "-m", str(out / "model.xlsx"), "-o", str(tmp_path / "a")]) == 0
    capsys.readouterr()
    assert main(["check", str(out / "deck_errors.pptx"), "-m", str(out / "model.xlsx"), "-o", str(tmp_path / "b"), "--json"]) == 1
    d = json.loads(capsys.readouterr().out)
    assert d["counts"]["critical"] >= 9
    assert set(d["files"]) == {"marked_deck", "exceptions", "links"}
