"""tickmark command line.

    tickmark check   deck.pptx [--model model.xlsx]        tie every number to the model
    tickmark rebuild deck.pptx --model model.xlsx          screenshots of tables -> linked native tables
    tickmark restyle deck.pptx                             messy pasted tables -> house style
    tickmark table   model.xlsx "Sheet!A4:G15" --deck deck.pptx   Excel range -> clean linked table
    tickmark refresh deck.pptx --model model.xlsx [--apply]   push model changes into the deck
    tickmark styles                                        list / show house styles

`check` exits 1 when anything critical is found, so it can gate a send in CI.
Commands that change a deck always write a new file.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .core import check
from .report import check_and_write, summary_text


def _slides(s: str | None) -> set[int] | None:
    return {int(x) for x in s.split(",")} if s else None


def _print_log(log, as_json: bool) -> None:
    if as_json:
        print(json.dumps(log.to_dict(), indent=2))
        return
    print(f"tickmark wrote {log.out_path}")
    for it in log.items:
        a = it["action"]
        if a == "corrected":
            print(f"  slide {it['slide']:>2}  corrected {it['row']} {it['column']}: screenshot {it['screenshot']} -> {it['now']}  ({it['model_cell']}; {it['reason']})")
        elif a == "kept_ocr_text":
            print(f"  slide {it['slide']:>2}  CHECK BY HAND {it['row']} {it['column']}: {it['value']} (no model cell)")
        elif a == "replaced_screenshot":
            print(f"  slide {it['slide']:>2}  screenshot '{it['shape']}' -> native table {it['rows']}x{it['columns']}, {it['from_model']} values from the model")
        elif a == "restyled_table":
            print(f"  slide {it['slide']:>2}  restyled '{it['shape']}' ({it['cells_reformatted']} cells reformatted)")
        elif a == "inserted_range":
            print(f"  slide {it['slide']:>2}  inserted {it['range']} as a {it['rows']}x{it['columns']} table (cells linked)")


def _out(deck: Path, given: str | None, tag: str) -> Path:
    return Path(given) if given else deck.with_name(f"{deck.stem}.{tag}.pptx")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="tickmark", description="Tie every number in a deck back to its model.")
    ap.add_argument("--version", action="version", version=f"tickmark {__version__}")
    sub = ap.add_subparsers(dest="cmd", required=True)

    c = sub.add_parser("check", help="check a deck (optionally against an Excel model)")
    c.add_argument("deck")
    c.add_argument("--model", "-m", help=".xlsx model (omit for deck-only checks)")
    c.add_argument("--out", "-o", help="output folder (default: <deck>-tickmark/)")
    c.add_argument("--links", help="link map from a previous run; confirmed links are reused")
    c.add_argument("--json", action="store_true", help="machine-readable output")
    c.add_argument("--no-files", action="store_true", help="don't write the marked-up deck / Excel report")
    c.add_argument("--no-ocr", action="store_true", help="don't read screenshots")

    r = sub.add_parser("rebuild", help="replace screenshots of tables with native tables linked to the model")
    r.add_argument("deck")
    r.add_argument("--model", "-m", help=".xlsx model (strongly recommended: values come from it)")
    r.add_argument("--out", "-o", help="output .pptx (default: <deck>.rebuilt.pptx)")
    r.add_argument("--style", "-s", help="house style preset or .json file")
    r.add_argument("--slides", help="only these slides, e.g. 3,7")
    r.add_argument("--json", action="store_true")

    s = sub.add_parser("restyle", help="apply the house style to every native table")
    s.add_argument("deck")
    s.add_argument("--out", "-o", help="output .pptx (default: <deck>.restyled.pptx)")
    s.add_argument("--style", "-s")
    s.add_argument("--slides")
    s.add_argument("--json", action="store_true")

    t = sub.add_parser("table", help="insert an Excel range into the deck as a clean, linked table")
    t.add_argument("model")
    t.add_argument("range", help='e.g. "Summary!A4:G15"')
    t.add_argument("--deck", "-d", required=True)
    t.add_argument("--out", "-o", help="output .pptx (default: <deck>.table.pptx)")
    t.add_argument("--slide", type=int, help="add to this slide (default: a new slide at the end)")
    t.add_argument("--title", help="title for the new slide")
    t.add_argument("--style", "-s")
    t.add_argument("--json", action="store_true")

    rf = sub.add_parser("refresh", help="push model changes into the deck (shows the plan; --apply writes)")
    rf.add_argument("deck")
    rf.add_argument("--model", "-m", required=True)
    rf.add_argument("--links", help="links.json from an earlier check (default: <deck>-tickmark/links.json)")
    rf.add_argument("--out", "-o", help="output .pptx (default: <deck>.refreshed.pptx)")
    rf.add_argument("--apply", action="store_true", help="write the refreshed deck (default: just show the plan)")
    rf.add_argument("--json", action="store_true")

    st = sub.add_parser("styles", help="list house style presets, or print one as JSON to customise")
    st.add_argument("name", nargs="?")

    a = ap.parse_args(argv)

    def need(p: str | None, what: str) -> bool:
        if p and not Path(p).exists():
            print(f"tickmark: {what} not found: {p}", file=sys.stderr)
            return False
        return True

    if a.cmd == "styles":
        from .tables import PRESETS, Style
        if a.name:
            print(Style.load(a.name).to_json())
        else:
            for k, v in PRESETS.items():
                print(f"{k:<11} font {v.font} {v.size}pt, header #{v.header_fill}, negatives {v.negatives}")
            print("\ncustomise: tickmark styles banking > mystyle.json, edit, then --style mystyle.json")
        return 0

    if a.cmd == "check":
        deck = Path(a.deck)
        if not need(a.deck, "deck") or not need(a.model, "model"):
            return 2
        res, files = check_and_write(deck, a.model, a.out, a.links, ocr=not a.no_ocr, write_files=not a.no_files)
        if a.json:
            d = res.to_dict()
            d["files"] = files
            print(json.dumps(d, indent=2))
        else:
            print(summary_text(res))
            if files:
                print("\n  files: " + "\n         ".join(files.values()))
        return 1 if res.counts()["critical"] else 0

    if a.cmd == "refresh":
        if not need(a.deck, "deck") or not need(a.model, "model"):
            return 2
        from .refresh import apply_refresh, plan_refresh
        from .report import write_links as _wl
        deck = Path(a.deck)
        links = a.links or str(deck.with_name(deck.stem + "-tickmark") / "links.json")
        plan = plan_refresh(str(deck), a.model, links if Path(links).exists() else None)
        out = _out(deck, a.out, "refreshed")
        written = 0
        if a.apply and plan.changes:
            written = apply_refresh(str(deck), plan, str(out))
            res2 = check(str(out), a.model)
            _wl(res2, out.with_suffix(".links.json"))
        if a.json:
            d = plan.to_dict()
            d.update(applied=bool(a.apply), written=written, output=str(out) if a.apply and plan.changes else None)
            print(json.dumps(d, indent=2))
            return 0
        if not plan.changes and not plan.skipped:
            print("tickmark refresh: deck already matches the model - nothing to change")
            return 0
        print(f"tickmark refresh  {deck.name}  <-  {Path(a.model).name}" + ("" if Path(links).exists() else "   (no links.json: matching by label/period)"))
        for c in plan.changes:
            print(f"  slide {c.fact.slide:>2}  {c.old:>12} -> {c.new:<12} {c.cell.ref:<14} ({c.via})  {c.fact.context[:60]}")
        for sk in plan.skipped:
            print(f"  slide {sk['slide']:>2}  {sk['shown']:>12}    SKIPPED: {sk['reason']}")
        if a.apply:
            print(f"\n  wrote {out} ({written}/{len(plan.changes)} changes applied)")
            if written < len(plan.changes):
                print("  some changes could not be placed (text split oddly) - check the listed slides")
        else:
            print(f"\n  {len(plan.changes)} change(s) planned. Re-run with --apply to write {out.name}")
        return 0

    from .actions import insert_range, merge_links, rebuild_pictures, restyle_tables
    from .tables import Style
    try:
        style = Style.load(a.style)
    except ValueError as e:
        print(f"tickmark: {e}", file=sys.stderr)
        return 2

    if a.cmd == "rebuild":
        if not need(a.deck, "deck") or not need(a.model, "model"):
            return 2
        from .ocr import backend
        if backend() is None:
            print('tickmark: rebuild needs an OCR engine: pip install "tickmark[ocr]"', file=sys.stderr)
            return 2
        deck = Path(a.deck)
        log = rebuild_pictures(str(deck), a.model, str(_out(deck, a.out, "rebuilt")), style, _slides(a.slides))
        if log.links:
            merge_links(Path(log.out_path).with_suffix(".links.json"), log.links)
        _print_log(log, a.json)
        return 0

    if a.cmd == "restyle":
        if not need(a.deck, "deck"):
            return 2
        deck = Path(a.deck)
        _print_log(restyle_tables(str(deck), str(_out(deck, a.out, "restyled")), style, _slides(a.slides)), a.json)
        return 0

    if a.cmd == "table":
        if not need(a.model, "model") or not need(a.deck, "deck"):
            return 2
        deck = Path(a.deck)
        try:
            log = insert_range(a.model, a.range, str(deck), str(_out(deck, a.out, "table")), style, a.slide, a.title)
        except ValueError as e:
            print(f"tickmark: {e}", file=sys.stderr)
            return 2
        merge_links(Path(log.out_path).with_suffix(".links.json"), log.links)
        _print_log(log, a.json)
        return 0
    return 2


if __name__ == "__main__":
    sys.exit(main())
