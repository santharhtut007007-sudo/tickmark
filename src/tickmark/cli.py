"""tickmark command line.

    tickmark check deck.pptx --model model.xlsx [--out tickmark-out] [--json]

Exit code 1 when any critical issue is found, so it can gate a send in CI.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .core import check
from .report import annotate_deck, summary_text, write_excel, write_links


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="tickmark", description="Tie every number in a deck back to its model.")
    ap.add_argument("--version", action="version", version=f"tickmark {__version__}")
    sub = ap.add_subparsers(dest="cmd", required=True)

    c = sub.add_parser("check", help="check a deck (optionally against an Excel model)")
    c.add_argument("deck", help="path to .pptx")
    c.add_argument("--model", "-m", help="path to .xlsx model (omit for deck-only checks)")
    c.add_argument("--out", "-o", default=None, help="output folder (default: <deck>-tickmark/)")
    c.add_argument("--links", help="link map from a previous run; confirmed links are reused")
    c.add_argument("--json", action="store_true", help="print machine-readable JSON instead of the summary")
    c.add_argument("--no-files", action="store_true", help="don't write the marked-up deck / Excel report")

    a = ap.parse_args(argv)
    if a.cmd == "check":
        deck = Path(a.deck)
        if not deck.exists():
            print(f"tickmark: deck not found: {deck}", file=sys.stderr)
            return 2
        if a.model and not Path(a.model).exists():
            print(f"tickmark: model not found: {a.model}", file=sys.stderr)
            return 2
        out = Path(a.out) if a.out else deck.with_name(deck.stem + "-tickmark")
        links = a.links or (str(out / "links.json") if (out / "links.json").exists() else None)
        res = check(str(deck), a.model, links)
        files = {}
        if not a.no_files:
            out.mkdir(parents=True, exist_ok=True)
            files = {
                "marked_deck": str(out / f"{deck.stem}.tickmark.pptx"),
                "exceptions": str(out / "exceptions.xlsx"),
                "links": str(out / "links.json"),
            }
            annotate_deck(res, files["marked_deck"])
            write_excel(res, files["exceptions"])
            if res.model is not None:
                write_links(res, files["links"])
            else:
                files.pop("links")
        if a.json:
            d = res.to_dict()
            d["files"] = files
            print(json.dumps(d, indent=2))
        else:
            print(summary_text(res))
            if files:
                print("\n  files: " + "\n         ".join(files.values()))
        return 1 if res.counts()["critical"] else 0
    return 2


if __name__ == "__main__":
    sys.exit(main())
