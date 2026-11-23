"""tickmark as an MCP server, so Claude, Codex, Cursor or any MCP client can call it directly.

    tickmark-mcp            (stdio)

Install: pip install "tickmark[mcp,ocr]". Every tool takes file paths on this
machine and returns JSON. Tools that change a deck always write a NEW file.
"""

from __future__ import annotations

from pathlib import Path

from mcp.server.mcpserver import MCPServer

from . import __version__

server = MCPServer(
    name="tickmark",
    version=__version__,
    instructions=(
        "tickmark ties every number in a PowerPoint deck to its Excel model. Start with check_deck. "
        "Report criticals first (slide, shown value, model value and cell, diagnosis), then items to review, "
        "then coverage (which screenshots were read, which pictures could not be). Tools that change a deck "
        "write a new file; refresh_deck only writes when apply=true, so show the plan to the user first."
    ),
)


def _path(p: str | None) -> str | None:
    if p is None:
        return None
    q = Path(p).expanduser().resolve()
    if not q.exists():
        raise FileNotFoundError(f"not found: {q}")
    return str(q)


def _out(p: str | None) -> str | None:
    return str(Path(p).expanduser().resolve()) if p else None


@server.tool()
def check_deck(deck_path: str, model_path: str | None = None, read_screenshots: bool = True,
               write_files: bool = True, links_path: str | None = None) -> dict:
    """Check a .pptx against an Excel model (or alone, if model_path is omitted).

    Returns counts, coverage and every finding that is not a clean tie (critical first),
    plus paths of the marked-up deck, exceptions.xlsx and links.json when write_files is true.
    """
    from .report import check_and_write

    res, files = check_and_write(_path(deck_path), _path(model_path), None, _path(links_path) if links_path else None,
                                 ocr=read_screenshots, write_files=write_files)
    d = res.to_dict()
    order = {"critical": 0, "review": 1, "info": 2}
    d["findings"] = sorted((f for f in d["findings"] if f["severity"] != "ok"), key=lambda f: (order[f["severity"]], f["slide"]))
    d["files"] = files
    return d


@server.tool()
def refresh_deck(deck_path: str, model_path: str, apply: bool = False, links_path: str | None = None,
                 out_path: str | None = None) -> dict:
    """Push model changes into the deck, keeping formatting.

    With apply=false (default) returns the plan only. Show it to the user and get a yes before
    calling again with apply=true, which writes <deck>.refreshed.pptx (or out_path).
    """
    from .core import check
    from .refresh import apply_refresh, plan_refresh
    from .report import write_links

    deck = Path(_path(deck_path))
    links = links_path or str(deck.with_name(deck.stem + "-tickmark") / "links.json")
    plan = plan_refresh(str(deck), _path(model_path), links if Path(links).exists() else None)
    d = plan.to_dict()
    d["applied"] = False
    if apply and plan.changes:
        out = Path(_out(out_path) or deck.with_name(f"{deck.stem}.refreshed.pptx"))
        d["written"] = apply_refresh(str(deck), plan, str(out))
        write_links(check(str(out), _path(model_path)), out.with_suffix(".links.json"))
        d.update(applied=True, output=str(out))
    return d


@server.tool()
def rebuild_screenshots(deck_path: str, model_path: str, out_path: str | None = None, style: str | None = None,
                        slides: list[int] | None = None) -> dict:
    """Replace screenshots of Excel tables with native tables whose values come from the linked model cells.
    Every correction and every value that must be checked by hand is in the returned change log."""
    from .actions import merge_links, rebuild_pictures
    from .tables import Style

    deck = Path(_path(deck_path))
    out = _out(out_path) or str(deck.with_name(f"{deck.stem}.rebuilt.pptx"))
    log = rebuild_pictures(str(deck), _path(model_path), out, Style.load(style), set(slides) if slides else None)
    if log.links:
        merge_links(Path(out).with_suffix(".links.json"), log.links)
    return log.to_dict()


@server.tool()
def restyle_tables(deck_path: str, out_path: str | None = None, style: str | None = None,
                   slides: list[int] | None = None) -> dict:
    """Apply the house style to every native table (fonts, alignment, number format, totals). Never changes a value.
    style: 'banking' (default), 'consulting', 'minimal', or a path to a style .json."""
    from .actions import restyle_tables as _restyle
    from .tables import Style

    deck = Path(_path(deck_path))
    out = _out(out_path) or str(deck.with_name(f"{deck.stem}.restyled.pptx"))
    return _restyle(str(deck), out, Style.load(style), set(slides) if slides else None).to_dict()


@server.tool()
def insert_excel_range(model_path: str, cell_range: str, deck_path: str, out_path: str | None = None,
                       slide: int | None = None, title: str | None = None, style: str | None = None) -> dict:
    """Insert an Excel range (e.g. "Summary!A4:G15") into the deck as a clean table linked to its cells.
    Goes on a new slide at the end unless `slide` (1-based) is given."""
    from .actions import insert_range, merge_links
    from .tables import Style

    deck = Path(_path(deck_path))
    out = _out(out_path) or str(deck.with_name(f"{deck.stem}.table.pptx"))
    log = insert_range(_path(model_path), cell_range, str(deck), out, Style.load(style), slide, title)
    merge_links(Path(out).with_suffix(".links.json"), log.links)
    return log.to_dict()


def main() -> None:
    server.run("stdio")


if __name__ == "__main__":
    main()
