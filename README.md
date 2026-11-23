# tickmark

**Every number in your deck, tied to your model. Free, offline, no API key.**

tickmark reads every number in a PowerPoint deck (text boxes, tables, native
charts, and pasted screenshots of Excel), finds the Excel cell it came from,
and tells you what doesn't tie:
the stale period, the $m that should be $bn, the transposed digit, the total
that stopped adding up after someone changed one row.

It's the automated version of the analyst's 2 a.m. page-flip. And it fixes the
two things that make decks painful to maintain: **screenshots of Excel** (dead
pixels nobody can update) and **tables pasted from Excel** (broken fonts, widths
and number formats). Both become clean native tables, linked to the model.

```
$ tickmark check deck_errors.pptx --model model.xlsx

tickmark  deck_errors.pptx  vs  model.xlsx
  numbers read: 100   text boxes 12 · tables 2 · charts 1
  screenshots read with OCR: 1 (slide 7)
  ✓ ties 90   ✗ mismatch 10   ? unsure 0   ∅ no source 0
  ✗ totals that don't add up 1   ✗ same metric differs across slides 0

  Critical
   slide  2  $4.2m        scale/units error (deck is /1,000 the model)  (model: $4,213.5m @ Summary!D5)
   slide  2  23.5%        matches the FY2025 value (Summary!D10) - stale period?  (model: 24.1% @ Summary!E10)
   slide  3  4,667.0      digits transposed  (model: 4,676.0 @ Summary!E5)
   slide  3  24.4%        off in the last digit - check rounding  (model: 24.5% @ Summary!F10)
   slide  3  (446.1)      sign is flipped  (model: 446.1 @ Summary!C13)
   slide  4  4,213.5      total doesn't add up: rows above sum to 4,263.5
   slide  5  5452.2       value differs from the model  (model: 5,143.6 @ Summary!F5)
   slide  6  8.5x         value differs from the model  (model: 9.5x @ Valuation!B4)
   slide  7  960.2        value differs from the model (read from screenshot)  (model: 990.2 @ Summary!D9)
   ...
```

You get back:

| File | What it is |
|---|---|
| `<deck>.tickmark.pptx` | A copy of your deck with ✓ / ✗ / ? markers on every checked shape, wrong table cells shaded, details in the speaker notes |
| `exceptions.xlsx` | Only the problems (slide, shown, model cell, model value, diagnosis) plus a sheet of every number and its source cell |
| `links.json` | Which model cell each number tied to. Mark an entry `"confirmed": true` and it's pinned for future runs |

Exit code is `1` when anything critical is found, so it can block a send in CI.

## The model changed? Refresh the deck

```
$ tickmark refresh deck.pptx --model model_v2.xlsx
  slide  3       4,676.0 -> 4,750.0      Summary!E5     (link)  Revenue | FY2026E
  slide  3       1,126.9 -> 1,160.3      Summary!E9     (link)  EBITDA | FY2026E
  slide  5        4676.0 -> 4750.0       Summary!E5     (link)  chart 'Revenue ($ in millions)'
  slide  6       $10.7bn -> $11.0bn      Valuation!B5   (link)  Implied enterprise value of $10.7bn ...
  slide  7       4,676.0    SKIPPED: inside a screenshot - run `tickmark rebuild` first

  4 change(s) planned. Re-run with --apply to write deck.refreshed.pptx
```

It follows the links recorded by an earlier `check` (or matches by label and period
if there are none), updates text, table cells and native chart data in place, and keeps
the formatting. It always shows the plan first. It never auto-fixes a scale/units
mismatch, and it skips numbers inside screenshots.

## Screenshots and messy pastes → clean, linked tables

```
$ tickmark rebuild deck.pptx --model model.xlsx
  slide  7  corrected EBITDA FY2025A: screenshot 960.2 -> 990.2  (Summary!D9)
  slide  7  screenshot 'Picture 2' -> native table 3x6, 18 values from the model

$ tickmark restyle deck.pptx                 # 3412 -> 3,412.0 · -446.1 -> (446.1) · one font, aligned, totals ruled
$ tickmark table model.xlsx "Summary!A4:G15" --deck deck.pptx --title "Financial summary"
$ tickmark styles                            # banking · consulting · minimal, or your own JSON
```

| Command | What it does |
|---|---|
| `rebuild` | Reads screenshots of tables with OCR and replaces them with native tables. Every value comes from the model cell it ties to, so a stale or misread screenshot gets corrected. Each correction is logged, and anything without a model cell is flagged "check by hand". |
| `restyle` | Puts every pasted table into the house style: fonts, right-aligned numbers, thousands separators, one negative style, ruled totals, sensible column widths. **It never changes a value.** Decimals are padded to make a row consistent, never cut. |
| `table` | Inserts an Excel range as a clean table, formatted from each cell's Excel number format, with the model's unit line carried over and every cell linked to its source. |

All three write a new file and leave your original alone.

## Use it in Claude Code (plugin)

```
/plugin marketplace add santharhtut007007-sudo/tickmark
/plugin install tickmark@tickmark
```

Then ask *"check my deck against the model"*, or run `/check-deck deck.pptx model.xlsx`.
Claude runs tickmark, explains each issue in plain English, and asks you about anything ambiguous.

The plugin also starts the tickmark **MCP server**, so Claude can call `check_deck`,
`refresh_deck`, `rebuild_screenshots`, `restyle_tables` and `insert_excel_range` directly.

## Use it in Codex (skill + MCP)

Copy the skill folder into your Codex skills directory:

```bash
git clone https://github.com/santharhtut007007-sudo/tickmark
cp -r tickmark/skills/tickmark ~/.codex/skills/
```

The skill's wrapper runs tickmark from GitHub via `uvx` if it isn't installed. To give Codex
the MCP tools too, add this to `~/.codex/config.toml`:

```toml
[mcp_servers.tickmark]
command = "uvx"
args = ["--quiet", "--from", "tickmark[mcp,ocr] @ git+https://github.com/santharhtut007007-sudo/tickmark", "tickmark-mcp"]
```

The same command works in any MCP client (Cursor, Claude Desktop, ...).

## Use it from the command line

```bash
uvx --from git+https://github.com/santharhtut007007-sudo/tickmark tickmark check deck.pptx --model model.xlsx
```

or `pip install "tickmark[ocr] @ git+https://github.com/santharhtut007007-sudo/tickmark"` and then `tickmark check ...`.
The `[ocr]` extra adds Apple Vision OCR on macOS (free, on-device). Elsewhere, `pip install rapidocr-onnxruntime` enables screenshots.
No model handy? `tickmark check deck.pptx` still checks totals and cross-slide consistency.

## How it works

1. **Read the deck.** Every number becomes a fact: value as shown, decimals shown
   (so `$4.2bn` means 4.15-4.25bn), units, scale (from the token, the table header or
   a "$ in millions" subtitle), period (`FY2026E`, `3Q26`, `LTM`...) and the words around it.
2. **Index the model.** Every numeric cell with its row label, column header, period,
   sheet scale and number format.
3. **Match.** A number *ties* when its value fits a cell within rounding *and* the
   cell's label and period fit. When the right cell exists but the value is off,
   tickmark says why: scale, stale period, sign, rounding, transposed digits.
4. **Check without the model.** Table totals vs. the rows above them; the same metric
   and period shown differently on two slides (majority vote picks the reference).

No language model is involved: same input, same answer, every time. Nothing leaves your machine.

## Try it

```bash
git clone https://github.com/santharhtut007007-sudo/tickmark && cd tickmark
uv run python examples/build_samples.py      # fictional "Northwind Industrials" model + decks
uv run tickmark check examples/northwind/deck_errors.pptx -m examples/northwind/model.xlsx
uv run pytest
```

`deck_errors.pptx` has 10 planted errors (`planted_errors.json`), one of them inside a
pasted screenshot; all 10 are caught, and the clean deck ties fully with zero false alarms.
`deck_messy_paste.pptx` is a badly pasted table to try `restyle` on.

## Limits (v0.1)

- **Screenshots need an OCR engine** (Apple Vision on macOS via the `[ocr]` extra, or RapidOCR).
  Without one they're listed as "not readable" so nobody assumes they were checked.
  OCR mismatches below 90% confidence are "review", not "critical". The OCR has only been
  tested on clean, Excel-like screenshots so far; blurry or tiny images will read worse.
- **think-cell charts, embedded Excel objects and pictures of charts** aren't read; they're counted.
- **Rebuilt tables haven't been checked in every PowerPoint version yet.** They're plain
  native tables, but please report anything that renders oddly.
- **The model needs saved values.** A workbook saved by Excel has them; a workbook
  written by a script with formulas may not (tickmark warns).
- **Matching uses labels and periods.** Unusual row labels or periods the parser doesn't
  recognise can leave numbers as "unsure"; confirm them once in `links.json`.
- Tested so far on the bundled sample and synthetic decks. A public benchmark with
  hundreds of planted errors is on the roadmap; until then, treat precision claims as unproven.

## Roadmap

- ~~v0.2: OCR for screenshots → rebuild as clean linked tables; restyle messy pastes; insert ranges~~ ✓
- ~~v0.3: `tickmark refresh` (push model changes into the deck, keep formatting); MCP server~~ ✓
- v0.4: auto-check hook when an agent writes a .pptx; optional local-LLM check of sentences vs. numbers
- Benchmark: planted-error decks + real SEC earnings decks vs. XBRL, with recall/precision per error type

## License

MIT
