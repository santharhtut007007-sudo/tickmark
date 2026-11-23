# tickmark

**Every number in your deck, tied to your model. Free, offline, no API key.**

tickmark reads every number in a PowerPoint deck (text boxes, tables, native
charts), finds the Excel cell it came from, and tells you what doesn't tie:
the stale period, the $m that should be $bn, the transposed digit, the total
that stopped adding up after someone changed one row.

It's the automated version of the analyst's 2 a.m. page-flip.

```
$ tickmark check deck_errors.pptx --model model.xlsx

tickmark  deck_errors.pptx  vs  model.xlsx
  numbers read: 82   text boxes 12 · tables 2 · charts 1
  not readable yet: 1 picture/embedded object(s) (slide 7) - OCR comes in v0.2
  ✓ ties 73   ✗ mismatch 9   ? unsure 0   ∅ no source 0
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
   ...
```

You get back:

| File | What it is |
|---|---|
| `<deck>.tickmark.pptx` | A copy of your deck with ✓ / ✗ / ? markers on every checked shape, wrong table cells shaded, details in the speaker notes |
| `exceptions.xlsx` | Only the problems (slide, shown, model cell, model value, diagnosis) plus a sheet of every number and its source cell |
| `links.json` | Which model cell each number tied to. Mark an entry `"confirmed": true` and it's pinned for future runs |

Exit code is `1` when anything critical is found, so it can block a send in CI.

## Use it in Claude Code (plugin)

```
/plugin marketplace add santharhtut007007-sudo/tickmark
/plugin install tickmark@tickmark
```

Then ask *"check my deck against the model"*, or run `/check-deck deck.pptx model.xlsx`.
Claude runs tickmark, explains each issue in plain English, and asks you about anything ambiguous.

## Use it in Codex (skill)

Copy the skill folder into your Codex skills directory:

```bash
git clone https://github.com/santharhtut007007-sudo/tickmark
cp -r tickmark/skills/tickmark ~/.codex/skills/
```

The skill's wrapper runs tickmark from PyPI/GitHub via `uvx` if it isn't installed.

## Use it from the command line

```bash
uvx --from git+https://github.com/santharhtut007007-sudo/tickmark tickmark check deck.pptx --model model.xlsx
```

or `pip install git+https://github.com/santharhtut007007-sudo/tickmark` and then `tickmark check ...`.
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

`deck_errors.pptx` has 9 planted errors (`planted_errors.json`); all 9 are caught,
and the clean deck ties 81/81 with zero false alarms.

## Limits (v0.1)

- **Pictures aren't read yet.** Pasted screenshots of Excel are listed as "not readable"
  so nobody assumes they were checked. OCR is next (v0.2).
- **think-cell charts and embedded Excel objects** aren't read yet either; they're counted.
- **The model needs saved values.** A workbook saved by Excel has them; a workbook
  written by a script with formulas may not (tickmark warns).
- **Matching uses labels and periods.** Unusual row labels or periods the parser doesn't
  recognise can leave numbers as "unsure"; confirm them once in `links.json`.
- Tested so far on the bundled sample and synthetic decks. A public benchmark with
  hundreds of planted errors is on the roadmap; until then, treat precision claims as unproven.

## Roadmap

- v0.2: OCR for screenshots → rebuild them as clean, linked native tables; fix messy Excel pastes
- v0.3: `tickmark refresh` (push model changes into the deck, keep formatting); MCP server
- v0.4: auto-check hook when an agent writes a .pptx; optional local-LLM check of sentences vs. numbers
- Benchmark: planted-error decks + real SEC earnings decks vs. XBRL, with recall/precision per error type

## License

MIT
