---
name: tickmark
description: Tie out a PowerPoint deck against its Excel model, and turn screenshots / messy pasted tables into clean native tables linked to the model. Checks that every number on the slides (text, tables, native charts) matches a model cell, and flags mismatches, stale periods, scale/unit errors, sign flips, rounding, broken totals and the same metric shown differently on different slides. Use whenever the user wants to check, QC, proof, tick-and-tie or "do a final pass" on a deck, pitch book, board pack or client materials against a model or spreadsheet, asks "do the numbers in my deck match the model?", or wants to find which slide numbers went stale after the model changed. Also use it when the user wants a screenshot of an Excel table turned into a real table, a pasted table cleaned up / restyled to house style, or an Excel range put into a deck. Works on a deck alone (no model) for totals and cross-slide consistency.
---

# tickmark: deck-to-model tie-out

tickmark is a deterministic checker. It reads every number in the deck, finds
the model cell it came from, and reports what doesn't tie. Code does all the
comparing; your job is to run it, read the result, and explain it clearly.

## 1. Find the files

- The deck: a `.pptx` (ask if there are several).
- The model: a `.xlsx` with saved values. If the user has no model, run deck-only.
- If the model was produced by a script rather than saved in Excel, formula cells
  may have no stored values; tickmark warns about this. Tell the user to open and
  save it in Excel (or LibreOffice) and re-run.

## 2. Run it

If the `tickmark` MCP tools are available (`check_deck`, `refresh_deck`,
`rebuild_screenshots`, `restyle_tables`, `insert_excel_range`), call them
directly with absolute paths; they return the same JSON. Otherwise use the bundled wrapper (it finds an installed `tickmark`, the plugin's own
copy, or runs it from GitHub with `uvx`):

```bash
bash <this-skill-dir>/scripts/tickmark.sh check "<deck.pptx>" --model "<model.xlsx>" --json
```

Deck-only: drop `--model`. Exit code 1 means critical issues were found; that is
a normal result, not a failure.

Outputs go to `<deck>-tickmark/` next to the deck:
- `<deck>.tickmark.pptx` - a copy with ✓ / ✗ / ? markers on each checked shape,
  wrong table cells shaded red, and details in the speaker notes
- `exceptions.xlsx` - only the problems, plus a sheet of every number and its cell
- `links.json` - which model cell each deck number tied to

## 3. Report back

Lead with criticals. For each one give: slide, the number as shown, what it
should be, the model cell, and the diagnosis in plain words, e.g.

> **Slide 3**: FY2026E revenue shows **4,667.0**, model has **4,676.0** (Summary!E5): digits transposed.

Then, briefly:
- **Totals / cross-slide** flags (these need no model).
- **To review** (`unsure`): the value exists but the label or period is ambiguous.
  Show the candidate cells and ask the user which is right.
- **Coverage**: say how many numbers were read and which screenshots were read
  with OCR. Name any pictures or embedded objects that could not be read. Never
  imply those were checked. Screenshot numbers are marked `[screenshot]`; a
  low-confidence OCR mismatch is "review", not "critical" - say it may be a misread.
- If there are no criticals, say so explicitly: "Every readable number ties to the model."

Don't list the hundreds of numbers that tie; give the count.

See `references/statuses.md` for what each status and diagnosis means.

## 4. Follow-ups

- **Confirming links**: when the user says a match is right (or picks a candidate
  for an `unsure` item), set `"confirmed": true` on that entry in `links.json`
  (change `"cell"` if they picked a different one). Confirmed links are reused
  automatically on the next run in the same output folder.
- **Fixing numbers**: edit a copy of the deck, never the original, change only the
  values (keep formatting), then re-run `check` to prove the fixes tie.
- **The model changed**: use refresh (below) rather than editing numbers by hand.

## 4b. Refreshing the deck after the model changes

```bash
bash <this-skill-dir>/scripts/tickmark.sh refresh deck.pptx --model model.xlsx          # plan only
bash <this-skill-dir>/scripts/tickmark.sh refresh deck.pptx --model model.xlsx --apply  # write <deck>.refreshed.pptx
```

- It follows `links.json` from an earlier `check` (run `check` against the OLD model
  first if there isn't one); without it, it matches by label and period.
- Always show the plan (old -> new, model cell, and anything SKIPPED) and get a
  yes before `--apply`. Scale/unit mismatches and screenshot numbers are skipped
  on purpose; say why.
- Text runs, table cells and native chart data are updated in place; formatting stays.
- Afterwards, run `check` on the refreshed deck and report the result. A total
  that no longer adds up usually means the model itself is inconsistent; say so.

## 5. Turning pictures and pastes into clean tables

All of these write a NEW .pptx and print a change log. Show the user the log,
especially every `corrected` and `CHECK BY HAND` line.

| User wants | Command |
|---|---|
| Screenshot of an Excel table -> real table linked to the model | `tickmark.sh rebuild deck.pptx --model model.xlsx [--slides 7]` |
| Messy pasted tables -> consistent house style (fonts, alignment, 1,234.5, (negatives), totals) | `tickmark.sh restyle deck.pptx [--slides 3]` |
| An Excel range into the deck as a clean table | `tickmark.sh table model.xlsx "Summary!A4:G15" --deck deck.pptx [--slide 5 \| --title "..."]` |
| See / customise the house style | `tickmark.sh styles` · `tickmark.sh styles banking > mystyle.json`, edit, then `--style mystyle.json` |

Notes:
- `rebuild` needs an OCR engine (`pip install "tickmark[ocr]"` on macOS). Values
  come from the model cells they tie to, so a stale or misread screenshot gets
  corrected - each correction is listed. Values with no model cell keep the OCR
  text and are flagged "check by hand".
- `restyle` never changes a value: decimals are padded to make a row consistent,
  never cut.
- `table` cells are linked (confirmed) to their source cells in `<out>.links.json`.
- After any of these, run `check` on the new file to confirm everything ties.
