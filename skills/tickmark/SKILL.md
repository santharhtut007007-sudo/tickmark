---
name: tickmark
description: Tie out a PowerPoint deck against its Excel model - checks that every number on the slides (text, tables, native charts) matches a model cell, and flags mismatches, stale periods, scale/unit errors, sign flips, rounding, broken totals and the same metric shown differently on different slides. Use whenever the user wants to check, QC, proof, tick-and-tie or "do a final pass" on a deck, pitch book, board pack or client materials against a model or spreadsheet, asks "do the numbers in my deck match the model?", or wants to find which slide numbers went stale after the model changed. Also works on a deck alone (no model) for totals and cross-slide consistency.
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

Use the bundled wrapper (it finds an installed `tickmark`, the plugin's own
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
- **Coverage**: say how many numbers were read, and name any slides with pictures
  or embedded objects that could not be read (screenshots of Excel are not read
  in v0.1). Never imply those were checked.
- If there are no criticals, say so explicitly: "Every readable number ties to the model."

Don't list the hundreds of numbers that tie; give the count.

See `references/statuses.md` for what each status and diagnosis means.

## 4. Follow-ups

- **Confirming links**: when the user says a match is right (or picks a candidate
  for an `unsure` item), set `"confirmed": true` on that entry in `links.json`
  (change `"cell"` if they picked a different one). Confirmed links are reused
  automatically on the next run in the same output folder.
- **Fixing the deck**: tickmark v0.1 only reports. If the user asks you to fix
  numbers, edit a copy of the deck, never the original, change only the values
  (keep formatting), then re-run tickmark to prove the fixes tie.
- Re-run after any model change to find stale numbers.
