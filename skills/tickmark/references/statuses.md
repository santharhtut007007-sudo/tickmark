# What tickmark's results mean

## Status of each deck number (tie-out against the model)

| Status | Marker | Meaning |
|---|---|---|
| `ties` | ✓ | The value matches a model cell (within what the shown rounding allows) and the cell's label and period fit. |
| `mismatch` | ✗ | A model cell with the right label and period exists, but the value differs. Critical. |
| `unsure` | ? | The value exists in the model but the label/period don't clearly fit, or several different cells fit equally well. Needs a human. |
| `no_source` | ∅ | Nothing in the model looks like this number (e.g. a market statistic or a hard-coded figure). Informational. |

"Within rounding" means: `$4.2bn` ties to anything from 4.15bn to 4.25bn; `23.5%` to 23.45%-23.55%.

## Diagnoses on a mismatch

| Message | What happened |
|---|---|
| `scale/units error` | Off by a factor of 1,000 or 1,000,000 ($m vs $bn, thousands vs millions). |
| `stale period` | The number equals the same metric for a different period (e.g. last year's value left in). |
| `sign is flipped` | Right size, wrong sign; often a negative shown in brackets by mistake, or vice versa. |
| `off in the last digit - check rounding` | Differs by about one unit of the last shown digit. |
| `digits transposed` | Same digits, different order (4,676.0 vs 4,667.0). |
| `value differs from the model` | Anything else. |

## Checks that need no model

| Check | Meaning |
|---|---|
| `total` | A table row labelled "Total ..." doesn't equal the sum of the rows above it (allowing for rounding). |
| `consistency` | The same metric for the same period is shown with different values on different slides. The value most slides agree on is treated as the reference. When a model is given, this is only reported for numbers the tie-out couldn't settle. |

## Coverage

Pictures (e.g. pasted screenshots of Excel) and embedded objects are counted but
not read in v0.1. They are listed so nobody assumes they were checked.
