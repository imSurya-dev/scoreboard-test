# Scoreboard → JSON

Converts the clinic scoreboard spreadsheet (`Scoreboard Test.xlsx`) into a JSON file that's directly queryable by another developer, a dashboard, or an LLM.

## How to run

```bash
pip install -r requirements.txt
python convert.py
```

Reads `support_data/Scoreboard Test.xlsx`, writes `output.json` to the project root.
Python 3.9+.

## JSON shape

Three top-level keys: `source` (small context block), `metric_metadata` (per-metric schema, written once, keyed by snake_case slug), and `weeks` (the actual data, one entry per week, with metric values keyed by the same slug).

```json
{
  "source": {
    "file": "Scoreboard Test.xlsx",
    "sheet": "SCOREBOARD",
    "currency": "CAD",
    "weeks_count": 3,
    "metrics_count": 124
  },
  "metric_metadata": {
    "total_revenue_all_services": {
      "label": "Total Revenue - All Services",
      "focus": "Financial",
      "source": "EMR",
      "role": "J",
      "unit": "currency",
      "target": { "value": null, "note": null },
      "section": null
    },
    "booked_prescribed_pct_total": {
      "label": "Booked:Prescribed % (Total)",
      "focus": "Tx Plan",
      "source": "Formula",
      "role": "J",
      "unit": "percent",
      "target": { "value": 0.75, "note": "Target = 75%" },
      "section": null
    },
    "pt_total_revenue": {
      "label": "PT Total Revenue",
      "focus": "Financial",
      "source": "EMR",
      "role": "J",
      "unit": "currency",
      "target": { "value": null, "note": null },
      "section": "PT"
    }
  },
  "weeks": [
    {
      "week_ending": "2026-02-02",
      "metrics": {
        "total_revenue_all_services": 39202.17,
        "answer_rate": 0.94,
        "pt_total_revenue": 30394
      }
    }
  ]
}
```

### Why this shape

- **Schema split from data.** `metric_metadata` is written once (not duplicated on every weekly row), so the data is roughly half the size and the metric definition lives in one place. Natural for both a dashboard ("show me everything Beth owns") and a time-series consumer ("plot total revenue over time").
- **snake_case slugs as keys, original label preserved.** Code consumers (Python/JS/SQL/dashboard tools) get clean attribute-friendly identifiers like `data["metrics"]["total_revenue_all_services"]`; UIs and LLMs read the human label from `metric_metadata[slug].label`. The slug is stable against whitespace/punctuation drift in the source spreadsheet.
- **Flat metric → value per week.** Lets `weeks[i].metrics[<slug>]` be a one-step lookup. Pandas/Polars users can reshape with one `pd.DataFrame([{**w["metrics"], "week": w["week_ending"]} for w in d["weeks"]])`; LLMs can answer most questions without joins.
- **Object key order is preserved.** Both `metric_metadata` and each week's `metrics` are written in original column order, so the spreadsheet's funnel sequence (`total_calls_5530` → `answer_rate` → `booking_rate` → `nbo` → `dnb`) is retained without needing an explicit `order` field.
- **Weeks ordered chronologically (oldest first).** The spreadsheet has them newest-first; reversing reads more naturally.

### Slug rules

- lowercase
- `%` → `pct`, `>` → `gt`, `<` → `lt`, `&` → `and`, `/` → `per`
- any remaining non-alphanumeric character becomes a separator
- collapse repeated `_`, strip leading/trailing `_`

Examples:

| Original label | Slug |
|---|---|
| `Total Revenue - All Services` | `total_revenue_all_services` |
| `AR > 90 days` | `ar_gt_90_days` |
| `Booked:Prescribed % (Total)` | `booked_prescribed_pct_total` |
| `% Tx Plan Used` | `pct_tx_plan_used` |
| `PT AHS Tx (Hip&Knee Class)` | `pt_ahs_tx_hip_and_knee_class` |
| `$$/Visit` | `per_visit` |

The slug is mechanical — for ambiguous abbreviations (e.g. `MD F/U post VV tx calls` → `md_f_per_u_post_vv_tx_calls`, because "F/U" is short for "follow-up" but the slugifier can't know that), the original `label` field is the source of truth.

### Per-metric metadata fields

| Field    | Purpose |
|----------|---------|
| `label`  | The original spreadsheet header (whitespace collapsed). The display name; safe to render in UIs. |
| `focus`  | The "Focus:" tag from row 3 (Financial / Marketing / Caseload / Phone / Tx Plan / Commitment / etc.). |
| `source` | The "Source:" tag from row 4 (EMR, NAR, Formula, CallHero, Form, Tracker, Jane, etc.). |
| `role`   | The "Role:" / owner from row 5 (J, Beth, Nicole, Tracy, Paula). |
| `unit`   | One of `currency`, `percent`, `ratio`, `count`, `hours`, `number`, `string`. Inferred from the cell's number format first, falling back to label heuristics. **Percents are stored as decimals** (e.g. `0.93` means 93%). |
| `target` | `{ "value": <num\|null>, "note": <str\|null> }`. Numeric targets become `value`; the original string is preserved verbatim in `note`. |
| `section` | Service-line grouping inferred from the spreadsheet structure: `PT`, `RMT`, `CHIRO`, `Pelvic Health`, `Phone Performance`, or `null`. |

## How the messy bits were handled

| Mess | Decision |
|------|----------|
| **Spacer columns** (S, X, AF, AI, AQ, BB, BE, BI, CF, CH, CI, DB, DN, DZ, EE, EH) — empty columns separating visual groups. | Skipped entirely. They have no header in row 2, so they're not metrics. The spacing gave us section boundaries: contiguous non-spacer column blocks become sections. |
| **Section names** — only `AJ1:AP1` is an explicit merged banner ("PHONE PERFORMANCE"). The other service-line groupings (PT, RMT, CHIRO, Pelvic Health) have no banner. | Inferred from the dominant label prefix in each block (≥50% of labels in the block start with the prefix). This catches PT/RMT/CHIRO/Pelvic Health while leaving genuinely unbannered blocks as `section: null`. |
| **Formulas** — every cell that's a formula has its computed value cached in the file. | Used cached values via `openpyxl`'s `data_only=True` mode. The original formula text is not preserved — the brief asked for "usable" data, not formula provenance. |
| **`#REF!` errors** (e.g. `ED10`, the Pelvic Health PVA formula) | Rendered as `null` in the output. The original spreadsheet had a broken reference; we don't pretend it's valid. |
| **Hyperlinks** (`AZ4`, `BA4`) point to two Google Sheets trackers (Follow-up won, Dropped Clients won). | The display text "Tracker" is preserved as the `source` value. The actual URLs are dropped — they're external resources that change over time and don't fit the row-4 "where does this data come from" semantics meaningfully. |
| **Orphan data** — cell `U8` has a value (`498.0`) but no header in row 2. | Dropped. Without a label we can't define what it represents. |
| **Multi-line headers** (e.g. `'Total Revenue \n- All Services'`) | Whitespace collapsed to single spaces (`'Total Revenue - All Services'`). The original spacing was for visual layout, not semantics. |
| **Stringified numerics** (e.g. `'2.87'` in the "Average Prescribed" cells) | Coerced to floats on read. Otherwise time-series charts would sort lexicographically. |
| **Dirty role/focus values** (`'J '`, `'Beth  '`, `'BETH'` vs `'Beth'`, `' '`) | Whitespace trimmed. **Casing is preserved** as written — `'BETH'` and `'Beth'` are kept distinct because we can't safely tell whether they're the same person without asking. |
| **Targets row is heterogeneous** — mixes numbers (`426`, `3062.5`), percent strings (`"Target = 75%"`), prose (`"Single (2/hr) Team (4/hr )"`, `"Total Available = 32"`), and junk (`` ` ``, lone spaces). | Parser extracts the first number from any string; if the string contains `%`, the number is divided by 100. The original string is always preserved in `target.note` so consumers can disambiguate when the auto-extraction is ambiguous (e.g. "Single (2/hr) Team (4/hr)" yields `value: 2`, but the note makes the real meaning recoverable). |
| **Duplicate metric labels across service lines** (e.g. `Utilization` and `PVA (4 wk avg)` appear once per discipline) | When a slug collides, it's prefixed with its section: `rmt_utilization`, `chiro_utilization`, `pelvic_health_utilization`. Collisions without a section (e.g. two unrelated `Conversion` columns) fall back to a column-letter suffix: `conversion_by`, `conversion_cd`. The full original label is always preserved in `metric_metadata[slug].label`. |
| **Latest week (2026-02-16) has many `null`s** (~94 of 124 metrics). | Real data, not a bug — the PT/RMT/CHIRO/Pelvic Health sections lag a week or two in data entry. Schema is kept consistent (every metric appears in every week), with `null` for missing values, so downstream consumers don't need defensive `.get()`s. |

### Key trade-offs

- **Cached formulas vs source formulas.** I picked cached values because the brief emphasized "usable, not lossless." Formula provenance is gold-plating for a dashboard JSON.
- **Inferred sections vs no sections.** Inferring (PT, RMT, etc.) costs ~20 lines of code and makes service-line questions trivial. Without it, every consumer reinvents the grouping from label prefixes.
- **Best-effort unit inference.** Label heuristics + format strings get most metrics right but will misclassify edge cases (e.g. "Pillows" defaults to `number` even though it's really a count). Format strings would be the gold standard, but the spreadsheet often uses `General` even on currency/count cells.
- **snake_case slugs as primary keys, label preserved.** The original consideration was to keep the human label as the JSON key, which is more readable but punctuation-heavy and unstable. The dev/dashboard consumer was the deciding voice: `data.metrics.total_revenue_all_services` beats `data.metrics["Total Revenue - All Services"]` in every language. The original label is kept in `metric_metadata[slug].label` so nothing is lost.

## What I'd do with another two hours

- **Discovery / Outreach section.** Columns BJ-CG (Beth's discovery-call funnel and Paula's MD outreach) form a clear sub-section but don't share a single label prefix, so my inference leaves them as `section: null`. With the current heuristic + a bit of role-based grouping this could be surfaced as a `Discovery` section. Two `Conversion` metrics currently fall back to `Conversion [BY]` / `Conversion [CD]` as a result.
- **Funnel-pair flagging.** Several metrics come in numerator/denominator pairs (`Submitted` + `Unsubmitted`, `# of Tx Plan Given` / `Total Ax`, etc.). Tagging these explicitly would make data-quality checks one-liners (the `Submitted = 498` / `Unsubmitted = 100` row 8 is suspicious; a pair tag would have made that pop).
- **Glossary block.** Acronyms like `Ax`, `Tx`, `PVA`, `NAR`, `NBO`, `DNB`, `AHS` are domain-specific and would help an LLM answer cold. I scoped this out as outside the brief, but it's ~10 lines and meaningful for the LLM consumer.
- **Better unit inference using Excel format codes.** Currently I lean on label heuristics; reading the actual `numFmt` per cell would catch cases where the label is ambiguous (e.g. "Pillows" as count vs number, `AR > 90 days` as currency).
- **Wider validation.** The script trusts the spreadsheet shape (rows 2-5 = headers, rows 8+ = data). A real production version would assert the layout and fail loudly if someone inserted a row.
