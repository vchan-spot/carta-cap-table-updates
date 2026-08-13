# Carta Cap Table Updates (Spot AI)

Automates Spot AI's monthly cap-table refresh from **Carta** into a standardized,
formula-linked Excel workbook, and posts a summary to Slack for review.

The output is a standalone dated workbook `SpotAI Cap Table YYYY-MM-DD.xlsx` with three
**linked** tabs, where `Detailed Cap` is the single source of truth and the two summary
tabs pull from it with live formulas:

| Tab | Purpose |
|---|---|
| **Detailed Cap** | Per-stakeholder holdings broken out by share class, sorted by fully-diluted shares desc, with a `=SUM()` total row plus reference cells for the option pool available and the company fully-diluted base. |
| **Major Investors** | Founders / Key Investors / All Others / Total. Every cell is a `SUMIF` against `Detailed Cap`; investor legal entities are grouped by wildcard (e.g. `*Redpoint*`, `*StepStone*`, `*Bessemer*`, `*GSBackers*`). Includes a **Preferred Conversion Ratio** line under each round, fed by a live Original-Issue-Price ÷ Conversion-Price block. |
| **Simple Cap Table** | One row per share class linked to the `Detailed Cap` totals, plus a SAFE convertibles line and a cash-raised column. Authorized shares, the option pool, cash raised, and SAFE are inputs read from the Carta summary. |

## Files

- `SKILL.md` — the full agent skill (run modes, business-day gate, data pull, build, verify, Slack). This is the exact prompt used by the scheduled task.
- `build_captable.py` — the workbook builder. Reads a Carta ledger export and writes the 3 linked tabs.
- `.gitignore` — excludes `*.xlsx` so real cap-table data is never committed.

## Prerequisites

- **Carta** access (MCP or export). Spot AI corporation_id: `572610`.
- **Python 3** with `openpyxl` (`pip install openpyxl`).
- **LibreOffice** (`soffice`) for the headless recalc/verification step.

## Input: two ways to get per-class detail

**Path A — Carta ledger export (preferred).** In Carta, export the
"Summary + Detailed Cap + ledgers" workbook (filename like
`spot-ai-inc_<date>_summary_cap_detailed_cap_ledgers.xlsx`). It contains a
`Summary Cap Table` sheet and a per-class `Detailed Cap Table` sheet (including the
`Share Class Original Issue Price` row used for conversion ratios). The builder reads
this file directly.

**Path B — Carta MCP reconstruction (unattended fallback).** Pull `cap_table_by_share_class`
and `cap_table_by_stakeholder`, then pull `cap_table_by_stakeholder` once per active
preferred `share_class_id` and once each for `security_type=OptionGrant` / `Warrant`.
Derive each holder's Common = (aggregate outstanding − their preferred), and reconcile
`outstanding + options + warrants == aggregate FD` for every holder. See `SKILL.md` Step 2.

## Usage

```bash
python3 build_captable.py "<carta_export.xlsx>" 2026-07-31 "As of 7/31/2026" "SpotAI Cap Table 2026-07-31.xlsx"
```

Then **verify** (formulas are written without cached values, so recalc before trusting/opening):

```bash
soffice --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir recalc "SpotAI Cap Table 2026-07-31.xlsx"
```

Assert the recalculated file ties: Detailed total Outstanding == Carta total outstanding;
company FD == total FD; Simple Cap Table Total matches; Major Investors Total (issued)
Outstanding/FD tie; conversion ratios are 1.000000 for active classes (Series B = 1.2685807,
0 outstanding). If anything doesn't tie, stop — do not distribute.

## Notes on the current structure

- After the recapitalization, the active preferred classes are **New Series A (PSA1)**,
  **Series A-3 (PSA3)**, **Series A-4 (PSA4)**; the legacy Series A/A-1/B/B-1/B-2 are 0
  outstanding. `build_captable.py` detects the active preferred automatically from the
  Carta summary (any preferred class with outstanding > 0), so it adapts if a new round
  is added.
- Conversion ratios come from Original Issue Price ÷ Conversion Price. All active classes
  are 1:1; the only anti-dilution exception on record is **Series B = 1.2685807** (0 shares
  outstanding, so no fully-diluted impact).

## Confidentiality

Cap-table data contains individuals' equity holdings (PII + confidential financials). This
repo intentionally ships **code and instructions only** — no real workbooks. The
`.gitignore` blocks `*.xlsx`. Keep generated cap tables in the FP&A shared drive, not here.

## Scheduling

Runs as an agent scheduled task on the **3rd US business day** of each month (also supports
forced/manual runs). See `SKILL.md` for the exact run-mode logic, verification gate, and
the Slack draft format posted to `#fpa-model-updates`.
