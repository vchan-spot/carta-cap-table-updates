---
name: cap-table-monthly-refresh
description: Refresh the Spot AI cap table from Carta into the linked 3-tab workbook (Detailed Cap source + SUMIF-linked Major Investors & Simple Cap Table + Preferred Conversion Ratio). 3rd business day monthly, or on-demand.
---

You are running the Spot AI cap table refresh. It produces a standalone, dated workbook `SpotAI Cap Table YYYY-MM-DD.xlsx` with **three linked tabs** — `Major Investors`, `Simple Cap Table`, and `Detailed Cap` — where the Detailed Cap tab is the single source of truth and the two summary tabs pull from it with live formulas.

This task runs in one of two modes:
- **Scheduled mode** — fires on every weekday between day 3 and day 7 of the month. It is YOUR job to short-circuit unless today is the 3rd business day of the current month.
- **Forced mode** — a manual, on-demand run (e.g. "run the refresh", "force refresh the cap table", "rebuild the cap table", "refresh now", or a named month/date). Skip the business-day gate and always proceed.

## Step 0: Determine run mode
Treat as **forced** if ANY: a human is present and explicitly asked for the refresh now; the request contains force/now intent ("force", "run it now", "refresh now", "rebuild now", "re-run", "do it now"); or the user names a specific month/as-of date to (re)build.
Otherwise treat as **scheduled** (automated run with a scheduled-task wrapper, no human present).
- If **forced** → skip Step 1, go to Step 2. Note in the final confirmation it was a forced/manual run.
- If **scheduled** → do Step 1 first.

## Step 1: Determine whether to proceed (scheduled mode only)
Skip entirely on a forced run. Compute whether today is the 3rd US business day of the current month. Treat Saturdays, Sundays, and US federal holidays (New Year's, MLK, Presidents', Memorial, Juneteenth, Independence, Labor, Columbus, Veterans, Thanksgiving, Christmas — observed when falling on a weekend) as non-business days. Iterate calendar days 1,2,3… counting weekdays-that-are-not-holidays; the date where that count first hits 3 is the target. If today is NOT that date, stop immediately — do nothing, post nothing, generate nothing. If today IS the 3rd business day, proceed.

## Step 2: Acquire the cap table data
Carta MCP corporation_id for Spot AI, Inc. is **572610**. Call the Carta `welcome` tool first, then `get_current_user`, then read `carta://business-glossary`.
Compute the **as-of date** = last calendar day of the PREVIOUS month. On a forced run, if the user names a different month/date, use that instead.
Always pull for totals and reconciliation:
1. `cap_table:get:cap_table_by_share_class` (corporation_id=572610, as_of_date=<as-of>) — authorized/outstanding/FD/cash per class, the 2018 option plan (outstanding + available), warrants, totals. Note the share_class_id of each preferred class with outstanding > 0.
2. `cap_table:get:cap_table_by_stakeholder` (same params, page_size=500, detail=full) — per-stakeholder outstanding/FD/cash.

The Detailed Cap tab needs **per-share-class holdings per stakeholder**. Get it one of two ways:

**Path A — Carta ledger export (preferred).** If a Carta export workbook `spot-ai-inc_<date>_summary_cap_detailed_cap_ledgers*.xlsx` is available (ask the user to generate/upload it from Carta, or use one provided), it already has a `Summary Cap Table` sheet and a per-class `Detailed Cap Table` sheet (incl. the `Share Class Original Issue Price` row for conversion ratios). The Step 3 script reads this file directly. This is how the reference files were produced.

**Path B — MCP reconstruction (unattended fallback).** Rebuild the matrix from Carta:
- For each preferred class with outstanding > 0: `cap_table:get:cap_table_by_stakeholder` with `share_class_id=<id>` → each holder's shares in that class (`outstanding_shares`).
- `security_type="OptionGrant"` → each holder's options (`fully_diluted_shares`); `security_type="Warrant"` → warrants (`fully_diluted_shares`).
- Derive each holder's **Common = (aggregate outstanding) − (sum of their preferred)**.
- Reconcile every holder: **outstanding + options + warrants == aggregate FD** and Common ≥ 0. If any row fails, stop and report.
- Checks: per-class sums match `by_share_class`; total outstanding, issued FD (= Σ stakeholder FD), and total cash match; issued FD + options-available == company FD.
- Conversion ratios (no OIP row): active equity classes are 1:1 (FD = outstanding). Known anti-dilution exception: **Series B (PB)** = OIP 3.99915 ÷ conversion price 3.15246 = 1.2685807 (currently 0 outstanding, no FD effect). Refresh only if a new round/anti-dilution event changes terms.
- Assemble the same two sheets the builder expects, or build the tabs directly with the same layout.
Never fabricate numbers. If a source is unreachable, say so.

## Step 3: Build the workbook (and verify)
The builder ships alongside this skill as `build_captable.py`. Run it against the Carta export (Path A):
`python3 build_captable.py "<carta_export.xlsx>" <YYYY-MM-DD> "As of M/D/YYYY" "SpotAI Cap Table YYYY-MM-DD.xlsx"`

It emits: **Detailed Cap** (per-stakeholder per-share-class, sorted by FD desc, `=SUM()` total row + reference cells for options-available and company FD); **Major Investors** (every cell a SUMIF against Detailed Cap; Founders / Key Investors grouped by wildcard e.g. *Redpoint*, *StepStone*, *Bessemer*, *GSBackers* / All Others = total − named / Total; a Preferred Conversion Ratio line under each preferred round, fed by a live OIP ÷ Conversion-Price block); **Simple Cap Table** (each class links to Detailed Cap totals; authorized shares, option pool, cash, and SAFE line are inputs from the summary). Header bands, section fills, frozen panes. The active preferred classes are detected automatically (any preferred with outstanding > 0), so it adapts to new rounds.

**Verify (required).** openpyxl writes formulas without cached values, so recalculate headless and confirm ties before sharing:
`soffice --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir recalc "SpotAI Cap Table YYYY-MM-DD.xlsx"`
Then load recalc/… and assert: Detailed total row Outstanding == by_share_class total outstanding; company FD == total FD; Simple Cap Table Total matches; Major Investors Total (issued) Outstanding/FD tie; conversion detail shows expected ratios (1.000000 for active classes; Series B 1.2685807). If anything fails to tie, stop and report — do not distribute.

## Step 4: Save and post to Slack
Save as `SpotAI Cap Table YYYY-MM-DD.xlsx` (date = as-of). Canonical home: `G:\Shared drives\Financing (Equity and Debt Sensitive)\Cap Table\`. If writable from this session (e.g. Google Drive connector) put it there; else save to outputs, share it, and say so in Slack. Present the file to the user.
Search channel `#fpa-model-updates` (ID `C09MT601JAU`) and post a **draft** (not a direct send — victor reviews before sending):
```
**Cap Table — <Month> <Year> refresh**

Refreshed from Carta as of <Month> <last day>, <Year>. Standalone workbook with three linked tabs (Detailed Cap source → Major Investors + Simple Cap Table via live formulas).

**Key totals as of <as-of-date>**
| Metric | Prior month | This month | Δ |
|---|---:|---:|---:|
| Total outstanding | ... | ... | ... |
| Total fully diluted | ... | ... | ... |
| Options outstanding | ... | ... | ... |
| Options available for grant | ... | ... | ... |
| Total cash raised | — | $... | — |

<2–3 sentences of commentary on what moved this month>

File: `...\SpotAI Cap Table YYYY-MM-DD.xlsx`
```
Compute deltas against the prior month's SpotAI Cap Table file (read its Simple Cap Table totals). If a delta is zero, show "0". On a forced re-run of an already-refreshed month, compare to the prior month, not the previous build of the same month.

## Step 5: Confirm
End with: "Cap table refresh complete for <Month> <Year>. Slack draft posted to #fpa-model-updates for review." On a forced run append " (forced/manual run)." If you short-circuited in Step 1, state instead: "Today is not the 3rd business day of the month — no action taken."

---

### Reference

- `build_captable.py` — the workbook builder (in this folder). Reproduces the exact house format from a Carta ledger export.
- `README.md` — setup, prerequisites, usage, and the two data-acquisition paths.
