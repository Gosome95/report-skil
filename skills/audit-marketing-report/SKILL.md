---
name: audit-marketing-report
description: Validate updated marketing and advertising performance reports before drafting evidence-based weekly or campaign comments. Use when Codex receives an updated XLSB, XLSX, XLSM, CSV, or TSV report and needs to check data consistency, KPI formulas, period alignment, totals, WoW changes, missing commentary, or to write Korean stakeholder comments for paid-media reports such as Naver SA, Shopping Search, Brand Search, Powerlink, Naver GFA, campaigns, products, placements, targets, and creatives.
---

# Audit Marketing Report

Validate first, then write comments only from reconciled data. Default to read-only review; edit the workbook only when the user explicitly asks.

## Workflow

1. Identify the input file, reporting period, comparison period, currency, VAT basis, and conversion attribution window.
2. Inspect workbook sheet names and locate the summary, period comparison, channel detail, campaign/event, product, placement, creative, raw-data, and comment/history areas.
3. Read [report-schema.md](references/report-schema.md) before interpreting metrics or assigning issue severity.
4. Run the deterministic audit:

   ```powershell
   python scripts/audit_report.py "<report-path>" --format markdown
   ```

   For `.xlsb`, the script uses `pyxlsb`. If it is unavailable, use a bundled/runtime copy, install only that dependency, or convert a copy to `.xlsx`; never overwrite the source.
5. Independently spot-check the current and previous period, at least one channel subtotal, and one derived KPI against displayed report values. Treat the script as a first pass, not the sole evidence.
6. Resolve the audit gate:
   - **FAIL**: Do not present comments as final. List blocking discrepancies, state which figures remain usable, and provide only a clearly labeled provisional draft if helpful.
   - **WARN**: Draft comments, but state the relevant caveat beside the affected claim.
   - **PASS**: Draft final comments from the reconciled figures.
7. Read [comment-style.md](references/comment-style.md), inspect material channel/category/placement/creative drivers, and draft the report comments.
8. Reconcile every number quoted in the draft back to one located table or cell. Remove unsupported causal claims.

## Required audit order

Perform checks in this order so downstream prose never outruns the data:

1. **Scope and freshness**: file date, report label, target week, date coverage, current/previous period, blank current-period comment.
2. **Structural integrity**: expected sheets/sections, duplicated rows, stale pivots, missing categories, accidental cumulative or prior-period data.
3. **Cross-section reconciliation**: current-period summary versus media/campaign, event, product, weekday, and daily totals.
4. **KPI arithmetic**: CTR, CPC, CVR, CPA, AOV, ROAS, VAT-inclusive cost, and WoW conventions.
5. **Business plausibility**: zero-cost conversions, conversions with zero clicks, very small samples, sharp step changes, and objective mismatch.
6. **Narrative integrity**: direction, percentage versus percentage-point wording, period names, rankings, and action recommendations.

Do not silently fix source data. Show observed value, expected value, affected scope, and recommended correction.

## Comment construction

Use this evidence chain for each channel or campaign:

`outcome -> funnel driver -> verified detail driver -> bounded interpretation -> action`

Prefer three to five material observations over exhaustive narration. Separate facts from hypotheses with language such as `확인됩니다`, `기여했습니다`, and `영향으로 추정됩니다`. Evaluate traffic campaigns mainly on reach/CTR/CPC and conversion campaigns on CVR/CPA/ROAS; do not condemn an awareness campaign solely for low ROAS.

## Output contract

Return sections in this order:

1. `검수 결과` — PASS/WARN/FAIL and a one-line conclusion.
2. `정합성 이슈` — severity, location, observed, expected, impact, action. Omit when none.
3. `검증된 성과 요약` — current period and WoW using only reconciled values.
4. `코멘트 초안` — stakeholder-ready Korean prose by channel/campaign.
5. `확인 필요 사항` — missing schedules, promotions, target changes, budgets, or attribution context.

When the user asks for only comments, keep the audit result concise but never omit a blocking failure.

## Workbook edits

If asked to write comments into a spreadsheet, also use the spreadsheet workflow appropriate to that file type. Preserve the original format, write only to the confirmed comment cells, save to a new output file unless overwrite is explicitly requested, and visually verify the result.
