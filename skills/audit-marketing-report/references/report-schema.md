# Marketing report schema and audit rules

## Contents

- Canonical KPI definitions
- Period-change conventions
- Reconciliation rules
- Severity levels
- Reference workbook cues

## Canonical KPI definitions

Use the report's declared cost basis consistently. In the reference reports, headline CPC, CPA, and ROAS use `총비용(vat-)`.

| KPI | Formula | Zero-denominator handling |
| --- | --- | --- |
| CTR | clicks / impressions | Undefined when impressions = 0 |
| CPC | cost / clicks | Undefined when clicks = 0 |
| Cart CVR | carts / clicks | Undefined when clicks = 0 |
| Cart CPA | cost / carts | Undefined when carts = 0 |
| Purchase CVR | purchases / clicks | Undefined when clicks = 0 |
| Purchase CPA | cost / purchases | Undefined when purchases = 0 |
| AOV | revenue / purchases | Undefined when purchases = 0 |
| ROAS | revenue / cost | Undefined when cost = 0 |

Do not interpret a displayed zero as genuine zero efficiency when the denominator is zero. Nonzero conversions or revenue with zero current-period spend can be delayed attribution; flag it and exclude the row from spend-efficiency rankings.

`총비용(vat+/마크업+)` is commonly 1.1 times `총비용(vat-)` in the reference reports. Treat a different relationship as a warning until markup rules are confirmed.

## Period-change conventions

Observed weekly workbooks use two conventions in the same WoW row:

- Counts and amount metrics such as impressions, clicks, cost, CPC, CPA, purchases, revenue, and AOV: `(current / previous) - 1`.
- Rate metrics such as CTR, CVR, and ROAS: `current - previous`, expressed as percentage-point movement when presented to readers.

Do not call a ROAS difference a percent change unless the workbook explicitly uses relative change. Example: 1,224% to 2,183% is `+959%p`, not `+959%`.

## Reconciliation rules

For the selected target period, reconcile the headline row to every parallel cut that claims to cover the same scope:

- Media/campaign total
- Event or promotion total
- Product/category total
- Weekday total
- Daily total over the exact target dates
- Raw-data aggregate, when accessible

Compare at least impressions, clicks, base cost, purchases, and revenue. Use a practical tolerance of 0.5 units for counts and currency rounding, and 0.5% relative tolerance for floating calculations unless the report specifies otherwise.

If several detail totals equal one another but not the current weekly row, suspect a stale date filter, cumulative-period leakage, duplicated data, or an unrefreshed pivot. This is a blocking error because drill-down comments would describe a different scope from the headline.

Check that rankings use the requested basis and scope. A `Top creative` claim should normally require a meaningful denominator and should state whether it is ranked by revenue, purchases, ROAS, or another KPI. Do not rank ROAS rows with zero spend or tiny samples as winners without a caveat.

## Severity levels

- **Critical / FAIL**: headline conflicts with raw data or same-scope totals; wrong target period; duplicated source rows; formula corruption affecting reported KPIs.
- **Error / FAIL**: material KPI arithmetic mismatch; current and previous periods swapped; wrong cost basis in a quoted efficiency metric.
- **Warning / WARN**: blank comment, unexplained zero-denominator attribution, suspicious outlier, missing promotion context, small-sample winner, or VAT/markup variance.
- **Info**: non-blocking note or documentation gap.

## Reference workbook cues

Common sheets include `요약`, `코멘트`, `행사별`, `브랜드검색`, `파워링크`, `쇼핑검색`, `네이버GFA`, and `RD`.

The `요약` sheet commonly contains:

- Monthly comparison
- Weekly comparison with current/previous week and WoW
- Media/campaign summary
- Promotion summary
- Product summary
- Weekday and daily summaries

The `코멘트` sheet stores weekly narrative history. A current week label with an empty adjacent comment is a drafting trigger, not a data failure.

Observed failure patterns worth checking explicitly:

- The delivery file is updated to a new week while downstream summary blocks still include multiple weeks.
- The email/report title retains the previous week label.
- A campaign shows purchases or revenue after spend stops due to attribution lag.
- Traffic objectives are mixed into conversion totals and then judged only on ROAS.
- Product or creative commentary overstates causal explanations that are not supported by schedules or targeting-change notes.
