# Senior Management Scenarios – Results (model v1.45, macro v8, refreshed 2026-10-16)

Supersedes the earlier 10-run note. Five scenarios only; BW/IP always bought by AAH at 64.93% of P&I on 12/31/2026. G53 (auto SN pay-off) and G54 (auto dividends) are Off in every run; everything is macro-sized. 0 Goal Seek non-convergences.

| Scenario | IRR | MOIC | SN retired | First dividend | Cash to 2037 ($M) | Total cash ($M) | Invested ($M) |
|---|---|---|---|---|---|---|---|
| 1 Base: 5-yr exit 2030, ATBV % per model | 15.1% | 2.03x | 2037 | none | 1,287 | 1,287 | 634 |
| 2 Upside: 5-yr exit, ramp to 90% ATBV | 19.4% | 2.44x | 2037 | none | 1,545 | 1,545 | 634 |
| 3 No exit, SN 2037, XS $200M | 9.5% | 4.23x | 2037 | 2037 | 1,242 | 2,687 | 635 |
| 4 XS > $200M pays SN at 100% of P&I, pro rata | 9.9% | 4.08x | 2037 | 2037 | 1,008 | 2,454 | 602 |
| 5 As 4, AAH sells SN to AAC for cash at 140% of par | 10.2% | 3.96x | 2036 | 2036 | 872 | 2,324 | 587 |

## Scenario 5 mechanics (cash sale, v1.45)
- AAH sells all its SN (incl. BW/IP) to AAC for cash at 140% of par on 12/31/2026: $257.3M for $183.8M par.
- P&I retired $408.4M (AAH ownership 35.4% incl. BW/IP); price 63.0% of P&I.
- AAC XS capital drops below $200M by design: $39.6M (2026), $93.5M (2027), $157.8M (2028), back to $200M from 2029. SN balance peaks ~$842M in 2029, retired 2036.
- Model change in v1.45: Vectors E24 price (C43 × principal/balance ratio) and AAH BS row 28 receipt at the contribution date (see claude/v1.45-change-log.md). Only a 2026 sale year is supported.

## Open items
- CQS trade (10/8/26) allocated 100% to AAH pending confirmation (CODI flag).
- Tax/CODI treatment of the Scenario 5 gain (P&I retired $408M for $257M cash).
- Model Checks tab baseline refresh or removal.

Deliverables: AAC_AAH_Senior_Management_Scenarios_Oct2026.pptx (33 slides) and .html in the Q2 2026 folder. AUK Sale HTML unchanged.
