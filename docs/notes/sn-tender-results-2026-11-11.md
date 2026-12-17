# Surplus Note tender analysis: results (model v1.55, Q3 2026, run 2026-11-11)

Request (David): $300M cash tender of the senior SNs at 140% / 150% of par on 12/31/2026, AETC included, no BW/IP or AUK sale to AAH, AUK stays in AAC (Q3 vector, back-ended: first dividend 2035). No-other-bidder case = AAH + BW/IP only.
Macro: modTender.bas (RunTenderOne / RunTenderRunoff / RunTenderPaydown). Sheets 'Tender Runoff' (SN paid 2037 as modeled, no dividends) and 'Tender Paydown' (min-XS glide 200 -> 50 at 2037, XS above it pays SN at par). Cash in the Paydown tab can include the 12/31/26 par paydown; use the Runoff tab for tender cash.

## Day one (12/31/2026)
- AETC benefit = +$81M XS (399.7 Off, 481.0 On). SN P&I 1,153.9.
- 140%: cash 300, P&I retired 476.2 (41.3%), discount income 176.2; XS 187.4 (On) / 106.1 (Off); SN P&I 677.7.
- 150%: P&I retired 444.5 (38.5%), income 144.5; XS 193.6 / 112.4.
- Strict XS/SN falls: 41.7% -> 27.6% (On), 34.6% -> 15.7% (Off). XS+50% AUK measure rises: 76.7% -> 87.3% (On). Break-even price = today's ratio (about 93% / 77% of par), so the strict ratio cannot rise at 140-150%.
- XS falls 293.6 for 300 cash.

## Paths
- Pay-down policy (On): strict ratio 27.6% vs 23.4% (par paydown of 298.9) on day one; 2034 25.0% / 22.7% vs 16.0%. SN retired 2035 in all On cases; Off: 2035 with tender vs 2036 without.
- Run-off (On): strict ratio lower than no tender until 2034, higher from 2035 (AUK dividends). XS-SN net +183 day one, +219 by 2036. Wider ratio higher in all years.
- Interest accrual avoided 2027-2037 (run-off): 347 (140%), 324 (150%). Pay-down 2027-2035: 84 / 70. Cash to retire in 2037: 1,994 vs 1,171 / 1,226; break-even asset return 9.6% / 8.9%.
- No other bidder (AAH + BW/IP, 183.8 par): cash 257.3 (140%) / 275.7 (150%), P&I retired 408.4 (35.4%); unfilled 42.7 / 24.3. On: XS 232.5, strict 31.2%.

## Deliverable
AAC_SN_Tender_Analysis_Q3_2026.pptx (30 slides, Q2 house template). Open items: 3Q ASBV tie-out; AETC treatment; approvals / related-party tender; tax on the discount gain left as modeled.
