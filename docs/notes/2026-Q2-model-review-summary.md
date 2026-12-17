# AAC Corporate & Capital Model — Q2 2026 (v1.36) Review Summary

Source workbook: `2026_Q2_AAC_financial_model_v1.36.xlsm`. Active case: **Scenario 3**. Pro forma as of **June 30, 2026**.

## Headline figures

- Total ATBV: $940M (2026) → $1,818M (2040), +93%.
- Total ASBV: $415M (2026) → $1,499M (2040), +262%.
- AAC Excess Capital: $251M (2026) → $1,161M (2040), 4.6x.
- AAC acquisition IRR / MOIC (2030 modeled exit): 14.8% / 2.06x.

## The single biggest driver: 2037 Surplus Note pay-off

The Assumptions Vectors sheet's "% of Surplus Notes Repaid at Par" row shows 0%
every year through 2035, then a repayment flag under the column the sheet
itself labels **"2036"** under Scenario 3. However, the AAC Capital sheet's
actual Surplus Notes Balance (P&I) — the ground-truth series the charts
plot — still shows a nonzero balance ($1,897M) at the 2036-12-31 snapshot and
only drops to $0 at the **2037-12-31** snapshot. The effective, cash/balance-
sheet pay-off year is **2037**, not 2036 — follow the Capital sheet's own
year-end balances for "when did this happen," not the vector's column
header; they can disagree by a year depending on how the model times the
flag vs. the cash effect. This one input explains nearly all of the modeled
step-change in ATBV, ASBV, RAA, RAPL, and Excess Capital between 2036 and
2037:

- AAC ATBV jumps from ~$42M (2034) to over $1.5B by 2037 once ~$1.1B of
  Surplus Note par + accrued interest stops being subtracted from AAC's book
  value.
- AAC ASBV swings from roughly –$294M (2034) to +$1.19B (2037) in the same
  window.
- Total RAA peaks at $3,054M in 2036 (assets built up ahead of the pay-off),
  then resets to $1,491M in 2037 once those assets fund the repayment.
- The Surplus Notes balance (P&I) itself grows from $1,125M (2026) to $1,897M
  (2036) under the 5.1% accrual rate — the last year-end balance before
  pay-off — then drops to $0 from the 2037 year-end point forward.
- A one-time $648M AUK dividend (Solvency II basis) is also modeled for 2037,
  the same year as the pay-off — worth confirming these two events are
  modeled independently rather than sharing a common trigger.

## Other notable items for next quarter's follow-up

- **Scenario 4 shows higher AAC dividend NPV** than the active Scenario 3:
  $326.8M vs. $281.6M (NPV @ 10%). Worth revisiting scenario selection.
- **RAPL sensitivity**: the "MH Lower" case shows RAPL ~18% below Base Case by
  2029 ($884.4M vs. $1,079.4M) — net par run-off assumptions matter even
  before the 2037 inflection.
- AUK winds down toward its 2047 liquidation date; AUK ATBV/ASBV both peak
  around 2034 (~$1.3B) then decline sharply through the 2037 transition.

## Chart convention note (for whoever runs this next)

The report's line charts caption a value every other calendar year (in
addition to the bold end-of-line label), to make mid-horizon movement
legible without listing every year. The inflection year itself is
deliberately left uncaptioned in that scheme, since it already carries a
dashed marker line + italic annotation, and a numeric caption there collides
with the line. Where two series cross near the same year (AAC/AUK do, around
2035-2036, in both the ATBV and ASBV charts), that year's caption is dropped
for both series to avoid overlapping text. See `reference/house_style.md` in
the skill package for the full convention.

## For next quarter

A reusable skill (`aac-quarterly-model-report`) was delivered to the user
(as a `.skill` file) to regenerate this report each quarter. It re-extracts
data by label search (robust to row-number drift) and explicitly instructs
the next run to re-discover the driving story from that quarter's fresh
numbers rather than assuming the 2037 Surplus Note pay-off story still
holds — including re-checking, from scratch, whether the vector's flagged
column and the Capital sheet's actual year-end balance agree on the year.
