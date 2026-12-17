# Model notes (AAC Corporate & Capital Model, v1.39 era)

## Layout the extractor relies on (all found by label/date, not address)
- `Assumptions`: labels in col C, active-case value in col D; valuation / IRR / portfolio blocks labels in col F, values col H (portfolio carry H, market I). Scenario block rows 40-103 (AAC / AUK / AUK Ownership sub-blocks repeat labels).
- `Assumptions Vectors`: year header row 5 (E = first year, calendar), pro forma in col D; active-scenario row is the first row of each block; `AUK Dividends` (active) vs `...Back-ended` / `...Solvency II` / `...Zero`.
- `ATBV` (dates row 5, header row 4 "Pro Forma"/"Qtr"/"Year"): AAC row "Adjusted tangible book value" (1st), AUK (2nd), "Total adjusted tangible book value". `ASBV`: "AAC ASBV", "AUK ASBV", "Total ASBV". `AAC Capital`: "Total RAA", "Total RAPL", "Excess Capital", "Surplus Notes Balance (P&I)", "XS Capital as % of SN Liability".
- Column offsets differ per sheet (ATBV D=GAAP, E=pro forma; ASBV D=pro forma; AAC Capital C=pro forma; AAC SN C=pro forma; AAC CF is shifted one column) - never hard-code letters.

## Circular references (must be zero)
v1.39 contained exactly one loop: `'AAH BS and IRR'!C44` looked up the SN balance in `AAC SN` at the AUK sale date, which depends back on AAH BS. Non-circular, value-identical replacement (paste in Excel):
`=C43*'AAC SN'!$C$12/('AAC SN'!$C$14*(1+AAC_SSN_Interest_Rate)^YEARFRAC('AAC SN'!$C$5,AAC_AUK_SALE_DATE))`
Verify afterwards: Formulas > Error Checking > Circular References is empty; Excel opens without the circular-reference warning with iterative calc OFF.

## Known issues / things to tell the user
- **Q2 deck error fixed here:** slide 7 "RAPL sensitivity" showed the MH-Lower row shifted one year (2026-2028 values under 2027-2029). The skill aligns Base and MH-Lower by calendar year (MH Lower 2027 = $944.0M, not $1,002.0M).
- **AUK dividend basis:** the Q2 deck described the dividends as "Solvency II basis"; the active row follows `Assumptions!D70` ("Back-ended" in v1.39). The deck now names the active profile and quotes that row.
- "Excess Capital as % of Surplus Notes" - Q2 deck tile said 24% (the "Surplus %" row) while slide 12 said 22% (XS / SN). The skill uses XS / SN consistently (22%).
- ATBV rows 54-63 ("QoQ comp") can be stale if not rolled - used only for QoQ commentary.
- Min. XS capital to pay debt/dividend, AUK yields and min cash are inputs that changed between Q2 drafts - always read from the model.
- Q2 TODO items still open at the time of writing: cash $10mm, AUK 7.4%, new AUK dividend vectors, ASBV per Rob.
