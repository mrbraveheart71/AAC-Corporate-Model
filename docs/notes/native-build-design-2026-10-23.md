# Native build of strategies 1-5 in the AAC model (design and Phase 0 findings, 2026-10-23)

Goal (user): eliminate model risk by modelling all five AAH strategies inside the model, clean structure, no pile of add-ons. Timing: before the president reacts to the idea-stage deck. Scope: all five. Use the model's own period logic (quarterly first, then annual). Sweep design: formula driven (decided 10/23).

## Validation of the overlays (tie-out target)
Exchange overlay v4 (fixed 42/58 mix, debt-first sweep, close sweep) was run in Excel 10/23: every cell of every grid (S4 and S5, run-off and exit estimate) equals the offline copy (max diff 0.00000). The 102-slide deck uses these figures.

## Phase 0 findings (v1.51 workbook of 10/23)
Column map for one period (Periods col L = 12/31/2028): Eco BS L, ATBV L, ASBV K, AAC IS N, AAC Tax K, AAC CF K, AAC SN J, AAC Capital J, AAC Investments J, AAC Stat BS M, AUK CF K, AAH BS and IRR N. Periods: as-of 6/30/2026, Q cadence to 12/31/2027, annual from 2028.
1. The model ALREADY has an "AAH sells SN to AAC" mechanism: Assumptions Vectors row 17 (% of SN repurchased at discount) = AAH ownership (AAH BS C32) in the year of AAH_SN_Contrib_Date, and row 24 (purchase price) = 140% logic (C43/C44). AAC SN rows 17-21 turn these into paydown P&I and cash cost (row 27 in AAC CF, gross). The exchange reuses this pattern: row 17 += exchange retired fraction (incl. third-party participation, prorated to budget); row 24 = exchange price in the exchange year.
2. Debt leg without row inserts: AAC CF row 28 ("Paydown of borrowed money and other financing", currently 0) carries +debt issued (non-cash gross-up of the SN cost in row 27) and -cash debt service. The senior debt roll-forward lives on the new sheet 'AAC Senior Debt'.
3. Liabilities: Eco BS rows 20-26 have no free row (surplus is row 31 = assets - liabilities - common). ATBV starts from AAC Stat BS equity (row 7) and deducts SN par/interest/AMPS, so a senior debt liability booked on the Stat BS at par lowers ATBV automatically; no special ATBV deduction. STILL TO TRACE: Stat BS liability rows and Pro-forma.
4. Income statement and tax: IS row 17 (interest expense) = AAC SN row 24; add debt interest. AAC Tax row 8 adds back interest; SN deduction is row 17 (non-AHYDO) and the 163(j) block rows 62-73 uses it. Debt interest needs its own deduction (placeholder rows 14/18/20) and inclusion in the 163(j) test. NOTE: the overlays ignore tax on the debt interest (current NOL position makes tax expense about 0 in 2028, so the effect is small but must be in the native model).
5. XS cash at the exchange date: the model avoids circularity by using the previous column's XS capital (AAC SN row 16 uses INDIRECT ADDRESS(24, COLUMN(prev))). The native cash budget uses the same lag; the overlays used run 3/4's $293.5M, so expect a small difference.
6. AAH tab: rows 9 and 28 zero the AAH SN asset after AAH_SN_Contrib_Date and pay at C44/C43; the AAH exchange reuses this (price and cash/debt split). AAH senior debt receipts and 100 redemption at exit go into row 28 (no row insert; total row 29 = SUM(22:28)).
7. AAH BS C36/C37 (SN fully retired year) works unchanged when the exchange retires all notes.
8. Existing runs 1-51 are written by modSMScenarios (sheet 'Senior Management Scenarios'); other result sheets 'Scenario Runs', 'Exit Year Sweep'. Regression compares these.

## Structure
1. New sheet 'AAC Senior Debt' (inputs, named SD_*; roll-forward). 2. Hooks (formula edits, no row inserts): vectors rows 17/24, AAC CF row 28, IS row 17, Tax deduction row, Stat BS liability, AAH row 28. 3. Facility rows for 2b and 3 in AAH BS and IRR (below row 84). 4. One-time setup macros; delete afterwards with the overlay modules. 5. Scenario macro gains rows that set the switches.

## Phases
P1 skeleton and regression (modNativeBuild_P1.bas: Phase1_Setup, Reg_SaveBaseline, Reg_Compare) - delivered. P2 senior debt and sweep. P3 exchange (S4, S5 run-off). P4 AAH facility (2b, 3). P5 exits in the model. P6 tie-out, cleanup, deck refresh. Tie-out tolerance: about 0.2 pt IRR vs overlay; explain the rest.
