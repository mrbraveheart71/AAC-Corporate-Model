# Q3 2026 Corporate Model update tracker (as of 9/30/2026) — manual update by Hartmut, Claude tracks and double-checks

Working model: `Corporate Model/Q3 2026/2026 Q3 AAC financial model_v1.54.xlsm` (copy of the Q2 v1.54). Inputs folder: `Corporate Model/Q3 2026/Inputs`. Started 2026-10-27.
Method: Hartmut pastes each input by hand and ticks the Model Update sheet (cols D/E/G/H); Claude keeps this list, reads each received file and the pasted tab, and checks at the end. Requests/reminders follow `quarterly-input-request-plan.md` (manual sends).

Status key: ARRIVED = file in Inputs, not yet loaded; LOADED = pasted by Hartmut; CHECKED = verified by Claude; WAITING = not received.

## A. Inputs (the Model Update sheet rows, plus the AUK dividend vector in row 18)
| # | Model tab / location | Source | Q3 file | Status 10/27 | Check at the end |
|---|---|---|---|---|---|
| 1 | Assumptions inputs (transaction, scenario, valuation) | Hartmut | n/a | TODO (see section B) | dates, FX, cadence consistent with 9/30 |
| 2 | Assumptions: unrealized gains AAC/AUK (C20, C23) | Rob Eisman, ATBV dashboard; Lisa Blatt breakout | `RE_ Q3 2026 Corporate Model - ATBV AUK _ AAC breakout (as of 9_30_2026).msg` (Lisa's breakout); dashboard not seen | PARTLY ARRIVED | tie to dashboard; AAC/AUK split |
| 3 | Assumptions Vectors row 41, AFS cash flows | Gene Priemyshev | AFS loan amort 3Q26 | WAITING | first period = Q4 2026; sum vs Q2 file |
| 4 | Assumptions Vectors rows 71-74, AAC capital assumptions | OCI Capital Model (own cycle) | `OCI_Capital_Framework_9.30.2026_OCI_Draft.xlsx` | ARRIVED 10/27; CHECKED vs OCI Opex/Inv Mgmt/LAE sheets: 2026+ values unchanged from Q2; TODO change stub E71:E73 from *2/4 to *1/4 (only Q4 remains) | opex/investment mgmt/LAE rows non-blank |
| 5 | Assumptions Vectors rows 83-84, RAPL Base and MH Lower | OCI Capital Projection Model (own) | `OCI_Capital_Framework_9.30.2026_OCI_Draft.xlsx` (RAPL; Q2 also used the GAAP Cashflow projections file, not seen yet) | PARTLY ARRIVED | MH Lower below Base each year |
| 6 | Assumptions Vectors rows 78-81, D:AL, net par run-off by currency | to be confirmed | `Net-Par-Runoff 2026 Q3.xlsx` (630 rows, quarterly from 2026 Q3, currencies USD/GBP/EUR) | LOADED by Hartmut 10/27 (Claude check pending on the saved file; expected USD 9/30 = 7,940.39, GBP 5,111.72, EUR 685.72, AUD 455.96)  EUR/AUD question resolved 10/28 | values = local currency $mm, no FX conversion; year-end 2026 onward |
| 7 | AAC IS, AAC CF, AUK IS, AUK CF historical | AAC Stat financials; Sachin Patel for AUK | AUK Historical Data 2026 Q3; 3Q26 cash flow | WAITING | Q3 column added; YTD = sum of quarters |
| 8 | AAC Other, Other Expenses detail | Carla Dickens | `09302026 Details of Other Expenses STAT.xlsx` | ARRIVED | total ties to the STAT TB other expenses |
| 9 | AAC Other, Other Liabilities detail | Carla Dickens | `09302026_Details of Other Liabilites STAT.xlsx` | ARRIVED | total ties to the STAT TB other liabilities |
| 10 | USD Curve (whole sheet) | OCI Capital Model (own) | `OCI_Capital_Framework_9.30.2026_OCI_Draft.xlsx` | LOADED (model USD Curve already has LOAD_DATE 9/30/2026, 359 rows) | curve dated 9/30/2026 |
| 11 | CORE (whole sheet): losses, UPR, installment premiums | CORE / old model | `2026 Q3 Base - STAT Corporate Model V21_S1 v3.xlsm` | ARRIVED | first projection month is Oct 2026; UPR rolls from 6/30 |
| 12 | CORE: AUK losses (subrogation recoverable) | Andrew Douce | `EIB + A5 Schedules - Sep 2026 Subrogation Recoverable.xlsx` | ARRIVED | AUK BS subrogation recoverable 7,353 (GBP 000) |
| 13 | Opex AAC, Opex AUK (whole sheets) | Carla Dickens | `OPEX Budget 2026.xlsx` | ARRIVED 10/27; CHECKED: totals equal the model sheets (AAC opex 30,398,231; AAC investment 14,183,724; AUK 7,572,993), unchanged vs Q2, no paste needed | none |
| 14 | AUK Balance Sheet (whole sheet) | Andrew Douce | `AUK_BSheet_Sep26.xlsx` | ARRIVED | Total assets 737,822; equity 598,182; Dec-25 column unchanged (705,325) |
| 15 | AAC_2026Q3_ASSETS*/LIAB* (5 tabs; rename from 2026Q2) | Kenya Rourk | AAC STAT TB 09_30_2026 | WAITING | assets = liabilities + surplus; tab names and formula references renamed |
| 16 | AAC_STAT_VAL | OCI Capital Model (own) | `OCI_Capital_Framework_9.30.2026_OCI_Draft.xlsx` | ARRIVED 10/27 | Stat BS assets tie to TB |
| 17 | AAC_CF and AAC_Holdings | Kristine McKay | Gordian 3Q26 Values | WAITING | holdings market value vs Assumptions rows 19-26 |
| 18 | AUK dividend scenarios (vector) | Alan Dee | `AUK Dividend Scenarios Jun26 data.xlsx` | DECIDED 10/27: keep the June file this quarter (no new file) | vector unchanged from Q2; TODO item on a new vector dropped for Q3 |

Other files in the Inputs folder not on the Model Update list: `5.4.5 Historical OPEX - Sep 2026.xlsx` (actual expenses by quarter, updated 10/20; use for the AAC IS/CF actuals if needed), `GAAP Cashflow 3Q 2026 Capital Projections v0.91.xlsx` (RAPL source, row 5 above; Hartmut says RAPL is already updated), Lisa's ATBV AUK/AAC breakout email.

## B. Roll-forward items inside the workbook (to confirm when opening it)
- Assumptions C6 As of Date to 9/30/2026; Initial cadence and First Year Months (was 6 at Q2) set for the 3Q start; Start year annual reporting.
- Assumptions FX table (rows 28-31): add the 9/30/2026 rates (GBP, EUR, AUD).
- Assumptions investment table (rows 19-26) and unrealized gains/deferred fees (C20-C25) from Gordian and the dashboard.
- Assumptions C38 (ASBV accreted price of AAH-owned SNs) and C34 (minimum AUK surplus) re-check.
- Rename tabs AAC_2026Q2_* to 2026Q3 and make sure every formula follows.
- Model Update sheet: new As Of Date (9/30/2026), received dates, file names, status.
- Hartmut's TODO: reduce required cash on AAC to $10M; work in the new AUK dividend vector.
- Do not re-run the old scenario macros before the inputs are in; v1.66 of modSMScenarios is the current one. Exchange-gain tax is left as it is (decision 10/27).

## C. End-of-update checks (Claude does these on the saved Q3 file)
1. Every Model Update row has the 9/30/2026 as-of date, a received date and a file name.
2. Balance checks: AUK BS, AAC Stat BS, AAC Eco BS, AUK Eco BS tie out.
3. No stale 6/30 values: compare each pasted tab with its Q2 counterpart (first/last dates, totals) and flag any unchanged block.
4. Cash flow roll: Q3 actuals replace the Q3 projection in IS/CF; Q4 2026 onward are projections.
5. No Excel errors (#REF!, #VALUE!) and no circular references (full dependency scan as done for v1.39).
6. Headline movement vs Q2: ATBV, ASBV, excess capital, AAC IRR/MOIC; explain each large move.
7. Rebuild the quarterly report deck (`aac-quarterly-model-report` skill) and the senior-management scenario runs only after 1-6 pass.

## D. Claude check of the saved Q3 file (10/28, file "2026_Q3_AAC_financial_model_v1.54.xlsm", cached values)
OK: Assumptions D6=9/30/2026, D10=3, D13 SN interest 620.414 (P&I 1,139.649 ties to AAC Capital row 26), FX I28:I31 (GBP 1.3258, EUR 1.1324, AUD 0.6944), D34 74.2448; Assumptions Vectors D5=9/30, E71:E73 halved (*1/4), net par rows 78-81 equal the Q3 file (USD 7,940.39; GBP 5,111.72; EUR 685.72; AUD 455.96); AUK Balance Sheet loaded (assets 737,822; equity 598,182); CORE loaded (2026 premium 2.04 vs 4.31); USD Curve LOAD_DATE 9/30/2026; Periods/AAC Other timelines rolled; balance checks tie (AAC Stat BS, AAC Eco BS, AUK Eco BS, AUK GAAP BS); no new Excel errors (48 #N/A in AAH BS and IRR and 1 in AAC_CF exist in Q2 too).
PROBLEM: 'AAH BS and IRR' loses the 6/30/2026 column, so the Q2 SN purchases (rows 70-74, $37.3M, Qtr-end CF 6/30/2026) are in no IRR flow. XIRR shows 15.83% / MOIC 2.13x; with the -37.3 at 6/30/2026 it is 14.48% / 1.99x (Q2 was 15.2% / 2.05x). Fix needed (extra column or SUMIFS range in G28).
NOT YET LOADED (still identical to Q2): AAC_2026Q2_ASSETS/ASSETSW/ASSETS_IN/LIAB/LIABW (Kenya TB; tabs not renamed; AAC Pro-forma and ATBV Tie 'Q2 2026' column still 6/30), AAC_STAT_VAL (OCI file; Model Update row says 'not requested'), AAC_CF and AAC_Holdings (Gordian), Opex tabs (unchanged by design), unrealized gains/deferred fees C20:C25 (Rob's dashboard / Lisa's breakout), Assumptions Vectors row 41 AFS (Gene), AUK/AAC IS+CF historical (Sachin/Stat), AUK dividend vector (June kept).
Model Update sheet: row 4 (Assumptions user inputs) still 6/30 as-of; rows 6,7,11,19-22 still Q2 dates/status; row 20 AAC_STAT_VAL should be Q3.

## E. Claude re-check 10/28 (second save, file 1bba5d94)
OK now: AAH BS and IRR has the 6/30/2026 column again (-37.3), XIRR 15.09% / MOIC 2.05x (Q2 15.2% / 2.05x); Model Update row 4 and row 20 updated to 9/30; unrealized gains and deferred fees loaded (AAC -33.576 / 1.268; AUK -2.203 / 5.961); AAC_STAT_VAL loaded (243 rows vs 249 in Q2); balance sheets still tie (Stat, Eco, AUK Eco, AUK GAAP); no new errors; AAC minimum cash already 10 from 2024 (unchanged from Q2).
PROBLEM: AAC_Holdings columns A:Y and AAC_CF are still the 6/30 Gordian data, but Holdings columns Z:AA (STAT BV/MV) now look up the new AAC_STAT_VAL. Securities not in both come out as 0, so the Assumptions investment table (rows 19-26) fell from carry 1,626.6 to 1,408.3 and market 1,630.2 to 1,376.1, and AAC Pro-forma Working Capital bonds shows -218.3 (was -0.01), cash +168. Fix: load the Gordian Q3 holdings and cash flows (Kristine).
STILL OPEN: Kristine McKay's Gordian Q3 files (AAC_CF cash flows and AAC_Holdings holdings, same file; blocks the investment table and the pro-forma check), Kenya TB (5 tabs, rename), Gene AFS row 41, Sachin historical IS/CF, Model Update rows 6,7,11,19,21,22 (Q2 dates/status). Net par EUR/AUD question RESOLVED 10/28 (nothing to ask).

## F. Update 10/30
Gene's AFS file (AFS_Loan_Amort_3Q26) received and formatted: paste block in AFS_row41_Q3_paste.xlsx for 'Assumptions Vectors'!E41:AL41 (total 30.8 vs 39.5 in Q2; 2028-2032 flows lower). Not yet verified in the saved model.
STILL MISSING: Rob Eisman's ATBV dashboard (unrealized gains C20/C23 and deferred fees were entered from Lisa's breakout; tie them to the dashboard when it arrives; Model Update row 6 still Q2); Kristine's Gordian files (AAC_CF, AAC_Holdings); Kenya's TB (5 tabs, rename); Sachin's AUK historical + AAC IS/CF history; Model Update rows 6,7,11,19,21,22.

## G. Update 11/6 (file 415c537f)
Gordian CHECKED OK: AAC_Holdings (239 rows, Sovereign mapped to Government Obligors, BV 1,720.16 / MV 1,686.58) and AAC_CF (15,495 rows, all as-of 9/30/2026, principal/interest sums equal Gordian, formulas I:N filled to row 15,496), named ranges AAC_Investment_Holdings $A$1:$AD$240 and Investments_Cashflows $A$1:$N$15496. Investment table carry 1,638.25 / market 1,604.67; pro-forma bond/cash adjustments cleared. Model Update rows 21-22 entered 11/5.
ASBV vs Finance (Lisa) table, 9/30/2026: model total ASBV 589.883 vs Lisa 562.629 (diff 27.25). Bridge: AAC equity +0.344 (ceded reinsurance premiums payable 0.344 counted twice: Carla's other-liabilities detail 2.679 already includes it and Pro-forma row 30 carries it); AAH SN ownership -8.096 (model 29.68% includes the CQS trade of 10/8/26, par 3.689, settling 10/9; at 9/30 par 150.421 = 28.97%); AAH SN price -4.126 (model 133% of par in Assumptions D38, Lisa 139.0% = 63.33% of P&I); AUK unrealized -0.718 (D23 -2.203 is GBP; USD -2.921 = x1.3258); loss reserve discount -15.696 (68.659 at D37 6.309%; Lisa 52.963 needs about 6.02%); expected losses +1.030 (model 16.625 vs Lisa 16.452 gross, 15.595 after her +0.857 adjustment). After these the bridge closes to 0.00. ASBV 'Check' row 30 holds stale constants (540.496).
STILL OPEN: Rob's dashboard (Model Update row 6 still Q2), Sachin historical IS/CF (row 11), ATBV Tie 'Q2 2026' columns, the ASBV fixes above, Model Update rows 6 and 11.

## H. Update 11/9 (file 4c4b8688, ASBV/ATBV reconciliation to Lisa)
Fixes done since 11/6: SN ownership (D38 0.6333 x par/P&I), AUK unrealized corrected: -2.203 is USD (Lisa's breakout), so -2.921 in her first ASBV table was a double FX conversion; F17 fixed; ATBV Tie sheet updated (paste file sent).
ATBV: model 914.278 (AAC -11.209, AUK 925.486) vs Lisa 914.386 = -0.109, ties.
ASBV: model 578.934 vs Lisa 563.348 (11/2 e-mail) = +15.586. Loss reserve discount line 68.659 vs 52.963 (+15.696); expected losses -0.108; AMPS -0.011; owned SN +0.007; rounding ~+0.003.
Deck: AAC_ASBV_Reconciliation_Q3_2026.pptx (4 slides) delivered 11/9.

## I. Update 11/11 (ASBV loss-reserve line: root cause found, fix TABLED)
Cause of the ~15.7 gap: the model's CORE loss vector is the policy-level STAT run with COFINA (26827BE) at its worst case (Stress: $184mm over 2047-2054) while Finance/recorded STAT has COFINA at Base ($51.6mm in 2030). PR Highways 1998 (24623BE) at Stress is also what the recorded STAT run uses, so that one is correct. Lisa's file ties to the policy-level file (LOSSES_DATA_1586) in every year (Cahflow + Remediation), her 52.963 = recorded reserve 499.090 less PV at 6.309% 446.127 (not additive; the 41.752 cell is the QoQ change); 6.309% is the 9/30 BBBI yield (6/30 was 5.268%; Kristine's "6/30" label is a typo). Model structure item: row 31 also adds back the non-defaulted PV (-0.6).
Model fix designed, NOT applied (tabled 11/11 at Hartmut's request): `claude/modASBVStat.bas` (ASBV_InstallFromFile) reads LOSSES_DATA directly, builds Losses rows 34-48 (STAT-basis PV with mid-year timing 0.5, calibration, STAT/CAPITAL toggle in C25) and repoints Losses row 31; expected 9/30 result about 52.3 vs Finance 52.963, total ASBV about 563.2 vs 562.6 (set Losses!C24 = 0; NC return-premium add-back 3.735 in C48, Finance item not in the loss file). Design note: `claude/asbv-stat-basis-directions-2026-11-11.md`; findings: `claude/lisa-asbv-review-2026-11-11.md`.
State of the last saved model he sent (v1.55, file 595006a1): rows 34-43 and the toggle are in, ASBV_STAT_CF points to Losses C46:AY47 with an earlier vector, row 38 still the true-up version; ASBV total there 577.886 (loss line 67.611). Until the fix is run, the model keeps the capital-basis loss line (68.06 defaulted-only) and ASBV about 578.
Open if resumed: run the macro on a copy, set C24 = 0, decide on C48, confirm each quarter with Finance which policies are recorded at Stress (macro constant STRESS_POLICIES), re-run the senior-management scenarios afterwards (ASBV-based exits shift about -12 to -13 at 2030). Questions for Lisa (ask, do not accuse): confirm 6.309% date/source and the +104bp move; how the 3.735 NC add-back is treated; whether COFINA is Base in the recorded STAT run.
Other older open items: D37 source/date documentation; AUK D25 deferred fees currency; ATBV tab contingency reserve staleness; ticking fee and H28 facility tweaks; Rob's dashboard and Sachin's historical data still missing.
