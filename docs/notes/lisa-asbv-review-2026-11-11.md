# Lisa's 3Q26 ASBV package vs. Corporate Model (reviewed 11/11/2026)

Files: ASBV_Calculation_9.3026.xlsx, 3Q26_Loss_Resserve_ASBV_adjustment.xlsx, Expected_Losses_ASBV_Adjustment_3Q26.xlsx. Model: v1.55.

## Bottom line
Total ASBV: Lisa 562.6 vs model 578.9 (gap ~16.3). ~15.6 of it is the loss-reserve discount line. Everything else ties closely.

| Line ($mm) | Lisa | Model |
|---|---|---|
| Loss reserves at market rate (BBB) | +52.963 | +68.659 (defaulted-only +68.059) |
| Expected losses, non-defaulted | -15.595 | -15.703 |
| Net of the two | +37.4 | +53.0 |

## Findings
1. Lisa's 52.963 is the TOTAL adjustment, not additive: recorded STAT reserves 499.090 (5.1%) minus PV at 6.309% 446.127 (cash flow 504.932, remediation -62.540, NC return premiums add-back +3.735). The 41.752 "Change to discount rate" cell is just 52.963 minus the June line (11.211), a QoQ variance. No double count in her file.
2. 6.309% / 116.8bp is the 9/30 BBBI yield (6/30 was 5.268%, G-spread 100.2 in her Approximation sheet). Kristine's e-mail label "6/30" is a typo. The move is +104bp in one quarter; worth a sanity check because it drives ~$54mm.
3. Model structure issue (small, ~0.6): model row 31 = (defaulted + non-defaulted at stat) minus (same at BBB) = 68.659. Non-defaulted flows were never in STAT equity, so only the defaulted piece (500.028 - 431.969 = 68.059) should be added back; non-defaulted is then deducted at BBB (15.703). Correct model net = 52.4, not 53.0.
4. Main gap (~15mm) is the cash flow vector, not the rate. Model defaulted flows (Losses rows 9+11, from Data Import / CORE sheet) sum to ~1,003 undiscounted; Lisa's Cahflow is 950 gross / ~873 net of remediation and recoveries. Model has ~+120 in 2049-2053 and larger 2047/2048 (96/138 vs her 48/113), where Lisa's file has ~0; model has much less in 2027-2030 (2030: 8 vs 68). Implied sensitivity: model ~$57mm per 100bp vs Lisa ~$46mm. Both tie to recorded reserves at the STAT rate. 2037 (~452) and 2038 (~83) agree.
5. Expected losses: her duration approximation (duration = LN(undisc/disc)/LN(1.051), PV = undisc/(1+6.309%)^duration) gives 15.595 vs model 15.703. Immaterial.
6. Check: model ASBV_LR_Discount_Rate_Adj (4.2bp earlier noted) is ~$2mm if actually non-zero.

## COFINA hypothesis (user, 11/11): model loss vector = COFINA worst scenario for capital-model run-off
- Lisa's Cahflow is 100% STAT scenario. COFINA (26827BE, Puerto Rico Sales Tax Fing Corp, scenario ID 1) is ONE flow: $51.6mm in 2030 (net STAT PV 44.1). Other scenario-1 policies: PR Hwy&Trns 1998 (24623BE, 30.7, mostly 2036 21.2), Nevada Dept Bus & Industry (24.2 over 2027-2040).
- Model's 2030 flow is only ~8 vs Lisa 68.4, i.e. the 51.6 COFINA lump is not in the model at 2030, and the model has ~+190 more in 2047-2053 (COFINA bonds are long-dated to the 2050s). Pattern fits a worst-case COFINA run-off re-timed to maturity, but this is inferred from aggregates; the model only has pasted annual totals (CORE sheet, source '2026 Q3 Base - STAT Corporate Model V21_S1 v3.xlsm'), no policy detail.
- Oddity: model PV at 5.155% = 500.0 vs recorded 499.9, so the vector is calibrated to recorded reserves even though nominal is ~130 higher (later timing). Confirm in the CORE file which scenario selector is set for COFINA.
- Test: switch COFINA in the CORE source to the STAT scenario (51.6 in 2030), reload CORE, re-read Losses row 31. If hypothesis holds the ASBV line falls toward Lisa's ~53.
- Principle: the ASBV add-back adjusts recorded (STAT) reserves, so the 9/30 tie-out should use STAT flows; the capital-model run-off vector is fine for forward projections but overstates the discount benefit at 9/30 by ~15 (longer tail).

## Open questions for Lisa (ask, do not accuse)
- Confirm her Cahflow tab is STAT scenario for all policies (COFINA = $51.6mm in 2030) and which scenario Kristine/CORE uses for COFINA.
- Are remediation and NC return premiums netted in the Cahflow tab per year or only in the PV (B3, B4)?
- Confirm 6.309% date/source and the +104bp move.

## Model to-do
- Fix ASBV line to defaulted-only (-0.6).
- Decide: reconcile 9/30 ASBV on STAT flows (COFINA lump) or show the ~15 as a labelled scenario difference vs Finance.
