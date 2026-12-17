# ASBV loss-reserve line on STAT basis - final design (11/11/2026)

Input: ONLY the policy-level file LOSSES_DATA_<run>.xlsx (run 1586, 9/30/2026). No extra sheet, no Finance cash flow file.

## Findings
- Model CORE loss vector = STAT run with COFINA (26827BE) at Stress. PR Highways 1998 (24623BE) at Stress is what Finance's recorded STAT run also uses (correct in model). Only COFINA differs: Finance/STAT $51.6mm in 2030; model $184mm 2047-2054.
- STAT vector = file Net, Defaulted, Base for all policies except 24623BE at Stress. Equals Finance Cahflow + Remediation in every year (total 870.2).
- The file's own PV_AMT = year-end timing at 5.1% (verified exactly, e.g. COFINA Base 41.79). Model annual columns are year-end too (Q4'26 + 2027 quarterly, 2028+ annual). Finance discounts dated flows, so year-end timing understates PV by ~12 and distorts the ASBV line. Mid-year timing (flows 0.5 yr before period end) reproduces Finance's PV: PV@5.155% 501.4 vs dated 501.3.

## Method (Losses sheet only)
Adjustment = recorded reserve (C12) - PV at BBB rate of STAT flows x (1+r)^0.5 (mid-year shift). Rows 34-43 as before; C44 shift 0.5; C48 NC return premium add-back 3.735 (Finance item, 10/1/26, not in loss file; set 0 to drop). Row 31 = IF(ASBV_Loss_Basis="CAPITAL",C40,C39).
Expected 9/30: C36 ~501.4, C37 ~447.6, C38 ~-1.5, C39 ~52.3 (Finance 52.963, diff ~-0.7) with Losses!C24 = 0 (6.309%); with C24 = 0.00042 about 54.1. Without the NC add-back about 56.1 (+3.1).
Total ASBV ~563.2 vs Finance 562.6 (remaining: Finance AUK unrealized double FX +0.7, expected losses -0.1).

## Macro
modASBVStat.bas: ASBV_InstallFromFile (asks for the LOSSES_DATA file, aggregates, builds rows 34-48, names, row 31). ASBV_UndoStatBasis restores row 31.
STRESS_POLICIES constant (default 24623BE) must be revisited each quarter against Finance's recorded scenario.
