# AUK Sale Analysis dashboard: SN contribution assumptions (model v1.39, 10/6/2026; updated for v1.41 on 10/13/2026 and v1.42 on 10/14/2026, see the last sections)

Dashboard has 4 tabs: 1 AUK standalone DDM, 2 AAC capital impact, 3 AAH acquirer IRR, 4 Surplus Note repurchases. Buyer is American Acorn Corp (sub of AAH); "AAH" only on Tab 3 and Tab 4 ownership.

## Consideration (always cash + SN)
- AAH SN holding: 28.97% of $519.235mm third-party SN (factored par $150.42mm); cost $198.37mm = 131.9% of par = 62.12% of P&I; P&I-weighted purchase date 1/30/2026 (12 trades, 11/5/2025 to 9/29/2026).
- BW/IP New Mexico (2 trades, 5.72%, $29.68mm par, cost $40.66mm, 137% of par) is NOT in the model's AAH holding and is not contributed.
- Contribution price 140% / 150% of par = 63.01% / 67.51% of P&I at 12/31/2026 (P&I $1,153.689mm, factor 2.2219).
- Credit $210.59mm / $225.63mm; AAC retires $334.2mm P&I (SN balance $1,153.7mm to $819.5mm); discount to P&I $123.6mm / $108.6mm.
- Model cells ('AAH BS and IRR'): C32 ownership, C33 P&I holding, C34 avg price, C35 WA date, C43 contribution % of par, C44 % of P&I at sale.

## Data issues found
- SN Rollforward 2026 "ETD Purchase SN" ownership block: ESM row uses $141.3mm (market value) as par; true ESM par is $106.25mm (20.46%). MV @140/@150 for ESM and the block total are overstated.
- Exit-year sweep: the first saved run had 105 stale runs (7 No-Sale and the $345mm groups identical across exit years). After RunExitYearSweep was rerun with the stale check and saved (10/6/2026), all 301 runs are valid and match the main sweep at 2047/2047. The Tab 3 Exit-Year Timing card is on (294 slider combinations verified against the raw runs).

## Results (126 scenario runs, v1.39 at the 2047 exit; superseded by the 10/14/2026 section)
- Selling AUK lowered AAH XIRR vs no-sale in 98 of 120 sell combinations; the 22 exceptions were all "Scheduled, No Dividend After Payoff" (break-even about $355mm / $373mm back-ended at 140% / 150%; $392mm / $410mm front-ended). MOIC lower in all 120.

## Update 10/13/2026: model v1.41, single valuation basis, full sweep re-run
- Decision: AUK is valued on one basis before and after the sale. ATBV!C51 = 3.32% (closing calibration, (946.56 - 368.54) / 17,401); ATBV!C52 (AAC charge) and C53 (AUK charge) both equal C51. The split-charge machinery stays in the model but is inert. The price only changes the cash that moves; it does not re-mark AUK.
- Carried value of AUK in AAH: 665.2mm at 6/30/2026 and 689.9mm at 12/31/2026 (ATBV 936.9 less 3.32% of 7,436.1 net par), against a 405mm price. AAH combined (AAC + AUK - price) equals the no-sale total (439.2mm).
- Full sweep (RunFullAUKSweep) re-run and saved in v1.41: the main 126 runs are unchanged. At the 2047 exit AUK has fully run off, so valuation basis and method do not move XIRR (<0.1bp). The Exit-Year Timing card changed in 252 of 294 sell combinations (e.g. 345 / 1.4 / AAC 2030 / AUK 2030: 8.11% to 13.26%); no-sale exit-year XIRRs are unchanged.
- Single-basis XIRRs (saved scenario): no sale 14.96%; sale at 400mm Cash+SN 12.89%. The gap is cash drag: proceeds stay in AAC at about 5.4% and are not distributed. Open item: model the cash (dividend to AAH, surplus-note buyback, or stay in AAC).
- RunFullAUKSweep forced 'AAH BS and IRR'!C38 and C42 to 2047 and did not restore them (fixed in macro v2, which defaults to 2030).
- Dashboard (AUK Sale Analysis.html) rebuilt from the v1.41 data: new "AUK Valuation Basis in AAH's Return" card on Tab 3, a pointer note on Tab 1, and "v1.39" changed to "v1.41".
- Open: Model Checks baseline rows (ASBV row 34 re-baseline, stale row 30); VBA hand-back (remove Module2, test module, RefreshAllScenarios; keep modRunAUKScenarios).

## Update 10/14/2026: model v1.42, new net-par run-off, 2030 default, net-par valuation card
- v1.42: new net-par run-off loaded into 'Assumptions Vectors' rows 78-81 (D = 6/30/26, E..AL = year-ends 2026-2059, hardcoded local currency in $mm). 'Model Update' sheet rebuilt (18 rows, net-par line added). Source of the net-par file still "To be confirmed".
- Macro: modRunAUKScenarios_v2.bas (in the Q2 2026 folder and in this Project). RunFullAUKSweep now defaults both exit years (C38, C42) to 2030 and leaves them there (fixes the earlier 2047 leftover). It also captures ATBV rows 19, 33, 40 (all 48 columns) per scenario and a static net-par/charge/FX block. VBA is untested outside Excel but the sweep ran cleanly on 10/14/2026 (0 non-convergence).
- Sweep (v1.42, saved 10/14/2026): 126 main runs at 2030/2030 + 301 exit-year runs (2030-2047). Main equals exit-sweep at 2030/2030 exactly. Capital data (Tab 2) and Tab 1 AUK dividends are unchanged vs v1.41.
- Results at the 2030 exit: no-sale XIRR 15.04% (Scheduled and No Dividend After Payoff), 17.34% Accelerated (back-ended); sale at 405mm, 140%, % of ATBV: 12.92% / 15.61%. Selling lowers XIRR in all 120 sell combinations (-109 to -287bp at % of ATBV; -536 to -881bp at Dividend Accretion) and MOIC in all 120. Valuation method now matters (Dividend Accretion lowers XIRR by 347-737bp at 2030) because AUK has not run off; 2047 convergence was checked in v1.41 only. Price: -4 to -7bp per +10mm at % of ATBV, +19bp per +10mm at Dividend Accretion. 150% vs 140% adds 13-29bp (% of ATBV). Front-ended adds 19-42bp to Sell XIRR. Leave-one-out price interpolation error in XIRR: 4.7bp (Scheduled, No Dividend), 6.2bp (Accelerated), larger than in v1.41.
- No-sale XIRR by AAC exit year: 2030 15.04%, 2033 12.56%, 2036 11.59%, 2039 10.85%, 2042 10.39%, 2045 10.06%, 2047 9.90%.
- Net-par valuation (back-ended, Keep): combined value 400.0mm today (42.5% of ATBV 940.2mm) to 781.4mm at 2030 (67.7% of ATBV 1,155.0mm) and 1,422.6mm at 2036 (90.4%), first year at 90% is 2036; AUK alone 665.2mm today, 927.6mm at 2030 (82.4%); AAC alone is negative until the SN retire (about 2035). Net par runs off by 2055 (AAC) and 2047 (AUK).
- Dashboard (AUK Sale Analysis.html) rebuilt: new Tab 3 card "Valuation from Net-Par Run-Off, Now to the End" (entity Combined/AAC/AUK, case Keep/Sell, KPIs, ATBV/charge/value chart, value as % of ATBV with 90% line, annual growth chart, year table); exit-year card baseline and sliders default to 2030; cash-flow chart trims to the exit year; all result prose regenerated; "v1.41" changed to "v1.42". Published (same URL) and saved to the Q2 2026 folder. Skill updated (proposal).
- Open: ATBV row 41 growth divides by (opening value + dividend), which differs from a total-return convention in dividend years (ask Hartmut which to show); AAC dividend data in the card only covers 2026-2042; cash treatment of the 400mm proceeds; exit-price input proposal (not implemented); Model Checks baseline rows; VBA cleanup; provider of the net-par file; TODO.txt items (min cash 10mm, new AUK dividend vectors, AUK 7.4% yield, ASBV change, additional SN buyback).
