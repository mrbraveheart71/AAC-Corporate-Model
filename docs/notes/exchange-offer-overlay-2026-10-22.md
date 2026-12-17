# Exchange-offer overlay (strategies 4 and 5), 2026-10-22

Assumptions given by Hartmut: (1) pro rata across all holders; (2) debt counted at par; (3) interest cash-pay if AAC cash is available, otherwise PIK; (4) AAH holds the debt to maturity, or redeemed at 100 in exit cases.

Macro: modSMOverlays_v2.bas adds RunExchangeOverlay (sheet 'SM Exchange'). Deck pages 1, 6, 7, 8 updated; appendix pp. 24-27 relabelled as cash tender (outside raise).

Results (offline Python copy that reproduces the SM Tender grid; Excel run pending):
- Strategy 4 run-off IRR 10.9%-13.3%, MOIC 3.5x-4.4x; 60% price, 100% participation 13.3% (4.39x) vs 13.7% cash tender.
- 2030 exit estimate 17.5%-23.1%.
- No PIK in any cell; debt repaid 2034-35.
- Strategy 5 unchanged (AAH holds no SNs after the contribution).
- At 60% price and 0% participation no debt is needed, so exchange equals cash tender.
