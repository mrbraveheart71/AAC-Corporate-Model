# Native build of the AAH strategies: results and cleanup (2026-10-26, workbook v1.53 with Phases 1-5)

All five strategies now run natively (sheet 'AAC Senior Debt', AAH BS and IRR rows 86-109, scenario macro modSMScenarios v1.63).

## Tie-out to the overlays (native includes 21% tax on the exchange gain; overlays do not)
Run-off, 75% of P&I: EX4 q100/50/0 = 11.59 / 11.56 / 11.20 (overlay 12.09 / 12.03 / 11.51); EX5 q100/50 = 10.05 / 9.50 (10.72 / 9.80). Exit 2030: EX4X = 18.79 / 18.69 / 18.57 (19.64 / 19.42 / 18.92); EX5X = 15.90 / 14.84 (design differs: native sweeps XS before the exit). Facility runs (strategies 3 and 2b, draws 100-300) equal the overlay exactly (e.g. strategy 3 $150M 10.89%, 2b $150M 8.94%).
XS capital at close is exactly the $200M minimum in all runs (cash leg shrunk via X0 netting: 271.9 / 277.9 / 293.5 / 390.8 / 429.9).

## Dave's email 1 (native, 140% / 145% of par = 63.0% / 65.3% of P&I, $400M notes only, no cash)
No AUK: 11.3% IRR at both prices, 55.0% / 53.1% of SN P&I retired, notes repaid 2029 (140%) / 2028 (145%), $130M / $126M left after the close sweep. AUK $400M: 10.5% / 10.3%, notes repaid 2027, $19M / $15M left after close. AUK $350M: 10.65% / 10.47%, repaid 2028, $69M / $65M left.
Max-notes vs fixed mix: identical AAH IRR (unused XS repays debt at close anyway); only notes issued / cash split differ.
Email 2: the 42/58 split is cash/notes (293.5 / 400 pre-tax); after tax netting at q100 it is 271.9 cash / 400 notes (40.5% / 59.5%).

## Open items
Deck grid slides still show overlay numbers until RunSMGridOnly (110 runs, overnight) is run and the deck refreshed. Cleanup (delete overlay and regression sheets and the one-off modules) per Run_Guide_NativeBuild_P6.md.
