# Native build of the five AAH strategies — final state on model v1.54 and deck refresh (2026-10-27)

Model: `2026 Q2 AAC financial model_v1.54.xlsm` (all five strategies native: sheet 'AAC Senior Debt', AAH BS and IRR rows 86-109, price basis C57, mix override C58). Scenario macro: modSMScenarios v1.65 ran all 213 runs (1-103 core; 104-213 exchange grids). v1.66 (`claude/modSMScenarios_v1_66.bas`) skips the FAST cache for exchange runs.
Deck: `AAH_Strategic_Options_Oct2026_v2.pptx` (104 pages): new page 7 (notes-only exchange, no AUK) and page 10 (notes-only tender with the AUK sale, max-notes vs fixed mix); pages 2, 5, 6-9, 11-13 refreshed from the native runs; all version labels v1.54; cross-references renumbered. Appendix pages 28-31 and the "model vs earlier overlay" page still carry overlay numbers (no tax) and need a refresh from the grid.

## Headline numbers (taxed, 75% of P&I unless stated)
- Strategy 4 run-off 10.6-12.0% (MOIC 3.45-4.05x); 2030 exit 17.3-20.1%. Strategy 5 run-off 8.8-10.9%; exit 13.2-17.7%. Status quo 10.66% / 3.64x.
- Dave email 1, notes only $400M, 140% / 145% of par (63.0% / 65.3% of P&I): no AUK 11.31% / 11.30%, SN P&I retired 55.0% / 53.1%, notes repaid 2029 / 2028, third-party acceptance 30.4% / 27.5%. With AUK $400M: 10.48% / 10.30%, repaid 2027. AUK $350M: 10.65% / 10.47%, repaid 2028. AUK sale alone 8.90% ($400M), 9.09% ($350M).
- Dave email 2: 42/58 is cash/notes (293.5/400 pre-tax); after tax netting at q100: 271.9 cash / 400 notes (40.5% / 59.5%). Max-notes mix gives the same AAH IRR as the fixed mix (unused XS repays notes at close).
- Dave email 3 (2b $200M/$250M facility): with the SN contributed AAH needs about $143M cash; the rest of the draw is paid to AAH owners as a dividend ($57M at $200M, $107M at $250M). Facility rows equal the overlay exactly.

## Findings and decisions
- Stale cached X0 in main-sheet runs 70-74 (FAST cache); fixed in macro v1.66 (not used in the deck).
- No SD_Gain_Excl tax switch in the workbook (older Phase3_Setup was run), so runs 99-103 equal the taxed runs. Decision 2026-10-27 (Hartmut): leave the tax as it is for now.
- Dividend Goal Seek flags: 23 of 103 core runs and 32 of 110 grid runs, none in exit runs; no SN-sizing failures.
- Cleanup (Phase 6) still to run: Cleanup_Sheets then Cleanup_Modules after the macro v1.66 re-run.

## Deck build method (for the next refresh)
python-pptx edit of the prior deck: grid results exported from 'SM Grid Runs' (key 'strategy|exit|price|participation'), tables filled cell by cell, new slides cloned from the strategy 4 page chrome, page numbers = slide index minus 1, static cross-references remapped when slides are inserted, render with soffice and check text fit.
