# Simplified AUK Model for Chairman/Greg — Plan & Status (updated 2026-09-03)

## The ask (email, forwarded by Hartmut)
Create and share a simplified AUK financial model with:
(a) last 3-5 years of historicals
(b) next 3-5 years projected, in summary format, for Greg
Requirements: simple to view; matches the quarterly AAC model Hartmut maintains; annual format (not quarterly).

Hartmut's decisions: 5 years back / 5 years forward (FY2021-FY2030); US GAAP/economic basis (AUK's filings turn out to already be UK **GAAP** filings, not Stat — so no GAAP/Stat basis mismatch to manage); Hartmut will supply the last 3-5 years of AUK UK GAAP filings; deliverable = both the in-model tab AND a separate one-page export for Greg.

## What already exists in the v1.36 model
A full AUK sub-model already lives inside the corporate model (`AUK->` section): `AUK Pro-Forma`, `AUK Eco BS`, `AUK GAAP BS`, `AUK IS`, `AUK CF`, plus AUK rows inside `ATBV`, `ASBV`, `AAC CF`. `AUK GAAP BS` already carries FY2022-FY2025 actuals; `AUK IS`/`AUK CF` only carry FY2025 actual + 2026 YTD (the real historical gap, to be filled from Hartmut's UK GAAP filings for FY2021-FY2024, and FY2021 balance sheet too). Projections already run annually to 2047+ wind-down.

## Built: `AUK Summary` tab (delivered as a standalone companion file)
Built the full annual summary tab: Balance Sheet (Total Cash & Investments, Total Assets, UPR, Total Liabilities, Policyholder Surplus/Equity, Net Insured Exposure), Income Statement (Premiums Earned, Net Investment Income, Total Revenues, Total Expenses, Net Income), Cash Flow (Net Cash from Operations, Dividends Paid to AAC), and Valuation (ATBV, ASBV — model only computes these from Q2 2026 forward, flagged accordingly). Columns FY2021-FY2030; live formula links (green) to the existing AUK GAAP BS/IS/CF/ATBV/ASBV tabs for every year the model already covers; yellow "TBD" placeholder cells (with a comment noting exactly what's needed) for the pre-2025 IS/CF actuals and FY2021 balance sheet, awaiting Hartmut's UK GAAP filings.

**Important delivery-mechanism finding:** round-tripping the full 3.5MB/115K-formula/49-sheet .xlsm through openpyxl (to hand back a complete modified copy) silently stripped chart styling/rels, ~20 sheets' worth of review comments and their VML anchors, an embedded image, and every sheet's print settings — unacceptable for Hartmut's live, actively-maintained board model. Instead, the new tab was built as a small standalone `.xlsx` (`AUK Summary tab (to insert into corporate model).xlsx`) for Hartmut to bring in himself via Excel's native **right-click tab → Move or Copy → to Book: [his model] → Create a copy**, positioning it after `AUK CF` and before `Inputs->`. This is a zero-risk, ~10-second operation in real Excel; formulas referencing sheets by name (e.g. `='AUK GAAP BS'!G14`) resolve correctly against the destination workbook's identically-named sheets. The model's `fullCalcOnLoad` is already `True`, so everything recalculates automatically on open — no separate recalculation step needed.

## Still open / next steps
1. Hartmut sends the AUK UK GAAP filings (FY2021-FY2024, ideally also confirming FY2021 balance sheet) so the yellow TBD cells can be filled with real figures.
2. Once the tab is inserted and confirmed correct in the live model, extend/add a sibling to the `aac-quarterly-model-report` skill so it reads this exact tab and produces the polished one-page PDF/PPT export for Greg each quarter (deliberately sequenced after the tab is finalized, since the skill should key off the tab's final row layout).
