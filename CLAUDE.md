# AAC Corporate Model (quarterly update, scenarios, report)

Project for the AAC Corporate & Capital Model workbook (`<yyyy> Q<n> AAC financial model_v<x.xx>.xlsm`): the quarterly input update, ASBV/ATBV reconciliation, senior-management / AAH strategy scenarios, and the quarterly report deck. History from the claude.ai project is in `docs/notes/` (change logs, results, plans, the Q3-2026 update tracker).

## Hard rules
- **The .xlsm is the book of record.** Never edit it with scripts and never save it through openpyxl (VBA and formulas would be lost). Scripts open it `read_only=True, data_only=True` (cached values). Recalculate and save in Excel first.
- The workbook must have **no circular references** (iterative calc OFF). Known fix in `docs/reference/model_notes.md`.
- **OneDrive quarter folders are READ-ONLY sources** (`...\Oaktree and OCI Reporting\Corporate Model\Q<n> <yyyy>\`). Work on copies in `quarters/<Qn-YYYY>/`, write outputs only to `outputs/`. Never modify, move or delete anything in OneDrive.
- No number is computed in a report builder: everything is extracted from the model, labels and date headers, never fixed cell addresses. Any extractor warning stops the build.
- The quarterly update is **manual**: Hartmut pastes each input and ticks the Model Update sheet; Claude tracks and checks (`docs/notes/q3-2026-update-tracker.md` is the pattern: inputs A, roll-forward items B, end checks C). Do not re-run scenario macros before inputs are in.
- Run untrusted inputs with `python -I`. Never ask for or handle passwords or tokens.
- Git on the UNC share: `-c safe.directory='//stgaacfilesp01.file.core.windows.net/aac-dept/Risk/ABKMBS/Projects/AAC-Corporate-Model'` per command; do not change global git config. Commit and push only when asked.

## What is here
- `scripts/extract_model_data.py`, `make_charts.py`, `build_deck.py`: the quarterly report (14-slide deck). Workflow in `docs/skill-aac-quarterly-model-report.md`.
- `docs/notes/`: change logs (v1.40-v1.51), scenario specs and results, native-build design (strategies 1-5), ASBV vs STAT basis, SN tender analyses, input request plan, Q3 tracker.

## Missing (not in the zip; ask the user)
- `assets/template_q2_2026.pptx` (approved house-style template, needed by `build_deck.py`) and `scripts/run_all.sh`.
- VBA modules referenced in the notes (`modASBVStat.bas`, `modSMScenarios`, `modRunAUKScenarios_v3`, `modNativeBuild_P1.bas`): they live in the workbook; export copies into `vba/` if they should be version-controlled.
- Python scripts for the input checks (the tracker's checks were done by Claude interactively, not by script).

## Next (platform)
Quarterly console like the OCI one (inputs tracker from the Model Update sheet, end-of-update checks C1-C7 as code, report build), `validate_extract.py` for the report data, shared `aac_common` in AAC-Console, and the shared-data export to the other projects.

## Corporate console (built)
`python scripts/corp_console.py [--quarter Q4-2026] [--port 8771]` or double-click `Start Corporate Console.bat`.
- **The Excel model is never touched.** The console copies the model to a temp folder and the scripts open only that copy (`openpyxl read_only`, cached values). The model's SHA-256 is recorded before and after every step; a change during a step raises a red alarm. No upload feature: the model stays in OneDrive.
- Steps: setup (quarter, model, Inputs folder, prior Final) -> tracker (reads the model's `Model Update` sheet and checks the files exist in Inputs) -> manual roll-forward items (you tick them after doing them in Excel) -> extract (report data for model and prior) -> checks C1-C6 (`scripts/model_checks.py`) -> deck (needs `assets/template_q2_2026.pptx`).
- Checks: C1 Model Update rows current; C2 balance-check rows zero (Stat, Eco, AUK Eco, AUK GAAP); C3 whole-sheet loads differ from prior quarter (stale data); C4 Periods dates; C5 no new Excel error cells vs prior, 'AAH BS and IRR'!C44 closed-form formula; C6 headline movement. Circular references cannot be proven from cached values: item 8 of the manual list.
- Outputs go to `quarters/<Q>/outputs` (git-ignored). Status in `quarters/<Q>/console_state.json` feeds the AAC Console hub card.
- Pick the prior-quarter **Final** model, not a working copy: the Q2 v1.54 working file already carried Q3 values (identical USD Curve, same IRR/MOIC).

## Input writes are allowed (rule adopted 2026-12-18)
Code may write **input data** into Excel workbooks, under these conditions: (1) only into a **new copy**, never the original, a prior-quarter file or a OneDrive/SharePoint source (new versioned file, never overwritten); (2) only into the ranges listed in the model's input map (`config/input_map.json` where it exists); (3) a **diff guard** proves nothing else changed (other package parts byte-identical, no cell outside the map differs, formulas never overwritten); (4) edited at XML level or through Excel itself, never saved through openpyxl; (5) values only, from files whose SHA-256 is recorded; (6) recalculation, saving as the next version, judgment calls, review and sign-off stay with the user in Excel; (7) every loader is backtested against a hand-loaded quarter before it is trusted. This replaces the older "never edit the workbook with scripts" wording wherever it appears for inputs; everything else in the hard rules stands.

### Input loaders (built 2026-12-18)
- `scripts/xlsx_input_writer.py` (XML-level writer + diff guard), `config/input_map.json` (the only places code may write), `scripts/load_usd_curve.py` (USD Curve from the OCI model, columns A:E, 358 rows; validates header, one USD curve id, load date = quarter-end, extent = the named range `USDRate`, newer than the model's current curve), `tests/test_input_writer.py` (synthetic workbook).
- Console step `2a load_usd` (optional): writes `quarters/<Q>/work/<model>_w<n>.xlsm`; you open it in Excel (fullCalcOnLoad is set), check it and save it as the next version yourself, then pick it as the model in step 1.
- Backtest done 2026-12-18: the Q3 OCI Draft curve loaded into a copy of the Q2 v1.36 Final reproduces the hand-loaded Q3 v1.56 `USD Curve` A:E exactly (358 rows); 304 package parts byte-identical; Excel opens the copy and `USDRate` has 358 rows. Next loaders (same pattern): AUK Balance Sheet, Net par rows, AFS row 41, CORE, Opex, AAC_STAT_VAL.
- **AUK Balance Sheet loader** (`scripts/load_auk_balance_sheet.py`, console step `2b load_auk`, optional, chains on the USD-curve copy): writes only column E rows 3-44 of sheet `AUK Balance Sheet` (date, unit line, every figure and total; source row r -> model row r+1) from the AUK CFO file `AUK Balance Sheet <Mon> <yy>.xlsx` (Sheet1, not the `AUK_BSheet` 7 BS pack, whose short-term investments / cash split differs). Labels and the prior year-end column G are checked, not written (labels equal, G within 0.01, same date); source must foot and balance; model's current date must be older than the quarter-end. Sheet holds values only (no formulas).
- Backtest 2026-12-18: Q3 AUK file loaded into a copy of the Q2 v1.36 Final reproduces the hand-loaded Q3 v1.56 sheet (only float-noise 1e-12 at one cell); 304 parts identical; Excel opens it (E26 = 737,821.86). Refuses: model already at Q3, wrong quarter, wrong source file.
- **STATUS: backtested on Q3 only. NOT PROVEN until it runs on the real Q4 files (user decision 2026-12-18: test loaders in Q4).** Q4 test checklist: (1) run the loader on the real Q4 model copy and AUK file; (2) open the `_w<n>` copy in Excel, recalc, confirm AUK Eco BS / AUK GAAP BS balance checks tie and total assets/equity equal the tracker figures; (3) compare with a hand load of the same sheet; (4) record the result here.
