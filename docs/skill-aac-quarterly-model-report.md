---
name: aac-quarterly-model-report
description: Build the quarterly AAC Corporate & Capital Model Review PowerPoint (14 slides, house style) from the AAC .xlsm model - extracts figures by label, draws the five charts, edits the approved template deck, and QA-renders it. Use when asked to produce, refresh or regenerate the quarterly AAC / Ambac management report from a new model version.
---

# AAC quarterly model report

Turns the quarterly **AAC Corporate & Capital Model (.xlsm)** into the 14-slide management deck
"Corporate & Capital Model Review" in the approved house style. Everything numeric and every
sentence of narrative is generated from the model; the Q2-2026 final deck is the style template.

## Hard rules
1. **Never save the live model through openpyxl.** Scripts open it `read_only=True, data_only=True` (cached values only). Make sure the model was recalculated and saved in Excel before extraction.
2. The model must contain **no circular references** (iterative calc is OFF). If Excel warns about one, stop - see `reference/model_notes.md` (known cause: `'AAH BS and IRR'!C44`, closed-form fix there).
3. Nothing is sent or published from this skill. Output is a local .pptx for the user to review.
4. Read the `warnings` printed by the extractor. Any warning means a label moved or a check failed - resolve it before building.

## Workflow
Inputs: the model file (e.g. `2026 Q3 AAC financial model_v1.40.xlsm`), its version number, and the report month.

```bash
S=<skill dir>
python3 -I $S/scripts/extract_model_data.py  "<model.xlsm>" work/data.json 1.40     # 1. extract (0 warnings expected)
python3 -I $S/scripts/make_charts.py          work/data.json work/charts              # 2. five PNG charts
python3 -I $S/scripts/build_deck.py work/data.json work/charts $S/assets/template_q2_2026.pptx \
        "AAC_Corporate_Capital_Model_Review_<Qn>_<YYYY>.pptx" --report-date "<Month YYYY>"   # 3. deck
# optional: --overrides overrides.json  to replace generated narrative (keys: s3_intro, s8_bullets ... s12_bullets, s13_cards, s14_takeaway, s14_steps)
soffice --headless --convert-to pdf --outdir work/render <deck.pptx>; pdftoppm -r 80 -png work/render/*.pdf work/render/s   # 4. QA render
```
(`scripts/run_all.sh` wraps steps 1-4.)

### QA checklist (do it - look at every slide image)
- No text overflowing its card; no chart caption sitting on a line (charts omit a caption rather than collide).
- Footers/quarter labels, "Source: ... v<version>", report date correct. Next-quarter label on slide 14.
- Reconcile 6 headline numbers to the model: Total ATBV and ASBV (first year, last year), Excess Capital first/last, IRR/MOIC.
- The narrative is data-driven but generic. Read slides 3, 8-13 for plausibility: e.g. which years the AAC ATBV steps up, what drives it (AUK dividends vs. Surplus Note pay-off), whether the active scenario still has the highest dividend NPV. Rewrite via overrides if the story changed.
- Mention to the user anything in `reference/model_notes.md` "Known issues" that still applies.

## What is where
| Slide | Content | Source in model |
|---|---|---|
| 1-2 | Title, agenda | Assumptions (case, as-of date) |
| 3 | 8 KPI tiles + intro | ATBV, ASBV, AAC Capital, Assumptions IRR block |
| 4-5 | Case/dates, acquisition valuation, IRR, portfolio, capital/tax/AAC/AUK assumptions | Assumptions (active column D) |
| 6-7 | Vectors: SN repayment, capex-style inputs, min cash, net par run-off, RAPL sensitivity, dividend NPV, AUK dividends | Assumptions Vectors |
| 8-12 | Charts + "what's driving this" | ATBV, ASBV, AAC Capital (as-of column then each 12/31) |
| 13-14 | Observations, takeaway, next steps | derived |

Extraction is by **label** (col B / col C text) and **date headers** (row 5), so inserted rows/columns are tolerated. If a label is renamed in the model, update the string in `extract_model_data.py` (warnings name the label).

## Conventions
- Year points: first point = as-of (pro forma) column labelled with the as-of year; then each year-end 12/31 through 2040.
- Surplus Notes pay-off year = first year-end where the AAC Capital "Surplus Notes Balance (P&I)" is 0 (convention: **2037** in Q2 2026 even though the vector column is labelled 2036 - pay-off happens in the 12/31/2037 period).
- Units $ millions; negatives with an en dash; accounting parentheses in tables.
- House style (fonts Calibri/Cambria, colours C00000 / 900000 / 1A1A1A / 6E6E6E / F2F2F2) is inherited from the template - do not restyle. See `reference/house_style.md`.
