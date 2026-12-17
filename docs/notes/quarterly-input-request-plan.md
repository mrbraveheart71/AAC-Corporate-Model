# Quarterly Corporate Model — Input Request Plan (updated 2026-10-14, Q3 2026 cycle)

Source of truth for the input list: the `Model Update` sheet in the model (v1.39). Past request wording lives in Outlook Sent Items (e.g. "Request for Updated Files – 2Q 2025 Corporate Model"; AUK BS requests to Andrew Douce; "ATBV Dashboard 2Q 2026" with Rob Eisman / Lisa Blatt).

## Changes made 2026-10-14 (Hartmut's instructions)
- **No deadline in any email.** The "Would it be possible to have this by <date>?" sentence is removed from every draft. Replaced by: "Please let me know if the format has changed or if anything will be delayed."
- **Gary Stein is dropped.** No investments request file is needed any more; no draft exists for him.
- Andrew Douce's draft no longer lists AUK historical IS/CF (item 3); Sachin Patel's draft covers it.
- All 9 drafts were recreated fresh and are saved in Hartmut's Outlook **Drafts** folder (the 2026-10-07 versions sit in Deleted Items and can be ignored).

## Rule for dates (set by Hartmut 2026-10-07)
First request goes out **10 days before the date the input arrived last quarter**, measured from quarter-end (Q2 received date minus 10 days = days after 6/30; applied to 9/30). Weekend dates roll to Monday. Reminder **5 days** after the first request. The due date is no longer written in the emails (2026-10-14); it is kept below only as Hartmut's internal target. Cadence: quarterly (Acorn expects the model quarterly until end of 2027).

**Reminders are MANUAL (decided by Hartmut 2026-10-07):** no scheduled tasks / auto-sends. Drafts are plain saved drafts (NOT scheduled-send). Hartmut sends each first request and reminder himself from Outlook on the dates below (Outlook's Send dropdown > "Schedule send" is available if he wants it to go automatically); Claude only prepares drafts when asked. Never send on his behalf without an explicit OK.

## Providers, Q3 2026 schedule (9 drafts in Drafts; NOTHING is sent until he says so)

| Provider (address) | Input | Q2 received | First request | Reminder | Internal target |
|---|---|---|---|---|---|
| Carla Dickens (CDickens@ambaccorp.com) | Other Expenses, Other Liabilities (STAT), OPEX Budget | 7/31 | Wed 10/21 | Mon 10/26 | Fri 10/30 |
| Andrew Douce, AUK CFO (adouce@ambac.co.uk) | AUK balance sheet, EIB+A5 subrogation schedule | 8/3 | Mon 10/26 (10/24 is Sat) | Mon 11/2 | Tue 11/3 |
| Sachin Patel, AUK (spatel@ambac.co.uk) | AUK historical income statement + cash flow data through Q3 2026 | n/a | Mon 10/26 (with AUK package) | Mon 11/2 | Tue 11/3 |
| Alan Dee, AUK (adee@ambac.co.uk) | AUK Solvency II dividend scenarios + note on what moved | n/a (Jun26 file) | Mon 10/26 (assumed with AUK package) | Mon 11/2 | Tue 11/3 |
| Rob Eisman (REisman@ambaccorp.com) | ATBV Dashboard | 8/3 | Mon 10/26 | Mon 11/2 | Tue 11/3 |
| Kristine McKay (KMckay@ambaccorp.com) | Gordian investment cash flows, duration | 8/7 | Wed 10/28 | Mon 11/2 | Fri 11/6 |
| Kenya Rourk (KRourk@ambaccorp.com) | AAC STAT TB / financial statements | 8/7 | Wed 10/28 | Mon 11/2 | Fri 11/6 |
| Gene Priemyshev (GPriemyshev@ambaccorp.com) | AFS loan payment schedule | 8/9 | Fri 10/30 | Wed 11/4 | Mon 11/9 |
| Lisa Blatt (LBlatt@ambaccorp.com) | ATBV AUK/AAC breakout, AUK fee income run-off | 8/10 | Mon 11/2 (10/31 is Sat) | Mon 11/9 | Tue 11/10 |

Removed: Gary Stein (investments request file), per Hartmut 2026-10-14.

Not emailed (internal/own process): OCI Capital Framework + RAPL projections (Hartmut's OCI capital model cycle), CORE losses/UPR/premiums.

Downstream consumers: Acorn — Mike Minnich, Anthony Zhou, Jared Tramontano (cc David Barranco, Rob Eisman).

## Draft wording (template)
Subject: `Q3 2026 Corporate Model - <topic> (as of 9/30/2026)`
Body: "Hi <Name>,\n\nGood morning. I am starting the 3Q 2026 update of the Corporate Model (as of September 30, 2026). When you have a chance, could you please send:\n\n1. …\n\nPlease let me know if the format has changed or if anything will be delayed.\n\nThanks,\nHartmut" (signature auto-added).

## How drafts were made
Outlook on the web in Hartmut's Chrome (compose deep link `https://outlook.cloud.microsoft/mail/deeplink/compose?to=…&subject=…&body=…`; signature auto-added; ctrl+S saves; navigating to the next compose needs the "Leave site?" dialog discarded, which is safe once "Draft saved" shows). The Microsoft 365 connector is blocked by Conditional Access (AADSTS53000, compliant device required) until IT approves; then the connector could search/draft/send directly. Send only on Hartmut's explicit OK.

## Open model items
- Q2 TODO: required cash on AAC to $10mm; new AUK dividend vectors; AUK investment income 7.4%; ASBV per Rob's email.
- **Circularity resolved and APPLIED (verified 2026-10-07):** Hartmut pasted the fix into v1.39 (OneDrive Q2 2026 folder). `'AAH BS and IRR'!C44` now = `=C43*'AAC SN'!$C$12/('AAC SN'!$C$14*(1+AAC_SSN_Interest_Rate)^YEARFRAC('AAC SN'!$C$5,AAC_AUK_SALE_DATE))`. Full-model dependency scan of the saved file: 0 cycles (115,867 formulas); report extraction values identical to before the fix. The 185 `=OFFSET(self,,n)` selector cells are not circular. Original loop was `Assumptions Vectors!E24` -> `'AAH BS and IRR'!C44` -> `'AAC SN'!` rows 8/10 -> row 17 HLOOKUP over the whole `Capital_Assumptions` table -> back to E24. Mike Minnich also fixed a circular ref in his v34a (July 2026).
- **Report skill rebuilt 2026-10-07:** `aac-quarterly-model-report` (sources in Project under `claude/aac-report-skill/`; template deck = Q2 final deck). Test deck regenerated from v1.39. Q2 deck errors fixed in the rebuild: RAPL sensitivity MH-Lower row was shifted one year; AUK dividends were called "Solvency II basis" but active row is Back-ended; Excess Capital % of SN inconsistent (24% vs 22%).
- AUK Sale Analysis dashboard (v1.42) is tabled for now (2026-10-14); see `claude/auk-sale-dashboard-sn-assumptions.md`.
