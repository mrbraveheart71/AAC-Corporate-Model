# Senior Management AAH scenarios - spec and status (Oct 2026)

**Status:** implemented in `2026 Q2 AAC financial model_v1.43.xlsm` (see `v1.43-change-log.md`). Scenarios 1-5 run from the macro `modRunSeniorManagementScenarios` (`RunSeniorManagementScenarios`); the AUK sweep macro was updated as `modRunAUKScenarios_v3`. Excel results are pending - figures below are replica estimates.

## Scenarios
1. Base: 5-year exit (2030) at the model's ATBV % (~68%).
2. Upside: 5-year exit at 90% of ATBV, ramped linearly.
3. Downside: no exit; SN paid 2037 as modeled; dividends only after pay-off, keeping XS capital at $200M.
4. XS capital above $200M pays down the SN at 100% of P&I (no discount), pro rata to AAH; no exit.
5. As 4, with AAH downstreaming its SN to AAC at 140% of par (non-cash contribution, 12/31/2026); no exit.
Plus: quarterly SN purchases in the AAH model, a BW/IP purchase toggle (AAH pays BW/IP's price, 64.93% of P&I, 12/31/2026), and the CQS trade (10/8/2026, S/D 10/9, cash $5.164M, current face $3.689M).

## Confirmed interpretations
- "100%" = 100% of P&I pay-down. Scenario 5 is a non-cash contribution. BW/IP date and price as above. CQS allocated 100% to AAH for now. CODI/tax treatment of Scenario 5 still to be confirmed.
- Scenario 3 dividends only after the 2037 pay-off; Scenarios 4 and 5 are no-exit only.

## Replica results (v1.42 + CQS; to be replaced by Excel)
S1 15.1% / 2.06x; S2 19.4% / 2.49x; S3 9.1% / 4.07x; S4 9.7% / 4.23x; S5 9.4% / 4.36x (no-exit cases through 2055, annual steps). Quarterly purchase dating +13 bp (S1); BW/IP toggle about -54 bp (S1).

## Remaining
Run the macro in Excel and replace replica numbers; run the updated AUK sweep and refresh the AUK dashboard; CQS allocation / confirmed P&I; Scenario 5 tax treatment.
