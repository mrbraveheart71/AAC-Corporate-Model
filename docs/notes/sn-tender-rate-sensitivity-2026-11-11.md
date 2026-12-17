# SN tender deck v5 – capital fix and rate sensitivity (2026-11-11)

## Model fix (modCapitalFix.bas, run in v1.55 -> results re-exported from Tender Runoff)
- Buyback portfolio ($363mm AAC-wrapped RMBS/STL) capital charge 6.25% -> 0% (OCI: wrapped bonds = $0 charge).
- Covariance calibration (Assumptions G107) now a formula tying 9/30/26 covariance charge to OCI $108.53mm (G108); value ~0.9% (was 10.49%).
- 9/30/26 now ties to OCI: RAA 1,365.41, RAPL 979.09, XS 386.31 (AETC Off).
- New results (AETC On, 12/31/26): XS 485.9 no tender; 183.6 at 140%; 190.2 at 150%. Coverage 42.1% -> 27.1% / 26.8%. XS used $302.3mm for $300mm cash (buyback assets carry 0% charge).

## Rate sensitivity (parallel shift of Q3 curve, 9/30/26, AETC On; OCI basis AETC Off in brackets)
| move | dXS | XS | RAA/RAPL |
|---|---|---|---|
| -100bp | -109 (-117) | 359 (269) | 1.36x |
| -50bp | -53 (-57) | 416 (330) | 1.44x |
| +50bp | +49 (+53) | 517 (439) | 1.61x |
| +100bp | +95 (+102) | 563 (488) | 1.69x |
- Method: re-discounted 126 cash-flow policies (GAAP cashflow v0.91, exact replication of Cashflow Reserves), notching GCL, 10-yr op assumptions; scaled to per-policy OCI RAPL. Assets (statutory book value) unchanged.
- Check: +100bp = +102.2 vs observed Q2->Q3 +104.5 (15-yr spot +84bp; sector split ties: RMBS 37.5 vs 37.8, PF 16.1 vs 17.0, STL 10.5 vs 11.9).
- Tender: same dollars; -100bp = -22% of XS with no tender, -59% after 140% tender; coverage at -100bp 33% vs 11%.
