# Post-tender sensitivity of excess capital to investment allocation (Dave's question, 11/13/26)

OCI covariance structure (verified at 9/30/26): Cov = sqrt(R1^2 + R2^2) + non-controlling, R1 = fixed income block (non-wrapped bonds 17.84 + cash 0.30 + size 19.04 + concentration 4.08 = 41.26), R2 = equity block (Sched BA 337.4 @20% = 67.48 + Sched D 52.8 = 9.67 + concentration 23.13 = 100.28), NC 0.09 -> 108.52 vs OCI 108.53. Marginal cost of $1 of charge: R1 0.38, R2 0.92.
Corporate model uses a blended 7.1% "other invested" charge x fixed 0.78 factor (ties only via calibration), so it cannot answer BA-vs-bond allocation questions as built.
'Other invested' $1,275mm = non-wrapped bonds 758.9 + Sched BA 337.4 + Sched D 52.8 + other wrapped 126.2 (0%).

Static, 9/30/26 balances, $mm change in XS:
- Fund $300mm tender from wrapped bonds -300; non-wrapped bonds -297.5; pro rata -285.7; Sched BA -249.2 (illiquid, only $337mm).
- Per $100mm: BA -> IG bonds (2.1%) +17.2; BA -> Treasuries +18.2; non-wrapped bonds -> Treasuries +0.9; IG -> B+ -2.0; avg bond charge +100bp (whole book) -3.1; Treasuries -> BA -18.7.
- Post-tender scale (140%, 12/31/26): XS 183.6, SN P&I 677.7 -> $18mm = ~10% of XS, ~2.7 pts of coverage ratio.
- Payback of $100mm BA->IG relief (17.7) vs yield pickup: 1%->17.7y, 2%->8.8y, 3%->5.9y, 5%->3.5y.
Open: dynamic (multi-year) run needs the model's covariance block rebuilt as FI vs equity buckets.
