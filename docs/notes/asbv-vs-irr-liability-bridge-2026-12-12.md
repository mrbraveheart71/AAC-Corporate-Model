# ASBV loss-reserve change vs IRR rate-file liability change, Q2 to Q3 2026 (12/12/2026)

Question (CIO, Mike Minnich): ASBV liabilities lost ~$40mm in Q3; Hartmut's Q2/Q3 rate files show ~$25mm. Hartmut does not supply the ASBV figure; Lisa/Finance prepares it and the corporate model is tied to it.

Files: IRR v1.1 Q2 and v1.2 Q3 rate files; corporate model v1.54 (Q2) and v1.56 (Q3).

## Numbers ($mm)
| | Q2 | Q3 | Change |
|---|---|---|---|
| ASBV loss-reserve discount line (model; Finance 11.211 at Q2) | 11.175 | 52.963 | +41.8 |
| IRR loss lines (remediation + RMBS claims + recoveries + STL + other policy claims), PV | 448.5 | 423.3 | -25.2 |
| IRR Sr Surplus | 751.7 | 749.3 | -2.4 |
| IRR AMPS | 35.5 | 34.4 | -1.1 |
| IRR AUK Phoenix | 22.9 | 21.5 | -1.4 |
| IRR total liabilities | 1,258.5 | 1,228.5 | -30.0 |

IRR loss lines: -25.2 = rate effect about -22 (SOFR curve +72 to +115bp, ~+85bp; Q3 table interpolated at -85bp gives 22.4; 80-90bp gives 21-24) plus about -3 roll-down / cash-flow updates. Spread (3.25%) did not change.

## Bridge, 25.2 to 41.8 (approximate; uses Finance's ~$46mm per 100bp)
- Larger rate move (BBB +104bp vs ~+85bp SOFR): about +5
- Higher sensitivity (ASBV on ~$499mm recorded STAT reserves, ~$46/100bp; IRR loss lines PV ~$423mm, ~$25/100bp): about +20
- Roll-down / other: ASBV about -6 vs IRR +2.8, a difference of about -9

## Basis differences
- ASBV: Finance recorded STAT reserves (5.1%), defaulted-credit cash flows re-discounted at BBB 6.309% flat (6/30: 5.268%). Line = STAT minus PV at BBB; non-defaulted expected losses (15.7) are a separate ASBV line. PR Highways 1998 at Stress in the recorded STAT run, COFINA at Base.
- IRR file: SOFR forward + 3.25% (1% remediation, 10% SN/AMPS, 2% Phoenix), about 7.2% to 8.5%. RMBS/STL base-case analytics; other policy claims = highest-probability GAAP scenario net of reinsurance (LVM 24.2, PR 73.0, other 8.4 undiscounted), extrapolated at 84.7% coverage. Includes gross claims, recoveries, remediation, SN, AMPS, Phoenix.
- Q2 model v1.54 line 11.175 was on the capital-basis vector; v1.56 is on the STAT basis (Losses!C25 = STAT, calibrated to Finance 52.963). Capital basis in v1.56 would be 68.058.
- Q3 file's "Base Last Quarter" SOFR column ties to the Q2 file by date (596 matched dates, no differences): no restated curve. "Retroactive change after 2Q" not identified; Hartmut's 9/1 e-mail says the 2Q rate file was revised for automation.
