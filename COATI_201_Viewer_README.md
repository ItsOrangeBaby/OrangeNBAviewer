# Orange NBA Viewer — COATI /201 (December 2026)

## Installation

Replace the GitHub repository's `app.py` with the updated `app.py`. Keep a compatible `requirements.txt` (Streamlit and pandas). Restart or redeploy the Streamlit application. Upload the NBA workbook, player projections CSV, and optimizer lineup CSV through the three existing filename-unlocked upload boxes. The scoring workbook **does not** need to be uploaded to Streamlit; all 97 rules are embedded.

## Changes from /205

The supplied `COATI_201_Point_Scoring_System(1).xlsx` is the source of truth. Its seven universal builds and Battle Royale remain unchanged. Small-Field GPP and Large-Field GPP are removed. Cash is replaced with 14 metrics totaling **25.5**; a unified GPP build has 18 metrics totaling **25.5**. Battle Royale retains eight metrics worth **10.2**. The resulting 97 scoring rules total **201.0** points.

| Section | Maximum |
|---|---:|
| Corner | 18.6 |
| Offensive | 23.4 |
| Attack | 24.0 |
| Transition | 18.0 |
| Interior | 19.8 |
| Slate | 27.0 |
| Roto Foundation | 9.0 |
| Cash | 25.5 |
| GPP | 25.5 |
| Battle Royale | 10.2 |
| **Master Overall** | **201.0** |

The first seven sections sum to Universal /139.8. COATI (Corner, Offensive, Attack, Transition, Interior) is /103.8. `RScore` (Roto Foundation + Cash + GPP + Battle Royale) is /70.2.

## Ranking totals (raw scores)

- Complete Cash = Universal + Cash, maximum 165.3.
- Complete GPP = Universal + GPP, maximum 165.3.
- BR View / Complete BR = COATI + Foundation + BR, maximum 123.0.
- Classic Overall = Universal + Cash + GPP, maximum 190.8.
- Master Overall = all ten builds, maximum 201.0.

The scorecard retires the previous normalized/weighted contest ratings. All of the above are **raw point sums**, not weighted percentages. The ranking selector, matchup filters, Q/D injury indicators, and injury watch are retained.

## Scoring source and precision

The 57 universal rules and their exact existing ranges are preserved. Contest tiers are scored at full source precision and have inclusive thresholds, awarding the highest attained tier. The unified GPP Projected Ownership uses **lower-is-better** (`<=`) thresholds; Cash Projected Ownership uses **higher-is-better** (`>=`). Missing values are left blank and flagged partial, not converted to zeros. There is no minimum projected minutes eligibility cutoff.

Cash PO+MO, PA+MA, PI+MI and GPP MT+MC, PT+PC use **raw earned points** from the universal COATI portion; these are not normalized. Blended Fantasy Production uses (Last 6 DK Fantasy + RG FPTS)/2. Value stats use projected fantasy/simulation points divided by salary in $1,000 units.

GPP G-14 reads the mean of both teams' actual **last-six Team Pace** (column AM in the updated workbook). It does not use Expected Pace (column AA). The viewer can still load older spreadsheets, but scoring inputs unavailable in those sheets remain partial.

## Verification

Checked Python compilation, all 40 contest metrics' inclusive thresholds, 57 unchanged universal definitions, maximum 201.0 points, and calculations using the previously uploaded November 27 NBA workbook, projection CSV, and 300-lineup optimizer export (181 eligible players; 2,400 matched lineup appearances). Several metrics were missing from that older workbook, so real-world comparison rows were appropriately labeled Partial. The December 3 workbook was additionally checked for direct actual Team Pace. **This is not a live Streamlit deployment test.**

See `COATI_201_Scoring_Reference.csv` for each rule, cap, formula and tier.
