# Orange NBA Viewer — COATI /210 (December 8, 2026 revision)

Updated from the supplied `COATI_210_Point_Scoring_System_Updated(1).xlsx`. This app embeds the workbook's **85 scoring rows** and keeps the **210.0-point** master maximum.

## Deployment

Replace the previous Streamlit `app.py` with this version. Requirements:

```text
streamlit>=1.35
pandas>=2.1
```

Start with `streamlit run app.py`. The original daily workbook and its worksheets do not need to change; projections CSV and generated lineup CSV uploaders remain content-validated and filename-unlocked.

## Category caps

| Category | Rules | Maximum |
|---|---:|---:|
| Corner | 9 | 18.6 |
| Offensive | 9 | 23.4 |
| Attack | 9 | 24.0 |
| Transition | 9 | 18.0 |
| Interior | 9 | 19.8 |
| Slate | 9 | 27.0 |
| Roto Foundation | 3 | 9.0 |
| **Universal** | **57** | **139.8** |
| Cash | 10 | 27.0 |
| GPP | 10 | 27.0 |
| Battle Royale | 8 | 16.2 |
| **Master Overall** | **85** | **210.0** |

Ranking caps: Complete Cash /166.8; Complete GPP /166.8; Battle Royale view /129; Classic Overall /193.8; Master Overall /210.0. `RScore` (Foundation + Cash + GPP + Battle Royale) is /79.2. No normalized ratings.

## Cash /27: new ten-rule model

1. C-1: SIM15TH / (Salary / 1000), maximum 3.0
2. C-2: Projected minutes, maximum 3.0: **24 -> 0.6, 28 -> 1.2, 32 -> 2.1, 36 -> 3.0**; values below 24 earn zero
3. C-3: Projected fantasy points / (Salary / 1000), maximum 3.0
4. C-4: Blended Fantasy = (Last 6 DK Fantasy + RG FPTS) / 2, maximum 3.0
5. C-5: Supplemental Production = L6 REB + AST + 3PM + BLK + STL - TOV, maximum 3.0
6. C-6: Game Total, maximum 3.0
7. C-7: Historical Involvement = L6 MPG + FGA + FTA, maximum 3.0
8. C-8: RG OPTO (percentage points), maximum 3.0
9. C-9: SIM33RD / (Salary / 1000), maximum 1.5
10. C-10: Absolute Spread (lower is better; inclusive `<=` thresholds), maximum 1.5

## GPP /27: new ten-rule model

1. G-1: RG projected MINUTES - L6 MPG, maximum 2.4
2. G-2: RG FPTS - L6 DK FPTS, maximum 2.4
3. G-3: SIM90TH / (Salary / 1000), maximum 3.0
4. G-4: SIM66TH / (Salary / 1000), maximum 3.0
5. G-5: Game Total, maximum 2.1
6. G-6: **Ownership Leverage = RG OPTO - RG POWN**, percentage-point difference, maximum 3.0
7. G-7: RG SMASH percentage, maximum 3.0
8. G-8: Supplemental Production = L6 REB + AST + 3PM + BLK + STL - TOV, maximum 3.0
9. G-9: Average Matchup Pace = (Team actual L6 Pace + Opponent actual L6 Pace) / 2, maximum 2.1
10. G-10: Projected fantasy points / (Salary / 1000), maximum 3.0

G-9 uses **actual** `Team Pace` from the daily Team Stats sheet, including AM in the Dec 3 layout. **Expected Pace never substitutes.**

## Battle Royale /16.2: new eight-rule model

1. BR-1: Projected FPTS, max 3.0
2. BR-2: Raw RG SIM90TH, max 3.0
3. BR-3: Raw RG SIM99TH, max 2.4
4. BR-4: Blended Fantasy, max 2.4
5. BR-5: RG Projected MINUTES + projected PTS + REB + AST, max 1.5
6. BR-6: L6 `%AST + %FGM + %DREB`, max 1.5
7. BR-7: L6 `USG%`, max 1.2
8. BR-8: Game Total, max 1.2

**Important:** BR has no salary-based multiplier, ownership metric, or normalized COATI profile in this revision.

## Awarding points and unavailable metrics

- The exact 0.3–3.0 tier columns and inclusive thresholds are in `COATI_210_Dec08_85_Rule_Reference.csv` and embedded in `app.py`.
- For contest scoring, a valid input below the first threshold gets **0 points**. A *missing contest input* also awards **0 points**, but is flagged as missing and left blank in raw-stat displays, so it is not mistaken for a valid zero.
- Universal scoring rules remain unchanged: actual missing inputs remain unscored/blank and are flagged through player completeness.
- Rankings include an `Inputs Present`, `Missing Inputs`, `Missing Metric IDs`, and `Status` in the expanded details; the requested main ranking columns are preserved.
- Contest thresholds use full-precision raw values. Universal tiers retain their previous one-decimal rounding convention.

## Viewer features preserved

- Five pages including Q/D Injury Watch, with Q/D tags in Player Stats and Rankings.
- Slate sorted by Pacific time and shown using **AM/PM**. Games can be excluded, which removes both teams from the selected slate view.
- Matchup-based rankings, dual-position PG/SG/SF/PF/C eligibility only (never UTIL), optimizer lineup counts separate from ownership.
- Red = **valid** 0 points, yellow = second-highest tier, green = maximum; missing source inputs are not colored as if zero.
- Uploads accept any filename and determine content by structure.

## Verification

Compiled Python syntax, verified all 85 scoring rule maxima against the uploaded workbook, checked all 28 contest rules at every inclusive threshold and directly below/above, verified all 28 new raw formulas with synthetic inputs, and scored 181 projection-eligible players from the November 27 daily files (15,385 individual metric rows). Also checked actual last-six Team Pace for all six teams in the Dec 3 workbook and confirmed Expected Pace is never used as a fallback.

The workbook was not modified. Live Streamlit deployment and its complete browser interaction have **not** been tested.
