# Orange NBA Viewer — COATI /200 Update

## Install

Replace the `app.py` in your Streamlit GitHub repository with the one in this ZIP. Keep a compatible `requirements.txt`. The daily input files are **not** part of the repository: upload your NBA workbook, player projections CSV, and optimized-lineups CSV in the app. Upload filenames and extensions are not used as eligibility checks; the app validates file contents.

## Scoring rules

The `COATI_200_Point_Scoring_System` workbook is the exact scoring specification. All 93 rules are **embedded into app.py**; you do not upload the scoring workbook each day.

| Build | Maximum |
|---|---:|
| Corner | 18.6 |
| Offensive | 23.4 |
| Attack | 24.0 |
| Transition | 18.0 |
| Interior | 19.8 |
| Slate | 27.0 |
| Roto Foundation | 9.0 |
| **Universal subtotal** | **139.8** |
| Cash | 20.0 |
| Small-Field GPP | 20.0 |
| Large-Field GPP | 15.0 |
| Battle Royale | 5.2 |
| **Master Overall** | **200.0** |

The first seven builds contain the original 57 universal scoring rules. Cash, Small-Field GPP, Large-Field GPP, and Battle Royale contain 36 **new** contest rules. Cash and each GPP build are independently computed, not multiplied or merged. Contest cutoffs use full numeric precision and the exact inclusive conditions given in the scorecard; universal rules preserve their existing 1-decimal ranges. Missing values stay blank, and completed totals are marked Complete only with all 93 inputs present.

Rankings support Master Overall /200, Complete Cash /159.8, Complete Small GPP /159.8, Complete Large GPP /154.8, Classic Overall /194.8, and BR View /118. Additional normalized /100 Cash, Small GPP, 20-Max Hybrid, Large GPP, and BR ratings are available in an expandable section and **do not** change /200.

`MScore` /39.6, `Pscore` /64.2, and the five category M/P pairs are preserved. `RScore` now includes Foundation and **all four** contest builds (/69.2), not the retired Roto Cash/Roto GPP definitions.

## Q and D injury tags

- An `INJURY` entry of `Q` (Questionable) is displayed in amber.
- An entry of `D` (Doubtful) is displayed in red.
- The tag appears beside each player in both Player Stats and Player Rankings, in the exports, and in a separate **Page 5: Q/D Injury Watch**.
- Other/blank injury fields are not used to assume the athlete is healthy or available.
- The uploaded projections CSV supplies these tags; a status is not inferred from optimizer inclusion.

## Data limitations

- **Last-six team PACE** for `LG-5` must be actual historical team PACE from the T4 source, preferably in a Team Stats extra column labeled `PACE` or `Last 6 PACE`. The November 29 example workbook contains `Expected Pace`, which is **not** the same statistic. The new app leaves `LG-5` blank and warns when no last-six team PACE is supplied. It does not fabricate values.
- Several COATI scoring inputs, such as the direct 3P% and Last 6 DK Fantasy statistics, may be missing from older workbook formats. The resulting players receive Partial scores; all valid components continue contributing.
- A projection-eligible player with zero optimized lineup appearances remains in Player Rankings and receives zero for any lineup-count metric when a valid optimizer file is loaded.
- Optimizer files are evaluated independently; MAIN and NIGHT are not combined.
- The slate continues to be sorted by game start in Pacific time, with **12-hour AM/PM** display and the ability to remove individual matchups.

## Validation performed

Compiled the script as Python, checked the 93-rule totals and all new contest-tier boundary values, and evaluated the scoring engine on the previously provided November 29 NBA workbook and November 27 projection/optimizer data. Scores remained between zero and the applicable maxima, and Q tagging was recognized. This is local calculation validation, **not a test of the live Streamlit app**.
