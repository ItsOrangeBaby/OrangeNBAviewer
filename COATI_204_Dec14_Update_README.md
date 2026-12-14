# Orange NBA Viewer — COATI /204 (December 14, 2026)

Updated using `COATI_204_Updated_Scoring_2026-12-14(1).xlsx` and smoke-tested with the supplied December 14 daily Team Stats / Player Stats workbook, projections CSV, and optimized lineups CSV. Neither the scorecard nor the daily files was altered.

## Install

Replace your deployed `app.py` with the one in this ZIP. Install dependencies from `requirements.txt` and run `streamlit run app.py`.

The app retains **three content-validated, filename-unlocked uploaders**: (1) daily NBA workbook; (2) projections CSV; (3) one or more optimized lineup CSVs. All uploads remain user-selected at runtime. There are no hardcoded date-specific filepaths, filename restrictions, or embedded December 14 player stats. The scorecard's scoring definitions are embedded as the user's requested updated system.

## Scoring maximums

| Category | Rules in catalog | Rules scored per eligible player | Maximum |
|---|---:|---:|---:|
| Corner | 9 | 9 | 18.6 |
| Offensive | 9 | 9 | 23.4 |
| Attack | 9 | 9 | 24.0 |
| Transition | 9 | 9 | 18.0 |
| Interior | 9 | 9 | 19.8 |
| Slate | 9 | 9 | 27.0 |
| Foundation | 3 | 3 | 9.0 |
| **Universal** | **57** | **57** | **139.8** |
| Cash | 15 | **8 common + 2 salary-specific** | **24.0** |
| GPP | 15 | **8 common + 2 salary-specific** | **24.0** |
| Battle Royale | 9 | 9 | 16.2 |
| **Master Overall** | **96** | **86** | **204.0** |

Every contest metric has inclusive thresholds awarding 0.3-point increments. Cash/GPP metrics have eight steps to 2.4; BR has six steps to 1.8. Only Spread is a lower-is-better rule. All source values are unrounded for contest scoring. Missing contest inputs award 0 points and are explicitly marked as unavailable. Salary rules not assigned to a player's band are **not** included in that player's 86 active metrics or missing-input counts.

## Player Rankings salary groups

The user-supplied band labels are matched to the salary assignments in the scoring workbook:

| Viewer selection | Actual individual player salary | Cash extra two metrics | GPP extra two metrics |
|---|---|---|---|
| 30K–44K | $3,000–$4,400 | Minutes Increase; FPPM | FPPM; Fantasy Difference |
| 45K–59K | $4,500–$5,900 | PPD; Minutes Increase | Fantasy Difference; Minutes Increase |
| 60K–74K | $6,000–$7,400 | OPTO%; PPD | Ownership Leverage; Projected Fantasy |
| 75K–94K | $7,500–$9,400 | Spread; Usage Rating | Ownership Leverage; Ceiling Upside |
| 95K+ | $9,500+ | Spread; Total Production | Ownership Leverage; Total Production |

The five labels are the user's abbreviated bracket names; they **refer to player salaries**, not 8-player lineup salary totals. Rankings has a salary-band dropdown plus the pre-existing matchup, player search, and score sort. Rank numbering starts within a selected salary band. All salaries remains the default.

## Revised outputs and other behavior

- Master Overall /204; Universal /139.8; Complete Cash /163.8; Complete GPP /163.8; BR View /129; Classic Overall /187.8; RScore /73.2.
- Source formulas are recorded in `COATI_204_96_Rule_Reference.csv`. Existing 57 universal metric definitions were preserved, byte-for-byte after Python object comparison against the preceding app.
- Actual matchup PACE is drawn from the daily workbook's **Team Pace (Last 6)** column when present; **Expected Pace** is not substituted.
- Player positions remain PG/SG/SF/PF/C, no UTIL, maximum two. Q and D indicators and the separate injury page are retained.
- Game Slate keeps PST/PDT (Pacific) chronological order and 12-hour AM/PM display, and matchup removal remains available.
- Cash/GPP Player Stats shows points for applicable rules. In a mixed-salary comparison, the catalog spans all 15 available definitions, with inapplicable salary-specific cells blank. Each player's eligibility and input coverage are accurately counted out of 10.

## December 14 sample checks

- Team workbook parsed: **22 teams, 310 workbook players, 11 games**. All teams had actual last-six pace.
- MAIN projection pool: **205 eligible players**, 0 duplicate player/team records.
- Supplied optimized lineups: **300 lineups, 2,399/2,400 lineup appearances matched**; one source label could not be matched by the existing name-matching logic. The app shows unmatched labels when uploaded.
- Score maximums and salary bracket assignments tested. Player Stats matrices constructed for Cash, GPP, and BR. Contest tier boundaries checked. Python compilation passed.

The live Streamlit service was not deployed in this environment. This package contains app code and references only; supplied scorecard, stats, projection and optimizer inputs are left untouched.
