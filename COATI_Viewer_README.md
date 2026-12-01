# Orange NBA Viewer — COATI / Slate — December 2026

## Install

1. Replace GitHub `app.py` with the included `app.py`.
2. Keep `requirements.txt` with Streamlit and pandas installed.
3. Deploy/refresh your Streamlit app.
4. Upload an NBA Excel workbook (Team Stats and Player Stats worksheets), a projections CSV, and optimized lineups CSV(s).
5. Select the projection pool and ONE optimized-lineup file (Auto matches the selected pool). All three upload boxes accept arbitrary filenames and extensions, but the file contents must be the expected Excel or CSV structures.

**No daily scorecard upload required** — all 69 rules and source mappings from `COATI_Complete_Scoring_System(1).xlsx` are embedded in `app.py`.

## Slate controls

- Games come from workbook Team Stats `Opponent` and `Game Time (PT)` and sort earliest to latest in **Pacific Time**. Missing or unreadable times are placed last, never guessed.
- All games start selected; deselect any game to exclude both teams from each page.
- The chosen projection pool is the exclusive player roster. Players with projections but missing last-six-game stats remain visible and receive partial scores. Zero lineup appearances are **not** grounds for exclusion.
- The optimized-lineup selector uses upload order, NOT filename. Main and night optimizer counts are never merged.

## Page layout

1. **Team Essentials** — original Scoring, Interior, Exterior and Fantasy Outlook charts; expandable COATI and Slate threshold diagnostics.
2. **Matchup Score** — for each COATI build, 3 opponent last-six-game metrics (15 total), and Slate's 4 game metrics. Displays raw values, awarded points, and category totals. Defensive statistics are applied to the *opposing* offense.
3. **Player Stats** — positions, per-player optimizer lineup counts, lineup exposure, projected ownership, historical player metric values, and their exact scorecard points.
4. **Player Rankings** — Overall /175.8, COATI /103.8, Complete Cash /157.8, Complete GPP /157.8; all nine build scores and the reference's ranking combinations. Detailed scoring and cutoffs are available below rankings.

## Scorecard maximums (exact)

| Build | Max |
|---|---:|
| Corner | 18.6 |
| Offensive | 23.4 |
| Attack | 24.0 |
| Transition | 18.0 |
| Interior | 19.8 |
| Roto Foundation | 9.0 |
| Roto Cash | 18.0 |
| Roto GPP | 18.0 |
| Slate | 27.0 |
| **Overall** | **175.8** |

- COATI = Corner + Offensive + Attack + Transition + Interior (**103.8**).
- Complete Cash = COATI + Roto Foundation + Roto Cash + Slate (**157.8**).
- Complete GPP = COATI + Roto Foundation + Roto GPP + Slate (**157.8**).
- Overall = COATI + Roto Foundation + Roto Cash + Roto GPP + Slate (**175.8**). Foundation is counted **once**, not once per Roto variant.

## Colors

- **Red** means a valid metric earned **0 points**, including values below its first qualifying cutoff.
- **Yellow** means it earned the **second-highest available score tier for that specific metric**.
- **Green** means it reached that metric's **maximum points**.
- Lower intermediate non-zero tiers retain the default text color (not mislabeled as second-highest). A missing or invalid source value is **blank/uncolored**, not zero.

## Position rules

- Positions are read from the projections CSV's `POS` field, preserving no more than two of `PG`, `SG`, `SF`, `PF`, `C` (e.g. `PG,SG`).
- `UTIL`, `G`, `F`, captain, and optimizer lineup slots are **not** displayed as a player's position.
- Missing/unsupported positions display an em dash, never an invented eligibility tag.

## Source handling

- Last-six-game player metrics are from Player Stats, including new columns FTM, `%PF`, 3PM, FG%, 3P%, FT%, REB, and Last 6 DK Fantasy whenever present.
- The opponent stats use Team Stats, including the `OPP FTM` supplement.
- Roto Cash and Roto GPP use the CSV's minutes, projections, simulated quantiles, POWN, OPTO and SMASH as specified in Metric Sources.
- `OPP 3PM = OPP FGM - OPP 2PM`, following the source mapping. Historical rebounds may use OREB + DREB when an older workbook lacks a REB column.
- Missing metrics remain unavailable. The script does not upscale partial scores or replace missing data with fabricated zero values.

## Verification

- Python syntax checked.
- All 69 scorecard rules and inclusive threshold starts tested, with maxima totaling 175.8.
- November 27 workbook: 22 teams, 322 player rows, 11 games; projection MAIN pool: 181 players; 300 optimized lineups with all 2,400 appearances matched.
- November 29 workbook: 20 teams, 288 player rows, 10 games; its time ordering parses correctly.
- Four-page UI path smoke-tested with a Streamlit stand-in. A live Streamlit Cloud deployment has NOT been tested.
- Older workbooks may lack 3P% / Last 6 DK Fantasy; these scoring inputs stay partial rather than using guessed values.
