# Orange NBA Viewer — 12 Build /107.50

This is a date-independent, four-page Streamlit NBA viewer. Upload current-day data inside the app. File names do not determine the slate; the program reads the file columns and the selected projection pool.

## GitHub deployment

1. Replace your repository's `app.py` with the `app.py` in this ZIP.
2. Keep `requirements.txt` in the repository (or use the bundled file).
3. Push to GitHub and let Streamlit Community Cloud refresh.
4. Upload the daily NBA stats workbook, player projections CSV and optimized lineups CSV(s).
5. Choose MAIN or LATE projection pool, then choose the matching optimizer CSV. `Auto` selects the CSV with the strongest player overlap. You may upload one or both optimized-lineup files in a single uploader.
6. Filter to one game or the whole workbook slate.

## Pages

### 1. Team Essentials

- Scoring Essentials: Points, FGM, FTM, RA FGA, NRA FGA, MR FGA, ATB 3PTA, C3 PTA.
- Interior Essentials: Paint points, second-chance points, 2PTM, **2PTA derived as opponent FGA minus corner/above-the-break 3PA**, RA FGM, NRA FGM, FTA, offensive rebounds.
- Exterior Essentials: FGA, derived 2PTA, combined 3PTA, MR FGM, ATB 3PTM, corner 3PTM, AST + STL, DREB + BLK.
- Fantasy Outlook: sportsbook game total and team spread from the workbook; distinct optimizer players in the game; count of players projected for >=20 minutes; count projected for >=30 fantasy points; **sum of the players' projected CEIL values**. The last value is a summed projection, not a prediction of how many players hit their ceilings.

### 2. Matchup Score

Three diagnostic charts appear for every selected team. Each displays the underlying numbers and awarded points. The first two charts continue using the original 80-row player scorecard rules without changes.

- Scoring /5.25: scorecard rule IDs **43, 7, 25, 19, 20, 77**.
- Production /6.25: rule IDs **74, 76, 55, 26, 13, 14**.
- **Expected Outlook /2.00**: the workbook Team Stats supplemental columns **AB = Expected Offense** and **AA = Expected Pace**, with five user-supplied bands for each metric (see below).
- **Combined Matchup Rating /13.50**: Scoring /5.25 + Production /6.25 + Expected Outlook /2.00. The original Scoring + Production subtotal remains visible at /11.50.

The new five-band ratings use the existing scorecard's quarter-point progression **0, 0.25, 0.50, 0.75, 1.00** (the user provided ranges but did not separately specify points). An input below the lowest stated band scores zero, and a missing source value stays blank. Values are rounded to one decimal place before the thresholds, consistent with the existing scorecard.

| Expected Offense | Awarded points | Expected Pace | Awarded points |
|---|---:|---|---:|
| Below 111.0 or 111.0–112.9 | 0.00 | Below 97.0 or 97.0–97.9 | 0.00 |
| 113.0–114.9 | 0.25 | 98.0–98.9 | 0.25 |
| 115.0–116.9 | 0.50 | 99.0–99.9 | 0.50 |
| 117.0–119.9 | 0.75 | 100.0–100.9 | 0.75 |
| 120.0+ | 1.00 | 101.0+ | 1.00 |

These statistical projections are from the workbook; they are **not** sportsbook lines, and the extra diagnostics do **not** change the 12-build Player Rankings /107.50. Missing values are not substituted with an invented estimate. Quarter-point totals are shown with two decimal places so .25/.75 awards remain legible.

### 3. Player Stats

One section per scorecard build with raw/derived player metric values. Each of the first ten builds (Corner, Interior, Chaos, Attack, Star, Playmaker, Rebound, Upside, Fantasy, PRA) contains four player metrics. Roto contains ten player metrics; Matchup contains only team metrics.

### 4. Player Rankings

**12 builds / 107.50 maximum**, from the user's `NBA_12_Build_Blank_Scorecard_107_50(1).xlsx`. All 80 row thresholds (including quarter-point, 1.25, 1.5 and 2-point awards) are embedded in `app.py`. The scorecard itself does not need to be uploaded in the daily workflow.

- Ten 7.5-point builds: Corner, Interior, Chaos, Attack, Star, Playmaker, Rebound, Upside, Fantasy, PRA.
- Roto /20.
- Matchup /12.5.

The program uses the defending **opponent's** team statistics for each opposing-team metric, not the player's own defense. Game Total and absolute Spread use the player’s game, with spread taken from their workbook team row. Missing inputs remain blank and cause a Partial status; a real zero can score 0. Scores are assigned to the one-decimal-rounded input, using the exact original scorecard intervals. Calculations are not normalized upward to fill unavailable weights.

## Matching and stat calculations

- Team code variants like GS/GSW, NY/NYK, NO/NOP, PHO/PHX and SA/SAS are normalized. Named player aliases in the uploaded rules document are recognized, with no arbitrary fuzzy matches.
- The projections CSV determines the player roster. A projected player absent from the workbook remains visible with missing historical stats.
- Optimized lineup appearances are distinct per uploaded lineup row (eight DK slots); raw lineups stay separate from points.
- If both optimizer CSVs are uploaded, only one is used at a time to avoid counting main and night lineups together.
- Player 3PM = C3PM + ATB 3PM when no direct 3PM appears in the workbook.
- Opponent 3PTM = team C3PM + ATB 3PM; opponent 3PTA = C3PA + ATB 3PA. Opponent FTM is read directly from the extra Team Stats column.
- Minutes difference = CSV projected minutes minus last-six-game workbook MPG. Team OPP and player R-A values are not guessed from missing sources.
- All twelve requested Page 2 metrics have exact threshold matches in the uploaded scorecard.

## Local verification completed

- Python syntax compilation passed.
- Tested all 80 scorecard scoring rows with the actual scorecard tiers (no mismatches in the representative tier-boundary tests).
- Parsed the uploaded November 27 workbook: 22 teams and 322 player rows.
- MAIN: 181 projection players, all 2,400 optimized lineup appearances matched across 300 lineups; 172 players had complete 80-input data.
- LATE: 106 projection players, 2,399 of 2,400 appearances matched across 300 lineups; 102 players had complete data.
- Full interface-path smoke test passed with a Streamlit test stub. A live hosted Streamlit deployment has **not** been tested.

## File-name independent uploads (November 27 update)

All three uploader slots accept **any file name**, including renamed files with
spaces, dates, parenthetical suffixes, duplicate filenames and unconventional
extensions. Streamlit upload filters by extension have been removed. The app
checks actual workbook/CSV bytes and the expected content structure instead.

1. **NBA workbook:** any filename is fine, but its contents must be an Excel
   `.xlsx`-format ZIP workbook with `Team Stats` and `Player Stats` worksheets
   in the supported NBA layout. Worksheet/header names are data requirements,
   not restrictions on the uploaded file's filename.
2. **Player projections:** any filename is fine, but the CSV needs the required
   projection columns, including `PLAYER`, `TEAM`, `OPP`, `FPTS`, `MINUTES`,
   `SALARY` and `SLATE`.
3. **Optimized lineups:** any filename is fine. CSV roster-slot columns such as
   `PG`, `SG`, `SF`, `PF`, `C`, `G`, `F`, and `UTIL` are detected by content.
   Multiple uploads can have identical filenames. The selector identifies them
   as `File #1`, `File #2`, etc., not by matching names. Automatic selection
   chooses the best match from uploaded lineup contents.

Invalid file types or missing required data receive a visible error. Renaming
an arbitrary non-Excel/non-CSV file does not turn it into valid NBA data.

Regression checks with renamed November 27 files confirmed the master workbook,
projection pool, and independently selected main/night optimized lineups could
be loaded without referencing their original filenames. This is a local test,
not a verification of your live Streamlit deployment.


## Player Rankings — two-table layout (November 28 update)

Page 4 now shows **two tables at the top**. The detailed per-build point and threshold tabs remain below them.

### Chart 1: Overall & Combined Scores

Column order:

`Rank | Player Name | Team | OPP | Overall Score | Salary | Projected Minutes | Matchups | Lineups | Roto | Upside | Roto + Matchup + Upside + Fantasy | Fantasy + Star + PRA + Playmaker + Attack + Matchup | Upside + Chaos + Corner + Matchup | Rebound + Interior + Playmaker + Matchup | Chaos + Corner + Rebound + Upside`

- `Overall Score` is the **existing /107.50 player score**, not a new weighting scheme.
- `Matchups` is the points awarded in the existing **Matchup** scorecard build, while `Lineups` is the raw DraftKings optimizer lineup appearance count. They are distinct columns.
- The five combined scores are simple sums of the original build scores. No additional weights, thresholds or multipliers are introduced.
- The combined score remains **blank** when any one of its constituent build scores is unavailable. This prevents a partial total appearing as a complete subtotal.
- Player `Rank` is calculated by the existing overall score across the current selected player pool, before any on-screen name/team filters.

### Chart 2: Individual Build Scores

Column order:

`Rank | Player Name | Salary | Projected Minutes | Roto | Upside | Fantasy | PRA | Star | Playmaker | Attack | Interior | Rebound | Corner | Chaos`

- Both charts are directly downloadable as separate CSV files.
- Both charts display scored build values with **two decimals** so quarter-point scores (0.25 / 0.75) remain visible.
- Detailed tabs for all 12 builds remain available after the two charts, including the Matchup component breakdown.

### Verification

- Syntax compilation passed.
- November 27 workbook and MAIN projection pool: 181 eligible players; 300 optimized lineups and 2,400/2,400 lineup appearances matched.
- Each combined score tested against the sum of its named component builds.
- Verified exact column ordering and consistent overall ranks in both tables.
- Page 4 interface smoke test passed with a Streamlit stand-in. **Not tested on the hosted Streamlit deployment.**

### Unchanged

- Three uploaders remain filename-unlocked and validate their contents rather than filename or extension.
- Page 1 Team Essentials, Page 2 Matchup Score with Expected Outlook, and Page 3 Player Stats are unchanged.
- The 80 scoring rules, all 12 builds, and the /107.50 overall ranking formula are unchanged.
