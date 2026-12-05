# Orange NBA Viewer — COATI /210

Updated for **COATI_210_Point_Scoring_System(1).xlsx** (December 2026).

## Install / run

Replace `app.py` in your Streamlit project with the included `app.py` and keep `requirements.txt`:

```
streamlit>=1.35
pandas>=2.1
```

Local execution: `streamlit run app.py`.

The viewer still accepts three *content-validated, filename-unlocked* uploads: daily stats Excel (`Team Stats` and `Player Stats`), a player projections CSV, and lineup optimizer CSV files. Input filenames do not need to match specific patterns.

## Scoring maxima

| Category | Maximum |
|---|---:|
| Corner | 18.6 |
| Offensive | 23.4 |
| Attack | 24.0 |
| Transition | 18.0 |
| Interior | 19.8 |
| Slate | 27.0 |
| Roto Foundation | 9.0 |
| **Universal subtotal** | **139.8** |
| Cash (15 rules) | 27.0 |
| GPP (19 rules) | 27.0 |
| Battle Royale (12 rules) | 16.2 |
| **Master Overall (103 rules)** | **210.0** |

### Rankings

| Ranking | Maximum |
|---|---:|
| COATI (five builds) | 103.8 |
| Universal | 139.8 |
| Complete Cash | 166.8 |
| Complete GPP | 166.8 |
| BR View / Complete BR (salary-free) | 129.0 |
| Classic Overall (excludes BR) | 193.8 |
| Master Overall | 210.0 |
| RScore (Foundation + Cash + GPP + BR) | 79.2 |

All rankings use **raw earned points**; the previous normalized contest ratings remain retired.

## Exact six additional metrics

The 97 earlier rules have not changed. Every new rule awards 0, 0.3, 0.6, 0.9, 1.2, or 1.5 points for the inclusive ascending thresholds below:

| Rule | Metric and calculation | Thresholds for 0.3 → 1.5 |
|---|---|---|
| Cash C-15 | Projected FPTS per Minute = RG FPTS / RG MINUTES | 0.85, 0.95, 1.05, 1.15, 1.25 |
| GPP G-19 | Projected FPTS per Minute = RG FPTS / RG MINUTES | 0.85, 0.95, 1.05, 1.15, 1.25 |
| BR-9 | Projected FPTS per Minute = RG FPTS / RG MINUTES | 0.85, 0.95, 1.05, 1.15, 1.25 |
| BR-10 | RG SIM99TH Fantasy | 45, 55, 65, 75, 85 |
| BR-11 | Last-six USG% from Player Stats | 21, 24, 27, 30, 33 |
| BR-12 | Last-six STL + BLK + 3PM + OREB − TOV | 2.5, 3.6, 4.8, 5.9, 7.0 |

The new contest thresholds use *full-precision* raw values, not one-decimal rounding or normalization. A valid stat below the first threshold scores zero. Missing inputs yield a blank/partial score. Projected FPTS per Minute requires projected minutes greater than zero. For BR-12, all five underlying stats must be present; 3PM uses the workbook's supplied `3PM` when available, or derives it from corner + above-the-break makes when omitted, as the existing reader already did.

## Existing viewer functions retained

- Five pages: Team Essentials, Matchup Score, Player Stats, Player Rankings, and Q/D Injury Watch.
- Game slate sorted by **Pacific Time** and displayed in **12-hour AM/PM** format.
- Any game can be removed from the selected slate, excluding both teams from analysis.
- Player Rankings remain matchup-based and retain the specified main ranking column order and MC/PC through MI/PI breakdown.
- Q / D status tags, PG/SG/SF/PF/C positions (maximum two, never UTIL), and lineup counts/ownership remain separate.
- Red for zero, yellow for second-highest tier, green for maximum; unavailable values are left blank.
- **GPP G-14 uses last-six actual Team Pace**, including the `Team Pace` column in the newer daily workbook. It does **not** use `Expected Pace` as a substitute.

## Verification

- Python syntax compilation passed.
- All 103 scoring rule maxima and six new cutoff boundary sets passed.
- The 97 existing rules were compared against the COATI /201 app: 17,848 actual player-metric values and award amounts matched for 184 projection-eligible test players.
- New metric availability was checked on the November 27 test slate; missing inputs correctly remain partial.
- Team Pace checked for all six teams of the December 3 workbook, with no substitution from Expected Pace; PST times verified for 12:00 PM, 4:00 PM and 7:30 PM.
- Full Streamlit deployment/interactive testing was not available in this environment.

The uploaded COATI /210 source workbook was not modified. `COATI_210_Scoring_Reference.csv` lists all 103 scorecard rules and their source mappings.
