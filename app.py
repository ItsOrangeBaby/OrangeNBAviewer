#!/usr/bin/env python3
"""Orange NBA Viewer — COATIS matchup and player scoring system.
Content-validated daily uploads; 87 catalog rules; 77 applicable to each standard salary player; Q/D injury watch.
"""
from __future__ import annotations
import io, math, re, zipfile, json, hashlib, unicodedata
from xml.etree import ElementTree as ET
from decimal import Decimal, ROUND_HALF_UP
import pandas as pd
import streamlit as st

# GPP universal positive tiers: (minimum source value, points).
# SMASH and SIM Ceiling emphasize tournament upside at four points.
GPP_POSITIVE_TIERS = {
    'G-1': ((19,.5),(26,1),(33,2),(40,4)),    # SMASH%
    'G-5': ((26,.5),(30,1),(35,1.5),(40,2)), # Opportunity
    'G-6': ((45,.5),(55,1),(65,2),(80,4)),    # SIM Ceiling
    'G-7': ((20,.5),(24,1),(29,1.5),(34,2)), # Involvement Rate
    'G-8': ((30,.5),(40,1),(50,1.5),(65,2)), # Blended Fantasy
}
# Signed bands: inclusive ceiling of -2, start of 0, start of +1, start of +2.
GPP_SIGNED_BOUNDS = {
    'G-2': (97, 99, 101, 104), # Matchup Pace
    'G-3': (68, 73, 77, 82),   # OPP Scoring
    'G-4': (24, 26, 28, 31),   # OPP Defensive Production
}

# Cash universal positive tiers: each pair is (minimum source value, points).
CASH_POSITIVE_TIERS = {
    'C-1': ((1,.5),(40,1),(80,2),(120,4)),      # Number of Lineups
    'C-3': ((25,.5),(35,1),(45,1.5),(55,2)),   # Projected Fantasy
    'C-5': ((24,.5),(28,1),(32,1.5),(36,2)),   # Minutes; ascending final threshold
    'C-6': ((20,.5),(28,1),(36,1.5),(44,2)),   # SIM Floor
    'C-7': ((20,.5),(30,1),(40,2),(50,4)),     # Ownership
    'C-8': ((10,.5),(14,1),(18,1.5),(22,2)),   # Player Production
}
# Same signed convention as BR: <= low is -2, then -1/0/+1/+2.
CASH_SIGNED_BOUNDS = {
    'C-2': (215, 221, 226, 232), # Game Total
    'C-4': (83, 87, 91, 95),     # Opponent Production
}
# Convert original salary-specific tiers at the original thresholds.
# Old points -> new points; intervening tiers are removed.
SALARY_POINT_MAP = {0.6:0.5, 1.2:1.0, 1.8:1.5, 2.4:2.0}

# BR: seven positive metrics; each threshold earns the corresponding points.
BR_POSITIVE_POINTS = (0.5, 1.0, 1.5, 2.0)
BR_POSITIVE_THRESHOLDS = {
    'BR-2': (24, 28, 32, 36),   # Minutes
    'BR-3': (32, 40, 48, 54),   # Blended Fantasy
    'BR-4': (32, 40, 48, 54),   # SIM Average
    'BR-5': (10, 13, 16, 19),   # Player Production
    'BR-7': (25, 35, 45, 55),   # Projected Fantasy
    'BR-8': (20, 23, 26, 29),   # Involvement Rate
    'BR-9': (20, 30, 40, 50),   # Projected PRABS
}
# Signed bands: (inclusive ceiling of -2, start of 0, start of +1, start of +2).
# -1 applies strictly above the -2 ceiling and below the neutral threshold.
BR_SIGNED_BOUNDS = {
    'BR-1': (215, 221, 226, 232), # Game Total
    'BR-6': (115, 120, 125, 130), # Opponent Production
}

TEAM_CODES = {
    "Atlanta Hawks": "ATL", "Boston Celtics": "BOS", "Brooklyn Nets": "BKN",
    "Charlotte Hornets": "CHA", "Chicago Bulls": "CHI", "Cleveland Cavaliers": "CLE",
    "Dallas Mavericks": "DAL", "Denver Nuggets": "DEN", "Detroit Pistons": "DET",
    "Golden State Warriors": "GSW", "Houston Rockets": "HOU", "Indiana Pacers": "IND",
    "LA Clippers": "LAC", "Los Angeles Clippers": "LAC", "Los Angeles Lakers": "LAL",
    "Memphis Grizzlies": "MEM", "Miami Heat": "MIA", "Milwaukee Bucks": "MIL",
    "Minnesota Timberwolves": "MIN", "New Orleans Pelicans": "NOP",
    "New York Knicks": "NYK", "Oklahoma City Thunder": "OKC", "Orlando Magic": "ORL",
    "Philadelphia 76ers": "PHI", "Phoenix Suns": "PHX",
    "Portland Trail Blazers": "POR", "Sacramento Kings": "SAC",
    "San Antonio Spurs": "SAS", "Toronto Raptors": "TOR", "Utah Jazz": "UTA",
    "Washington Wizards": "WAS",
}


def valid_number_or_nan(value: object) -> float:
    """Convert numeric source input; blanks, errors and infinities stay unavailable.

    Crucially, a genuine zero remains 0.0. Invalid source values are not replaced
    by made-up numbers and cannot poison a player's total.
    """
    try:
        number = float(value)
    except (ValueError, TypeError, OverflowError):
        return float("nan")
    return number if math.isfinite(number) else float("nan")


def player_raw_stat_values(entry: dict, boxes: list[dict]) -> tuple[dict, list[str]]:
    """Flatten the nine player groups, checking duplicate column names."""
    result = {}
    conflicts = []
    for box, group in zip(boxes, entry["groups"]):
        for label, raw in zip(box["fields"], group):
            number = valid_number_or_nan(raw)
            if label in result:
                existing = result[label]
                if pd.notna(existing) and pd.notna(number) and not math.isclose(
                    float(existing), float(number), abs_tol=1e-8
                ):
                    conflicts.append(label)
                    result[label] = float("nan")
                elif pd.isna(existing) and pd.notna(number) and label not in conflicts:
                    result[label] = number
            else:
                result[label] = number
    # Additional headers after BD (the original 56-column, 9 x 6 layout) are
    # real source stats, not a tenth six-stat group. In the Nov 22 workbook,
    # column BE (57) is FTM. Keep it available to charts and player detail.
    for label, raw in entry.get("_extra_stats", {}).items():
        number = valid_number_or_nan(raw)
        if label in result:
            existing = result[label]
            if pd.notna(existing) and pd.notna(number) and not math.isclose(
                float(existing), float(number), abs_tol=1e-8
            ):
                conflicts.append(label)
                result[label] = float("nan")
            elif pd.isna(existing) and pd.notna(number) and label not in conflicts:
                result[label] = number
        else:
            result[label] = number

    # There is no standalone player 3PM in the verified Nov 22 workbook.
    # Its total is corner three makes + above-the-break three makes. Do not
    # confuse attempt columns (C3PA/ATB 3PA) with made three-pointers.
    # Prefer a real 3PM source if future workbooks provide one.
    if "3PM" not in result or pd.isna(result["3PM"]):
        corner = result.get("C3PM", float("nan"))
        above_break = result.get("ATB 3PM", float("nan"))
        if pd.notna(corner) and pd.notna(above_break):
            result["3PM"] = round(float(corner) + float(above_break), 1)

    # Recover total field goals from 2PM + total 3PM when no FGM exists.
    if "FGM" not in result or pd.isna(result["FGM"]):
        two = result.get("2PM", float("nan"))
        three = result.get("3PM", float("nan"))
        if pd.notna(two) and pd.notna(three):
            result["FGM"] = round(float(two) + float(three), 1)
    return result, conflicts


ESPN_CODE_ALIASES = {
    "GS": "GSW", "SA": "SAS", "NY": "NYK", "NO": "NOP", "PHO": "PHX",
    "UTAH": "UTA", "WSH": "WAS", "NJ": "BKN",
}


XML_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


XML_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


XML_PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def _col_idx(reference: str) -> int:
    match = re.match(r"[A-Z]+", reference)
    if not match:
        raise ValueError(f"Invalid Excel cell: {reference}")
    index = 0
    for char in match.group():
        index = index * 26 + ord(char) - ord("A") + 1
    return index - 1


def _read_rows(archive: zipfile.ZipFile, sheet_path: str, shared: list[str]) -> list[list]:
    root = ET.fromstring(archive.read(sheet_path))
    rows = []
    for row in root.findall(f".//{XML_MAIN}sheetData/{XML_MAIN}row"):
        values = {}
        for cell in row.findall(f"{XML_MAIN}c"):
            position = _col_idx(cell.attrib.get("r", "A1"))
            kind = cell.attrib.get("t", "")
            raw = cell.findtext(f"{XML_MAIN}v")
            if kind == "inlineStr":
                value = "".join(tag.text or "" for tag in cell.findall(f".//{XML_MAIN}t"))
            elif raw is None:
                value = None
            elif kind == "s":
                value = shared[int(raw)]
            elif kind in ("str", "e"):
                value = raw
            elif kind == "b":
                value = raw == "1"
            else:
                try:
                    number = float(raw)
                    value = int(number) if number.is_integer() else number
                except ValueError:
                    value = raw
            values[position] = value
        if values:
            rows.append([values.get(i) for i in range(max(values) + 1)])
    return rows


def parse_workbook(contents: bytes) -> dict:
    """Read the two-tab master workbook from upload bytes (no local file needed)."""
    with zipfile.ZipFile(io.BytesIO(contents)) as archive:
        shared = []
        if "xl/sharedStrings.xml" in archive.namelist():
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            shared = [
                "".join(t.text or "" for t in si.findall(f".//{XML_MAIN}t"))
                for si in root.findall(f"{XML_MAIN}si")
            ]

        book = ET.fromstring(archive.read("xl/workbook.xml"))
        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        relpaths = {r.attrib["Id"]: r.attrib["Target"] for r in rels.findall(f"{XML_PKG}Relationship")}
        source_sheets = {}
        for node in book.findall(f".//{XML_MAIN}sheets/{XML_MAIN}sheet"):
            target = relpaths[node.attrib[XML_REL + "id"]]
            if target.startswith("/"):
                filename = target.lstrip("/")
            elif target.startswith("xl/"):
                filename = target
            else:
                filename = "xl/" + target
            source_sheets[node.attrib["name"]] = _read_rows(archive, filename, shared)

    required = {"Team Stats": (25, 1, 4), "Player Stats": (56, 2, 9)}
    data = {}
    for sheet, (width, stat_start, expected_boxes) in required.items():
        if sheet not in source_sheets:
            raise ValueError(f'Missing required tab "{sheet}". Use an NBA master-format workbook.')
        rows = source_sheets[sheet]
        if len(rows) < 3:
            raise ValueError(f'"{sheet}" needs a grouped-header row, a column-header row, and data.')
        headers = (rows[1] + [None] * width)[:width]
        if any(not isinstance(h, str) or not h.strip() for h in headers):
            raise ValueError(f'"{sheet}" must have all {width} column headers in row 2.')
        if len(headers) != width or (width - stat_start) != 6 * expected_boxes:
            raise ValueError(f'Unexpected column layout in "{sheet}".')
        # Supplemental player columns may follow the original 56. Example:
        # column BE is FTM in the Nov 22 workbook. Preserve every named trailing
        # header without changing the nine original six-stat box boundaries.
        extra_fields = []
        team_extra_fields = []
        if sheet == "Team Stats":
            for extra_header in rows[1][width:]:
                if isinstance(extra_header, str) and extra_header.strip():
                    team_extra_fields.append(extra_header.strip())
                else:
                    break
        if sheet == "Player Stats":
            for extra_header in rows[1][width:]:
                if isinstance(extra_header, str) and extra_header.strip():
                    extra_fields.append(extra_header.strip())
                else:
                    break
            if len(set(headers + extra_fields)) != len(headers + extra_fields):
                raise ValueError('Player Stats contains duplicate source headers.')

        boxes = [
            {"name": (f"Team Box #{i+1}" if sheet == "Team Stats" else f"Player Stats #{i+1}"),
             "fields": headers[stat_start+6*i:stat_start+6*(i+1)]}
            for i in range(expected_boxes)
        ]
        entries = []
        for source in rows[2:]:
            data_width = width + len(extra_fields)
            row = (source + [None] * data_width)[:data_width]
            name = str(row[0]).strip() if row[0] is not None else ""
            if not name:
                continue  # Empty separator rows are not players or teams.

            # Uploaded daily workbooks may include supplemental tables BELOW the
            # standard 25-column team grid, plus source notes below Player Stats.
            # _read_rows intentionally omits completely blank Excel rows, so a
            # blank-row delimiter alone is not enough to locate these sections.
            # Stop at their header/title instead of counting those rows as
            # additional teams/players. The full workbook is left untouched.
            upper_name = name.upper()
            is_new_section = (
                name.casefold() == str(headers[0]).strip().casefold()
                or upper_name.startswith((
                    "MATCHUP CALCULATION INPUTS", "MATCHUP SOURCE TABLE",
                    "MATCHUP PROJECTION INPUTS", "MATCHUP PROJECTIONS",
                    "SOURCE:", "NOTES:", "DATA SOURCE:",
                ))
            )
            if sheet == "Player Stats" and (
                row[1] is None or str(row[1]).strip() == ""
            ):
                is_new_section = True  # Footer note, not an NBA player.
            if is_new_section:
                if entries:
                    break
                continue

            entry = {"name": name,
                     "groups": [row[stat_start+6*i:stat_start+6*(i+1)] for i in range(expected_boxes)]}
            if sheet == "Player Stats":
                entry["team"] = str(row[1]).strip()
                entry["_extra_stats"] = dict(zip(extra_fields, row[width:data_width]))
            elif team_extra_fields:
                entry["_team_projection"] = dict(zip(
                    team_extra_fields, (source + [None] * (width + len(team_extra_fields)))[
                        width:width + len(team_extra_fields)]))
            entries.append(entry)
        if not entries:
            raise ValueError(f'"{sheet}" has no data rows.')
        data[sheet] = {"boxes": boxes, "entries": entries,
                       "extra_fields": extra_fields}

    team_list = [t["name"] for t in data["Team Stats"]["entries"]]
    if len(team_list) != len(set(team_list)):
        raise ValueError("Team Stats contains duplicate team names.")
    data["teamNames"] = team_list
    return data


@st.cache_data(show_spinner=False)
def cached_workbook(contents: bytes) -> dict:
    return parse_workbook(contents)


def clean_player_name(raw: object) -> str:
    if pd.isna(raw):
        return ""
    value = str(raw).strip()
    # Remove a trailing player ID, or team abbreviation inside parentheses.
    value = re.sub(r"\s*\((?:\d{2,}|[A-Z]{2,4})\)\s*$", "", value)
    value = re.sub(r"\s*\[\d{2,}\]\s*$", "", value)
    # Sometimes a lineup export is `Last, First`.
    if value.count(",") == 1 and not re.search(r"\d", value):
        last, first = (p.strip() for p in value.split(",", 1))
        if last and first:
            value = first + " " + last
    value = unicodedata.normalize("NFKD", value)
    value = "".join(c for c in value if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]", "", value.casefold())


def normalized_team(raw: object) -> str:
    if pd.isna(raw):
        return ""
    team = str(raw).strip().upper()
    if team in TEAM_CODES.values():
        return team
    for name, code in TEAM_CODES.items():
        if name.casefold() == str(raw).strip().casefold():
            return code
    return ESPN_CODE_ALIASES.get(team, team)


def read_optional_csv(contents: bytes) -> pd.DataFrame:
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            result = pd.read_csv(io.BytesIO(contents), sep=None, engine="python",
                                 dtype=str, encoding=encoding)
            if len(result.columns) > 0:
                result.columns = [str(c).strip() for c in result.columns]
                return result.dropna(how="all")
        except (UnicodeDecodeError, pd.errors.ParserError, ValueError):
            pass
    raise ValueError("Unable to parse the uploaded CSV. Try exporting as a standard UTF-8 CSV.")


def roster_position_columns(columns: list[str]) -> list[str]:
    positions = r"(pg|sg|sf|pf|c|g|f|util|utility|flex|guard|forward|center|cpt|captain|mvp|star)"
    found = []
    for col in columns:
        key = str(col).strip().lower()
        # Standard DFS CSV roster slots (including pandas' duplicate `.1` headers).
        if re.fullmatch(positions + r"(?:[ ._-]?\d+)?", key) or re.fullmatch(r"player[ _-]?\d+", key):
            found.append(col)
    return found


def uploaded_workbook_check(contents: bytes) -> str | None:
    """Validate Excel by its ZIP structure, never its filename/extension."""
    if not contents:
        return "The NBA workbook is empty."
    try:
        with zipfile.ZipFile(io.BytesIO(contents)) as archive:
            if "xl/workbook.xml" not in archive.namelist():
                return "This is not an Excel .xlsx workbook (missing Excel workbook data)."
    except (OSError, zipfile.BadZipFile):
        return "The NBA workbook must contain Excel .xlsx data. The filename does not matter."
    return None


def uploaded_csv_check(contents: bytes) -> str | None:
    """Validate CSV text by bytes and parsing, not extension/filename."""
    if not contents:
        return "The CSV file is empty."
    if contents[:4] in (b"PK\x03\x04", b"PK\x05\x06") or b"\x00" in contents[:4096]:
        return "This is not a text CSV export. Please select the original CSV data file."
    try:
        table = read_optional_csv(contents)
        if not len(table.columns) or table.empty:
            return "This CSV has no usable rows."
    except (UnicodeError, ValueError, OSError, pd.errors.EmptyDataError) as exc:
        return f"Unable to read the CSV text: {exc}"
    return None


# COATIS revision — 48 COATIS rules plus unchanged supplementary and contest rules
# Self-contained: no scorecard file in the daily Streamlit uploads.
from decimal import Decimal, ROUND_HALF_UP
from collections import Counter, defaultdict

COATI_RULES = [{'build': 'Corner',
  'metric': 'Corner 3PTA',
  'id': 'MC-1',
  'max': 1.0,
  'source': 'T3',
  'tiers': [(1, '12.5+'),
            (0.5, '11.5–12.4'),
            (0.25, '10.5–11.4'),
            (0, '9.5–10.4'),
            (-0.25, '9.0–9.4'),
            (-0.5, '8.5–8.9'),
            (-1, '8.4 or less')],
  'signed_cutoffs': [12.5, 11.5, 10.5, 9.5, 9, 8.5]},
 {'build': 'Corner',
  'metric': '3PTM + AST',
  'id': 'MC-2',
  'max': 1.0,
  'source': 'T1',
  'tiers': [(1, '44.0+'),
            (0.5, '41.5–43.9'),
            (0.25, '40.0–41.4'),
            (0, '39.0–39.9'),
            (-0.25, '37.5–38.9'),
            (-0.5, '35.0–37.4'),
            (-1, '34.9 or less')],
  'signed_cutoffs': [44, 41.5, 40, 39, 37.5, 35]},
 {'build': 'Corner',
  'metric': 'C3PTM + 2nd Chance PTS',
  'id': 'MC-3',
  'max': 1.0,
  'source': 'T3 + T2',
  'tiers': [(1, '22.0+'),
            (0.5, '21.0–21.9'),
            (0.25, '20.0–20.9'),
            (0, '19.0–19.9'),
            (-0.25, '18.0–18.9'),
            (-0.5, '17.0–17.9'),
            (-1, '16.9 or less')],
  'signed_cutoffs': [22, 21, 20, 19, 18, 17]},
 {'build': 'Corner',
  'metric': 'C3PTA',
  'id': 'PC-1',
  'max': 4.0,
  'source': 'P4',
  'tiers': [(0.5, '1.5–1.9'), (1, '2.0–2.4'), (2, '2.5–2.9'), (4, '3.0+')]},
 {'build': 'Corner',
  'metric': '3PTM',
  'id': 'PC-2',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '2.0–2.4'), (1, '2.5–2.9'), (2, '3.0–3.4'), (4, '3.5+')]},
 {'build': 'Corner',
  'metric': 'OREB + AST',
  'id': 'PC-3',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '5.0–6.4'), (1, '6.5–7.9'), (2, '8.0–9.4'), (4, '9.5+')]},
 {'build': 'Corner',
  'metric': '%PTS 3PT',
  'id': 'PC-4',
  'max': 4.0,
  'source': 'P3',
  'tiers': [(0.5, '55.0–59.9'), (1, '60.0–64.9'), (2, '65.0–69.9'), (4, '70.0+')]},
 {'build': 'Corner',
  'metric': '3PT%',
  'id': 'PC-5',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '37.0–39.9'), (1, '40.0–42.9'), (2, '43.0–45.9'), (4, '46.0+')]},
 {'build': 'Offensive',
  'metric': 'FGA + FTA',
  'id': 'MO-1',
  'max': 1.0,
  'source': 'T1',
  'tiers': [(1, '116.5+'),
            (0.5, '114.0–116.4'),
            (0.25, '112.5–113.9'),
            (0, '110.0–112.4'),
            (-0.25, '108.5–109.9'),
            (-0.5, '106.5–108.4'),
            (-1, '106.4 or less')],
  'signed_cutoffs': [116.5, 114, 112.5, 110, 108.5, 106.5]},
 {'build': 'Offensive',
  'metric': 'NRA FGM + MR FGM',
  'id': 'MO-2',
  'max': 1.0,
  'source': 'T3',
  'tiers': [(1, '13.5+'),
            (0.5, '12.5–13.4'),
            (0.25, '12.0–12.4'),
            (0, '11.0–11.9'),
            (-0.25, '10.0–10.9'),
            (-0.5, '9.0–9.9'),
            (-1, '8.9 or less')],
  'signed_cutoffs': [13.5, 12.5, 12, 11, 10, 9]},
 {'build': 'Offensive',
  'metric': 'ATB 3PTM + AST',
  'id': 'MO-3',
  'max': 1.0,
  'source': 'T3 + T1',
  'tiers': [(1, '39.5+'),
            (0.5, '37.5–39.4'),
            (0.25, '36.5–37.4'),
            (0, '35.0–36.4'),
            (-0.25, '34.0–34.9'),
            (-0.5, '32.0–33.9'),
            (-1, '31.9 or less')],
  'signed_cutoffs': [39.5, 37.5, 36.5, 35, 34, 32]},
 {'build': 'Offensive',
  'metric': 'RA FGM + NRA FGM + FTM',
  'id': 'PO-1',
  'max': 4.0,
  'source': 'P4 + P2',
  'tiers': [(0.5, '4.5–5.9'), (1, '6.0–7.9'), (2, '8.0–9.9'), (4, '10.0+')]},
 {'build': 'Offensive',
  'metric': 'AST + MR FGA + 3PTA',
  'id': 'PO-2',
  'max': 4.0,
  'source': 'P2 + P4',
  'tiers': [(0.5, '10.0–12.4'), (1, '12.5–16.4'), (2, '16.5–19.9'), (4, '20.0+')]},
 {'build': 'Offensive',
  'metric': '%AST + %PTS + USG%',
  'id': 'PO-3',
  'max': 4.0,
  'source': 'P1',
  'tiers': [(0.5, '70.0–79.9'), (1, '80.0–89.9'), (2, '90.0–99.9'), (4, '100.0+')]},
 {'build': 'Offensive',
  'metric': '2FGM %UAST',
  'id': 'PO-4',
  'max': 4.0,
  'source': 'P3',
  'tiers': [(0.5, '54.0–60.9'), (1, '61.0–67.9'), (2, '68.0–74.9'), (4, '75.0+')]},
 {'build': 'Offensive',
  'metric': '3FGM %UAST',
  'id': 'PO-5',
  'max': 4.0,
  'source': 'P3',
  'tiers': [(0.5, '25.0–35.9'), (1, '36.0–44.4'), (2, '44.5–56.9'), (4, '57.0+')]},
 {'build': 'Attack',
  'metric': 'OPP PTS + REB + AST',
  'id': 'MA-1',
  'max': 1.0,
  'source': 'T1',
  'tiers': [(1, '191.0+'),
            (0.5, '185.0–190.9'),
            (0.25, '182.0–184.9'),
            (0, '177.0–181.9'),
            (-0.25, '174.0–176.9'),
            (-0.5, '170.0–173.9'),
            (-1, '169.9 or less')],
  'signed_cutoffs': [191, 185, 182, 177, 174, 170]},
 {'build': 'Attack',
  'metric': 'STL + RA FGM + C3PTM',
  'id': 'MA-2',
  'max': 1.0,
  'source': 'T1 + T3',
  'tiers': [(1, '30.5+'),
            (0.5, '29.5–30.4'),
            (0.25, '28.5–29.4'),
            (0, '27.0–28.4'),
            (-0.25, '26.0–26.9'),
            (-0.5, '25.5–25.9'),
            (-1, '25.4 or less')],
  'signed_cutoffs': [30.5, 29.5, 28.5, 27, 26, 25.5]},
 {'build': 'Attack',
  'metric': 'OPP NRA FGA + ATB 3PTA + FTA',
  'id': 'MA-3',
  'max': 1.0,
  'source': 'T3 + T1',
  'tiers': [(1, '73.0+'),
            (0.5, '71.0–72.9'),
            (0.25, '69.0–70.9'),
            (0, '67.0–68.9'),
            (-0.25, '65.0–66.9'),
            (-0.5, '62.0–64.9'),
            (-1, '61.9 or less')],
  'signed_cutoffs': [73, 71, 69, 67, 65, 62]},
 {'build': 'Attack',
  'metric': 'Last Six DK Fantasy',
  'id': 'PA-1',
  'max': 4.0,
  'source': 'HF',
  'tiers': [(0.5, '28.0–36.9'), (1, '37.0–45.9'), (2, '46.0–54.9'), (4, '55.0+')]},
 {'build': 'Attack',
  'metric': 'BLK + STL + 3PTM + DD',
  'id': 'PA-2',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '4.0–5.4'), (1, '5.5–6.9'), (2, '7.0–8.4'), (4, '8.5+')]},
 {'build': 'Attack',
  'metric': 'USG% + %DREB + %AST',
  'id': 'PA-3',
  'max': 4.0,
  'source': 'P1',
  'tiers': [(0.5, '65.0–74.9'), (1, '75.0–84.9'), (2, '85.0–94.9'), (4, '95.0+')]},
 {'build': 'Attack',
  'metric': '2PTA + FTA',
  'id': 'PA-4',
  'max': 4.0,
  'source': 'P2 + P4',
  'tiers': [(0.5, '13.0–15.9'), (1, '16.0–18.9'), (2, '19.0–21.9'), (4, '22.0+')]},
 {'build': 'Attack',
  'metric': '3PTA + AST',
  'id': 'PA-5',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '8.0–10.9'), (1, '11.0–13.9'), (2, '14.0–16.9'), (4, '17.0+')]},
 {'build': 'Transition',
  'metric': 'Fastbreak PTS + PTS Off TO',
  'id': 'MT-1',
  'max': 1.0,
  'source': 'T2',
  'tiers': [(1, '35.0+'),
            (0.5, '33.0–34.9'),
            (0.25, '31.5–32.9'),
            (0, '28.0–31.4'),
            (-0.25, '27.0–27.9'),
            (-0.5, '24.5–26.9'),
            (-1, '24.4 or less')],
  'signed_cutoffs': [35, 33, 31.5, 28, 27, 24.5]},
 {'build': 'Transition',
  'metric': 'STL + BLK',
  'id': 'MT-2',
  'max': 1.0,
  'source': 'T1',
  'tiers': [(1, '14.5+'),
            (0.5, '13.5–14.4'),
            (0.25, '13.0–13.4'),
            (0, '12.0–12.9'),
            (-0.25, '11.5–11.9'),
            (-0.5, '10.5–11.4'),
            (-1, '10.4 or less')],
  'signed_cutoffs': [14.5, 13.5, 13, 12, 11.5, 10.5]},
 {'build': 'Transition',
  'metric': 'FGA + FTA',
  'id': 'MT-3',
  'max': 1.0,
  'source': 'T1',
  'tiers': [(1, '116.0+'),
            (0.5, '114.0–115.9'),
            (0.25, '112.5–113.9'),
            (0, '110.0–112.4'),
            (-0.25, '108.5–109.9'),
            (-0.5, '106.5–108.4'),
            (-1, '106.4 or less')],
  'signed_cutoffs': [116, 114, 112.5, 110, 108.5, 106.5]},
 {'build': 'Transition',
  'metric': 'BLK + STL + FTM',
  'id': 'PT-1',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '5.0–6.9'), (1, '7.0–8.9'), (2, '9.0–10.9'), (4, '11.0+')]},
 {'build': 'Transition',
  'metric': 'AST + DREB − TOV',
  'id': 'PT-2',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '5.5–7.4'), (1, '7.5–9.4'), (2, '9.5–11.4'), (4, '11.5+')]},
 {'build': 'Transition',
  'metric': '%PTS Fastbreak',
  'id': 'PT-3',
  'max': 4.0,
  'source': 'P3',
  'tiers': [(0.5, '15.0–20.9'), (1, '21.0–26.9'), (2, '27.0–32.9'), (4, '33.0+')]},
 {'build': 'Transition',
  'metric': '%PTS Off Turnovers',
  'id': 'PT-4',
  'max': 4.0,
  'source': 'P3',
  'tiers': [(0.5, '15.0–20.9'), (1, '21.0–26.9'), (2, '27.0–32.9'), (4, '33.0+')]},
 {'build': 'Transition',
  'metric': '%STL + %BLK',
  'id': 'PT-5',
  'max': 4.0,
  'source': 'P1',
  'tiers': [(0.5, '45.0–59.9'), (1, '60.0–74.9'), (2, '75.0–89.9'), (4, '90.0+')]},
 {'build': 'Interior',
  'metric': 'Paint PTS + FTM',
  'id': 'MI-1',
  'max': 1.0,
  'source': 'T2 + T1',
  'tiers': [(1, '72.0+'),
            (0.5, '68.0–71.9'),
            (0.25, '65.0–67.9'),
            (0, '63.0–64.9'),
            (-0.25, '61.0–62.9'),
            (-0.5, '58.0–60.9'),
            (-1, '57.9 or less')],
  'signed_cutoffs': [72, 68, 65, 63, 61, 58]},
 {'build': 'Interior',
  'metric': 'OREB + RA FGA',
  'id': 'MI-2',
  'max': 1.0,
  'source': 'T1 + T3',
  'tiers': [(1, '42.0+'),
            (0.5, '38.0–41.9'),
            (0.25, '36.5–37.9'),
            (0, '34.0–36.4'),
            (-0.25, '32.5–33.9'),
            (-0.5, '30.0–32.4'),
            (-1, '29.9 or less')],
  'signed_cutoffs': [42, 38, 36.5, 34, 32.5, 30]},
 {'build': 'Interior',
  'metric': 'DREB + BLK',
  'id': 'MI-3',
  'max': 1.0,
  'source': 'T1',
  'tiers': [(1, '40.0+'),
            (0.5, '38.0–39.9'),
            (0.25, '37.0–37.9'),
            (0, '35.5–36.9'),
            (-0.25, '34.5–35.4'),
            (-0.5, '32.5–34.4'),
            (-1, '32.4 or less')],
  'signed_cutoffs': [40, 38, 37, 35.5, 34.5, 32.5]},
 {'build': 'Interior',
  'metric': 'RA FGM + OREB + FTM',
  'id': 'PI-1',
  'max': 4.0,
  'source': 'P4 + P2',
  'tiers': [(0.5, '8.0–9.9'), (1, '10.0–11.9'), (2, '12.0–13.9'), (4, '14.0+')]},
 {'build': 'Interior',
  'metric': 'DREB + BLK + NRA FGM',
  'id': 'PI-2',
  'max': 4.0,
  'source': 'P2 + P4',
  'tiers': [(0.5, '6.0–7.9'), (1, '8.0–9.9'), (2, '10.0–11.9'), (4, '12.0+')]},
 {'build': 'Interior',
  'metric': '%OREB + %FTA',
  'id': 'PI-3',
  'max': 4.0,
  'source': 'P1',
  'tiers': [(0.5, '40.0–54.9'), (1, '55.0–69.9'), (2, '70.0–84.9'), (4, '85.0+')]},
 {'build': 'Interior',
  'metric': '%PTS PITP',
  'id': 'PI-4',
  'max': 4.0,
  'source': 'P3',
  'tiers': [(0.5, '40.0–49.9'), (1, '50.0–59.9'), (2, '60.0–69.9'), (4, '70.0+')]},
 {'build': 'Interior',
  'metric': '%PTS FT',
  'id': 'PI-5',
  'max': 4.0,
  'source': 'P3',
  'tiers': [(0.5, '17.0–20.9'), (1, '21.0–24.9'), (2, '25.0–28.9'), (4, '29.0+')]},
 {'build': 'Synergy',
  'metric': 'Opponent DEF RTG',
  'id': 'MS-1',
  'max': 1.0,
  'source': 'T4',
  'tiers': [(1, '121.0+'),
            (0.5, '118.5–120.9'),
            (0.25, '116.5–118.4'),
            (0, '113.5–116.4'),
            (-0.25, '110.5–113.4'),
            (-0.5, '106.5–110.4'),
            (-1, '106.4 or less')],
  'signed_cutoffs': [121, 118.5, 116.5, 113.5, 110.5, 106.5]},
 {'build': 'Synergy',
  'metric': 'Expected Pace',
  'id': 'MS-2',
  'max': 1.0,
  'source': 'T4 (mean actual L6 team pace)',
  'tiers': [(1, '100.0+'),
            (0.5, '99.0–99.9'),
            (0.25, '98.0–98.9'),
            (0, '97.0–97.9'),
            (-0.25, '96.0–96.9'),
            (-0.5, '95.0–95.9'),
            (-1, '94.9 or less')],
  'signed_cutoffs': [100, 99, 98, 97, 96, 95]},
 {'build': 'Synergy',
  'metric': 'Expected Team Total',
  'id': 'MS-3',
  'max': 1.0,
  'source': 'S1 (own team implied total)',
  'tiers': [(1, '120.0+'),
            (0.5, '116.0–119.9'),
            (0.25, '113.0–115.9'),
            (0, '110.0–112.9'),
            (-0.25, '107.0–109.9'),
            (-0.5, '104.0–106.9'),
            (-1, '103.9 or less')],
  'signed_cutoffs': [120, 116, 113, 110, 107, 104]},
 {'build': 'Synergy',
  'metric': 'MPG',
  'id': 'PS-1',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '24.0–27.9'), (1, '28.0–31.9'), (2, '32.0–35.9'), (4, '36.0+')]},
 {'build': 'Synergy',
  'metric': 'USG%',
  'id': 'PS-2',
  'max': 4.0,
  'source': 'P1',
  'tiers': [(0.5, '23.0–25.9'), (1, '26.0–28.9'), (2, '29.0–31.9'), (4, '32.0+')]},
 {'build': 'Synergy',
  'metric': 'FGA',
  'id': 'PS-3',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '12.0–14.9'), (1, '15.0–17.9'), (2, '18.0–20.9'), (4, '21.0+')]},
 {'build': 'Synergy',
  'metric': 'FTA',
  'id': 'PS-4',
  'max': 4.0,
  'source': 'P2',
  'tiers': [(0.5, '4.0–5.9'), (1, '6.0–7.9'), (2, '8.0–9.9'), (4, '10.0+')]},
 {'build': 'Synergy',
  'metric': 'FGM %UAST',
  'id': 'PS-5',
  'max': 4.0,
  'source': 'P3',
  'tiers': [(0.5, '35.0–44.4'), (1, '44.5–55.4'), (2, '55.5–66.9'), (4, '67.0+')]},
 {'build': 'Cash',
  'metric': 'Number of Lineups',
  'id': 'C-1',
  'source': 'Generated lineup count',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Cash',
  'metric': 'Game Total',
  'id': 'C-2',
  'source': 'Projected combined game total',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Cash',
  'metric': 'Projected Fantasy',
  'id': 'C-3',
  'source': 'Projected DK FPTS',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Cash',
  'metric': 'OPP Production',
  'id': 'C-4',
  'source': 'L6 OPP (DREB + AST + 3PTM + RAFGM)',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Cash',
  'metric': 'Minutes',
  'id': 'C-5',
  'source': '(Projected MIN + L6 MPG) / 2',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Cash',
  'metric': 'SIM Floor',
  'id': 'C-6',
  'source': '(SIM15TH + SIM33RD) / 2',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Cash',
  'metric': 'Ownership',
  'id': 'C-7',
  'source': 'Projected OWN%',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Cash',
  'metric': 'Player Production',
  'id': 'C-8',
  'source': 'L6 (DREB + AST + 3PTM + RAFGM)',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Cash',
  'metric': 'Minutes Increase',
  'id': 'C-9',
  'max': 2.4,
  'source': 'Projected MIN - L6 MPG',
  'direction': '>=',
  'cutoffs': [(3.0, 0.3),
              (5.0, 0.6),
              (7.0, 0.9),
              (9.0, 1.2),
              (11.0, 1.5),
              (13.0, 1.8),
              (15.0, 2.1),
              (16.0, 2.4)],
  'tiers': [(0.3, '≥3'),
            (0.6, '≥5'),
            (0.9, '≥7'),
            (1.2, '≥9'),
            (1.5, '≥11'),
            (1.8, '≥13'),
            (2.1, '≥15'),
            (2.4, '≥16')],
  'eligibility': '$3,000–5,900',
  'salary_bands': [(3000, 4400), (4500, 5900)]},
 {'build': 'Cash',
  'metric': 'PPD',
  'id': 'C-10',
  'max': 2.4,
  'source': 'Projected FPTS / (Salary / 1000)',
  'direction': '>=',
  'cutoffs': [(4.9, 0.3),
              (5.4, 0.6),
              (5.9, 0.9),
              (6.4, 1.2),
              (6.9, 1.5),
              (7.4, 1.8),
              (7.9, 2.1),
              (8.0, 2.4)],
  'tiers': [(0.3, '≥4.9'),
            (0.6, '≥5.4'),
            (0.9, '≥5.9'),
            (1.2, '≥6.4'),
            (1.5, '≥6.9'),
            (1.8, '≥7.4'),
            (2.1, '≥7.9'),
            (2.4, '≥8')],
  'eligibility': '$4,500–7,400',
  'salary_bands': [(4500, 5900), (6000, 7400)]},
 {'build': 'Cash',
  'metric': 'Spread',
  'id': 'C-11',
  'max': 2.4,
  'source': 'ABS(projected game spread)',
  'direction': '<=',
  'cutoffs': [(8.5, 0.3),
              (7.5, 0.6),
              (6.5, 0.9),
              (5.5, 1.2),
              (4.5, 1.5),
              (3.5, 1.8),
              (2.5, 2.1),
              (1.5, 2.4)],
  'tiers': [(0.3, '≤8.5'),
            (0.6, '≤7.5'),
            (0.9, '≤6.5'),
            (1.2, '≤5.5'),
            (1.5, '≤4.5'),
            (1.8, '≤3.5'),
            (2.1, '≤2.5'),
            (2.4, '≤1.5')],
  'eligibility': '$7,500+',
  'salary_bands': [(7500, 9400), (9500, None)]},
 {'build': 'Cash',
  'metric': 'FPPM',
  'id': 'C-12',
  'max': 2.4,
  'source': 'Projected FPTS / Projected MIN',
  'direction': '>=',
  'cutoffs': [(0.8, 0.3),
              (0.85, 0.6),
              (0.9, 0.9),
              (0.95, 1.2),
              (1.0, 1.5),
              (1.05, 1.8),
              (1.1, 2.1),
              (1.15, 2.4)],
  'tiers': [(0.3, '≥0.8'),
            (0.6, '≥0.85'),
            (0.9, '≥0.9'),
            (1.2, '≥0.95'),
            (1.5, '≥1'),
            (1.8, '≥1.05'),
            (2.1, '≥1.1'),
            (2.4, '≥1.15')],
  'eligibility': '$3,000–4,400',
  'salary_bands': [(3000, 4400)]},
 {'build': 'Cash',
  'metric': 'OPTO%',
  'id': 'C-13',
  'max': 2.4,
  'source': 'Projected optimal lineup probability',
  'direction': '>=',
  'cutoffs': [(5.0, 0.3),
              (8.0, 0.6),
              (11.0, 0.9),
              (14.0, 1.2),
              (17.0, 1.5),
              (20.0, 1.8),
              (25.0, 2.1),
              (30.0, 2.4)],
  'tiers': [(0.3, '≥5'),
            (0.6, '≥8'),
            (0.9, '≥11'),
            (1.2, '≥14'),
            (1.5, '≥17'),
            (1.8, '≥20'),
            (2.1, '≥25'),
            (2.4, '≥30')],
  'eligibility': '$6,000–7,400',
  'salary_bands': [(6000, 7400)]},
 {'build': 'Cash',
  'metric': 'Usage Rating',
  'id': 'C-14',
  'max': 2.4,
  'source': 'L6 USG%',
  'direction': '>=',
  'cutoffs': [(21.0, 0.3),
              (23.0, 0.6),
              (25.0, 0.9),
              (27.0, 1.2),
              (29.0, 1.5),
              (31.0, 1.8),
              (33.0, 2.1),
              (35.0, 2.4)],
  'tiers': [(0.3, '≥21'),
            (0.6, '≥23'),
            (0.9, '≥25'),
            (1.2, '≥27'),
            (1.5, '≥29'),
            (1.8, '≥31'),
            (2.1, '≥33'),
            (2.4, '≥35')],
  'eligibility': '$7,500–9,400',
  'salary_bands': [(7500, 9400)]},
 {'build': 'Cash',
  'metric': 'Total Production',
  'id': 'C-15',
  'max': 2.4,
  'source': 'L6 (FGM + FTM + 3PTM + REB + AST + BLK + STL - TO)',
  'direction': '>=',
  'cutoffs': [(26.0, 0.3),
              (28.0, 0.6),
              (30.0, 0.9),
              (32.0, 1.2),
              (34.0, 1.5),
              (36.0, 1.8),
              (38.0, 2.1),
              (40.0, 2.4)],
  'tiers': [(0.3, '≥26'),
            (0.6, '≥28'),
            (0.9, '≥30'),
            (1.2, '≥32'),
            (1.5, '≥34'),
            (1.8, '≥36'),
            (2.1, '≥38'),
            (2.4, '≥40')],
  'eligibility': '$9,500+',
  'salary_bands': [(9500, None)]},
 {'build': 'GPP',
  'metric': 'SMASH%',
  'id': 'G-1',
  'source': 'Projected SMASH%',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'GPP',
  'metric': 'Matchup Pace',
  'id': 'G-2',
  'source': "Average of both teams' L6 PACE",
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'GPP',
  'metric': 'OPP Scoring',
  'id': 'G-3',
  'source': 'L6 OPP (FTA + 3PTA + MR FGA)',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'GPP',
  'metric': 'OPP Defensive Production',
  'id': 'G-4',
  'source': 'L6 OPP (STL + BLK + OREB)',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'GPP',
  'metric': 'Opportunity',
  'id': 'G-5',
  'source': '(Projected MIN + L6 MPG + Projected FPTS) / 3',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'GPP',
  'metric': 'SIM Ceiling',
  'id': 'G-6',
  'source': '(SIM90TH + SIM99TH) / 2',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'GPP',
  'metric': 'Involvement Rate',
  'id': 'G-7',
  'source': 'L6 (%PTS + %FGA + %FTA + %AST + %OREB + %DREB + USG% + %STL + %BLK) / 9',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'GPP',
  'metric': 'Blended Fantasy',
  'id': 'G-8',
  'source': '(L6 DK FPTS + Projected FPTS + CEILING) / 3',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'GPP',
  'metric': 'FPPM',
  'id': 'G-9',
  'max': 2.4,
  'source': 'Projected FPTS / Projected MIN',
  'direction': '>=',
  'cutoffs': [(0.95, 0.3),
              (1.0, 0.6),
              (1.05, 0.9),
              (1.1, 1.2),
              (1.15, 1.5),
              (1.2, 1.8),
              (1.25, 2.1),
              (1.3, 2.4)],
  'tiers': [(0.3, '≥0.95'),
            (0.6, '≥1'),
            (0.9, '≥1.05'),
            (1.2, '≥1.1'),
            (1.5, '≥1.15'),
            (1.8, '≥1.2'),
            (2.1, '≥1.25'),
            (2.4, '≥1.3')],
  'eligibility': '$3,000–4,400',
  'salary_bands': [(3000, 4400)]},
 {'build': 'GPP',
  'metric': 'Fantasy Difference',
  'id': 'G-10',
  'max': 2.4,
  'source': 'Projected FPTS - L6 DK FPTS',
  'direction': '>=',
  'cutoffs': [(3.0, 0.3),
              (5.0, 0.6),
              (7.0, 0.9),
              (9.0, 1.2),
              (11.0, 1.5),
              (13.0, 1.8),
              (15.0, 2.1),
              (16.0, 2.4)],
  'tiers': [(0.3, '≥3'),
            (0.6, '≥5'),
            (0.9, '≥7'),
            (1.2, '≥9'),
            (1.5, '≥11'),
            (1.8, '≥13'),
            (2.1, '≥15'),
            (2.4, '≥16')],
  'eligibility': '$3,000–5,900',
  'salary_bands': [(3000, 4400), (4500, 5900)]},
 {'build': 'GPP',
  'metric': 'Minutes Increase',
  'id': 'G-11',
  'max': 2.4,
  'source': 'Projected MIN - L6 MPG',
  'direction': '>=',
  'cutoffs': [(3.0, 0.3),
              (5.0, 0.6),
              (7.0, 0.9),
              (9.0, 1.2),
              (11.0, 1.5),
              (13.0, 1.8),
              (15.0, 2.1),
              (16.0, 2.4)],
  'tiers': [(0.3, '≥3'),
            (0.6, '≥5'),
            (0.9, '≥7'),
            (1.2, '≥9'),
            (1.5, '≥11'),
            (1.8, '≥13'),
            (2.1, '≥15'),
            (2.4, '≥16')],
  'eligibility': '$4,500–5,900',
  'salary_bands': [(4500, 5900)]},
 {'build': 'GPP',
  'metric': 'Ownership Leverage',
  'id': 'G-12',
  'max': 2.4,
  'source': 'OPTO% - OWN% (percentage points)',
  'direction': '>=',
  'cutoffs': [(1.0, 0.3),
              (2.0, 0.6),
              (3.0, 0.9),
              (4.0, 1.2),
              (5.0, 1.5),
              (6.0, 1.8),
              (7.0, 2.1),
              (8.0, 2.4)],
  'tiers': [(0.3, '≥1'),
            (0.6, '≥2'),
            (0.9, '≥3'),
            (1.2, '≥4'),
            (1.5, '≥5'),
            (1.8, '≥6'),
            (2.1, '≥7'),
            (2.4, '≥8')],
  'eligibility': '$6,000+',
  'salary_bands': [(6000, 7400), (7500, 9400), (9500, None)]},
 {'build': 'GPP',
  'metric': 'Projected Fantasy',
  'id': 'G-13',
  'max': 2.4,
  'source': 'Projected DK FPTS',
  'direction': '>=',
  'cutoffs': [(30.0, 0.3),
              (32.0, 0.6),
              (34.0, 0.9),
              (36.0, 1.2),
              (38.0, 1.5),
              (40.0, 1.8),
              (42.0, 2.1),
              (44.0, 2.4)],
  'tiers': [(0.3, '≥30'),
            (0.6, '≥32'),
            (0.9, '≥34'),
            (1.2, '≥36'),
            (1.5, '≥38'),
            (1.8, '≥40'),
            (2.1, '≥42'),
            (2.4, '≥44')],
  'eligibility': '$6,000–7,400',
  'salary_bands': [(6000, 7400)]},
 {'build': 'GPP',
  'metric': 'Ceiling Upside',
  'id': 'G-14',
  'max': 2.4,
  'source': 'CEILING - ((L6 DK FPTS + Projected FPTS) / 2)',
  'direction': '>=',
  'cutoffs': [(10.0, 0.3),
              (12.0, 0.6),
              (14.0, 0.9),
              (16.0, 1.2),
              (18.0, 1.5),
              (20.0, 1.8),
              (22.0, 2.1),
              (24.0, 2.4)],
  'tiers': [(0.3, '≥10'),
            (0.6, '≥12'),
            (0.9, '≥14'),
            (1.2, '≥16'),
            (1.5, '≥18'),
            (1.8, '≥20'),
            (2.1, '≥22'),
            (2.4, '≥24')],
  'eligibility': '$7,500–9,400',
  'salary_bands': [(7500, 9400)]},
 {'build': 'GPP',
  'metric': 'Total Production',
  'id': 'G-15',
  'max': 2.4,
  'source': 'L6 (FGM + FTM + 3PTM + REB + AST + BLK + STL - TO)',
  'direction': '>=',
  'cutoffs': [(26.0, 0.3),
              (28.0, 0.6),
              (30.0, 0.9),
              (32.0, 1.2),
              (34.0, 1.5),
              (36.0, 1.8),
              (38.0, 2.1),
              (40.0, 2.4)],
  'tiers': [(0.3, '≥26'),
            (0.6, '≥28'),
            (0.9, '≥30'),
            (1.2, '≥32'),
            (1.5, '≥34'),
            (1.8, '≥36'),
            (2.1, '≥38'),
            (2.4, '≥40')],
  'eligibility': '$9,500+',
  'salary_bands': [(9500, None)]},
 {'build': 'Battle Royale',
  'metric': 'Game Total',
  'id': 'BR-1',
  'source': 'Projected combined game total',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Battle Royale',
  'metric': 'Minutes',
  'id': 'BR-2',
  'source': '(Projected MIN + L6 MPG) / 2',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Battle Royale',
  'metric': 'Blended Fantasy',
  'id': 'BR-3',
  'source': '(L6 DK FPTS + FLOOR + CEILING) / 3',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Battle Royale',
  'metric': 'SIM',
  'id': 'BR-4',
  'source': '(SIM33RD + SIM66TH + SIM90TH) / 3',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Battle Royale',
  'metric': 'Player Production',
  'id': 'BR-5',
  'source': 'L6 (FGM + 3PTA + FTA + DREB + AST + STL + BLK - TO - FGA)',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Battle Royale',
  'metric': 'OPP Production',
  'id': 'BR-6',
  'source': 'L6 OPP (REB + AST + FTA + 3PTM + BLK + STL)',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Battle Royale',
  'metric': 'Projected Fantasy',
  'id': 'BR-7',
  'source': 'Projected DK FPTS',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Battle Royale',
  'metric': 'Involvement Rate',
  'id': 'BR-8',
  'source': 'L6 (%PTS + %FGA + %FTA + %AST + %OREB + %DREB + USG% + %STL + %BLK) / 9',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None},
 {'build': 'Battle Royale',
  'metric': 'Projected PRABS',
  'id': 'BR-9',
  'source': 'Projected (PTS + REB + AST + BLK + STL)',
  'direction': '>=',
  'eligibility': 'All salaries',
  'salary_bands': None}]
# Generate scoring cutoffs and displayed tiers from the centralized definitions.
assert set(BR_POSITIVE_THRESHOLDS)|set(BR_SIGNED_BOUNDS)=={r['id'] for r in COATI_RULES if r['build']=='Battle Royale'}
assert not set(BR_POSITIVE_THRESHOLDS)&set(BR_SIGNED_BOUNDS)
assert set(CASH_POSITIVE_TIERS)|set(CASH_SIGNED_BOUNDS)=={r['id'] for r in COATI_RULES if r['build']=='Cash' and r.get('salary_bands') is None}
assert not set(CASH_POSITIVE_TIERS)&set(CASH_SIGNED_BOUNDS)
assert set(GPP_POSITIVE_TIERS)|set(GPP_SIGNED_BOUNDS)=={r['id'] for r in COATI_RULES if r['build']=='GPP' and r.get('salary_bands') is None}
assert not set(GPP_POSITIVE_TIERS)&set(GPP_SIGNED_BOUNDS)
SIGNED_CONTEST_BOUNDS={**CASH_SIGNED_BOUNDS,**GPP_SIGNED_BOUNDS,**BR_SIGNED_BOUNDS}
UNIVERSAL_POSITIVE_TIERS={**CASH_POSITIVE_TIERS,**GPP_POSITIVE_TIERS}
for rule in COATI_RULES:
    rid=rule['id']
    if rid in SIGNED_CONTEST_BOUNDS:
        low,neutral,positive,high=SIGNED_CONTEST_BOUNDS[rid]
        assert low<neutral<positive<high
        rule.update(min=-2,max=2,contest_signed=True,signed_bounds=(low,neutral,positive,high),
                    cutoffs=[(low,-1),(neutral,0),(positive,1),(high,2)],
                    tiers=[(-2,f'≤{low:g}'),(-1,f'>{low:g} to <{neutral:g}'),
                           (0,f'{neutral:g} to <{positive:g}'),(1,f'{positive:g} to <{high:g}'),(2,f'≥{high:g}')])
    elif rid in UNIVERSAL_POSITIVE_TIERS:
        tiers=UNIVERSAL_POSITIVE_TIERS[rid]
        assert all(a[0]<b[0] and a[1]<=b[1] for a,b in zip(tiers,tiers[1:]))
        rule.update(min=0,max=tiers[-1][1],contest_signed=False,
                    cutoffs=list(tiers),tiers=[(0,f'<{tiers[0][0]:g}')]+[(pt,f'≥{cut:g}') for cut,pt in tiers])
    elif rule['build'] in ('Cash','GPP') and rule.get('salary_bands') is not None:
        # Exactly retain the original thresholds at the selected old point levels.
        cuts=[(cut,SALARY_POINT_MAP[oldpt]) for cut,oldpt in rule['cutoffs'] if oldpt in SALARY_POINT_MAP]
        assert len(cuts)==4
        direction=rule['direction']
        first=cuts[0][0]
        cmp='≥' if direction=='>=' else '≤'
        zero_cmp='<' if direction=='>=' else '>'
        rule.update(min=0,max=max(pt for _,pt in cuts),contest_signed=False,
                    cutoffs=cuts,tiers=[(0,f'{zero_cmp}{first:g}')]+[(pt,f'{cmp}{cut:g}') for cut,pt in cuts])
    elif rid in BR_POSITIVE_THRESHOLDS:
        cuts=BR_POSITIVE_THRESHOLDS[rid]
        assert len(cuts)==len(BR_POSITIVE_POINTS) and all(a<b for a,b in zip(cuts,cuts[1:]))
        rule.update(min=0,max=max(BR_POSITIVE_POINTS),contest_signed=False,
                    cutoffs=list(zip(cuts,BR_POSITIVE_POINTS)),
                    tiers=[(0,f'<{cuts[0]:g}')]+[(pt,f'≥{cut:g}') for cut,pt in zip(cuts,BR_POSITIVE_POINTS)])

BUILD_ORDER = list(dict.fromkeys(r["build"] for r in COATI_RULES))
RULE_INDEX = {r["id"]:r for r in COATI_RULES}
BUILD_MIN={b:sum(r.get('min', -1 if 'signed_cutoffs' in r else 0) for r in COATI_RULES if r['build']==b) for b in BUILD_ORDER}
SALARY_BANDS = [('30K–44K',3000,4400),('45K–59K',4500,5900),
                ('60K–74K',6000,7400),('75K–94K',7500,9400),('95K+',9500,None)]

def player_salary_band(salary):
    amount=valid_number_or_nan(salary)
    if pd.isna(amount):return 'Unknown'
    for label,minimum,maximum in SALARY_BANDS:
        if minimum <= amount and (maximum is None or amount <= maximum):return label
    return 'Outside specified bands'

def rule_applies(rule,salary):
    bands=rule.get('salary_bands')
    if bands is None:return True
    amount=valid_number_or_nan(salary)
    return pd.notna(amount) and any(low <= amount and (high is None or amount <= high)
                                    for low,high in bands)

UNIVERSAL_BUILDS = ("Corner","Offensive","Attack","Transition","Interior","Synergy")
CONTEST_BUILDS = ("Cash", "GPP", "Battle Royale")
RATING_CAPS = {}
RATING_WEIGHTS = {}
# Caps track the *applicable* legacy rules, not all 15 catalog rows.
BUILD_MAX = {b:round(sum(r['max'] for r in COATI_RULES if r['build']==b),2) for b in BUILD_ORDER}
for build in ('Cash','GPP'):
    BUILD_MAX[build]=max(round(sum(r['max'] for r in COATI_RULES
                                    if r['build']==build and rule_applies(r,salary)),2)
                         for _,salary,_ in SALARY_BANDS)
COATIS_MAX=round(sum(BUILD_MAX[b] for b in UNIVERSAL_BUILDS),2)
CONTEST_MAX=round(sum(BUILD_MAX[b] for b in CONTEST_BUILDS),2)
OVERALL_MAX=round(COATIS_MAX+CONTEST_MAX,2)
COMPLETE_CASH_MAX=round(COATIS_MAX+BUILD_MAX['Cash'],2)
COMPLETE_GPP_MAX=round(COATIS_MAX+BUILD_MAX['GPP'],2)
BR_VIEW_MAX=round(COATIS_MAX+BUILD_MAX['Battle Royale'],2)
CLASSIC_MAX=round(COATIS_MAX+BUILD_MAX['Cash']+BUILD_MAX['GPP'],2)
assert len(COATI_RULES)==87
assert all(sum(r['build']==b for r in COATI_RULES)==15 for b in ('Cash','GPP'))
assert sum(r['build']=='Battle Royale' for r in COATI_RULES)==9
assert all(sum(r['build']==b and rule_applies(r,salary) for r in COATI_RULES)==10
           for b in ('Cash','GPP') for _,salary,_ in SALARY_BANDS)
assert COATIS_MAX==138
assert BUILD_MIN['Battle Royale']==-4
assert BUILD_MIN['Cash']==-4
assert BUILD_MIN['GPP']==-6
assert sum(BUILD_MIN.values())==-32
COATI_NAMES = ('Corner','Offensive','Attack','Transition','Interior','Synergy')
TEAM_METRIC_IDS = [r['id'] for r in COATI_RULES if r['id'].startswith('M')]
_ALIAS = {'bobbyportis':'bobbyportisjr','mikelbrown':'mikelbrownjr',
 'jaimejaquez':'jaimejaquezjr','kellyoubre':'kellyoubrejr',
 'labaronphilon':'labaronphilonjr','chriscenac':'chriscenacjr',
 'ronharper':'ronharperjr','ludort':'luguentzdort',
 'terrenceshannon':'terrenceshannonjr','morezjohnson':'morezjohnsonjr',
 'walterclayton':'walterclaytonjr','marvinbagley':'marvinbagleyiii',
 'treymurphy':'treymurphyiii','tarrisreed':'tarrisreedjr',
 'robertwilliams':'robertwilliamsiii','moritzwagner':'moewagner'}


def canonical_name(v):
    key=clean_player_name(v)
    return _ALIAS.get(key,key)


def num(v):
    if isinstance(v,str):
        v=v.strip().replace(',','').replace('$','')
        if v.endswith('%'):v=v[:-1]
    return valid_number_or_nan(v)


def add(*v):
    x=[num(z) for z in v]
    return float('nan') if not x or any(pd.isna(z) for z in x) else float(sum(x))


def diff(a,b):
    a,b=num(a),num(b)
    return float(a-b) if pd.notna(a) and pd.notna(b) else float('nan')


def ratio(a,b):
    a,b=num(a),num(b)
    return float(a/b) if pd.notna(a) and pd.notna(b) and b>0 else float('nan')


def round_one(v):
    n=num(v)
    return float(Decimal(str(n)).quantize(Decimal('0.1'),rounding=ROUND_HALF_UP)) if pd.notna(n) else float('nan')


def tier_points(rule, raw):
    x=round_one(raw)
    if pd.isna(x):return float('nan')
    if 'signed_cutoffs' in rule:
        return next((points for cutoff,points in zip(rule['signed_cutoffs'],(1.0,0.5,0.25,0.0,-0.25,-0.5))
                     if x>=cutoff-1e-8),-1.0)
    # Every workbook cell gives the numeric scoring tier and a range. No guessed
    # cutoffs. A valid value below all qualifying tiers earns a genuine zero.
    earned=0.0
    for pt,label in rule['tiers']:
        text=str(label).replace(' ','').replace('$','').replace(',','').replace('–','-').replace('−','-')
        if text.endswith('+'):
            n=num(text[:-1]); hit=pd.notna(n) and x>=n-1e-8
        elif re.fullmatch(r'\d+(?:\.\d+)?-\d+(?:\.\d+)?',text):
            low,high=map(float,text.split('-'));hit=low-1e-8<=x<=high+1e-8
        else:
            n=num(text);hit=pd.notna(n) and abs(x-n)<1e-8
        if hit:earned=max(earned,float(pt))
    return round(earned,2)




def contest_points(rule, raw):
    """Full-precision contest thresholds, including signed environmental tiers."""
    x=num(raw)
    if pd.isna(x):
        # Revised scorecard: missing contest input = zero points AND flagged.
        # Raw Value stays NaN and is counted as missing in Inputs Present.
        return 0.0
    if rule.get('contest_signed'):
        low,neutral,positive,high=rule['signed_bounds']
        if x<=low:return -2.0
        if x<neutral:return -1.0
        if x<positive:return 0.0
        if x<high:return 1.0
        return 2.0
    direction=rule['direction']
    earned=0.0
    for cutoff,points in rule['cutoffs']:
        if (x>=cutoff-1e-10 if direction=='>=' else x<=cutoff+1e-10):
            earned=max(earned,points)
    return round(earned,2)


def injury_tag(raw):
    """Only explicit Q/D projection statuses are highlighted; missing is not healthy."""
    text=str(raw).strip().upper() if raw is not None and not pd.isna(raw) else ''
    if text in ('Q','QUESTIONABLE'):
        return 'Q'
    if text in ('D','DOUBTFUL'):
        return 'D'
    return ''


def injury_style(v):
    if v=='Q': return 'color:#E4A83D;font-weight:800;'
    if v=='D': return 'color:#E1535E;font-weight:800;'
    return ''


def style_injury(df):
    if 'Injury' not in df.columns:return df
    return df.style.map(injury_style,subset=['Injury'])

def score_style(points,maximum):
    if pd.isna(points):return ''
    p=float(points); m=float(maximum)
    if abs(p)<1e-9:return 'color:#E05B63;font-weight:700;'
    if abs(p-m)<1e-8:return 'color:#24B66C;font-weight:750;'
    levels=sorted({float(v) for r in COATI_RULES for v,_ in r['tiers'] if float(v)<=m})
    # Use the SECOND-HIGHEST *available* point tier for that metric.
    penult=levels[-2] if len(levels)>=2 else None
    if penult is not None and abs(p-penult)<1e-8:return 'color:#E2B242;font-weight:700;'
    return ''


def score_color(points,rule):
    if pd.isna(points):return ''
    p=float(points);m=rule['max']
    if rule.get('contest_signed'):
        color={2:'#25B86D',1:'#65A30D',-1:'#F97316',-2:'#E05B63'}.get(p)
        return f'color:{color};font-weight:750;' if color else ''
    if 'signed_cutoffs' in rule:
        colors={1.0:'#25B86D',0.5:'#65A30D',0.25:'#84CC16',-0.25:'#E8B447',-0.5:'#F97316',-1.0:'#E05B63'}
        color=colors.get(p)
        return f'color:{color};font-weight:750;' if color else ''
    if abs(p)<1e-8:return 'color:#E05B63;font-weight:750;'
    if abs(p-m)<1e-8:return 'color:#25B86D;font-weight:750;'
    levels=sorted(set([0.0,*[float(v) for v,_ in rule['tiers']]]))
    if len(levels)>2 and abs(p-levels[-2])<1e-8:return 'color:#E8B447;font-weight:750;'
    return ''


def metric_table(df, points_col='Points', value_col='Value', rule_col='ID', download=None, key=None):
    if df.empty:
        st.info('No matching data for this scope.');return
    styled=df.style
    if all(c in df.columns for c in (points_col,rule_col)):
        def cell_styles(row):
            rule=RULE_INDEX.get(str(row[rule_col]))
            # A missing source input earns zero in the revised contest scorecard,
            # but is not the same as a valid below-cutoff zero. Leave it neutral.
            style=score_color(row[points_col],rule) if rule and pd.notna(row.get(value_col)) else ''
            return [style if col in (points_col,value_col) else '' for col in row.index]
        styled=styled.apply(cell_styles,axis=1)
    show_cols=df.copy()
    st.dataframe(styled,hide_index=True,use_container_width=True,height=min(640,85+34*len(df)))
    if download:
        st.download_button('Download CSV',df.to_csv(index=False).encode('utf-8-sig'),
                           file_name=download,mime='text/csv',key=key or download)


def plain_table(df, file=None,key=None, max_height=520):
    if df.empty:st.info('No rows to display.');return
    st.dataframe(df,hide_index=True,use_container_width=True,height=min(max_height,85+32*len(df)))
    if file:st.download_button('Download CSV',df.to_csv(index=False).encode('utf-8-sig'),file_name=file,mime='text/csv',key=key or file)


def pacific_clock(minutes):
    """Show PT game times as 12-hour clock values, never military time."""
    if minutes is None or not math.isfinite(float(minutes)) or minutes >= 1440 or minutes < 0:
        return 'Time unavailable'
    hour, minute = divmod(int(minutes), 60)
    return f'{hour % 12 or 12}:{minute:02d} {"AM" if hour < 12 else "PM"} PT'


def matchup_summary(detail_frame):
    """One row per offensive opportunity; no repeated metric tables."""
    keys=['Matchup','Opponent benefits','Defense']
    if detail_frame.empty:
        return pd.DataFrame()
    by_build=(detail_frame.groupby([*keys,'Build'],as_index=False,sort=False)['Points']
              .sum(min_count=1))
    matrix=by_build.pivot(index=keys,columns='Build',values='Points').reset_index()
    for build in COATI_NAMES:
        if build not in matrix:matrix[build]=float('nan')
    max_team=sum(RULE_INDEX[rid]['max'] for rid in TEAM_METRIC_IDS)
    matrix[f'COATIS Matchup / ±{max_team:g}']=matrix[list(COATI_NAMES)].sum(axis=1,min_count=1)
    coverage=(detail_frame.groupby(keys,as_index=False)['Points'].count()
              .rename(columns={'Points':'Metrics available'}))
    return matrix.merge(coverage,on=keys,how='left')


def player_build_matrix(filtered_players, detailed, build, value_mode, scope='All metrics'):
    """Wide ranking table: one metric per column, with earned points or source values."""
    rules=[r for r in COATI_RULES if r['build']==build]
    matchup_ids=set(TEAM_METRIC_IDS)
    if scope=='Matchup / game metrics':rules=[r for r in rules if r['id'] in matchup_ids]
    elif scope=='Player metrics':rules=[r for r in rules if r['id'] not in matchup_ids]
    elif scope=='Universal metrics':rules=[r for r in rules if r.get('salary_bands') is None]
    elif scope=='Salary-specific metrics':rules=[r for r in rules if r.get('salary_bands') is not None]
    elif scope=='Signed metrics':rules=[r for r in rules if r.get('contest_signed')]
    elif scope=='Positive metrics':rules=[r for r in rules if not r.get('contest_signed')]
    basis=filtered_players[['Rank','Player','Injury','Pos','Team','OPP']].copy()
    subset=detailed[(detailed['Build']==build)&(detailed['ID'].isin([r['id'] for r in rules]))]
    idx=['Player','Team']
    points=subset.pivot(index=idx,columns='ID',values='Points').reset_index()
    values=subset.pivot(index=idx,columns='ID',values='Value').reset_index()
    for rule in rules:
        if rule['id'] not in points:points[rule['id']]=float('nan')
        if rule['id'] not in values:values[rule['id']]=float('nan')
    points=basis.merge(points,on=idx,how='left',validate='one_to_one')
    values=basis.merge(values,on=idx,how='left',validate='one_to_one')
    frame=points.copy() if value_mode=='Points earned' else values.copy()
    source=points.copy()
    # For the display, keep missing raw inputs blank while the underlying awarded
    # points remain zero and are included in totals. Source availability is explicit.
    if value_mode=='Points earned':
        for rule in rules:
            rid=rule['id']
            frame.loc[values[rid].isna(),rid]=float('nan')
    chosen=[]
    for rule in rules:
        rid=rule['id']
        label=f"{rid} · {rule['metric']}"
        frame[label]=frame.pop(rid) if rid in frame else float('nan')
        source[label]=source.pop(rid) if rid in source else float('nan')
        chosen.append(label)
    # Missing contest metrics earn zero, but their raw input is still flagged as absent.
    frame.insert(6,'Build Points',points[[r['id'] for r in rules]].sum(axis=1,min_count=1))
    if build in CONTEST_BUILDS:
        eligible=subset.groupby(idx).size().rename('Eligible').reset_index()
        actual_count=basis.merge(eligible,on=idx,how='left',validate='one_to_one')['Eligible'].fillna(0).astype(int).astype(str)
    else:
        actual_count=str(len(rules))
    frame.insert(7,'Stats',values[[r['id'] for r in rules]].notna().sum(axis=1).astype(str)+'/'+actual_count)
    frame=frame[['Rank','Player','Injury','Pos','Team','OPP','Build Points','Stats',*chosen]]
    styled=style_injury(frame).format({c:('{:.2f}' if value_mode=='Points earned' or (build in CONTEST_BUILDS) else '{:.1f}') for rule,c in zip(rules,chosen)},na_rep='—')
    for rule,col in zip(rules,chosen):
        if value_mode=='Points earned':
            styled=styled.map(lambda v,r=rule: score_color(v,r),subset=[col])
        else:
            # Source statistics take the color of the points they actually earned.
            expected=source[col].tolist()
            styled=styled.apply(lambda series,values=expected,r=rule:
                                [score_color(pt,r) if pd.notna(raw) else ''
                                 for pt,raw in zip(values,series)],axis=0,subset=[col])
    return frame,styled


# Daily-use ranking layout. Detailed totals remain available on demand.
RANKING_MAIN_COLUMNS=[
    'Rank','Player','Pos','Team','OPP','Injury','Salary','Salary Range',
    '# of lineups','Projected Minutes','Overall Points','COATIS','Cash','GPP','BR',
    'Matchup Score','PScore',
]
RANKING_EXTRA_COLUMNS=[
    'Contest Total','Complete Cash','Complete GPP','BR View',
    'Cash Universal','Cash Salary','Cash Signed','Cash Positive','GPP Universal','GPP Salary','GPP Signed','GPP Positive','BR Signed','BR Positive',
    'MC','PC','MO','PO','MA','PA','MT','PT','MI','PI','MS','PS',
]
RANKING_DISPLAY_NAMES={'Lineups':'# of lineups','Battle Royale':'BR','MScore':'Matchup Score'}


def ranking_display_frame(visible, score_sort, show_extras=False):
    """Default to the daily-use columns; expose other scores only by request."""
    frame=visible.rename(columns=RANKING_DISPLAY_NAMES)
    columns=RANKING_MAIN_COLUMNS.copy()
    # The explicitly selected ranking statistic remains visible if it would
    # otherwise be hidden, including individual Excel/metric rank values.
    selected=RANKING_DISPLAY_NAMES.get(score_sort,score_sort)
    if selected not in columns and selected in frame.columns:
        columns.append(selected)
    if show_extras:
        columns.extend(c for c in RANKING_EXTRA_COLUMNS if c not in columns)
    return frame[columns]


def raw_player_table(workbook, active_teams):
    """Use the workbook's own field order, without projections or derived statistics."""
    sheet=workbook['Player Stats']
    fields=[f for b in sheet['boxes'] for f in b['fields']]+sheet['extra_fields']
    records=[]
    for entry in sheet['entries']:
        team=normalized_team(entry.get('team'))
        if team not in active_teams:continue
        raw={}
        for box,values in zip(sheet['boxes'],entry['groups']):
            raw.update(zip(box['fields'],values))
        raw.update(entry.get('_extra_stats',{}))
        records.append({'Player':entry['name'],'Team':team,**{k:num(raw.get(k)) for k in fields}})
    return pd.DataFrame(records,columns=['Player','Team',*fields])


def player_display_table(workbook, active_teams, players):
    """Add projected MIN from the selected CSV pool to actual workbook stats."""
    raw=raw_player_table(workbook,active_teams)
    minutes={p['key']:qfield(p,'MINUTES') for p in players}
    raw['Projected Minutes']=[minutes.get((canonical_name(name),team),float('nan'))
                              for name,team in raw[['Player','Team']].itertuples(index=False,name=None)]
    return raw


PLAYER_CONTEXT_FIELDS=['MPG','Projected Minutes']
ALL_PLAYER_STATS='All stats (Excel order)'


def player_workbook_groups(workbook):
    """Display at most eight source stats alongside the two minute columns."""
    sheet=workbook['Player Stats']
    source_fields=[f for b in sheet['boxes'] for f in b['fields']]+sheet['extra_fields']
    fields=list(dict.fromkeys(f for f in source_fields if f not in PLAYER_CONTEXT_FIELDS))
    groups={}
    for start in range(0,len(fields),8):
        chunk=fields[start:start+8]
        groups[f"Group {start//8+1} · {', '.join(chunk)}"]=[*PLAYER_CONTEXT_FIELDS,*chunk]
    groups[ALL_PLAYER_STATS]=[*PLAYER_CONTEXT_FIELDS,*fields]
    return groups


def ranked_workbook_table(ranked, workbook, active_teams, fields, score_col):
    raw=raw_player_table(workbook,active_teams)
    raw['_key']=raw['Player'].map(canonical_name)
    raw=raw.drop_duplicates(['_key','Team'])
    base_columns=['Rank','Player','Team','OPP','Injury','Pos',score_col]
    if 'Projected Minutes' in fields and 'Projected Minutes' not in base_columns:
        base_columns.append('Projected Minutes')
    base=ranked[base_columns].copy()
    base['_key']=base['Player'].map(canonical_name)
    source_fields=[field for field in fields if field!='Projected Minutes']
    # Keep projection-only players in the ranking; raw workbook stats are blank.
    result=base.merge(raw[['_key','Team',*source_fields]],on=['_key','Team'],how='left',validate='many_to_one')
    return result[list(dict.fromkeys(['Rank','Player','Team','OPP','Injury','Pos',score_col,*fields]))]


def get_team_data(workbook):
    data={}
    for e in workbook['Team Stats']['entries']:
        code=normalized_team(e['name'])
        if code not in TEAM_CODES.values():continue
        stats={}
        for box,values in zip(workbook['Team Stats']['boxes'],e['groups']):
            for name,v in zip(box['fields'],values):stats[name]=num(v)
        for field,v in e.get('_team_projection',{}).items():
            n=num(v);stats[field]=n if pd.notna(n) else v
        data[code]=stats
    return data


def tfield(t,k):
    if t is None:return float('nan')
    n=num(t.get(k))
    if pd.notna(n):return n
    if k=='DEF RTG':
        allowed={'defrtg','defrtglast6','defensiverating','defensiveratinglast6',
                 'last6defrtg','last6defensiverating','teamdefrtg','teamdefrtglast6','drtg','drtglast6'}
        for source_name,value in t.items():
            normalized=re.sub(r'[^a-z0-9]','',str(source_name).casefold())
            if normalized in allowed and pd.notna(num(value)):return num(value)
    if k=='PACE':
        # The current NBA Excel workbook stores actual last-six-game team pace
        # in Team Stats column AM, header "Team Pace (Last 6)". This is G-9's source.
        # Keep it separate from column AA "Expected Pace", a projection that
        # MUST NOT be used as a fallback for actual last-six pace.
        allowed={'teampace','actualteampace','last6teampace',
                 'pace','last6pace','lastsixpace','teaml6pace','teampacelast6',
                 't4pace','last6gamepace'}
        for source_name,value in t.items():
            normalized=re.sub(r'[^a-z0-9]','',str(source_name).casefold())
            if normalized in allowed:
                actual=num(value)
                if pd.notna(actual):return actual
    if k=='OPP 3PM':
        return diff(tfield(t,'OPP FGM'),tfield(t,'OPP 2PM'))
    if k=='OPP 3PTA':return add(tfield(t,'ATB 3PA'),tfield(t,'C3PA'))
    if k=='OPP 2PTA':return diff(tfield(t,'OPP FGA'),tfield(t,'OPP 3PTA'))
    if k=='OPP REB':return add(tfield(t,'OPP OREB'),tfield(t,'OPP DREB'))
    return float('nan')


def pfield(p,k):
    return num(p['stats'].get(k)) if p else float('nan')


def qfield(p,k):
    return num(p['proj'].get(k)) if p else float('nan')


# Exact workbook "Metric Sources" field mappings, keyed by scorecard ID.
TEAM_FORMULAS={'MC-1': ['C3PA'],
 'MC-2': ['OPP 3PM', 'OPP AST'],
 'MC-3': ['C3PM', 'OPP PTS 2ND CHANCE'],
 'MO-1': ['OPP FGA', 'OPP FTA'],
 'MO-2': ['NRA FGM', 'MR FGM'],
 'MO-3': ['ATB 3PM', 'OPP AST'],
 'MA-1': ['OPP PTS', 'OPP OREB', 'OPP DREB', 'OPP AST'],
 'MA-2': ['OPP STL', 'RA FGM', 'C3PM'],
 'MA-3': ['NRA FGA', 'ATB 3PA', 'OPP FTA'],
 'MT-1': ['OPP PTS FB', 'OPP PTS OFF TOV'],
 'MT-2': ['OPP STL', 'OPP BLK'],
 'MT-3': ['OPP FGA', 'OPP FTA'],
 'MI-1': ['OPP PTS PAINT', 'OPP FTM'],
 'MI-2': ['OPP OREB', 'RA FGA'],
 'MI-3': ['OPP DREB', 'OPP BLK'],
 'MS-1': ['DEF RTG']}
PLAYER_FORMULAS={'PC-1': ['C3PA'],
 'PC-2': ['3PM'],
 'PC-3': ['OREB', 'AST'],
 'PC-4': ['%PTS 3PT'],
 'PC-5': ['3P%'],
 'PO-1': ['RA FGM', 'NRA FGM', 'FTM'],
 'PO-2': ['AST', 'MR FGA', '3PA'],
 'PO-3': ['%AST', '%PTS', 'USG%'],
 'PO-4': ['2FGM %UAST'],
 'PO-5': ['3FGM %UAST'],
 'PA-1': ['Last 6 DK Fantasy'],
 'PA-2': ['BLK', 'STL', '3PM', 'DD2'],
 'PA-3': ['USG%', '%DREB', '%AST'],
 'PA-5': ['3PA', 'AST'],
 'PT-1': ['BLK', 'STL', 'FTM'],
 'PT-3': ['%PTS FBPs'],
 'PT-4': ['%PTS OffTO'],
 'PT-5': ['%STL', '%BLK'],
 'PI-1': ['RA FGM', 'OREB', 'FTM'],
 'PI-2': ['DREB', 'BLK', 'NRA FGM'],
 'PI-3': ['%OREB', '%FTA'],
 'PI-4': ['%PTS PITP'],
 'PI-5': ['%PTS FT'],
 'PS-1': ['MPG'],
 'PS-2': ['USG%'],
 'PS-3': ['FGA'],
 'PS-4': ['FTA'],
 'PS-5': ['FGM %UAST']}
MATCHUP_CONTEXT_IDS=('MS-2','MS-3')
assert set(TEAM_FORMULAS)|set(MATCHUP_CONTEXT_IDS)==set(TEAM_METRIC_IDS)
assert {r['id'] for r in COATI_RULES if r['id'].startswith('P')}==set(PLAYER_FORMULAS)|{'PA-4','PT-2'}

def metric_source(rule_id,p,opp,own,context):
    if rule_id=='MS-2':return ratio(add(tfield(own,'PACE'),tfield(opp,'PACE')),2)
    if rule_id=='MS-3':
        total=tfield(own,'Expected Team Total')
        return total if pd.notna(total) else ratio(diff(tfield(own,'Game Total'),tfield(own,'Spread')),2)
    if rule_id=='PA-4':
        two=pfield(p,'2PA')
        if pd.isna(two):two=diff(pfield(p,'FGA'),pfield(p,'3PA'))
        return add(two,pfield(p,'FTA'))
    if rule_id=='PT-2':return diff(add(pfield(p,'AST'),pfield(p,'DREB')),pfield(p,'TOV'))
    if rule_id in TEAM_FORMULAS:
        return add(*(tfield(opp,k) for k in TEAM_FORMULAS[rule_id]))
    if rule_id in PLAYER_FORMULAS:
        return add(*(pfield(p,k) for k in PLAYER_FORMULAS[rule_id]))
    raise KeyError(f'Missing source formula for {rule_id}')


def available_positions(raw):
    # Use only provider POS eligibility, never the player's optimizer roster slot.
    # No UTIL/G/F/CPT tags are admitted as NBA positions.
    items=re.findall(r'(?<![A-Z])(PG|SG|SF|PF|C)(?![A-Z])',str(raw).upper())
    return ','.join(list(dict.fromkeys(items))[:2]) or '—'


def parse_players(csv_bytes,workbook,team_data,pool):
    df=read_optional_csv(csv_bytes)
    cols={str(c).strip().upper():c for c in df.columns}
    required={'PLAYER','TEAM','OPP','FPTS','MINUTES'}
    missing=required-set(cols)
    if missing:raise ValueError('Projections CSV missing: '+', '.join(sorted(missing)))
    if pool!='All pools' and 'SLATE' in cols:
        df=df[df[cols['SLATE']].fillna('').astype(str).str.upper().str.strip()==pool]
    by_key={}
    for entry in workbook['Player Stats']['entries']:
        team=normalized_team(entry.get('team'))
        if team not in team_data:continue
        key=(canonical_name(entry['name']),team)
        raw,conflicts=player_raw_stat_values(entry,workbook['Player Stats']['boxes'])
        if conflicts:
            # No invented stat values when repeated columns conflict.
            pass
        by_key[key]=(entry['name'],raw)
    selected=[];seen=set();duplicate=0
    for _,row in df.iterrows():
        name=str(row[cols['PLAYER']]).strip();team=normalized_team(row[cols['TEAM']]);opp=normalized_team(row[cols['OPP']])
        if not re.search('[A-Za-z]',name) or team not in team_data:continue
        key=(canonical_name(name),team)
        if key in seen:duplicate+=1;continue
        seen.add(key)
        found=by_key.get(key)
        stats=found[1] if found else {}
        proj={col:num(row[field]) for col,field in cols.items() if col not in ('PLAYER','TEAM','OPP','POS','SLATE','INJURY','SCHEDULE_ID')}
        selected.append({'name':found[0] if found else name,'team':team,'opp':opp,
                         'position':available_positions(row[cols['POS']]) if 'POS' in cols else '—',
                         'stats':stats,'proj':proj,'key':key,
                         'game':tuple(sorted((team,opp))),
                         'source':'Workbook' if found else 'Projection only',
                         'injury':injury_tag(row[cols['INJURY']]) if 'INJURY' in cols else ''})
    return selected,duplicate


def optimizer_matches(uploads,players):
    # Cache independent choices. Identical filenames are fine; the uploader index
    # determines which file is selected. Never merge MAIN and NIGHT lineups.
    by_name=defaultdict(set)
    for p in players:by_name[p['key'][0]].add(p['key'])
    output=[]
    for i,up in enumerate(uploads):
        try:df=read_optional_csv(up.getvalue())
        except Exception:continue
        slots=roster_position_columns(df.columns.tolist())
        if not slots:continue
        counts=Counter();unmatched=set()
        for _,row in df.iterrows():
            keys=set()
            for slot in slots:
                raw=row[slot]
                if pd.isna(raw) or str(raw).strip()=='':continue
                candidates=by_name.get(canonical_name(raw),set())
                if len(candidates)==1:keys.add(next(iter(candidates)))
                else:unmatched.add(str(raw).strip())
            counts.update(keys)
        output.append({'index':i,'counts':dict(counts),'matched':sum(counts.values()),
                       'rows':len(df),'unmatched':sorted(unmatched)})
    return output


def slate_context(players,counts):
    game30=Counter();game_lineup=defaultdict(set)
    for p in players:
        if pd.notna(qfield(p,'FPTS')) and qfield(p,'FPTS')>=30:game30[p['game']]+=1
        if counts is not None and counts.get(p['key'],0)>0:game_lineup[p['game']].add(p['key'])
    games={p['game'] for p in players}
    return {'lineup_counts':counts,
            'game_projected30':{g:game30[g] for g in games},
            'game_lineup_players':{g:len(game_lineup[g]) for g in games} if counts is not None else {}}


def contest_raw(rule_id,p,opp,own,ctx,awarded):
    """Original Cash, GPP and BR formulas, with standard salary eligibility."""
    def average(*values):
        return ratio(add(*values),len(values))
    def last6_rebounds():
        raw=pfield(p,'REB')
        return raw if pd.notna(raw) else add(pfield(p,'OREB'),pfield(p,'DREB'))
    def total_production():
        return diff(add(pfield(p,'FGM'),pfield(p,'FTM'),pfield(p,'3PM'),
                        last6_rebounds(),pfield(p,'AST'),pfield(p,'BLK'),pfield(p,'STL')),
                    pfield(p,'TOV'))
    def avg_minutes():return average(qfield(p,'MINUTES'),pfield(p,'MPG'))
    def min_increase():return diff(qfield(p,'MINUTES'),pfield(p,'MPG'))
    def fpp_value():return ratio(qfield(p,'FPTS'),ratio(qfield(p,'SALARY'),1000))
    def fppm():return ratio(qfield(p,'FPTS'),qfield(p,'MINUTES'))
    def last6_involvement():
        return average(*(pfield(p,k) for k in ('%PTS','%FGA','%FTA','%AST','%OREB',
                                              '%DREB','USG%','%STL','%BLK')))
    def opp_prod_cash():
        return add(tfield(opp,'OPP DREB'),tfield(opp,'OPP AST'),
                   tfield(opp,'OPP 3PM'),tfield(opp,'RA FGM'))
    def opp_prod_br():
        return add(tfield(opp,'OPP REB'),tfield(opp,'OPP AST'),tfield(opp,'OPP FTA'),
                   tfield(opp,'OPP 3PM'),tfield(opp,'OPP BLK'),tfield(opp,'OPP STL'))
    def opp_scoring_gpp():
        return add(tfield(opp,'OPP FTA'),tfield(opp,'OPP 3PTA'),tfield(opp,'MR FGA'))
    def player_prod_cash():
        return add(pfield(p,'DREB'),pfield(p,'AST'),pfield(p,'3PM'),pfield(p,'RA FGM'))
    def player_prod_br():
        return diff(add(pfield(p,'FGM'),pfield(p,'3PA'),pfield(p,'FTA'),pfield(p,'DREB'),
                        pfield(p,'AST'),pfield(p,'STL'),pfield(p,'BLK')),
                    add(pfield(p,'TOV'),pfield(p,'FGA')))

    # CASH: 8 metrics for everyone; two additional metrics by salary bracket.
    if rule_id=='C-1':return ctx['lineup_counts'].get(p['key'],0) if ctx['lineup_counts'] is not None else float('nan')
    if rule_id=='C-2':return tfield(own,'Game Total')
    if rule_id=='C-3':return qfield(p,'FPTS')
    if rule_id=='C-4':return opp_prod_cash()
    if rule_id=='C-5':return avg_minutes()
    if rule_id=='C-6':return average(qfield(p,'SIM15TH'),qfield(p,'SIM33RD'))
    if rule_id=='C-7':return qfield(p,'POWN')
    if rule_id=='C-8':return player_prod_cash()
    if rule_id=='C-9':return min_increase()
    if rule_id=='C-10':return fpp_value()
    if rule_id=='C-11':return abs(tfield(own,'Spread'))
    if rule_id=='C-12':return fppm()
    if rule_id=='C-13':return qfield(p,'OPTO')
    if rule_id=='C-14':return pfield(p,'USG%')
    if rule_id=='C-15':return total_production()

    # GPP: 8 standard metrics; 2 salary-specific metrics.
    if rule_id=='G-1':return qfield(p,'SMASH')
    if rule_id=='G-2':return average(tfield(own,'PACE'),tfield(opp,'PACE'))
    if rule_id=='G-3':return opp_scoring_gpp()
    if rule_id=='G-4':return add(tfield(opp,'OPP STL'),tfield(opp,'OPP BLK'),tfield(opp,'OPP OREB'))
    if rule_id=='G-5':return average(qfield(p,'MINUTES'),pfield(p,'MPG'),qfield(p,'FPTS'))
    if rule_id=='G-6':return average(qfield(p,'SIM90TH'),qfield(p,'SIM99TH'))
    if rule_id=='G-7':return last6_involvement()
    if rule_id=='G-8':return average(pfield(p,'Last 6 DK Fantasy'),qfield(p,'FPTS'),qfield(p,'CEIL'))
    if rule_id=='G-9':return fppm()
    if rule_id=='G-10':return diff(qfield(p,'FPTS'),pfield(p,'Last 6 DK Fantasy'))
    if rule_id=='G-11':return min_increase()
    if rule_id=='G-12':return diff(qfield(p,'OPTO'),qfield(p,'POWN'))
    if rule_id=='G-13':return qfield(p,'FPTS')
    if rule_id=='G-14':return diff(qfield(p,'CEIL'),average(pfield(p,'Last 6 DK Fantasy'),qfield(p,'FPTS')))
    if rule_id=='G-15':return total_production()

    # BATTLE ROYALE: all nine rows apply regardless of salary.
    if rule_id=='BR-1':return tfield(own,'Game Total')
    if rule_id=='BR-2':return avg_minutes()
    if rule_id=='BR-3':return average(pfield(p,'Last 6 DK Fantasy'),qfield(p,'FLOOR'),qfield(p,'CEIL'))
    if rule_id=='BR-4':return average(qfield(p,'SIM33RD'),qfield(p,'SIM66TH'),qfield(p,'SIM90TH'))
    if rule_id=='BR-5':return player_prod_br()
    if rule_id=='BR-6':return opp_prod_br()
    if rule_id=='BR-7':return qfield(p,'FPTS')
    if rule_id=='BR-8':return last6_involvement()
    if rule_id=='BR-9':return add(qfield(p,'PTS'),qfield(p,'REB'),qfield(p,'AST'),
                                 qfield(p,'BLK'),qfield(p,'STL'))
    raise KeyError(f'Unimplemented contest rule {rule_id}')


def score_players(players,teams,context):
    """Score 48 COATIS + 29 eligible legacy contest metrics for standard salaries."""
    rows=[];detail=[]
    for p in players:
        own=teams.get(p['team']);opp=teams.get(p['opp'])
        count=context['lineup_counts'].get(p['key'],0) if context['lineup_counts'] is not None else float('nan')
        r={'Player':p['name'],'Injury':p['injury'],'Team':p['team'],'OPP':p['opp'],
           'Matchup':' vs '.join(p['game']),'Pos':p['position'],
           'Salary':qfield(p,'SALARY'),'Salary Range':player_salary_band(qfield(p,'SALARY')),'Projected Minutes':qfield(p,'MINUTES'),
           'Projected FPTS':qfield(p,'FPTS'),'Lineups':count,
           'Exposure %':100.0*count/context['optimizer_lineup_rows'] if pd.notna(count) and context.get('optimizer_lineup_rows',0)>0 else float('nan'),
           'pOwn%':qfield(p,'POWN'),'Player Source':p['source']}
        awarded={}
        available_raw={}
        for rule in COATI_RULES:
            rid=rule['id']
            if not rule_applies(rule,qfield(p,'SALARY')):
                continue
            raw=(metric_source(rid,p,opp,own,context)
                 if rule['build'] in UNIVERSAL_BUILDS
                 else contest_raw(rid,p,opp,own,context,awarded))
            pts=(tier_points(rule,raw) if rule['build'] in UNIVERSAL_BUILDS else contest_points(rule,raw))
            awarded[rid]=pts
            available_raw[rid]=pd.notna(raw)
            detail.append({'Player':p['name'],'Injury':p['injury'],'Team':p['team'],
                           'OPP':p['opp'],'Matchup':r['Matchup'],'Pos':p['position'],
                           'Build':rule['build'],'ID':rid,'Source':rule['source'],
                           'Metric':rule['metric'],
                           'Value':round_one(raw) if rule['build'] in UNIVERSAL_BUILDS else raw,
                           'Points':pts,'Max':rule['max'],'Eligibility':rule.get('eligibility','All salaries'),
                           'Thresholds':' · '.join(f'{pt:g}: {label}' for pt,label in rule['tiers'])})
        def subtotal(ids,strict=False):
            pts=[awarded[x] for x in ids if x in awarded]
            if strict and (not pts or any(pd.isna(v) for v in pts)):
                return float('nan')
            found=[x for x in pts if pd.notna(x)]
            return round(sum(found),2) if found else float('nan')
        for build in BUILD_ORDER:
            r[build]=subtotal([rule['id'] for rule in COATI_RULES if rule['build']==build])
        for build in ('Cash','GPP'):
            r[f'{build} Universal']=subtotal([rule['id'] for rule in COATI_RULES if rule['build']==build and rule.get('salary_bands') is None])
            r[f'{build} Salary']=subtotal([rule['id'] for rule in COATI_RULES if rule['build']==build and rule.get('salary_bands') is not None])
        r['Cash Signed']=subtotal([rule['id'] for rule in COATI_RULES if rule['build']=='Cash' and rule.get('contest_signed')])
        r['Cash Positive']=subtotal([rule['id'] for rule in COATI_RULES if rule['build']=='Cash' and not rule.get('contest_signed')])
        r['GPP Signed']=subtotal([rule['id'] for rule in COATI_RULES if rule['build']=='GPP' and rule.get('contest_signed')])
        r['GPP Positive']=subtotal([rule['id'] for rule in COATI_RULES if rule['build']=='GPP' and not rule.get('contest_signed')])
        r['BR Signed']=subtotal([rule['id'] for rule in COATI_RULES if rule['build']=='Battle Royale' and rule.get('contest_signed')])
        r['BR Positive']=subtotal([rule['id'] for rule in COATI_RULES if rule['build']=='Battle Royale' and not rule.get('contest_signed')])
        r['MScore']=subtotal([x for x in awarded if re.fullmatch(r'M[COATIS]-\d+',x)])
        r['PScore']=subtotal([x for x in awarded if re.fullmatch(r'P[COATIS]-\d+',x)])
        for prefix in ('MC','PC','MO','PO','MA','PA','MT','PT','MI','PI','MS','PS'):
            r[prefix]=subtotal([x for x in awarded if x.startswith(prefix+'-')])
        def combo(builds,strict=False):
            a=[r.get(x,float('nan')) for x in builds]
            good=[v for v in a if pd.notna(v)]
            if strict and len(good)!=len(a):return float('nan')
            return round(sum(good),2) if good else float('nan')
        r['COATIS']=combo(COATI_NAMES)
        r['Contest Total']=combo(CONTEST_BUILDS)
        r['Complete Cash']=combo((*UNIVERSAL_BUILDS,'Cash'))
        r['Complete GPP']=combo((*UNIVERSAL_BUILDS,'GPP'))
        r['Complete BR']=combo((*COATI_NAMES,'Battle Royale'))
        r['BR View']=combo((*COATI_NAMES,'Battle Royale'))
        r['Classic Overall']=combo((*UNIVERSAL_BUILDS,'Cash','GPP'))
        r['Overall Points']=combo(BUILD_ORDER)
        r[f'Overall / {OVERALL_MAX:g}']=r['Overall Points']
        r['Inputs Present']=sum(available_raw.values())
        r['Missing Inputs']=len(awarded)-r['Inputs Present']
        r['Missing Metric IDs']=', '.join(k for k,present in available_raw.items() if not present)
        r['Status']='Complete' if r['Missing Inputs']==0 else 'Partial' if r['Inputs Present'] else 'Unavailable'
        # The updated scorecard RETIRES normalized weighted contest
        # ratings: all exported contest rankings are raw point totals.

        rows.append(r)
    board=pd.DataFrame(rows)
    if not board.empty:
        board=board.sort_values(['Overall Points','Player'],ascending=[False,True],na_position='last').reset_index(drop=True)
        board.insert(0,'Rank',board['Overall Points'].rank(ascending=False,method='min').astype('Int64'))
    return board,pd.DataFrame(detail)


def games_from_workbook(teams):
    result={}
    for team,data in teams.items():
        opp=normalized_team(data.get('Opponent'))
        if opp in teams and opp!=team:
            game=tuple(sorted((team,opp)))
            result[game]=[teams[game[0]],teams[game[1]]]
    def pacific_minutes(game):
        for rec in result[game]:
            raw=rec.get('Game Time (PT)')
            if raw is None or str(raw).strip()=='':continue
            if isinstance(raw,(int,float)) and 0<=raw<1:return int(float(raw)*1440)
            txt=str(raw).strip().replace('PST','').replace('PDT','').replace('PT','').strip()
            matched=re.search(r'(\d{1,2}):(\d\d)\s*(AM|PM)?',txt,re.IGNORECASE)
            if matched:
                hh,mm=int(matched.group(1)),int(matched.group(2))
                mer=(matched.group(3) or '').upper()
                if mer:hh=(hh%12)+(12 if mer=='PM' else 0)
                return hh*60+mm
        return 9999
    result_order=sorted(result,key=lambda g:(pacific_minutes(g),g))
    return result_order,pacific_minutes


TEAM_ESSENTIALS={
 'Scoring Essentials': [('Points','OPP PTS'),('FGM','OPP FGM'),('FTM','OPP FTM'),('RA FGA','RA FGA'),('NRA FGA','NRA FGA'),('MR FGA','MR FGA'),('ATB 3PTA','ATB 3PA'),('C3 PTA','C3PA')],
 'Interior Essentials':[('Paint Points','OPP PTS PAINT'),('Second Chance Points','OPP PTS 2ND CHANCE'),('2PTM','OPP 2PM'),('2PTA','OPP 2PTA'),('RA FGM','RA FGM'),('NRA FGM','NRA FGM'),('FTA','OPP FTA'),('OREB','OPP OREB')],
 'Exterior Essentials':[('FGA','OPP FGA'),('2PTA','OPP 2PTA'),('3PTA','OPP 3PTA'),('MR FGM','MR FGM'),('ATB 3PTM','ATB 3PM'),('C3 PTM','C3PM'),('AST + STL',('OPP AST','OPP STL')),('DREB + BLK',('OPP DREB','OPP BLK'))]
}


def team_essentials(teams,group):
    rows=[]
    for team,t in sorted(teams.items()):
        r={'Team':team}
        for label,fields in TEAM_ESSENTIALS[group]:
            r[label]=round_one(add(*(tfield(t,k) for k in fields))) if isinstance(fields,tuple) else round_one(tfield(t,fields))
        rows.append(r)
    return pd.DataFrame(rows)


def diagnostic_rows(teams,pairs,players,ctx):
    # Opponent L6 source is always the defending team listed in 'Defense'.
    team_rows=[]
    for game in pairs:
        for defense,beneficiary in ((game[0],game[1]),(game[1],game[0])):
            t=teams[defense]
            for rule in (r for r in COATI_RULES if r['id'] in TEAM_METRIC_IDS):
                raw=metric_source(rule['id'],None,t,teams.get(beneficiary),ctx)
                team_rows.append({'Matchup':' vs '.join(game),'Defense':defense,
                                  'Opponent benefits':beneficiary,'Build':rule['build'],
                                  'ID':rule['id'],'Metric':rule['metric'],
                                  'Value':round_one(raw),'Points':tier_points(rule,raw),'Max':rule['max']})
    return pd.DataFrame(team_rows)


# -------------------------- INTERFACE ------------------------------
st.set_page_config(page_title='Orange NBA Viewer · COATIS',page_icon='🏀',layout='wide',initial_sidebar_state='collapsed')
st.markdown("""<style>.block-container{max-width:1600px;padding-top:1.3rem}.nba-title{color:#f97316;letter-spacing:.09em;font-weight:750;font-size:.85rem}.stTabs [data-baseweb="tab"]{font-weight:650;white-space:nowrap}</style>""",unsafe_allow_html=True)
st.markdown('<div class="nba-title">ORANGE NBA VIEWER · COATIS</div>',unsafe_allow_html=True)
st.title('NBA Matchup & Player Score Explorer')
st.caption(f'Last-six-game matchup metrics · 87 catalog rules · 9 builds · Master Overall /{OVERALL_MAX:g}')
st.subheader('Upload daily files')
c1,c2,c3=st.columns(3)
with c1:up_workbook=st.file_uploader('1. NBA statistics workbook',type=None,key='coati_workbook')
with c2:up_projections=st.file_uploader('2. Player projections CSV',type=None,key='coati_projections')
with c3:up_lineups=st.file_uploader('3. Optimized lineups CSV',type=None,accept_multiple_files=True,key='coati_lineups')
st.caption('Last-six Team Pace and team ratings come from the NBA workbook. Upload projections and optimizer files separately; multiple optimizer files are kept separate.')
if up_workbook is None:
    st.info('Upload your NBA workbook to view Team Essentials and opponent matchup scoring. Projections and optimizer CSVs enable player scoring.');st.stop()
issue=uploaded_workbook_check(up_workbook.getvalue())
if issue:st.error(issue);st.stop()
try:
    wb=cached_workbook(up_workbook.getvalue())
    teams=get_team_data(wb)
except Exception as exc:
    st.error('Workbook reader error: '+str(exc));st.stop()

pairs,game_minutes=games_from_workbook(teams)
if not pairs:
    st.warning('No valid team opponent pairings found in the workbook; using all teams for Team Essentials.')

st.subheader('Game slate · Pacific time')
labels={}
for game in pairs:
    time_min=game_minutes(game)
    time_label=pacific_clock(time_min)
    labels[f'{time_label} · {game[0]} vs {game[1]}']=game
slate_key='coati_slate_'+hashlib.sha256(up_workbook.getvalue()).hexdigest()[:12]
chosen=st.multiselect('Games to include (deselect to remove a matchup)',list(labels),default=list(labels),key=slate_key)
selected_games=[labels[s] for s in chosen]
if pairs and not selected_games:
    st.info('Select at least one matchup above to populate the viewer.');st.stop()
active_teams={t:teams[t] for t in ({x for g in selected_games for x in g} if pairs else set(teams))}
st.caption(f'{len(selected_games)} games selected · {len(active_teams)} teams · ordered by Pacific game start time')

valid_lineups=[]
for i,f in enumerate(up_lineups or []):
    issue=uploaded_csv_check(f.getvalue())
    if issue:st.warning(f'Lineup file #{i+1}: {issue}')
    else:valid_lineups.append(f)
projections_df=None
if up_projections is not None:
    issue=uploaded_csv_check(up_projections.getvalue())
    if issue:st.warning('Projections CSV: '+issue)
    else:
        try:projections_df=read_optional_csv(up_projections.getvalue())
        except Exception as exc:st.warning('Projection CSV: '+str(exc))

with st.expander('Projection and optimizer selection',expanded=True):
    pools=['All pools']
    if projections_df is not None and 'SLATE' in projections_df:
        pool_values=[v for v in projections_df['SLATE'].fillna('').str.strip().str.upper().unique() if v]
        pools+=sorted(pool_values,key=lambda v:({'MAIN':0,'EARLY':1,'LATE':2,'NIGHT':3}.get(v,10),v))
    ppool=st.selectbox('Projection pool',pools,index=pools.index('MAIN') if 'MAIN' in pools else 0,key='coati_pool')
    opt_labels=['Auto match']+[f'File #{i+1} · {f.name}' for i,f in enumerate(valid_lineups)]
    selected_optimizer=st.selectbox('Optimizer lineup file',opt_labels,key='coati_optimizer_choice')

players=[];counts=None;optimizer_rows=0;unmatched=[]
if projections_df is not None:
    try:
        players,dupes=parse_players(up_projections.getvalue(),wb,teams,ppool)
        if dupes:st.warning(f'{dupes} duplicate player/team projection records ignored.')
        analyses=optimizer_matches(valid_lineups,players)
        if analyses:
            if selected_optimizer=='Auto match':used=max(analyses,key=lambda v:(v['matched'],len(v['counts'])))
            else:used=next((a for a in analyses if a['index']==opt_labels.index(selected_optimizer)-1),None)
            if used is not None:
                counts=used['counts'] if used['matched']>0 else None
                optimizer_rows=used['rows'];unmatched=used['unmatched']
                st.caption(f"Optimizer: File #{used['index']+1} · {used['rows']:,} lineups · {used['matched']:,} matched player appearances")
        if unmatched:
            with st.expander(f'{len(unmatched)} unmatched optimizer labels'):
                st.write(unmatched[:100])
    except Exception as exc:
        st.error('Player matching error: '+str(exc));players=[];counts=None
selected_players=[p for p in players if p['team'] in active_teams]
context=slate_context(players,counts)
context['optimizer_lineup_rows']=optimizer_rows
board,detail=score_players(selected_players,teams,context) if selected_players else (pd.DataFrame(),pd.DataFrame())
team_detail=diagnostic_rows(teams,selected_games,players,context) if selected_games else pd.DataFrame()
if selected_players:
    unknown_salary=sum(player_salary_band(qfield(p,'SALARY')) in ('Unknown','Outside specified bands') for p in selected_players)
    if unknown_salary:
        st.warning(f'{unknown_salary} selected players have unknown or out-of-band salaries; only their eight universal Cash/GPP metrics apply.')
if players:
    missing_actual_pace=[code for code,record in teams.items() if pd.isna(tfield(record,'PACE'))]
    if missing_actual_pace:
        st.warning('GPP G-2 and Synergy MS-2 require actual last-six Team Pace (Team Stats source header Team Pace (Last 6)). '
                   'Missing for: '+', '.join(sorted(missing_actual_pace))+'. '
                   'Expected Pace is not substituted; affected contest metrics receive 0 points; missing COATIS metrics stay blank.')

missing_def_rtg=[code for code,record in active_teams.items() if pd.isna(tfield(record,'DEF RTG'))]
if missing_def_rtg:
    st.warning('Synergy MS-1 needs the actual last-six-game defensive rating. Use a Team Stats column named Defensive Rating (Last 6) or DEF RTG (Last 6). Missing for: '+', '.join(sorted(missing_def_rtg))+'. No rating is imputed; MS-1 is blank/flagged.')

pages=st.tabs(['1 · Team Essentials','2 · Matchup Score','3 · Player Stats','4 · Player Rankings','5 · Q/D Injury Watch'])
with pages[0]:
    st.subheader('Team Essentials · defensive statistics allowed')
    st.caption('These are actual six-game defensive values from your workbook. Individual cutoffs are applied in Page 2; source fields without a scorecard rule are not artificially color-coded.')
    for i,group in enumerate(TEAM_ESSENTIALS,1):
        st.markdown(f'#### Chart {i} — {group}')
        plain_table(team_essentials(active_teams,group),f'coati_team_essentials_{i}.csv')
    st.markdown('#### Chart 4 — Fantasy Outlook')
    look=[]
    for game in selected_games:
        for team in game:
            t=teams[team]
            raw_game=context['game_lineup_players'].get(game,float('nan'))
            game_fpts=context['game_projected30'].get(game,float('nan')) if players else float('nan')
            gc=[qfield(p,'CEIL') for p in players if p['game']==game and pd.notna(qfield(p,'CEIL'))]
            mins=sum(1 for p in players if p['game']==game and pd.notna(qfield(p,'MINUTES')) and qfield(p,'MINUTES')>=20)
            look.append({'Team':team,'Matchup':' vs '.join(game),'Game Total':tfield(t,'Game Total'),
                         'Spread':tfield(t,'Spread'),'Players in Lineups':raw_game,
                         'Players 20+ MIN':mins if players else float('nan'),
                         'Players 30+ FPTS':game_fpts,
                         'Sum of Projected Ceilings':sum(gc) if gc else float('nan')})
    plain_table(pd.DataFrame(look),'coati_fantasy_outlook.csv')
    st.caption('Opponent defensive values, game totals, and player projections are kept separate; projected ceilings are summed, not presented as a betting line.')
    with st.expander('Team scoring cutoff colors · COATIS (3 metrics per build)'):
        if not team_detail.empty:
            metric_table(team_detail[['Matchup','Defense','Opponent benefits','Build','ID','Metric','Value','Points','Max']])
        else:st.info('Select a matchup to view rated defensive metrics.')

with pages[1]:
    st.subheader('Matchup Score · COATIS')
    st.caption('Compare offenses and opposing defenses at a glance. Choose a defense and build to see its individual thresholds. '
               'Green = positive matchup · Orange/red = negative matchup · 0 = neutral · Blank = missing data.')
    if team_detail.empty:
        st.info('Choose game matchups to display defensive scores.')
    else:
        matchup_select=st.selectbox('Game matchup', ['All selected matchups',*[' vs '.join(g) for g in selected_games]],key='coati_matchup_pick')
        display_team=team_detail if matchup_select=='All selected matchups' else team_detail[team_detail['Matchup']==matchup_select]
        tab_c,tab_detail=st.tabs(['COATIS overview','Metric breakdown'])
        with tab_c:
            st.markdown('#### Team matchup summary')
            st.caption('The offense benefits from the listed opposing defense. Each build combines three matchup statistics for a signed score between −3 and +3.')
            summary=matchup_summary(display_team)
            if not summary.empty:
                plain_table(summary.rename(columns={'Opponent benefits':'Offense','Defense':'Opposing defense'}),
                            'coati_matchup_overview.csv',max_height=600)
            st.caption('These are signed matchup points only, not the full player build scores. Synergy includes game environment for the benefiting offense.')
        with tab_detail:
            c_team,c_build=st.columns(2)
            # Always show just one defending team / one build: three metrics, not all games at once.
            available_defenses=list(dict.fromkeys(display_team['Defense'].tolist()))
            with c_team:
                defense_pick=st.selectbox('Opposing defense',available_defenses,key='coati_detail_defense')
            with c_build:
                detail_build=st.selectbox('COATIS build',list(COATI_NAMES),key='coati_detail_build')
            selected_detail=display_team[(display_team['Defense']==defense_pick)&(display_team['Build']==detail_build)]
            maximum=sum(r['max'] for r in COATI_RULES if r['build']==detail_build and r['id'] in TEAM_METRIC_IDS)
            current=selected_detail['Points'].sum(min_count=1)
            st.metric(f'{detail_build} opponent metrics',f'{current:+.2f} / ±{maximum:g}' if pd.notna(current) else '—')
            metric_table(selected_detail[['Metric','Value','Points','Max','ID']],
                         download='coati_selected_matchup_detail.csv',key='coati_selected_matchup_detail')
            with st.expander('See original scorecard thresholds'):
                chosen=[r for r in COATI_RULES if r['build']==detail_build and r['id'] in TEAM_METRIC_IDS]
                plain_table(pd.DataFrame([{'Metric':r['metric'],'Max':r['max'],
                                          'Thresholds':' | '.join(f'{v:g} pts: {label}' for v,label in r['tiers'])}
                                         for r in chosen]))

with pages[2]:
    st.subheader('Player Stats · Excel source')
    st.caption('Each group shows up to eight Excel statistics in source order plus actual MPG (Excel) and Projected Minutes (selected projection pool). Missing projections stay blank; no scorecard points are shown.')
    raw=player_display_table(wb,active_teams,selected_players)
    groups=player_workbook_groups(wb)
    a,b,c=st.columns([1,1.2,1.8])
    with a:
        team_pick=st.selectbox('Team',['All selected teams',*sorted(raw['Team'].unique())],key='coatis_raw_team')
    with b:
        search_raw=st.text_input('Search player',key='coatis_raw_search')
    with c:
        group_pick=st.selectbox('Stat group',list(groups),key='coatis_raw_group')
    if team_pick!='All selected teams':raw=raw[raw['Team']==team_pick]
    if search_raw.strip():raw=raw[raw['Player'].str.contains(search_raw.strip(),case=False,na=False,regex=False)]
    fields=groups[group_pick]
    sort_options=['Workbook order','Player','Team',*fields]
    s1,s2=st.columns([1.4,1])
    with s1:raw_sort=st.selectbox('Sort by',sort_options,key='coatis_raw_sort')
    with s2:raw_desc=st.checkbox('Highest first',value=True,key='coatis_raw_desc')
    if raw_sort!='Workbook order':raw=raw.sort_values(raw_sort,ascending=not raw_desc,na_position='last',kind='stable')
    display_raw=raw[['Player','Team',*fields]]
    st.caption(f'{len(display_raw)} workbook players · {len(fields)} displayed statistics')
    if display_raw.empty:st.info('No workbook players match these filters.')
    else:
        st.dataframe(display_raw,hide_index=True,use_container_width=True,height=min(680,85+32*len(display_raw)),
                     column_config={'Player':st.column_config.TextColumn('Player'),
                                    'Team':st.column_config.TextColumn('Team'),
                                    'MPG':st.column_config.NumberColumn('MPG',format='%.1f'),
                                    'Projected Minutes':st.column_config.NumberColumn('Projected Minutes',format='%.1f')})
        st.download_button('Download displayed player stats',display_raw.to_csv(index=False).encode('utf-8-sig'),
                           file_name='coatis_player_excel_stats.csv',mime='text/csv',key='coatis_raw_export')
        with st.expander('Inspect one player · grouped stats'):
            options=list(raw[['Player','Team']].itertuples(index=False,name=None))
            choice=st.selectbox('Player',range(len(options)),format_func=lambda i:f'{options[i][0]} ({options[i][1]})',key='coatis_raw_inspect')
            rec=raw[(raw['Player']==options[choice][0])&(raw['Team']==options[choice][1])].iloc[0]
            for label,cols in groups.items():
                if label==ALL_PLAYER_STATS:continue
                st.markdown(f'**{label.split(" · ")[0]}**')
                plain_table(pd.DataFrame({'Statistic':cols,'Value':[rec[f] for f in cols]}),max_height=310)

with pages[3]:
    st.subheader('Player Rankings · COATIS scoring')
    st.caption(f'Master Overall /{OVERALL_MAX:g} = COATIS /138 + Cash /{BUILD_MAX["Cash"]:g} + GPP /{BUILD_MAX["GPP"]:g} + BR /{BUILD_MAX["Battle Royale"]:g}. COATIS /138 = MScore (−18 to +18) + PScore /120. '
               'Rankings are raw scores; weighted normalized ratings from the prior system are retired. '
               'Q = Questionable · D = Doubtful. Missing contest inputs score 0 and are flagged; missing COATIS inputs stay blank.')
    if board.empty:
        st.info('Upload a player projections CSV to calculate rankings and injury tags.')
    else:
        rank_options=['Master Overall','Complete Cash','Complete GPP','Classic Overall','BR View','Contest Total',
                      'COATIS','MScore','PScore',*BUILD_ORDER,'Individual source stat','Individual metric points','Individual metric value']
        a,b,c,d=st.columns([1.2,1.2,1.2,1.3])
        with a:rk_game=st.selectbox('Matchup',['All selected matchups',*[' vs '.join(g) for g in selected_games]],key='coati_rank_game')
        with b:rk_search=st.text_input('Search player name',key='coati_rank_search')
        with c:rk_by=st.selectbox('Rank by',rank_options,key='coati_rank_by')
        with d:rk_salary=st.selectbox('Player salary range',['All salaries',*[b[0] for b in SALARY_BANDS]],key='coati_rank_salary')
        rank_base=board.copy()
        score_sort='Overall Points' if rk_by=='Master Overall' else rk_by
        rank_ascending=False
        if rk_by=='Individual source stat':
            groups=player_workbook_groups(wb)
            x1,x2,x3=st.columns([1.5,1.3,1])
            with x1:rank_group=st.selectbox('Stat group to rank',list(groups),key='coatis_rk_group')
            with x2:rank_field=st.selectbox('Statistic to rank',groups[rank_group],key='coatis_rk_field')
            with x3:rank_ascending=st.checkbox('Lowest first',key='coatis_rk_asc')
            if rank_field=='Projected Minutes':
                rank_base['Rank value']=rank_base['Projected Minutes']
                source_label='selected projection pool'
            else:
                raw_values=raw_player_table(wb,active_teams)[['Player','Team',rank_field]].copy()
                raw_values['_key']=raw_values['Player'].map(canonical_name)
                raw_values=raw_values.drop_duplicates(['_key','Team'])
                rank_base['_key']=rank_base['Player'].map(canonical_name)
                rank_base=rank_base.merge(raw_values[['_key','Team',rank_field]].rename(columns={rank_field:'Rank value'}),
                                          on=['_key','Team'],how='left',validate='many_to_one').drop(columns='_key')
                source_label='actual Excel value'
            score_sort='Rank value'
            st.caption(f'Ranking by {rank_field} ({source_label}). Missing values are unranked.')
        elif rk_by in ('Individual metric points','Individual metric value'):
            m1,m2,m3=st.columns([1,2,1])
            with m1:rank_build=st.selectbox('Section to rank',BUILD_ORDER,key='coatis_rk_build')
            choices={f"{r['id']} · {r['metric']}":r['id'] for r in COATI_RULES if r['build']==rank_build}
            with m2:rank_metric=st.selectbox('Metric to rank',list(choices),key='coatis_rk_metric')
            with m3:rank_ascending=st.checkbox('Lowest first',key='coatis_rk_metric_asc')
            value_column='Points' if rk_by=='Individual metric points' else 'Value'
            metric_values=detail[detail['ID']==choices[rank_metric]][['Player','Team','Value','Points']].copy()
            if value_column=='Points':metric_values.loc[metric_values['Value'].isna(),'Points']=float('nan')
            rank_base=rank_base.merge(metric_values[['Player','Team',value_column]].rename(columns={value_column:'Rank value'}),
                                      on=['Player','Team'],how='left',validate='one_to_one')
            score_sort='Rank value'
            st.caption(f'Ranking by {rank_metric} · {value_column.lower()}. Missing inputs are unranked.')
        ranked=rank_base.sort_values([score_sort,'Player'],ascending=[rank_ascending,True],na_position='last').reset_index(drop=True)
        ranked['Rank']=ranked[score_sort].rank(ascending=rank_ascending,method='min').astype('Int64')
        visible=ranked
        if rk_game!='All selected matchups':visible=visible[visible['Matchup']==rk_game]
        if rk_salary!='All salaries':visible=visible[visible['Salary Range']==rk_salary]
        if rk_search.strip():visible=visible[visible['Player'].str.contains(rk_search,case=False,na=False,regex=False)]
        # Salary-specific ranking is independent within each requested band.
        if rk_salary!='All salaries' and not visible.empty:
            visible=visible.copy()
            visible['Rank']=visible[score_sort].rank(ascending=rank_ascending,method='min').astype('Int64')
        st.markdown('#### Main Player Rankings')
        st.caption('Salary bands follow the uploaded scoring workbook: 30K–44K = $3,000–$4,400; 45K–59K = $4,500–$5,900; 60K–74K = $6,000–$7,400; 75K–94K = $7,500–$9,400; 95K+ = $9,500+. Cash and GPP use eight universal metrics plus two salary-specific metrics. Cash has two signed matchup metrics, GPP has three, and BR uses nine universal metrics: two signed and seven positive. Salary eligibility determines which rules apply, not a direct salary penalty.')
        view_mode=st.radio('Rankings display',['Ranking totals','Metric points','Metric values','Excel source stats'],
                           horizontal=True,key='coatis_rank_display')
        if visible.empty:st.info('No players match the ranking filters.')
        elif view_mode=='Ranking totals':
            show_extras=st.checkbox('Show additional scoring columns',value=False,key='coatis_rank_show_extras')
            ranking_view=ranking_display_frame(visible,score_sort,show_extras)
            config={col:st.column_config.NumberColumn(col,format='%.2f',width='small')
                    for col in ranking_view.columns if col not in ('Rank','Player','Injury','Pos','Team','OPP','Salary Range',
                                                                    'Projected Minutes','Salary','# of lineups')}
            config.update({'Rank':st.column_config.NumberColumn('Rank',format='%d',width='small'),
                           'Player':st.column_config.TextColumn('Player',width='medium'),
                           'Pos':st.column_config.TextColumn('Pos',width='small'),
                           'Team':st.column_config.TextColumn('Team',width='small'),
                           'OPP':st.column_config.TextColumn('OPP',width='small'),
                           'Salary Range':st.column_config.TextColumn('Salary Range',width='small'),
                           'Injury':st.column_config.TextColumn('Injury',width='small'),
                           'Salary':st.column_config.NumberColumn('Salary',format='$%d',width='small'),
                           'Projected Minutes':st.column_config.NumberColumn('Projected Minutes',format='%.1f',width='small'),
                           '# of lineups':st.column_config.NumberColumn('# of lineups',format='%d',width='small')})
            st.dataframe(style_injury(ranking_view),hide_index=True,use_container_width=True,
                         height=min(660,95+32*len(ranking_view)),column_config=config)
            st.download_button('Download Player Rankings CSV',ranking_view.to_csv(index=False).encode('utf-8-sig'),
                               file_name='coatis_player_rankings.csv',mime='text/csv',key='coatis_ranking_export')
        elif view_mode=='Excel source stats':
            groups=player_workbook_groups(wb)
            raw_group=st.selectbox('Stat group',list(groups),key='coatis_rank_raw_group')
            raw_rank=ranked_workbook_table(visible,wb,active_teams,groups[raw_group],score_sort)
            st.dataframe(style_injury(raw_rank),hide_index=True,use_container_width=True,
                         height=min(660,95+32*len(raw_rank)))
            st.download_button('Download ranked source statistics',raw_rank.to_csv(index=False).encode('utf-8-sig'),
                               file_name='coatis_ranked_excel_stats.csv',mime='text/csv',key='coatis_rank_raw_export')
        else:
            m1,m2=st.columns([1.2,1])
            with m1:build_pick=st.selectbox('Scoring section',BUILD_ORDER,key='coatis_rank_metric_build')
            scopes=['All metrics']
            if build_pick in COATI_NAMES:scopes+=['Matchup / game metrics','Player metrics']
            elif build_pick=='Cash':scopes+=['Universal metrics','Salary-specific metrics','Signed metrics','Positive metrics']
            elif build_pick=='GPP':scopes+=['Universal metrics','Salary-specific metrics','Signed metrics','Positive metrics']
            elif build_pick=='Battle Royale':scopes+=['Signed metrics','Positive metrics']
            with m2:scope=st.selectbox('Metric scope',scopes,key='coatis_rank_metric_scope')
            mode='Points earned' if view_mode=='Metric points' else 'Actual stat values'
            matrix,styled=player_build_matrix(visible,detail,build_pick,mode,scope)
            st.caption('Ranks follow the Rank by selection above. Build Points is the subtotal of the displayed metrics; blanks denote missing inputs or non-applicable salary metrics.')
            st.dataframe(styled,hide_index=True,use_container_width=True,height=min(660,95+32*len(matrix)))
            st.download_button('Download displayed metrics',matrix.to_csv(index=False).encode('utf-8-sig'),
                               file_name=f'coatis_rank_{build_pick.replace(" ","_").lower()}_{mode.replace(" ","_").lower()}.csv',
                               mime='text/csv',key='coatis_rank_metric_export')
            with st.expander('Inspect one player · exact thresholds'):
                choices=list(visible[['Player','Team']].itertuples(index=False,name=None))
                chosen_player=st.selectbox('Player',range(len(choices)),
                                            format_func=lambda i:f'{choices[i][0]} ({choices[i][1]})',key='coatis_rank_one_player')
                p_name,p_team=choices[chosen_player]
                dd=detail[(detail['Player']==p_name)&(detail['Team']==p_team)&(detail['Build']==build_pick)]
                if scope=='Matchup / game metrics':dd=dd[dd['ID'].isin(set(TEAM_METRIC_IDS))]
                elif scope=='Player metrics':dd=dd[~dd['ID'].isin(set(TEAM_METRIC_IDS))]
                elif scope=='Universal metrics':dd=dd[dd['ID'].map(lambda rid:RULE_INDEX[rid].get('salary_bands') is None)]
                elif scope=='Salary-specific metrics':dd=dd[dd['ID'].map(lambda rid:RULE_INDEX[rid].get('salary_bands') is not None)]
                elif scope=='Signed metrics':dd=dd[dd['ID'].map(lambda rid:bool(RULE_INDEX[rid].get('contest_signed')))]
                elif scope=='Positive metrics':dd=dd[~dd['ID'].map(lambda rid:bool(RULE_INDEX[rid].get('contest_signed')))]
                metric_table(dd[['ID','Metric','Source','Eligibility','Value','Points','Max','Thresholds']],
                             download='coatis_one_player_scoring.csv',key='coatis_one_player_export')
        st.caption('MScore = six signed matchup portions /±18 · Pscore = six player portions /120. '
                   f'Contest Total = Cash + GPP + BR /{CONTEST_MAX:g}. Overall Points /{OVERALL_MAX:g}. '
                   'The selected salary bracket receives its own ranks; filtering never changes scoring.')
        with st.expander('Contest-specific raw ranking totals',expanded=False):
            other=['Rank','Player','Injury','Pos','Team','OPP','Salary Range','COATIS','Contest Total',
                   'Complete Cash','Complete GPP','Complete BR','Classic Overall','BR View',
                   'Overall Points','Inputs Present','Missing Inputs','Missing Metric IDs','Status']
            st.dataframe(style_injury(visible[other]),hide_index=True,use_container_width=True)
            st.caption(f'Complete Cash /{COMPLETE_CASH_MAX:g} · Complete GPP /{COMPLETE_GPP_MAX:g} · BR View /{BR_VIEW_MAX:g} · '
                       f'Classic Overall /{CLASSIC_MAX:g} · Master Overall /{OVERALL_MAX:g}. No normalized weights.')
        with st.expander('Detailed scoring by build and thresholds',expanded=False):
            pick=st.selectbox('Build details',BUILD_ORDER,key='coati204_dec14_rank_build')
            st.markdown(f'**{pick} · {BUILD_MIN[pick]:g} to +{BUILD_MAX[pick]:g} points**')
            ids=visible.set_index(['Player','Team']).index
            d=detail[(detail['Build']==pick)&
                     (detail.set_index(['Player','Team']).index.isin(ids))]
            metric_table(d[['Player','Injury','Team','Pos','ID','Metric','Eligibility','Value','Points','Max']],
                         download=f'coatis_rank_{pick.lower().replace(" ","_")}.csv')
            with st.expander('Thresholds for this build'):
                plain_table(pd.DataFrame([{
                    'ID':r['id'],'Metric':r['metric'],'Source':r['source'],
                    'Eligibility':r.get('eligibility','All salaries'),'Max':r['max'],'Tiers':' | '.join(f'{pts:g}: {lab}' for pts,lab in r['tiers'])
                } for r in COATI_RULES if r['build']==pick]))

with pages[4]:
    st.subheader('Injury Watch · Q / D')
    st.caption('A separate view of Questionable (Q) and Doubtful (D) player tags supplied by the uploaded projections CSV. '
               'Q/D flags are also shown beside player names in Rankings. '
               'An empty injury field means no Q/D tag was provided, not guaranteed availability.')
    if board.empty:
        st.info('Upload projections with an INJURY column to see Q/D player statuses.')
    else:
        watch=board[board['Injury'].isin(['Q','D'])].copy()
        if watch.empty:st.info('No Q or D tags found in the selected projections pool.')
        else:
            watch=watch[['Player','Injury','Team','OPP','Matchup','Pos',
                         'Projected Minutes','Salary','Projected FPTS','Lineups',
                         'Overall Points','Inputs Present','Missing Inputs','Missing Metric IDs','Status']]
            st.caption(f'{(watch["Injury"]=="Q").sum()} questionable · {(watch["Injury"]=="D").sum()} doubtful')
            st.dataframe(style_injury(watch),hide_index=True,use_container_width=True,
                         height=min(620,85+35*len(watch)))
            st.download_button('Download Q/D injury watch CSV',
                               watch.to_csv(index=False).encode('utf-8-sig'),
                               file_name='coatis_injury_watch.csv',mime='text/csv')

st.divider()
st.caption('COATIS finalized scorecard: 18 signed matchup rules plus 30 player rules. '
           f'Cash /{BUILD_MAX["Cash"]:g} · GPP /{BUILD_MAX["GPP"]:g} · BR /{BUILD_MAX["Battle Royale"]:g}. '
           f'Master Overall /{OVERALL_MAX:g} · COATIS /138 · MScore /±18 · PScore /120. '
           'MS-1 requires DEF RTG (Last 6); MS-2 and GPP G-2 use actual last-six Team Pace. '
           'Cash and GPP: eight universal plus two salary-specific rules for valid salary bands. Cash has two signed matchup metrics, GPP has three, and BR has two signed and seven positive rules, all salaries. Missing inputs are flagged.')
