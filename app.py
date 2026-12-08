#!/usr/bin/env python3
"""Orange NBA Viewer — COATI 210-point daily scoring system.
Content-validated daily uploads; 85 embedded scorecard rules; Q/D injury watch.
"""
from __future__ import annotations
import io, math, re, zipfile, json, hashlib, unicodedata
from xml.etree import ElementTree as ET
import pandas as pd
import streamlit as st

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


# DECEMBER 8, 2026 — COATI 210-point revision, 57 universal + 28 contest rules
# Self-contained: no scorecard file in the daily Streamlit uploads.
from decimal import Decimal, ROUND_HALF_UP
from collections import Counter, defaultdict

COATI_RULES = [{'build': 'Corner',
  'metric': 'Corner 3PTA',
  'id': 'MC-1',
  'max': 3.0,
  'source': 'T3',
  'tiers': [(1.2, '8.5–9.9'), (2.1, '10–12.4'), (3.0, '12.5+')]},
 {'build': 'Corner',
  'metric': '3PTM + AST',
  'id': 'MC-2',
  'max': 2.1,
  'source': 'T1',
  'tiers': [(0.3, '36.0–39.9'), (1.2, '40.0–43.9'), (2.1, '44+')]},
 {'build': 'Corner',
  'metric': 'C3PTM + 2nd Chance PTS',
  'id': 'MC-3',
  'max': 2.1,
  'source': 'T3 + T2',
  'tiers': [(0.3, '18.0–19.9'), (1.2, '20.0–21.9'), (2.1, '22+')]},
 {'build': 'Corner',
  'metric': 'C3PTA',
  'id': 'PC-1',
  'max': 3.0,
  'source': 'P4',
  'tiers': [(0.3, '1.2–1.3'),
            (0.6, '1.4–1.5'),
            (0.9, '1.6–1.7'),
            (1.2, '1.8–1.9'),
            (1.5, '2.0–2.1'),
            (1.8, '2.2–2.3'),
            (2.1, '2.4–2.5'),
            (2.4, '2.6–2.7'),
            (2.7, '2.8–2.9'),
            (3.0, '3.0+')]},
 {'build': 'Corner',
  'metric': '3PTM + OREB + AST',
  'id': 'PC-2',
  'max': 2.4,
  'source': 'P2',
  'tiers': [(0.3, '6.0–7.9'), (0.9, '8.0–9.9'), (1.5, '10.0–11.9'), (2.4, '12+')]},
 {'build': 'Corner',
  'metric': '%PTS 3PT',
  'id': 'PC-3',
  'max': 2.4,
  'source': 'P3',
  'tiers': [(0.3, '55.0–59.9'), (0.9, '60.0–64.9'), (1.5, '65.0–69.9'), (2.4, '70+')]},
 {'build': 'Corner',
  'metric': '3PT%',
  'id': 'PC-4',
  'max': 1.2,
  'source': 'P2',
  'tiers': [(0.3, '37.0–39.9'), (0.6, '40.0–42.9'), (0.9, '43.0–45.9'), (1.2, '46+')]},
 {'build': 'Corner',
  'metric': '%FGA 3PT',
  'id': 'PC-5',
  'max': 1.2,
  'source': 'P3',
  'tiers': [(0.3, '47.5–53.4'), (0.6, '53.5–64.9'), (0.9, '65.0–70.9'), (1.2, '71+')]},
 {'build': 'Corner',
  'metric': 'FGM %AST',
  'id': 'PC-6',
  'max': 1.2,
  'source': 'P3',
  'tiers': [(0.3, '70.5–76.4'), (0.6, '76.5–82.4'), (0.9, '82.5–89.9'), (1.2, '90+')]},
 {'build': 'Offensive',
  'metric': 'FGA + FTA',
  'id': 'MO-1',
  'max': 3.0,
  'source': 'T1',
  'tiers': [(1.2, '108.5–112.4'), (2.1, '112.5–116.4'), (3.0, '116.5+')]},
 {'build': 'Offensive',
  'metric': 'NRA FGM + MR FGM',
  'id': 'MO-2',
  'max': 3.0,
  'source': 'T3',
  'tiers': [(1.2, '9.5–11.4'), (2.1, '11.5–13.4'), (3.0, '13.5+')]},
 {'build': 'Offensive',
  'metric': 'ATB 3PTM + AST',
  'id': 'MO-3',
  'max': 3.0,
  'source': 'T3 + T1',
  'tiers': [(1.2, '35–37.4'), (2.1, '37.5–39.4'), (3.0, '39.5+')]},
 {'build': 'Offensive',
  'metric': 'RA FGM + NRA FGM',
  'id': 'PO-1',
  'max': 2.4,
  'source': 'P4',
  'tiers': [(0.3, '3.1–3.9'), (0.9, '4.0–5.9'), (1.5, '6.0–7.4'), (2.4, '7.5+')]},
 {'build': 'Offensive',
  'metric': 'AST + MR FGA + 3PA',
  'id': 'PO-2',
  'max': 2.4,
  'source': 'P2 + P4',
  'tiers': [(0.3, '10.0–12.4'), (0.9, '12.5–16.4'), (1.5, '16.5–19.9'), (2.4, '20.0+')]},
 {'build': 'Offensive',
  'metric': 'MR FGA + ATB3PA + FTA',
  'id': 'PO-3',
  'max': 2.4,
  'source': 'P4 + P2',
  'tiers': [(0.3, '6.5–8.9'), (0.9, '9.0–11.9'), (1.5, '12.0–15.9'), (2.4, '16.0+')]},
 {'build': 'Offensive',
  'metric': '2FGM %UAST',
  'id': 'PO-4',
  'max': 2.4,
  'source': 'P3',
  'tiers': [(0.3, '54.0–60.9'), (0.9, '61.0–67.9'), (1.5, '68.0–74.9'), (2.4, '75.0+')]},
 {'build': 'Offensive',
  'metric': '3FGM %UAST',
  'id': 'PO-5',
  'max': 2.4,
  'source': 'P3',
  'tiers': [(0.3, '25.0–35.9'), (0.9, '36.0–44.4'), (1.5, '44.5–56.9'), (2.4, '57.0+')]},
 {'build': 'Offensive',
  'metric': '%AST',
  'id': 'PO-6',
  'max': 2.4,
  'source': 'P1',
  'tiers': [(0.3, '23.5–26.4'), (0.9, '26.5–33.9'), (1.5, '34.0–42.4'), (2.4, '42.5+')]},
 {'build': 'Attack',
  'metric': 'OPP PTS + REB + AST',
  'id': 'MA-1',
  'max': 3.0,
  'source': 'T1',
  'tiers': [(1.2, '180.0–184.9'), (2.1, '185.0–190.9'), (3.0, '191.0+')]},
 {'build': 'Attack',
  'metric': 'OPP STL + BLK + RA FGM',
  'id': 'MA-2',
  'max': 3.0,
  'source': 'T1 + T3',
  'tiers': [(1.2, '27.0–30.9'), (2.1, '31.0–34.9'), (3.0, '35+')]},
 {'build': 'Attack',
  'metric': 'OPP NRA FGA + ATB 3PTA + FTA',
  'id': 'MA-3',
  'max': 3.0,
  'source': 'T3 + T1',
  'tiers': [(1.2, '65.0–68.9'), (2.1, '69.0–72.9'), (3.0, '73+')]},
 {'build': 'Attack',
  'metric': 'Last Six Fantasy',
  'id': 'PA-1',
  'max': 3.0,
  'source': 'HF',
  'tiers': [(0.3, '18.0–22.9'),
            (0.6, '23.0–27.9'),
            (0.9, '28.0–32.9'),
            (1.2, '33.0–37.9'),
            (1.5, '38.0–42.9'),
            (1.8, '43.0–47.9'),
            (2.1, '48.0–52.9'),
            (2.4, '53.0–57.9'),
            (2.7, '58.0–62.9'),
            (3.0, '63+')]},
 {'build': 'Attack',
  'metric': 'Last Six BLK + STL + 3PTM + DD',
  'id': 'PA-2',
  'max': 2.4,
  'source': 'P2',
  'tiers': [(0.3, '2.0–7.9'), (0.9, '8.0–12.9'), (1.5, '13.0–17.9'), (2.4, '18.0+')]},
 {'build': 'Attack',
  'metric': 'ATB 3PTM + MR FGM + NRA FGM + AST',
  'id': 'PA-3',
  'max': 2.4,
  'source': 'P4 + P2',
  'tiers': [(0.3, '6.5–7.9'), (0.9, '8.0–10.9'), (1.5, '11.0–13.9'), (2.4, '14.0+')]},
 {'build': 'Attack',
  'metric': 'Usage',
  'id': 'PA-4',
  'max': 2.4,
  'source': 'P1',
  'tiers': [(0.3, '20.0–23.9'), (0.9, '24.0–27.9'), (1.5, '28.0–32.4'), (2.4, '32.5+')]},
 {'build': 'Attack',
  'metric': 'FGM %UAST',
  'id': 'PA-5',
  'max': 2.4,
  'source': 'P3',
  'tiers': [(0.3, '35.0–44.4'), (0.9, '44.5–55.4'), (1.5, '55.5–66.9'), (2.4, '67.0+')]},
 {'build': 'Attack',
  'metric': '%DREB + %AST',
  'id': 'PA-6',
  'max': 2.4,
  'source': 'P1',
  'tiers': [(0.3, '36.5–44.4'), (0.9, '44.5–58.4'), (1.5, '58.5–72.4'), (2.4, '72.5+')]},
 {'build': 'Transition',
  'metric': 'Fastbreak PTS + PTS Off TO + FTM + AST',
  'id': 'MT-1',
  'max': 3.0,
  'source': 'T2 + T1',
  'tiers': [(1.2, '75.0–79.9'), (2.1, '80.0–84.9'), (3.0, '85+')]},
 {'build': 'Transition',
  'metric': 'STL + BLK',
  'id': 'MT-2',
  'max': 2.1,
  'source': 'T1',
  'tiers': [(0.3, '11.5–13.4'), (1.2, '13.5–14.4'), (2.1, '14.5+')]},
 {'build': 'Transition',
  'metric': 'Points',
  'id': 'MT-3',
  'max': 2.1,
  'source': 'T1',
  'tiers': [(0.3, '110.0–114.9'), (1.2, '115.0–119.9'), (2.1, '120+')]},
 {'build': 'Transition',
  'metric': 'FTM + 3PTM + AST + DREB + BLK + STL',
  'id': 'PT-1',
  'max': 2.4,
  'source': 'P2',
  'tiers': [(0.3, '9.0–13.9'), (0.9, '14.0–19.9'), (1.5, '20.0–24.9'), (2.4, '25+')]},
 {'build': 'Transition',
  'metric': '%PTS Fastbreak',
  'id': 'PT-2',
  'max': 2.4,
  'source': 'P3',
  'tiers': [(0.3, '14.0–17.4'), (0.9, '17.5–22.9'), (1.5, '23.0–26.9'), (2.4, '27.0+')]},
 {'build': 'Transition',
  'metric': '%PTS Off Turnovers',
  'id': 'PT-3',
  'max': 2.4,
  'source': 'P3',
  'tiers': [(0.3, '16.0–19.4'), (0.9, '19.5–24.4'), (1.5, '24.5–28.9'), (2.4, '29.0+')]},
 {'build': 'Transition',
  'metric': 'STL%',
  'id': 'PT-4',
  'max': 1.2,
  'source': 'P1',
  'tiers': [(0.3, '20.0–23.9'), (0.6, '24.0–28.9'), (0.9, '29.0–34.9'), (1.2, '35.0+')]},
 {'build': 'Transition',
  'metric': 'BLK%',
  'id': 'PT-5',
  'max': 1.2,
  'source': 'P1',
  'tiers': [(0.3, '20.0–27.9'), (0.6, '28.0–33.9'), (0.9, '34.0–44.9'), (1.2, '45.0+')]},
 {'build': 'Transition',
  'metric': '%PTS FT',
  'id': 'PT-6',
  'max': 1.2,
  'source': 'P3',
  'tiers': [(0.3, '18.0–22.9'), (0.6, '23.0–27.9'), (0.9, '28.0–31.9'), (1.2, '32+')]},
 {'build': 'Interior',
  'metric': 'Paint PTS + FTM',
  'id': 'MI-1',
  'max': 3.0,
  'source': 'T2 + T1',
  'tiers': [(1.2, '64.0–67.9'), (2.1, '68.0–71.9'), (3.0, '72+')]},
 {'build': 'Interior',
  'metric': 'OREB + RA FGA',
  'id': 'MI-2',
  'max': 2.1,
  'source': 'T1 + T3',
  'tiers': [(0.3, '34.0–37.9'), (1.2, '38.0–41.9'), (2.1, '42+')]},
 {'build': 'Interior',
  'metric': 'DREB + BLK',
  'id': 'MI-3',
  'max': 2.1,
  'source': 'T1',
  'tiers': [(0.3, '35.5–37.4'), (1.2, '37.5–39.4'), (2.1, '39.5+')]},
 {'build': 'Interior',
  'metric': 'FTA + RA FGM',
  'id': 'PI-1',
  'max': 3.0,
  'source': 'P2 + P4',
  'tiers': [(0.3, '10.0–10.9'),
            (0.6, '11.0–11.9'),
            (0.9, '12.0–12.9'),
            (1.2, '13.0–13.9'),
            (1.5, '14.0–14.9'),
            (1.8, '15.0–15.9'),
            (2.1, '16.0–16.9'),
            (2.4, '17.0–17.9'),
            (2.7, '18.0–18.9'),
            (3.0, '19+')]},
 {'build': 'Interior',
  'metric': '%PTS PITP',
  'id': 'PI-2',
  'max': 2.4,
  'source': 'P3',
  'tiers': [(0.3, '48.0–56.4'), (0.9, '56.5–64.4'), (1.5, '64.5–74.9'), (2.4, '75.0+')]},
 {'build': 'Interior',
  'metric': '%PTS FT',
  'id': 'PI-3',
  'max': 2.4,
  'source': 'P3',
  'tiers': [(0.3, '18.0–22.9'), (0.9, '23.0–27.9'), (1.5, '28.0–31.9'), (2.4, '32+')]},
 {'build': 'Interior',
  'metric': '%OREB',
  'id': 'PI-4',
  'max': 2.4,
  'source': 'P1',
  'tiers': [(0.3, '15.0–20.4'), (0.9, '20.5–30.9'), (1.5, '31.0–48.9'), (2.4, '49.0+')]},
 {'build': 'Interior',
  'metric': '%BLK',
  'id': 'PI-5',
  'max': 1.2,
  'source': 'P1',
  'tiers': [(0.3, '20.0–27.9'), (0.6, '28.0–33.9'), (0.9, '34.0–44.9'), (1.2, '45.0+')]},
 {'build': 'Interior',
  'metric': 'DREB%',
  'id': 'PI-6',
  'max': 1.2,
  'source': 'P1',
  'tiers': [(0.3, '16.0–20.9'), (0.6, '21.0–28.9'), (0.9, '29.0–41.9'), (1.2, '42.0+')]},
 {'build': 'Slate',
  'metric': 'Game Total',
  'id': 'S-1',
  'max': 3.0,
  'source': 'S1',
  'tiers': [(1.8, '218.0–225.9'), (2.4, '226.0–231.9'), (3.0, '232.0+')]},
 {'build': 'Slate',
  'metric': 'Absolute Spread',
  'id': 'S-2',
  'max': 3.0,
  'source': 'S1',
  'tiers': [(1.8, '5.6–9.5'), (2.4, '2.6–5.5'), (3.0, '0.0–2.5')]},
 {'build': 'Slate',
  'metric': 'Players in Lineups',
  'id': 'S-3',
  'max': 3.0,
  'source': 'DK',
  'tiers': [(0.9, '8'),
            (1.2, '9'),
            (1.5, '10'),
            (1.8, '11'),
            (2.1, '12'),
            (2.4, '13'),
            (2.7, '14'),
            (3.0, '15+')]},
 {'build': 'Slate',
  'metric': 'Players Projected 30+ FPTS',
  'id': 'S-4',
  'max': 3.0,
  'source': 'RG',
  'tiers': [(0.9, '5'),
            (1.2, '6'),
            (1.5, '7'),
            (1.8, '8'),
            (2.1, '9'),
            (2.4, '10'),
            (2.7, '11'),
            (3.0, '12+')]},
 {'build': 'Slate',
  'metric': 'Price Per Dollar',
  'id': 'S-5',
  'max': 3.0,
  'source': 'RG',
  'tiers': [(0.9, '2.0–2.5'),
            (1.2, '2.6–3.2'),
            (1.5, '3.3–3.8'),
            (1.8, '3.9–4.7'),
            (2.1, '4.8–5.6'),
            (2.4, '5.7–6.9'),
            (2.7, '7.0–8.9'),
            (3.0, '9.0+')]},
 {'build': 'Slate',
  'metric': 'Floor',
  'id': 'S-6',
  'max': 3.0,
  'source': 'RG',
  'tiers': [(0.9, '10.0–14.9'),
            (1.2, '15.0–19.9'),
            (1.5, '20.0–24.9'),
            (1.8, '25.0–29.9'),
            (2.1, '30.0–34.9'),
            (2.4, '35.0–39.9'),
            (2.7, '40.0–44.9'),
            (3.0, '45.0+')]},
 {'build': 'Slate',
  'metric': 'Ceiling',
  'id': 'S-7',
  'max': 3.0,
  'source': 'RG',
  'tiers': [(0.9, '20.0–24.9'),
            (1.2, '25.0–29.9'),
            (1.5, '30.0–37.9'),
            (1.8, '38.0–45.9'),
            (2.1, '46.0–52.9'),
            (2.4, '53.0–61.9'),
            (2.7, '62.0–74.9'),
            (3.0, '75.0+')]},
 {'build': 'Slate',
  'metric': 'Number of Lineups',
  'id': 'S-8',
  'max': 3.0,
  'source': 'DK',
  'tiers': [(0.9, '1–10'),
            (1.2, '11–30'),
            (1.5, '31–55'),
            (1.8, '56–80'),
            (2.1, '81–115'),
            (2.4, '116–150'),
            (2.7, '151–224'),
            (3.0, '225+')]},
 {'build': 'Slate',
  'metric': 'Salary',
  'id': 'S-9',
  'max': 3.0,
  'source': 'RG',
  'tiers': [(0.9, '$8,900–$9,600'),
            (1.2, '$8,000–$8,800'),
            (1.5, '$7,100–$7,900'),
            (1.8, '$6,300–$7,000'),
            (2.1, '$5,500–$6,200'),
            (2.4, '$4,700–$5,400'),
            (2.7, '$3,900–$4,600'),
            (3.0, '$3,000–$3,800')]},
 {'build': 'Roto Foundation',
  'metric': 'Last Six MPG + FTA + FGA',
  'id': 'R-1',
  'max': 3.0,
  'source': 'P2',
  'tiers': [(0.3, '30.0–34.9'),
            (0.6, '35.0–39.9'),
            (0.9, '40.0–44.9'),
            (1.2, '45.0–49.9'),
            (1.5, '50.0–54.9'),
            (1.8, '55.0–59.9'),
            (2.1, '60.0–64.9'),
            (2.4, '65.0–69.9'),
            (2.7, '70.0–74.9'),
            (3.0, '75+')]},
 {'build': 'Roto Foundation',
  'metric': 'Blended Fantasy Production',
  'id': 'R-2',
  'max': 3.0,
  'source': 'HF + RG',
  'tiers': [(0.3, '18.0–22.9'),
            (0.6, '23.0–27.9'),
            (0.9, '28.0–32.9'),
            (1.2, '33.0–37.9'),
            (1.5, '38.0–42.9'),
            (1.8, '43.0–47.9'),
            (2.1, '48.0–52.9'),
            (2.4, '53.0–57.9'),
            (2.7, '58.0–62.9'),
            (3.0, '63+')]},
 {'build': 'Roto Foundation',
  'metric': 'Blended PRA',
  'id': 'R-3',
  'max': 3.0,
  'source': 'P2 + RG',
  'tiers': [(0.3, '13.0–17.9'),
            (0.6, '18.0–22.9'),
            (0.9, '23.0–27.9'),
            (1.2, '28.0–32.9'),
            (1.5, '33.0–37.9'),
            (1.8, '38.0–42.9'),
            (2.1, '43.0–47.9'),
            (2.4, '48.0–52.9'),
            (2.7, '53.0–57.9'),
            (3.0, '58+')]},
 {'build': 'Cash',
  'metric': 'SIM15TH/$',
  'id': 'C-1',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(2.0, 0.3),
              (2.3, 0.6),
              (2.6, 0.9),
              (2.9, 1.2),
              (3.2, 1.5),
              (3.5, 1.8),
              (3.8, 2.1),
              (4.1, 2.4),
              (4.4, 2.7),
              (4.7, 3)],
  'tiers': [(0.3, '>=2'),
            (0.6, '>=2.3'),
            (0.9, '>=2.6'),
            (1.2, '>=2.9'),
            (1.5, '>=3.2'),
            (1.8, '>=3.5'),
            (2.1, '>=3.8'),
            (2.4, '>=4.1'),
            (2.7, '>=4.4'),
            (3, '>=4.7')]},
 {'build': 'Cash',
  'metric': 'Projected Minutes',
  'id': 'C-2',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(24.0, 0.6), (28.0, 1.2), (32.0, 2.1), (36.0, 3)],
  'tiers': [(0.6, '>=24'), (1.2, '>=28'), (2.1, '>=32'), (3, '>=36')]},
 {'build': 'Cash',
  'metric': 'Points Per Dollar',
  'id': 'C-3',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(3.5, 0.3),
              (4.0, 0.6),
              (4.5, 0.9),
              (5.0, 1.2),
              (5.5, 1.5),
              (6.0, 1.8),
              (6.5, 2.1),
              (7.0, 2.4),
              (7.5, 2.7),
              (8.0, 3)],
  'tiers': [(0.3, '>=3.5'),
            (0.6, '>=4'),
            (0.9, '>=4.5'),
            (1.2, '>=5'),
            (1.5, '>=5.5'),
            (1.8, '>=6'),
            (2.1, '>=6.5'),
            (2.4, '>=7'),
            (2.7, '>=7.5'),
            (3, '>=8')]},
 {'build': 'Cash',
  'metric': 'Blended Fantasy',
  'id': 'C-4',
  'max': 3.0,
  'source': 'HF + RG',
  'direction': '>=',
  'cutoffs': [(18.0, 0.3),
              (23.0, 0.6),
              (28.0, 0.9),
              (33.0, 1.2),
              (38.0, 1.5),
              (43.0, 1.8),
              (48.0, 2.1),
              (53.0, 2.4),
              (58.0, 2.7),
              (63.0, 3)],
  'tiers': [(0.3, '>=18'),
            (0.6, '>=23'),
            (0.9, '>=28'),
            (1.2, '>=33'),
            (1.5, '>=38'),
            (1.8, '>=43'),
            (2.1, '>=48'),
            (2.4, '>=53'),
            (2.7, '>=58'),
            (3, '>=63')]},
 {'build': 'Cash',
  'metric': 'Supplemental Production',
  'id': 'C-5',
  'max': 3.0,
  'source': 'P2',
  'direction': '>=',
  'cutoffs': [(3.0, 0.3),
              (4.5, 0.6),
              (6.0, 0.9),
              (7.5, 1.2),
              (9.0, 1.5),
              (10.5, 1.8),
              (12.0, 2.1),
              (13.5, 2.4),
              (15.0, 2.7),
              (16.5, 3)],
  'tiers': [(0.3, '>=3'),
            (0.6, '>=4.5'),
            (0.9, '>=6'),
            (1.2, '>=7.5'),
            (1.5, '>=9'),
            (1.8, '>=10.5'),
            (2.1, '>=12'),
            (2.4, '>=13.5'),
            (2.7, '>=15'),
            (3, '>=16.5')]},
 {'build': 'Cash',
  'metric': 'Game Total',
  'id': 'C-6',
  'max': 3.0,
  'source': 'S1',
  'direction': '>=',
  'cutoffs': [(218.0, 0.3),
              (220.0, 0.6),
              (222.0, 0.9),
              (224.0, 1.2),
              (226.0, 1.5),
              (228.0, 1.8),
              (230.0, 2.1),
              (232.0, 2.4),
              (234.0, 2.7),
              (236.0, 3)],
  'tiers': [(0.3, '>=218'),
            (0.6, '>=220'),
            (0.9, '>=222'),
            (1.2, '>=224'),
            (1.5, '>=226'),
            (1.8, '>=228'),
            (2.1, '>=230'),
            (2.4, '>=232'),
            (2.7, '>=234'),
            (3, '>=236')]},
 {'build': 'Cash',
  'metric': 'Historical Involvement',
  'id': 'C-7',
  'max': 3.0,
  'source': 'P2',
  'direction': '>=',
  'cutoffs': [(30.0, 0.3),
              (35.0, 0.6),
              (40.0, 0.9),
              (45.0, 1.2),
              (50.0, 1.5),
              (55.0, 1.8),
              (60.0, 2.1),
              (65.0, 2.4),
              (70.0, 2.7),
              (75.0, 3)],
  'tiers': [(0.3, '>=30'),
            (0.6, '>=35'),
            (0.9, '>=40'),
            (1.2, '>=45'),
            (1.5, '>=50'),
            (1.8, '>=55'),
            (2.1, '>=60'),
            (2.4, '>=65'),
            (2.7, '>=70'),
            (3, '>=75')]},
 {'build': 'Cash',
  'metric': 'OPTO%',
  'id': 'C-8',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(15.0, 0.3),
              (20.0, 0.6),
              (25.0, 0.9),
              (30.0, 1.2),
              (35.0, 1.5),
              (40.0, 1.8),
              (45.0, 2.1),
              (50.0, 2.4),
              (55.0, 2.7),
              (60.0, 3)],
  'tiers': [(0.3, '>=15'),
            (0.6, '>=20'),
            (0.9, '>=25'),
            (1.2, '>=30'),
            (1.5, '>=35'),
            (1.8, '>=40'),
            (2.1, '>=45'),
            (2.4, '>=50'),
            (2.7, '>=55'),
            (3, '>=60')]},
 {'build': 'Cash',
  'metric': 'SIM33RD/$',
  'id': 'C-9',
  'max': 1.5,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(3.0, 0.3), (3.5, 0.6), (4.0, 0.9), (4.5, 1.2), (5.0, 1.5)],
  'tiers': [(0.3, '>=3'), (0.6, '>=3.5'), (0.9, '>=4'), (1.2, '>=4.5'), (1.5, '>=5')]},
 {'build': 'Cash',
  'metric': 'Absolute Spread',
  'id': 'C-10',
  'max': 1.5,
  'source': 'S1',
  'direction': '<=',
  'cutoffs': [(9.5, 0.3), (7.5, 0.6), (5.5, 0.9), (3.5, 1.2), (1.5, 1.5)],
  'tiers': [(0.3, '<=9.5'), (0.6, '<=7.5'), (0.9, '<=5.5'), (1.2, '<=3.5'), (1.5, '<=1.5')]},
 {'build': 'GPP',
  'metric': 'Projected Minutes Increase',
  'id': 'G-1',
  'max': 2.4,
  'source': 'P2 + RG',
  'direction': '>=',
  'cutoffs': [(1.0, 0.3),
              (3.0, 0.6),
              (5.0, 0.9),
              (7.0, 1.2),
              (9.0, 1.5),
              (11.0, 1.8),
              (13.0, 2.1),
              (15.0, 2.4)],
  'tiers': [(0.3, '>=1'),
            (0.6, '>=3'),
            (0.9, '>=5'),
            (1.2, '>=7'),
            (1.5, '>=9'),
            (1.8, '>=11'),
            (2.1, '>=13'),
            (2.4, '>=15')]},
 {'build': 'GPP',
  'metric': 'Projected Fantasy Difference',
  'id': 'G-2',
  'max': 2.4,
  'source': 'HF + RG',
  'direction': '>=',
  'cutoffs': [(1.0, 0.3),
              (3.0, 0.6),
              (5.0, 0.9),
              (7.0, 1.2),
              (9.0, 1.5),
              (11.0, 1.8),
              (13.0, 2.1),
              (15.0, 2.4)],
  'tiers': [(0.3, '>=1'),
            (0.6, '>=3'),
            (0.9, '>=5'),
            (1.2, '>=7'),
            (1.5, '>=9'),
            (1.8, '>=11'),
            (2.1, '>=13'),
            (2.4, '>=15')]},
 {'build': 'GPP',
  'metric': 'SIM90TH/$',
  'id': 'G-3',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(6.5, 0.3),
              (7.0, 0.6),
              (7.5, 0.9),
              (8.0, 1.2),
              (8.5, 1.5),
              (9.0, 1.8),
              (9.5, 2.1),
              (10.0, 2.4),
              (10.5, 2.7),
              (11.0, 3)],
  'tiers': [(0.3, '>=6.5'),
            (0.6, '>=7'),
            (0.9, '>=7.5'),
            (1.2, '>=8'),
            (1.5, '>=8.5'),
            (1.8, '>=9'),
            (2.1, '>=9.5'),
            (2.4, '>=10'),
            (2.7, '>=10.5'),
            (3, '>=11')]},
 {'build': 'GPP',
  'metric': 'SIM66TH/$',
  'id': 'G-4',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(4.5, 0.3),
              (4.8, 0.6),
              (5.1, 0.9),
              (5.4, 1.2),
              (5.7, 1.5),
              (6.0, 1.8),
              (6.3, 2.1),
              (6.6, 2.4),
              (6.9, 2.7),
              (7.2, 3)],
  'tiers': [(0.3, '>=4.5'),
            (0.6, '>=4.8'),
            (0.9, '>=5.1'),
            (1.2, '>=5.4'),
            (1.5, '>=5.7'),
            (1.8, '>=6'),
            (2.1, '>=6.3'),
            (2.4, '>=6.6'),
            (2.7, '>=6.9'),
            (3, '>=7.2')]},
 {'build': 'GPP',
  'metric': 'Game Total',
  'id': 'G-5',
  'max': 2.1,
  'source': 'S1',
  'direction': '>=',
  'cutoffs': [(218.0, 0.3),
              (221.0, 0.6),
              (224.0, 0.9),
              (227.0, 1.2),
              (230.0, 1.5),
              (233.0, 1.8),
              (236.0, 2.1)],
  'tiers': [(0.3, '>=218'),
            (0.6, '>=221'),
            (0.9, '>=224'),
            (1.2, '>=227'),
            (1.5, '>=230'),
            (1.8, '>=233'),
            (2.1, '>=236')]},
 {'build': 'GPP',
  'metric': 'Ownership Leverage',
  'id': 'G-6',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(1.0, 0.3),
              (2.0, 0.6),
              (3.0, 0.9),
              (4.0, 1.2),
              (5.0, 1.5),
              (6.0, 1.8),
              (7.0, 2.1),
              (8.0, 2.4),
              (9.0, 2.7),
              (10.0, 3)],
  'tiers': [(0.3, '>=1'),
            (0.6, '>=2'),
            (0.9, '>=3'),
            (1.2, '>=4'),
            (1.5, '>=5'),
            (1.8, '>=6'),
            (2.1, '>=7'),
            (2.4, '>=8'),
            (2.7, '>=9'),
            (3, '>=10')]},
 {'build': 'GPP',
  'metric': 'SMASH%',
  'id': 'G-7',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(10.0, 0.3),
              (15.0, 0.6),
              (20.0, 0.9),
              (25.0, 1.2),
              (30.0, 1.5),
              (35.0, 1.8),
              (40.0, 2.1),
              (45.0, 2.4),
              (50.0, 2.7),
              (55.0, 3)],
  'tiers': [(0.3, '>=10'),
            (0.6, '>=15'),
            (0.9, '>=20'),
            (1.2, '>=25'),
            (1.5, '>=30'),
            (1.8, '>=35'),
            (2.1, '>=40'),
            (2.4, '>=45'),
            (2.7, '>=50'),
            (3, '>=55')]},
 {'build': 'GPP',
  'metric': 'Supplemental Production',
  'id': 'G-8',
  'max': 3.0,
  'source': 'P2',
  'direction': '>=',
  'cutoffs': [(3.0, 0.3),
              (4.5, 0.6),
              (6.0, 0.9),
              (7.5, 1.2),
              (9.0, 1.5),
              (10.5, 1.8),
              (12.0, 2.1),
              (13.5, 2.4),
              (15.0, 2.7),
              (16.5, 3)],
  'tiers': [(0.3, '>=3'),
            (0.6, '>=4.5'),
            (0.9, '>=6'),
            (1.2, '>=7.5'),
            (1.5, '>=9'),
            (1.8, '>=10.5'),
            (2.1, '>=12'),
            (2.4, '>=13.5'),
            (2.7, '>=15'),
            (3, '>=16.5')]},
 {'build': 'GPP',
  'metric': 'Average Matchup Pace',
  'id': 'G-9',
  'max': 2.1,
  'source': 'T4',
  'direction': '>=',
  'cutoffs': [(98.0, 0.3),
              (100.0, 0.6),
              (102.0, 0.9),
              (104.0, 1.2),
              (106.0, 1.5),
              (108.0, 1.8),
              (110.0, 2.1)],
  'tiers': [(0.3, '>=98'),
            (0.6, '>=100'),
            (0.9, '>=102'),
            (1.2, '>=104'),
            (1.5, '>=106'),
            (1.8, '>=108'),
            (2.1, '>=110')]},
 {'build': 'GPP',
  'metric': 'Points Per Dollar',
  'id': 'G-10',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(3.5, 0.3),
              (4.0, 0.6),
              (4.5, 0.9),
              (5.0, 1.2),
              (5.5, 1.5),
              (6.0, 1.8),
              (6.5, 2.1),
              (7.0, 2.4),
              (7.5, 2.7),
              (8.0, 3)],
  'tiers': [(0.3, '>=3.5'),
            (0.6, '>=4'),
            (0.9, '>=4.5'),
            (1.2, '>=5'),
            (1.5, '>=5.5'),
            (1.8, '>=6'),
            (2.1, '>=6.5'),
            (2.4, '>=7'),
            (2.7, '>=7.5'),
            (3, '>=8')]},
 {'build': 'Battle Royale',
  'metric': 'Projected FPTS',
  'id': 'BR-1',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(20.0, 0.3),
              (25.0, 0.6),
              (30.0, 0.9),
              (35.0, 1.2),
              (40.0, 1.5),
              (45.0, 1.8),
              (50.0, 2.1),
              (55.0, 2.4),
              (60.0, 2.7),
              (65.0, 3)],
  'tiers': [(0.3, '>=20'),
            (0.6, '>=25'),
            (0.9, '>=30'),
            (1.2, '>=35'),
            (1.5, '>=40'),
            (1.8, '>=45'),
            (2.1, '>=50'),
            (2.4, '>=55'),
            (2.7, '>=60'),
            (3, '>=65')]},
 {'build': 'Battle Royale',
  'metric': 'SIM90TH (Raw)',
  'id': 'BR-2',
  'max': 3.0,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(30.0, 0.3),
              (35.0, 0.6),
              (40.0, 0.9),
              (45.0, 1.2),
              (50.0, 1.5),
              (55.0, 1.8),
              (60.0, 2.1),
              (65.0, 2.4),
              (70.0, 2.7),
              (75.0, 3)],
  'tiers': [(0.3, '>=30'),
            (0.6, '>=35'),
            (0.9, '>=40'),
            (1.2, '>=45'),
            (1.5, '>=50'),
            (1.8, '>=55'),
            (2.1, '>=60'),
            (2.4, '>=65'),
            (2.7, '>=70'),
            (3, '>=75')]},
 {'build': 'Battle Royale',
  'metric': 'SIM99TH (Raw)',
  'id': 'BR-3',
  'max': 2.4,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(45.0, 0.3),
              (50.0, 0.6),
              (55.0, 0.9),
              (60.0, 1.2),
              (65.0, 1.5),
              (70.0, 1.8),
              (75.0, 2.1),
              (85.0, 2.4)],
  'tiers': [(0.3, '>=45'),
            (0.6, '>=50'),
            (0.9, '>=55'),
            (1.2, '>=60'),
            (1.5, '>=65'),
            (1.8, '>=70'),
            (2.1, '>=75'),
            (2.4, '>=85')]},
 {'build': 'Battle Royale',
  'metric': 'Blended Fantasy',
  'id': 'BR-4',
  'max': 2.4,
  'source': 'HF + RG',
  'direction': '>=',
  'cutoffs': [(28.0, 0.3),
              (33.0, 0.6),
              (38.0, 0.9),
              (43.0, 1.2),
              (48.0, 1.5),
              (53.0, 1.8),
              (58.0, 2.1),
              (63.0, 2.4)],
  'tiers': [(0.3, '>=28'),
            (0.6, '>=33'),
            (0.9, '>=38'),
            (1.2, '>=43'),
            (1.5, '>=48'),
            (1.8, '>=53'),
            (2.1, '>=58'),
            (2.4, '>=63')]},
 {'build': 'Battle Royale',
  'metric': 'Projected MIN + PRA',
  'id': 'BR-5',
  'max': 1.5,
  'source': 'RG',
  'direction': '>=',
  'cutoffs': [(45.0, 0.3), (53.8, 0.6), (62.5, 0.9), (71.3, 1.2), (80.0, 1.5)],
  'tiers': [(0.3, '>=45'), (0.6, '>=53.8'), (0.9, '>=62.5'), (1.2, '>=71.3'), (1.5, '>=80')]},
 {'build': 'Battle Royale',
  'metric': 'Team Production Share',
  'id': 'BR-6',
  'max': 1.5,
  'source': 'P1',
  'direction': '>=',
  'cutoffs': [(55.0, 0.3), (65.0, 0.6), (75.0, 0.9), (85.0, 1.2), (100.0, 1.5)],
  'tiers': [(0.3, '>=55'), (0.6, '>=65'), (0.9, '>=75'), (1.2, '>=85'), (1.5, '>=100')]},
 {'build': 'Battle Royale',
  'metric': 'L6 Usage%',
  'id': 'BR-7',
  'max': 1.2,
  'source': 'P1',
  'direction': '>=',
  'cutoffs': [(21.0, 0.3), (25.0, 0.6), (29.0, 0.9), (33.0, 1.2)],
  'tiers': [(0.3, '>=21'), (0.6, '>=25'), (0.9, '>=29'), (1.2, '>=33')]},
 {'build': 'Battle Royale',
  'metric': 'Game Total',
  'id': 'BR-8',
  'max': 1.2,
  'source': 'S1',
  'direction': '>=',
  'cutoffs': [(218.0, 0.3), (224.0, 0.6), (230.0, 0.9), (236.0, 1.2)],
  'tiers': [(0.3, '>=218'), (0.6, '>=224'), (0.9, '>=230'), (1.2, '>=236')]}]
BUILD_ORDER = list(dict.fromkeys(r["build"] for r in COATI_RULES))
RULE_INDEX = {r["id"]:r for r in COATI_RULES}
BUILD_MAX = {b:round(sum(r["max"] for r in COATI_RULES if r["build"]==b),2) for b in BUILD_ORDER}
UNIVERSAL_BUILDS = ("Corner","Offensive","Attack","Transition","Interior","Slate","Roto Foundation")
CONTEST_BUILDS = ("Cash", "GPP", "Battle Royale")
RATING_CAPS = {}  # Retired: 210 workbook uses raw ranking totals, not weighted ratings.
RATING_WEIGHTS = {}
assert len(COATI_RULES)==85 and round(sum(BUILD_MAX.values()),2)==210.0
assert BUILD_MAX['Cash']==27.0 and BUILD_MAX['GPP']==27.0
assert BUILD_MAX['Battle Royale']==16.2
assert round(sum(BUILD_MAX[b] for b in UNIVERSAL_BUILDS),2)==139.8

COATI_NAMES = ('Corner','Offensive','Attack','Transition','Interior')
TEAM_METRIC_IDS = [r['id'] for r in COATI_RULES if r['id'].startswith('M')]
SLATE_GAME_IDS = ('S-1','S-2','S-3','S-4')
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
    """Inclusive contest cutoffs at full source precision; varying tier counts."""
    x=num(raw)
    if pd.isna(x):
        # Revised scorecard: missing contest input = zero points AND flagged.
        # Raw Value stays NaN and is counted as missing in Inputs Present.
        return 0.0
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


def matchup_summary(detail_frame, slate=False):
    """One row per offensive opportunity; no repeated metric tables."""
    keys=['Matchup','Opponent benefits','Defense']
    if detail_frame.empty:
        return pd.DataFrame()
    if slate:
        frame=(detail_frame.groupby(keys,as_index=False,sort=False)['Points']
               .sum(min_count=1).rename(columns={'Points':'SLATE / 12'}))
        coverage=(detail_frame.groupby(keys,as_index=False)['Points']
                  .count().rename(columns={'Points':'Metrics available'}))
        return frame.merge(coverage,on=keys,how='left')
    by_build=(detail_frame.groupby([*keys,'Build'],as_index=False,sort=False)['Points']
              .sum(min_count=1))
    matrix=by_build.pivot(index=keys,columns='Build',values='Points').reset_index()
    for build in COATI_NAMES:
        if build not in matrix:matrix[build]=float('nan')
    max_team=sum(RULE_INDEX[rid]['max'] for rid in TEAM_FORMULAS)
    matrix[f'COATI Defense / {max_team:g}']=matrix[list(COATI_NAMES)].sum(axis=1,min_count=1)
    coverage=(detail_frame.groupby(keys,as_index=False)['Points'].count()
              .rename(columns={'Points':'Metrics available'}))
    return matrix.merge(coverage,on=keys,how='left')


def player_build_matrix(filtered_players, detailed, build, value_mode):
    """Wide player table with one metric per column, rather than 1000+ long rows."""
    rules=[r for r in COATI_RULES if r['build']==build and r['id'] not in TEAM_FORMULAS and r['id'] not in SLATE_GAME_IDS]
    basis=filtered_players[['Rank','Player','Injury','Pos','Team','OPP']].copy()
    subset=detailed[(detailed['Build']==build)&(detailed['ID'].isin([r['id'] for r in rules]))]
    idx=['Player','Team']
    points=subset.pivot(index=idx,columns='ID',values='Points').reset_index()
    values=subset.pivot(index=idx,columns='ID',values='Value').reset_index()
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
    frame.insert(7,'Stats',values[[r['id'] for r in rules]].notna().sum(axis=1).astype(str)+'/'+str(len(rules)))
    frame=frame[['Rank','Player','Injury','Pos','Team','OPP','Build Points','Stats',*chosen]]
    styled=style_injury(frame).format({c:('{:.2f}' if value_mode=='Points earned' else '{:.1f}') for c in chosen},na_rep='—')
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
    if k=='PACE':
        # The current NBA Excel workbook stores actual last-six-game team pace
        # in Team Stats column AM, header "Team Pace". This is G-9's source.
        # Keep it separate from column AA "Expected Pace", a projection that
        # MUST NOT be used as a fallback for actual last-six pace.
        allowed={'teampace','actualteampace','last6teampace',
                 'pace','last6pace','lastsixpace','teaml6pace',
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
TEAM_FORMULAS={
 'MC-1':['C3PA'],'MC-2':['OPP 3PM','OPP AST'],'MC-3':['C3PM','OPP PTS 2ND CHANCE'],
 'MO-1':['OPP FGA','OPP FTA'],'MO-2':['NRA FGM','MR FGM'],'MO-3':['ATB 3PM','OPP AST'],
 'MA-1':['OPP PTS','OPP OREB','OPP DREB','OPP AST'],
 'MA-2':['OPP STL','OPP BLK','RA FGM'],'MA-3':['NRA FGA','ATB 3PA','OPP FTA'],
 'MT-1':['OPP PTS FB','OPP PTS OFF TOV','OPP FTM','OPP AST'],
 'MT-2':['OPP STL','OPP BLK'],'MT-3':['OPP PTS'],
 'MI-1':['OPP PTS PAINT','OPP FTM'],'MI-2':['OPP OREB','RA FGA'],
 'MI-3':['OPP DREB','OPP BLK']}
PLAYER_FORMULAS={
 'PC-1':['C3PA'],'PC-2':['3PM','OREB','AST'],'PC-3':['%PTS 3PT'],
 'PC-4':['3P%'],'PC-5':['%FGA 3PT'],'PC-6':['FGM %AST'],
 'PO-1':['RA FGM','NRA FGM'],'PO-2':['AST','MR FGA','3PA'],
 'PO-3':['MR FGA','ATB 3PA','FTA'],'PO-4':['2FGM %UAST'],
 'PO-5':['3FGM %UAST'],'PO-6':['%AST'],
 'PA-1':['Last 6 DK Fantasy'],'PA-2':['BLK','STL','3PM','DD2'],
 'PA-3':['ATB 3PM','MR FGM','NRA FGM','AST'],'PA-4':['USG%'],
 'PA-5':['FGM %UAST'],'PA-6':['%DREB','%AST'],
 'PT-1':['FTM','3PM','AST','DREB','BLK','STL'],'PT-2':['%PTS FBPs'],
 'PT-3':['%PTS OffTO'],'PT-4':['%STL'],'PT-5':['%BLK'],'PT-6':['%PTS FT'],
 'PI-1':['FTA','RA FGM'],'PI-2':['%PTS PITP'],'PI-3':['%PTS FT'],
 'PI-4':['%OREB'],'PI-5':['%BLK'],'PI-6':['%DREB'],
 'R-1':['MPG','FTA','FGA']}
assert set(TEAM_FORMULAS)==set(TEAM_METRIC_IDS)
assert {r['id'] for r in COATI_RULES if r['id'].startswith(('P','R-'))}==set(PLAYER_FORMULAS)|{'R-2','R-3'}


def metric_source(rule_id,p,opp,own,context):
    if rule_id in TEAM_FORMULAS:
        return add(*(tfield(opp,k) for k in TEAM_FORMULAS[rule_id]))
    if rule_id in PLAYER_FORMULAS:
        return add(*(pfield(p,k) for k in PLAYER_FORMULAS[rule_id]))
    if rule_id=='R-2':return ratio(add(pfield(p,'Last 6 DK Fantasy'),qfield(p,'FPTS')),2)
    if rule_id=='R-3':
        pra=qfield(p,'P-R-A')
        if pd.isna(pra):pra=add(qfield(p,'PTS'),qfield(p,'REB'),qfield(p,'AST'))
        last_reb=pfield(p,'REB')
        if pd.isna(last_reb):last_reb=add(pfield(p,'OREB'),pfield(p,'DREB'))
        return ratio(add(pfield(p,'PPG'),last_reb,pfield(p,'AST'),pra),2)
    if rule_id in ('RC-1','RG-1','RG-2','RG-3','RC-5','RC-6','S-6','S-7','S-9'):
        lookup={'RC-1':'MINUTES','RG-1':'SIM90TH','RG-2':'SIM99TH',
                'RG-3':'SMASH','RC-5':'OPTO','RC-6':'POWN',
                'S-6':'FLOOR','S-7':'CEIL','S-9':'SALARY'}
        if rule_id=='RG-1':return ratio(qfield(p,'SIM90TH'),ratio(qfield(p,'SALARY'),1000))
        return qfield(p,lookup[rule_id])
    if rule_id in ('RC-2','RC-3','RC-4','S-5'):
        source={'RC-2':'FPTS','RC-3':'SIM15TH','RC-4':'SIM33RD','S-5':'FPTS'}[rule_id]
        return ratio(qfield(p,source),ratio(qfield(p,'SALARY'),1000))
    if rule_id=='RG-4':return diff(qfield(p,'OPTO'),qfield(p,'POWN'))
    if rule_id=='RG-5':return diff(qfield(p,'MINUTES'),pfield(p,'MPG'))
    if rule_id=='RG-6':return ratio(diff(qfield(p,'SIM90TH'),qfield(p,'SIM50TH')),ratio(qfield(p,'SALARY'),1000))
    if rule_id=='S-1':return tfield(own,'Game Total')
    if rule_id=='S-2':return abs(tfield(own,'Spread'))
    if rule_id=='S-3':return context['game_lineup_players'].get(p['game'],float('nan'))
    if rule_id=='S-4':return context['game_projected30'].get(p['game'],float('nan'))
    if rule_id=='S-8':return context['lineup_counts'].get(p['key'],0) if context['lineup_counts'] is not None else float('nan')
    raise KeyError(f'Missing source formula for {rule_id}')


def available_positions(raw):
    # Use only provider POS eligibility, never the player's optimizer roster slot.
    # No UTIL/G/F/CPT tags are admitted as NBA positions.
    items=re.findall(r'(?<![A-Z])(PG|SG|SF|PF|C)(?![A-Z])',str(raw).upper())
    return ','.join(list(dict.fromkeys(items))[:2]) or '—'


def parse_players(csv_bytes,workbook,team_data,pool):
    df=read_optional_csv(csv_bytes)
    cols={str(c).strip().upper():c for c in df.columns}
    required={'PLAYER','TEAM','OPP','SALARY','FPTS','MINUTES'}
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
    """2026-12-08 workbook: 28 independent contest inputs, no normalization."""
    def projected_value():
        return ratio(qfield(p,'FPTS'),ratio(qfield(p,'SALARY'),1000))
    def blended_fantasy():
        return ratio(add(pfield(p,'Last 6 DK Fantasy'),qfield(p,'FPTS')),2)
    def sim_value(field):
        return ratio(qfield(p,field),ratio(qfield(p,'SALARY'),1000))
    def supplemental_production():
        # The updated scorecard intentionally uses REB (not OREB) in this metric.
        reb=pfield(p,'REB')
        if pd.isna(reb):reb=add(pfield(p,'OREB'),pfield(p,'DREB'))
        return diff(add(reb,pfield(p,'AST'),pfield(p,'3PM'),
                        pfield(p,'BLK'),pfield(p,'STL')),pfield(p,'TOV'))
    def projected_pra():
        pra=qfield(p,'P-R-A')
        if pd.isna(pra):pra=add(qfield(p,'PTS'),qfield(p,'REB'),qfield(p,'AST'))
        return pra

    # CASH /27 — ten metrics.
    if rule_id=='C-1':return sim_value('SIM15TH')
    if rule_id=='C-2':return qfield(p,'MINUTES')
    if rule_id=='C-3':return projected_value()
    if rule_id=='C-4':return blended_fantasy()
    if rule_id=='C-5':return supplemental_production()
    if rule_id=='C-6':return tfield(own,'Game Total')
    if rule_id=='C-7':return add(pfield(p,'MPG'),pfield(p,'FGA'),pfield(p,'FTA'))
    if rule_id=='C-8':return qfield(p,'OPTO')
    if rule_id=='C-9':return sim_value('SIM33RD')
    if rule_id=='C-10':return abs(tfield(own,'Spread'))

    # GPP /27 — ten metrics, leverage is the RAW difference in pct points.
    if rule_id=='G-1':return diff(qfield(p,'MINUTES'),pfield(p,'MPG'))
    if rule_id=='G-2':return diff(qfield(p,'FPTS'),pfield(p,'Last 6 DK Fantasy'))
    if rule_id=='G-3':return sim_value('SIM90TH')
    if rule_id=='G-4':return sim_value('SIM66TH')
    if rule_id=='G-5':return tfield(own,'Game Total')
    if rule_id=='G-6':return diff(qfield(p,'OPTO'),qfield(p,'POWN'))
    if rule_id=='G-7':return qfield(p,'SMASH')
    if rule_id=='G-8':return supplemental_production()
    if rule_id=='G-9':
        # Actual last-six Team Pace for both sides; never Expected Pace.
        return ratio(add(tfield(own,'PACE'),tfield(opp,'PACE')),2)
    if rule_id=='G-10':return projected_value()

    # BATTLE ROYALE /16.2 — eight independent metrics, no salary weighting.
    if rule_id=='BR-1':return qfield(p,'FPTS')
    if rule_id=='BR-2':return qfield(p,'SIM90TH')
    if rule_id=='BR-3':return qfield(p,'SIM99TH')
    if rule_id=='BR-4':return blended_fantasy()
    if rule_id=='BR-5':return add(qfield(p,'MINUTES'),projected_pra())
    if rule_id=='BR-6':return add(pfield(p,'%AST'),pfield(p,'%FGM'),pfield(p,'%DREB'))
    if rule_id=='BR-7':return pfield(p,'USG%')
    if rule_id=='BR-8':return tfield(own,'Game Total')
    raise KeyError(f'Unimplemented contest rule {rule_id}')

def score_players(players,teams,context):
    """Score 57 universal and 28 contest metrics once each; 210-point ceiling."""
    rows=[];detail=[]
    for p in players:
        own=teams.get(p['team']);opp=teams.get(p['opp'])
        count=context['lineup_counts'].get(p['key'],0) if context['lineup_counts'] is not None else float('nan')
        r={'Player':p['name'],'Injury':p['injury'],'Team':p['team'],'OPP':p['opp'],
           'Matchup':' vs '.join(p['game']),'Pos':p['position'],
           'Salary':qfield(p,'SALARY'),'Projected Minutes':qfield(p,'MINUTES'),
           'Projected FPTS':qfield(p,'FPTS'),'Lineups':count,
           'Exposure %':100.0*count/context['optimizer_lineup_rows'] if pd.notna(count) and context.get('optimizer_lineup_rows',0)>0 else float('nan'),
           'pOwn%':qfield(p,'POWN'),'Player Source':p['source']}
        awarded={}
        available_raw={}
        for rule in COATI_RULES:
            rid=rule['id']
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
                           'Points':pts,'Max':rule['max'],
                           'Thresholds':' · '.join(f'{pt:g}: {label}' for pt,label in rule['tiers'])})
        def subtotal(ids,strict=False):
            pts=[awarded[x] for x in ids]
            if strict and (not pts or any(pd.isna(v) for v in pts)):
                return float('nan')
            found=[x for x in pts if pd.notna(x)]
            return round(sum(found),2) if found else float('nan')
        for build in BUILD_ORDER:
            r[build]=subtotal([rule['id'] for rule in COATI_RULES if rule['build']==build])
        r['MScore']=subtotal([x for x in awarded if re.fullmatch(r'M[COATI]-\d+',x)])
        r['PScore']=subtotal([x for x in awarded if re.fullmatch(r'P[COATI]-\d+',x)])
        for prefix in ('MC','PC','MO','PO','MA','PA','MT','PT','MI','PI'):
            r[prefix]=subtotal([x for x in awarded if x.startswith(prefix+'-')])
        def combo(builds,strict=False):
            a=[r.get(x,float('nan')) for x in builds]
            good=[v for v in a if pd.notna(v)]
            if strict and len(good)!=len(a):return float('nan')
            return round(sum(good),2) if good else float('nan')
        r['COATI']=combo(COATI_NAMES)
        r['Universal']=combo(UNIVERSAL_BUILDS)
        r['RScore']=combo(('Roto Foundation',*CONTEST_BUILDS))
        r['Complete Cash']=combo((*UNIVERSAL_BUILDS,'Cash'))
        r['Complete GPP']=combo((*UNIVERSAL_BUILDS,'GPP'))
        r['Complete BR']=combo((*COATI_NAMES,'Roto Foundation','Battle Royale'))
        r['BR View']=combo((*COATI_NAMES,'Roto Foundation','Battle Royale'))
        r['Classic Overall']=combo((*UNIVERSAL_BUILDS,'Cash','GPP'))
        r['Overall Points']=combo(BUILD_ORDER)
        r['Overall / 210']=r['Overall Points']
        r['Inputs Present']=sum(available_raw.values())
        r['Missing Inputs']=len(COATI_RULES)-r['Inputs Present']
        r['Missing Metric IDs']=', '.join(k for k,present in available_raw.items() if not present)
        r['Status']='Complete' if r['Missing Inputs']==0 else 'Partial' if r['Inputs Present'] else 'Unavailable'
        # The 210-point scorecard explicitly RETIRES normalized weighted contest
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
    team_rows=[];slate_rows=[]
    for game in pairs:
        for defense,beneficiary in ((game[0],game[1]),(game[1],game[0])):
            t=teams[defense]
            for rule in (r for r in COATI_RULES if r['id'] in TEAM_FORMULAS):
                raw=add(*(tfield(t,k) for k in TEAM_FORMULAS[rule['id']]))
                team_rows.append({'Matchup':' vs '.join(game),'Defense':defense,
                                  'Opponent benefits':beneficiary,'Build':rule['build'],
                                  'ID':rule['id'],'Metric':rule['metric'],
                                  'Value':round_one(raw),'Points':tier_points(rule,raw),'Max':rule['max']})
            for rid in SLATE_GAME_IDS:
                rule=RULE_INDEX[rid]
                own_player=next((p for p in players if p['team']==beneficiary and p['opp']==defense),None)
                # Game and optimizer fields do not require a player. Generate
                # a harmless game placeholder when the selected pool has none.
                pp=own_player or {'team':beneficiary,'opp':defense,'game':game,
                                  'key':('',beneficiary),'stats':{},'proj':{}}
                raw=metric_source(rid,pp,teams.get(defense),teams.get(beneficiary),ctx)
                slate_rows.append({'Matchup':' vs '.join(game),'Defense':defense,
                                   'Opponent benefits':beneficiary,'ID':rid,
                                   'Metric':rule['metric'],'Value':round_one(raw),
                                   'Points':tier_points(rule,raw),'Max':rule['max']})
    return pd.DataFrame(team_rows),pd.DataFrame(slate_rows)


# -------------------------- INTERFACE ------------------------------
st.set_page_config(page_title='Orange NBA Viewer · COATI',page_icon='🏀',layout='wide',initial_sidebar_state='collapsed')
st.markdown("""<style>.block-container{max-width:1600px;padding-top:1.3rem}.nba-title{color:#f97316;letter-spacing:.09em;font-weight:750;font-size:.85rem}.stTabs [data-baseweb="tab"]{font-weight:650;white-space:nowrap}</style>""",unsafe_allow_html=True)
st.markdown('<div class="nba-title">ORANGE NBA VIEWER · COATI / SLATE</div>',unsafe_allow_html=True)
st.title('NBA Matchup & Player Score Explorer')
st.caption('Last-six-game matchup metrics · 85 scorecard rules · 10 builds · Master Overall /210')
st.subheader('Upload daily files')
c1,c2,c3=st.columns(3)
with c1:up_workbook=st.file_uploader('1. NBA statistics workbook',type=None,key='coati_workbook')
with c2:up_projections=st.file_uploader('2. Player projections CSV',type=None,key='coati_projections')
with c3:up_lineups=st.file_uploader('3. Optimized lineups CSV',type=None,accept_multiple_files=True,key='coati_lineups')
st.caption('Filenames and extensions are not used to identify uploads. Only source contents and headers matter. Multiple optimizer files are kept separate.')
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
team_detail,slate_detail=diagnostic_rows(teams,selected_games,players,context) if selected_games else (pd.DataFrame(),pd.DataFrame())
if players:
    missing_actual_pace=[code for code,record in teams.items() if pd.isna(tfield(record,'PACE'))]
    if missing_actual_pace:
        st.warning('GPP G-9 requires actual last-six Team Pace (Team Stats column AM in current workbooks). '
                   'Missing for: '+', '.join(sorted(missing_actual_pace))+'. '
                   'Expected Pace is not substituted; affected G-9 metrics receive 0 points and are flagged missing.')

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
    with st.expander('Team scoring cutoff colors · COATI (3 metrics per build)'):
        if not team_detail.empty:
            metric_table(team_detail[['Matchup','Defense','Opponent benefits','Build','ID','Metric','Value','Points','Max']])
        else:st.info('Select a matchup to view rated defensive metrics.')
    with st.expander('Game scoring cutoff colors · SLATE (4 game metrics)'):
        if not slate_detail.empty:
            metric_table(slate_detail[['Matchup','Defense','Opponent benefits','ID','Metric','Value','Points','Max']])
        else:st.info('Select a matchup to view Slate ratings.')

with pages[1]:
    st.subheader('Matchup Score · COATI & SLATE')
    st.caption('Compare offenses and opposing defenses at a glance. Choose a defense and build to see its individual thresholds. '
               'Red = 0 points · Yellow = second-highest tier · Green = maximum tier · Blank = missing data.')
    if team_detail.empty:
        st.info('Choose game matchups to display defensive scores.')
    else:
        matchup_select=st.selectbox('Game matchup', ['All selected matchups',*[' vs '.join(g) for g in selected_games]],key='coati_matchup_pick')
        display_team=team_detail if matchup_select=='All selected matchups' else team_detail[team_detail['Matchup']==matchup_select]
        display_slate=slate_detail if matchup_select=='All selected matchups' else slate_detail[slate_detail['Matchup']==matchup_select]
        tab_c,tab_s,tab_detail=st.tabs(['COATI overview','SLATE overview','Metric breakdown'])
        with tab_c:
            st.markdown('#### Team matchup summary')
            st.caption('The offense benefits from the listed opposing defense. Each build combines three matchup statistics.')
            summary=matchup_summary(display_team)
            if not summary.empty:
                plain_table(summary.rename(columns={'Opponent benefits':'Offense','Defense':'Opposing defense'}),
                            'coati_matchup_overview.csv',max_height=600)
            st.caption('These are defensive matchup points only, not the full player build scores.')
        with tab_s:
            st.markdown('#### Game matchup summary')
            st.caption('Four SLATE game-level inputs are combined per team. Player-specific SLATE inputs remain on Player Stats.')
            summary_s=matchup_summary(display_slate,slate=True)
            plain_table(summary_s.rename(columns={'Opponent benefits':'Offense','Defense':'Opposing defense'}),
                        'coati_slate_overview.csv',max_height=600)
        with tab_detail:
            c_team,c_build=st.columns(2)
            # Always show just one defending team / one build: three metrics, not all games at once.
            available_defenses=list(dict.fromkeys(display_team['Defense'].tolist()))
            with c_team:
                defense_pick=st.selectbox('Opposing defense',available_defenses,key='coati_detail_defense')
            with c_build:
                detail_build=st.selectbox('COATI build',list(COATI_NAMES),key='coati_detail_build')
            selected_detail=display_team[(display_team['Defense']==defense_pick)&(display_team['Build']==detail_build)]
            maximum=sum(r['max'] for r in COATI_RULES if r['build']==detail_build and r['id'] in TEAM_FORMULAS)
            current=selected_detail['Points'].sum(min_count=1)
            st.metric(f'{detail_build} opponent metrics',f'{current:.2f} / {maximum:g}' if pd.notna(current) else '—')
            metric_table(selected_detail[['Metric','Value','Points','Max','ID']],
                         download='coati_selected_matchup_detail.csv',key='coati_selected_matchup_detail')
            with st.expander('Four SLATE game metrics for this matchup'):
                chosen_slate=display_slate[display_slate['Defense']==defense_pick]
                metric_table(chosen_slate[['Metric','Value','Points','Max','ID']],
                             download='coati_selected_slate_detail.csv',key='coati_selected_slate_detail')
            with st.expander('See original scorecard thresholds'):
                chosen=[r for r in COATI_RULES if r['build']==detail_build and r['id'] in TEAM_FORMULAS]
                plain_table(pd.DataFrame([{'Metric':r['metric'],'Max':r['max'],
                                          'Thresholds':' | '.join(f'{v:g} pts: {label}' for v,label in r['tiers'])}
                                         for r in chosen]))

with pages[2]:
    st.subheader('Player Stats · COATI 210 scorecard')
    st.caption('Q = Questionable; D = Doubtful. Choose one scoring build to compare players, then inspect an individual player below. '
               'The point color follows that stat’s exact scorecard threshold; missing stats remain blank.')
    if board.empty:
        st.info('Upload a projections CSV to show player scoring and position eligibility.')
    else:
        c1,c2=st.columns([1.2,1.6])
        with c1:
            show_game=st.selectbox('Game matchup',['All selected matchups',*[' vs '.join(g) for g in selected_games]],key='coati_player_matchup')
        with c2:
            search=st.text_input('Search player',key='coati_player_search')
        base=board
        if show_game!='All selected matchups':base=base[base['Matchup']==show_game]
        if search.strip():base=base[base['Player'].str.contains(search.strip(),case=False,na=False,regex=False)]
        if base.empty:
            st.info('No matching players. Adjust the game or player search.')
        else:
            st.caption(f'{len(base)} players · global ranks are preserved · player positions are PG, SG, SF, PF or C (maximum two)')
            c_build,c_mode=st.columns([1.3,1.4])
            with c_build:
                build_pick=st.selectbox('Scoring section',BUILD_ORDER,key='coati_player_build_pick')
            with c_mode:
                metric_mode=st.radio('Display', ['Points earned','Actual stat values'],horizontal=True,key='coati_player_metric_mode')
            filtered_details=detail.merge(base[['Player','Team']],on=['Player','Team'],how='inner',validate='many_to_one')
            matrix,styled_matrix=player_build_matrix(base,filtered_details,build_pick,metric_mode)
            player_rule_ids=[r['id'] for r in COATI_RULES if r['build']==build_pick and r['id'] not in TEAM_FORMULAS and r['id'] not in SLATE_GAME_IDS]
            player_max=sum(RULE_INDEX[rid]['max'] for rid in player_rule_ids)
            st.markdown(f'#### {build_pick} · player metrics / {player_max:g}')
            st.dataframe(styled_matrix,hide_index=True,use_container_width=True,
                         height=min(600,86+34*len(matrix)))
            st.download_button('Download this player comparison',matrix.to_csv(index=False).encode('utf-8-sig'),
                               file_name='coati_player_comparison.csv',mime='text/csv',key='coati_player_comparison_export')
            with st.expander('Player detail · exact values, points and thresholds',expanded=False):
                options=list(base[['Player','Team']].itertuples(index=False,name=None))
                picked=st.selectbox('Inspect player',range(len(options)),
                                    format_func=lambda i:f'{options[i][0]} ({options[i][1]})',key='coati_inspect_player')
                player_name,player_team=options[picked]
                pdetail=filtered_details[(filtered_details['Player']==player_name)&
                                         (filtered_details['Team']==player_team)&
                                         (filtered_details['Build']==build_pick)&
                                         (filtered_details['ID'].isin(player_rule_ids))]
                metric_table(pdetail[['Metric','Value','Points','Max','ID','Thresholds']],
                             download='coati_one_player_scoring.csv',key='coati_one_player_scoring')
            with st.expander('Roster, lineup exposure and ownership',expanded=False):
                plain_table(base[['Rank','Pos','Team','OPP','Player','Injury','Lineups','Exposure %','pOwn%',
                                  'Projected Minutes','Projected FPTS']],
                            'coati_player_roster_exposure.csv')

with pages[3]:
    st.subheader('Player Rankings · COATI 210-point scoring')
    st.caption('Master Overall /210 = Universal /139.8 + Cash /27 + GPP /27 + BR /16.2. '
               'Rankings are raw scores; weighted normalized ratings from the prior system are retired. '
               'Q = Questionable · D = Doubtful. Missing contest inputs score 0 and are flagged; missing universal inputs stay blank.')
    if board.empty:
        st.info('Upload a player projections CSV to calculate rankings and injury tags.')
    else:
        rank_options=['Master Overall','Complete Cash','Complete GPP',
                      'Classic Overall','BR View','Universal','COATI','Cash','GPP','Battle Royale']
        a,b,c=st.columns([1.2,1.2,1.2])
        with a:rk_game=st.selectbox('Matchup',['All selected matchups',*[' vs '.join(g) for g in selected_games]],key='coati_rank_game')
        with b:rk_search=st.text_input('Search player name',key='coati_rank_search')
        with c:rk_by=st.selectbox('Rank by',rank_options,key='coati_rank_by')
        score_sort={'Master Overall':'Overall Points','Complete Cash':'Complete Cash',
                    'Complete GPP':'Complete GPP','Classic Overall':'Classic Overall',
                    'BR View':'BR View','Universal':'Universal','COATI':'COATI',
                    'Cash':'Cash','GPP':'GPP','Battle Royale':'Battle Royale'}[rk_by]
        ranked=board.copy().sort_values([score_sort,'Player'],ascending=[False,True],na_position='last').reset_index(drop=True)
        ranked['Rank']=ranked[score_sort].rank(ascending=False,method='min').astype('Int64')
        visible=ranked
        if rk_game!='All selected matchups':visible=visible[visible['Matchup']==rk_game]
        if rk_search.strip():visible=visible[visible['Player'].str.contains(rk_search,case=False,na=False,regex=False)]
        st.markdown('#### Main Player Rankings')
        ranking_view=visible.rename(columns={
            'Lineups':'# of lineups','Roto Foundation':'Foundation',
            'Battle Royale':'BR','PScore':'Pscore'})
        ranking_columns=['Rank','Player','Injury','Pos','Team','OPP','Projected Minutes','Salary','Overall Points',
                         'Slate','# of lineups','MScore','Pscore','RScore','Foundation',
                         'Cash','GPP','BR','Universal','Complete Cash','Complete GPP',
                         'MC','PC','MO','PO','MA','PA','MT','PT','MI','PI']
        ranking_view=ranking_view[ranking_columns]
        config={col:st.column_config.NumberColumn(col,format='%.2f',width='small')
                for col in ranking_columns if col not in ('Rank','Player','Injury','Pos','Team','OPP',
                                                         'Projected Minutes','Salary','# of lineups')}
        config.update({'Rank':st.column_config.NumberColumn('Rank',format='%d',width='small'),
                       'Player':st.column_config.TextColumn('Player',width='medium'),
                       'Injury':st.column_config.TextColumn('Injury',width='small'),
                       'Salary':st.column_config.NumberColumn('Salary',format='$%d',width='small'),
                       'Projected Minutes':st.column_config.NumberColumn('Projected Minutes',format='%.1f',width='small'),
                       '# of lineups':st.column_config.NumberColumn('# of lineups',format='%d',width='small')})
        st.dataframe(style_injury(ranking_view),hide_index=True,use_container_width=True,
                     height=min(660,95+32*len(ranking_view)),column_config=config)
        st.download_button('Download Player Rankings CSV',
                           ranking_view.to_csv(index=False).encode('utf-8-sig'),
                           file_name='coati_210_dec08_player_rankings.csv',mime='text/csv',key='coati210_dec08_rankings_csv')
        st.caption('MScore = five opponent matchup portions /39.6 · Pscore = five player portions /64.2. '
                   'RScore = Foundation + Cash + GPP + BR /79.2. Overall Points /210. '
                   'Sorting changes rank order without changing player scores.')
        with st.expander('Contest-specific raw ranking totals',expanded=False):
            other=['Rank','Player','Injury','Pos','Team','OPP','COATI','Universal',
                   'Complete Cash','Complete GPP','Complete BR','Classic Overall','BR View',
                   'Overall Points','Inputs Present','Missing Inputs','Missing Metric IDs','Status']
            st.dataframe(style_injury(visible[other]),hide_index=True,use_container_width=True)
            st.caption('Complete Cash /166.8 · Complete GPP /166.8 · BR View /129 · '
                       'Classic Overall /193.8 · Master Overall /210. No normalized weights.')
        with st.expander('Detailed scoring by build and thresholds',expanded=False):
            pick=st.selectbox('Build details',BUILD_ORDER,key='coati210_dec08_rank_build')
            st.markdown(f'**{pick} · /{BUILD_MAX[pick]:g}**')
            ids=visible.set_index(['Player','Team']).index
            d=detail[(detail['Build']==pick)&
                     (detail.set_index(['Player','Team']).index.isin(ids))]
            metric_table(d[['Player','Injury','Team','Pos','ID','Metric','Value','Points','Max']],
                         download=f'coati210_rank_{pick.lower().replace(" ","_")}.csv')
            with st.expander('Thresholds for this build'):
                plain_table(pd.DataFrame([{
                    'ID':r['id'],'Metric':r['metric'],'Source':r['source'],
                    'Max':r['max'],'Tiers':' | '.join(f'{pts:g}: {lab}' for pts,lab in r['tiers'])
                } for r in COATI_RULES if r['build']==pick]))

with pages[4]:
    st.subheader('Injury Watch · Q / D')
    st.caption('A separate view of Questionable (Q) and Doubtful (D) player tags supplied by the uploaded projections CSV. '
               'Q/D flags are also shown beside player names in Stats and Rankings. '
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
                               file_name='coati210_dec08_injury_watch.csv',mime='text/csv')

st.divider()
st.caption('Source rules: COATI_210_Point_Scoring_System_Updated (Dec 8). All 85 rules are embedded in app.py: '
           '57 unchanged Universal + Cash /27 + GPP /27 + Battle Royale /16.2. '
           'GPP G-9 reads actual last-six Team Pace, never Expected Pace. '
           'Missing contest inputs score 0 and are flagged; missing universal inputs remain blank. All rankings use raw totals.')
