import re
import time
from collections import defaultdict
from typing import Dict, List, Optional
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# Auto-scan settings for the 2026-27 SPHL regular season
START_GAME_ID = 5827
MAX_CONSECUTIVE_UNPLAYED = 15  # Stop once this many unplayed games appear in a row
MAX_CONSECUTIVE_ERRORS = 5     # Fail fast if network/server errors persist
MAX_GAME_ID = 6500             # Safety upper bound covering a full season + buffer

OUTPUT_XLSX = "sphl_referee_stats_2026_27.xlsx"
TOP_N_INFRACTIONS = 5

URL_TEMPLATE = (
    "https://lscluster.hockeytech.com/game_reports/"
    "official-game-report.php?lang_id=1&client_code=sphl&game_id={game_id}"
)

HEADERS = {"User-Agent": "Mozilla/5.0"}


def split_offense_and_rule(offense_raw: str):
    """Separate trailing rule number in parentheses without stripping inner descriptors."""
    match = re.search(r"\s*\(([^()]+)\)\s*$", offense_raw)
    if match and re.search(r"\d", match.group(1)):
        rule_code = match.group(1).strip()
        infraction = offense_raw[: match.start()].strip()
        return infraction, rule_code
    return offense_raw.strip(), ""


def parse_penalties_table(soup: BeautifulSoup, away_team: str, home_team: str):
    """Extract every row from the gamesheet PENALTIES table."""
    penalties = []
    expected_headers = ["p", "t", "player", "m", "offense", "time"]

    header_row = None
    for tr in soup.find_all("tr"):
        cells = [
            c.get_text(" ", strip=True).lower()
            for c in tr.find_all(["th", "td"], recursive=False)
        ]
        if cells == expected_headers:
            header_row = tr
            break

    if header_row is None:
        return penalties

    penalties_table = header_row.find_parent("table")
    after_header = False

    for tr in penalties_table.find_all("tr"):
        if tr is header_row:
            after_header = True
            continue
        if not after_header:
            continue

        cells = [
            c.get_text(" ", strip=True)
            for c in tr.find_all(["th", "td"], recursive=False)
        ]
        if len(cells) < 6:
            continue

        period, side, player, mins_raw, offense_raw, clock_time = cells[:6]
        side_upper = side.upper()
        if side_upper not in ("V", "H"):
            continue

        try:
            minutes = float(mins_raw)
        except ValueError:
            minutes = 0.0

        infraction, rule_code = split_offense_and_rule(offense_raw)
        team = away_team if side_upper == "V" else home_team

        penalties.append(
            {
                "period": period,
                "side": side_upper,
                "team": team,
                "player": player.strip() or "Team / Bench",
                "minutes": minutes,
                "infraction": infraction,
                "rule_code": rule_code,
                "time": clock_time,
            }
        )

    return penalties


def parse_gamesheet(html: str):
    soup = BeautifulSoup(html, "html.parser")
    flat_text = " ".join(soup.get_text(" ", strip=True).split())
    lines = [line.strip() for line in soup.get_text("\n").splitlines() if line.strip()]

    # Skip unplayed, in-progress, or empty gamesheets
    if not re.search(r"Game End:\s*\d+:\d+", flat_text):
        return None

    header_match = re.search(
        r"Gamesheet:\s+(.+?)\s+at\s+(.+?)\s+-\s+([A-Z][a-z]{2}\s+\d+,\s+\d{4})",
        flat_text,
    )
    if not header_match:
        return None

    away_team = header_match.group(1).strip()
    home_team = header_match.group(2).strip()
    game_date = header_match.group(3).strip()

    # Extract referee name(s) listed between "Referee:" and "linesmen:"
    referees = []
    collecting = False
    for line in lines:
        lower = line.lower()
        if lower.startswith("referee"):
            collecting = True
            after_colon = line.split(":", 1)[1].strip() if ":" in line else ""
            if after_colon:
                referees.append(after_colon)
            continue
        if collecting:
            if lower.startswith(("linesm", "linesp", "three stars", "game start")):
                break
            referees.append(line)

    if not referees:
        return None

    penalties = parse_penalties_table(soup, away_team, home_team)

    return {
        "date": game_date,
        "referees": referees,
        "away_team": away_team,
        "home_team": home_team,
        "penalties": penalties,
    }


def fetch_gamesheet(session: requests.Session, url: str, retries: int = 2):
    """Fetch a gamesheet URL with a brief retry on transient request failures."""
    last_exc = None
    for attempt in range(retries):
        try:
            resp = session.get(url, headers=HEADERS, timeout=15)
            resp.raise_for_status()
            return resp.text
        except requests.RequestException as exc:
            last_exc = exc
            if attempt < retries - 1:
                time.sleep(1.0)
    if last_exc is not None:
        raise last_exc
    raise RuntimeError("Failed to fetch gamesheet.")


def fmt_num(value: float):
    return int(value) if float(value).is_integer() else round(value, 2)


def display_length(value, num_format: Optional[str]) -> int:
    """Estimate rendered character width for a cell value given its Excel format."""
    if value is None:
        return 0
    if isinstance(value, float):
        if num_format == "0.0%":
            return len(f"{value * 100:.1f}%")
        if num_format == "+0.00;-0.00;0.00":
            return len(f"{value:+.2f}")
        if num_format == "0.00":
            return len(f"{value:.2f}")
        return len(f"{value:g}")
    if isinstance(value, int):
        if num_format == "+#,##0;-#,##0;0":
            return len(f"{value:+,}")
        if num_format == "#,##0":
            return len(f"{value:,}")
        return len(str(value))
    return len(str(value))


def write_formatted_sheet(
    wb: Workbook,
    title: str,
    table_name: str,
    headers: List[str],
    rows: List[list],
    col_formats: Optional[Dict[int, str]] = None,
    col_alignments: Optional[Dict[int, str]] = None,
    max_col_width: int = 45,
):
    """Create a styled worksheet with a native Excel table, frozen header, and auto-sized columns."""
    ws = wb.create_sheet(title=title)
    col_formats = col_formats or {}
    col_alignments = col_alignments or {}

    header_fill = PatternFill(start_color="0C2340", end_color="0C2340", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, color="111111")

    ws.append(headers)
    for row in rows:
        ws.append(row)

    # Style header row
    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        align = col_alignments.get(col_idx, "left")
        cell.alignment = Alignment(horizontal=align, vertical="center")

    # Style data rows
    for row_idx in range(2, len(rows) + 2):
        ws.row_dimensions[row_idx].height = 19
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            if col_idx in col_formats:
                cell.number_format = col_formats[col_idx]
            align = col_alignments.get(col_idx, "left")
            cell.alignment = Alignment(horizontal=align, vertical="center")

    # Add native Excel Table for filtering, sorting, and banded rows
    if rows:
        last_col = get_column_letter(len(headers))
        last_row = len(rows) + 1
        table = Table(displayName=table_name, ref=f"A1:{last_col}{last_row}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(table)

    # Auto-size columns (extra room on headers for filter dropdown arrows)
    for col_idx, header in enumerate(headers, start=1):
        num_fmt = col_formats.get(col_idx)
        max_len = len(header) + 4
        for row in rows:
            cell_len = display_length(row[col_idx - 1], num_fmt) + 3
            if cell_len > max_len:
                max_len = cell_len

        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = max(10, min(max_len, max_col_width))

    ws.freeze_panes = "A2"
    ws.views.sheetView[0].showGridLines = True
    return ws


def add_penalties_per_game_chart(ws, num_rows: int, anchor: str = "J2"):
    """Add a horizontal bar chart comparing Penalties / Game across all referees."""
    if num_rows == 0:
        return

    last_row = num_rows + 1

    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = "Penalties per Game by Referee (2026-27 SPHL)"
    chart.legend = None
    chart.gapWidth = 75

    chart.x_axis.title = "Referee"
    chart.y_axis.title = "Penalties / Game"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.number_format = "0.00"

    chart.x_axis.scaling.orientation = "maxMin"
    chart.x_axis.crosses = "max"

    data = Reference(ws, min_col=4, min_row=1, max_row=last_row)
    categories = Reference