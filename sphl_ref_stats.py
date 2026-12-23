import re
import time
from collections import defaultdict
from typing import Dict, List, Optional, Set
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


def clean_player_name(name: str) -> str:
    """Remove captaincy/goalie tags like (C), (A), (W), (L) and normalize spaces."""
    cleaned = re.sub(
        r"\s*\((?:C|A|W|L|OTL|SOL|T|AP)\)\s*", " ", name, flags=re.I
    )
    cleaned = cleaned.replace("*", "")
    return " ".join(cleaned.split()).strip()


def normalize_player_key(name: str) -> str:
    return clean_player_name(name).lower()


def format_player_numbers(nums: Set[str]) -> str:
    """Format one or more jersey numbers sorted numerically (e.g., '#7' or '#15, #22')."""
    clean_nums = [n.strip() for n in nums if n and n.strip()]
    if not clean_nums:
        return ""
    ordered = sorted(
        set(clean_nums),
        key=lambda n: (int(n) if n.isdigit() else 999, n),
    )
    return ", ".join(f"#{n}" for n in ordered)


def _extract_num_and_name(cells: List[str]):
    """Parse (jersey_number, player_name) from a HockeyTech roster or goalie row."""
    if not cells:
        return None, None

    # Pattern 1: [Pos (or blank), No, Name, ...]
    if (
        len(cells) >= 3
        and re.match(r"^(?:[A-Za-z]{1,3}|)$", cells[0])
        and re.match(r"^\d{1,3}$", cells[1])
        and re.search(r"[A-Za-z]", cells[2])
    ):
        return cells[1], clean_player_name(cells[2])

    # Pattern 2: [No, Name, ...]
    if (
        len(cells) >= 2
        and re.match(r"^\d{1,3}$", cells[0])
        and re.search(r"[A-Za-z]", cells[1])
    ):
        return cells[0], clean_player_name(cells[1])

    # Pattern 3: ["LW 39", Name, ...]
    if len(cells) >= 2 and re.search(r"[A-Za-z]", cells[1]):
        m = re.match(r"^(?:[A-Za-z]{1,3}\s+)?(\d{1,3})$", cells[0])
        if m:
            return m.group(1), clean_player_name(cells[1])

    # Pattern 4: ["LW 39 A. Wagner", ...]
    m = re.match(r"^(?:[A-Za-z]{1,3}\s+)?(\d{1,3})\s+([A-Za-z].+)$", cells[0])
    if m:
        return m.group(1), clean_player_name(m.group(2))

    return None, None


def parse_rosters(soup: BeautifulSoup, away_team: str, home_team: str) -> Dict[str, Dict[str, str]]:
    """
    Build {side: {normalized_player_name: jersey_number}} from both team roster
    and goalie tables on a HockeyTech official game report.
    """
    rosters: Dict[str, Dict[str, str]] = {"V": {}, "H": {}}
    away_low = away_team.lower()
    home_low = home_team.lower()

    roster_table_idx = 0
    goalie_table_idx = 0

    for table in soup.find_all("table"):
        # Skip outer layout wrapper tables
        if table.find("table") is not None:
            continue

        rows = table.find_all("tr")
        if len(rows) < 2:
            continue

        header_idx = None
        table_kind = None
        for idx, tr in enumerate(rows[:4]):
            cells = [
                c.get_text(" ", strip=True).lower()
                for c in tr.find_all(["th", "td"], recursive=False)
            ]
            non_empty = [c for c in cells if c]
            if len(non_empty) >= 5 and "no" in non_empty[:3] and "name" in non_empty[:4]:
                if "pim" in non_empty and "g" in non_empty:
                    header_idx = idx
                    table_kind = "roster"
                    break
                if "svs" in non_empty and "ga" in non_empty:
                    header_idx = idx
                    table_kind = "goalies"
                    break

        if header_idx is None:
            continue

        # Identify Away ("V") vs. Home ("H") from table header or preceding heading
        context_parts = [
            rows[i].get_text(" ", strip=True).lower() for i in range(header_idx)
        ]
        prev_el = table.find_previous(["tr", "div", "h1", "h2", "h3", "h4", "p", "b", "strong"])
        if prev_el is not None:
            context_parts.append(prev_el.get_text(" ", strip=True).lower())
        context_text = " ".join(context_parts)

        side = None
        if away_low in context_text and home_low not in context_text:
            side = "V"
        elif home_low in context_text and away_low not in context_text:
            side = "H"
        elif table_kind == "roster":
            side = "V" if roster_table_idx == 0 else "H"
        else:
            side = "V" if goalie_table_idx == 0 else "H"

        if table_kind == "roster":
            roster_table_idx += 1
        else:
            goalie_table_idx += 1

        for tr in rows[header_idx + 1 :]:
            cells = [
                c.get_text(" ", strip=True)
                for c in tr.find_all(["th", "td"], recursive=False)
            ]
            if not cells:
                continue
            joined_low = " ".join(cells).lower()
            if joined_low.startswith(("totals", "team:")):
                continue

            num, player_name = _extract_num_and_name(cells)
            if num and player_name:
                rosters[side].setdefault(normalize_player_key(player_name), num)

    return rosters


def lookup_player_number(
    rosters: Dict[str, Dict[str, str]], side: str, player_name: str
) -> str:
    """Look up a penalized player's jersey number from the parsed game roster."""
    team_roster = rosters.get(side, {})
    if not team_roster:
        return ""

    norm = normalize_player_key(player_name)
    if norm in team_roster:
        return team_roster[norm]

    # Fallback: match by first initial + last name if unique on the team
    tokens = norm.replace(".", " ").split()
    if len(tokens) >= 2:
        first_init = tokens[0][0]
        last_name = tokens[-1]
        matches = []
        for r_name, r_num in team_roster.items():
            r_tokens = r_name.replace(".", " ").split()
            if len(r_tokens) >= 2 and r_tokens[0][0] == first_init and r_tokens[-1] == last_name:
                matches.append(r_num)
        if len(set(matches)) == 1:
            return matches[0]

    return ""


def parse_penalties_table(
    soup: BeautifulSoup,
    away_team: str,
    home_team: str,
    rosters: Dict[str, Dict[str, str]],
):
    """Extract every row from the gamesheet PENALTIES table and attach jersey numbers."""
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
        cleaned_player = clean_player_name(player) or "Team / Bench"
        player_num = (
            lookup_player_number(rosters, side_upper, cleaned_player)
            if cleaned_player != "Team / Bench"
            else ""
        )

        penalties.append(
            {
                "period": period,
                "side": side_upper,
                "team": team,
                "player_num": player_num,
                "player": cleaned_player,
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

    rosters = parse_rosters(soup, away_team, home_team)
    penalties = parse_penalties_table(soup, away_team, home_team, rosters)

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
    categories = Reference(ws, min_col=1, min_row=2, max_row=last_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)

    if chart.series:
        chart.series[0].graphicalProperties.solidFill = "0C2340"

    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True

    chart.width = 20
    chart.height = max(10.0, round(num_rows * 0.75 + 3.0, 1))

    ws.add_chart(chart, anchor)


def add_diverging_color_scale(
    ws,
    col_letter: str,
    num_rows: int,
    values: List[float],
    midpoint: float = 0.0,
    min_span: float = 1.0,
):
    """Apply a symmetrical 3-color diverging scale centered on midpoint."""
    if num_rows == 0 or not values:
        return

    max_dev = max((abs(v - midpoint) for v in values), default=min_span)
    span = max(max_dev, min_span)

    rule = ColorScaleRule(
        start_type="num",
        start_value=round(midpoint - span, 4),
        start_color="9DC3E6",  # Soft blue: more penalties called on Away team
        mid_type="num",
        mid_value=midpoint,
        mid_color="FFFFFF",    # Neutral white
        end_type="num",
        end_value=round(midpoint + span, 4),
        end_color="F4A6A6",    # Soft coral: more penalties called on Home team
    )
    ws.conditional_formatting.add(f"{col_letter}2:{col_letter}{num_rows + 1}", rule)


def main():
    ref_games = defaultdict(int)
    ref_total_calls = defaultdict(int)
    ref_total_pim = defaultdict(float)

    ref_team_stats = defaultdict(
        lambda: defaultdict(lambda: {"games": 0, "calls": 0, "pim": 0.0})
    )
    ref_infraction_stats = defaultdict(
        lambda: defaultdict(lambda: {"calls": 0, "pim": 0.0})
    )
    ref_side_stats = defaultdict(
        lambda: {"home_calls": 0, "away_calls": 0, "home_pim": 0.0, "away_pim": 0.0}
    )

    # Combined league-wide team and player stats (counted once per game/penalty)
    team_totals = defaultdict(
        lambda: {
            "games": 0,
            "calls": 0,
            "pim": 0.0,
            "home_calls": 0,
            "away_calls": 0,
        }
    )
    team_infractions = defaultdict(lambda: defaultdict(int))

    # Keyed by (player, team) so traded players keep accurate per-team totals
    player_totals = defaultdict(lambda: {"calls": 0, "pim": 0.0})
    player_numbers = defaultdict(set)
    player_infractions = defaultdict(
        lambda: defaultdict(lambda: {"calls": 0, "pim": 0.0})
    )

    penalty_log = []
    session = requests.Session()

    parsed_count = 0
    consecutive_unplayed = 0
    consecutive_errors = 0
    pending_unplayed_ids = []
    midseason_skipped_ids = []
    last_completed_id = None
    last_completed_date = None

    print(
        f"Scanning SPHL gamesheets starting at game_id={START_GAME_ID} "
        f"(stops after {MAX_CONSECUTIVE_UNPLAYED} consecutive unplayed games)..."
    )

    for game_id in range(START_GAME_ID, MAX_GAME_ID + 1):
        url = URL_TEMPLATE.format(game_id=game_id)
        try:
            html = fetch_gamesheet(session, url)
            consecutive_errors = 0
        except requests.RequestException as exc:
            consecutive_errors += 1
            print(f"Skipping game_id={game_id} (request error: {exc})")
            if consecutive_errors >= MAX_CONSECUTIVE_ERRORS:
                print(
                    f"Stopping scan after {MAX_CONSECUTIVE_ERRORS} consecutive "
                    "network/server errors."
                )
                break
            time.sleep(0.25)
            continue

        data = parse_gamesheet(html)
        if not data:
            consecutive_unplayed += 1
            pending_unplayed_ids.append(game_id)
            if consecutive_unplayed >= MAX_CONSECUTIVE_UNPLAYED:
                print(
                    f"Stopped at game_id={game_id} after {MAX_CONSECUTIVE_UNPLAYED} "
                    "consecutive unplayed games."
                )
                break
            time.sleep(0.25)
            continue

        # Any unplayed IDs encountered before a completed game were postponed/gap games
        if pending_unplayed_ids:
            midseason_skipped_ids.extend(pending_unplayed_ids)
            pending_unplayed_ids.clear()

        consecutive_unplayed = 0
        parsed_count += 1
        last_completed_id = game_id
        last_completed_date = data["date"]
        ref_label = " / ".join(data["referees"])

        if parsed_count % 25 == 0:
            print(
                f"  Parsed {parsed_count} completed games "
                f"(latest: game_id={game_id}, {data['date']})..."
            )

        # Count each game once per team for combined team totals
        team_totals[data["away_team"]]["games"] += 1
        team_totals[data["home_team"]]["games"] += 1

        for ref in data["referees"]:
            ref_games[ref] += 1
            ref_team_stats[ref][data["away_team"]]["games"] += 1
            ref_team_stats[ref][data["home_team"]]["games"] += 1

        for pen in data["penalties"]:
            num_display = f"#{pen['player_num']}" if pen["player_num"] else ""
            penalty_log.append(
                [
                    game_id,
                    data["date"],
                    ref_label,
                    pen["period"],
                    pen["team"],
                    pen["side"],
                    num_display,
                    pen["player"],
                    fmt_num(pen["minutes"]),
                    pen["infraction"],
                    pen["rule_code"],
                    pen["time"],
                ]
            )

            inf_key = (pen["infraction"], pen["rule_code"])

            # Combined team totals (counted once per penalty)
            t_stats = team_totals[pen["team"]]
            t_stats["calls"] += 1
            t_stats["pim"] += pen["minutes"]
            if pen["side"] == "H":
                t_stats["home_calls"] += 1
            else:
                t_stats["away_calls"] += 1
            team_infractions[pen["team"]][pen["infraction"]] += 1

            # Combined player totals (counted once per penalty)
            p_key = (pen["player"], pen["team"])
            player_totals[p_key]["calls"] += 1
            player_totals[p_key]["pim"] += pen["minutes"]
            if pen["player_num"]:
                player_numbers[p_key].add(pen["player_num"])
            player_infractions[p_key][inf_key]["calls"] += 1
            player_infractions[p_key][inf_key]["pim"] += pen["minutes"]

            # Per-referee stats
            for ref in data["referees"]:
                ref_total_calls[ref] += 1
                ref_total_pim[ref] += pen["minutes"]
                ref_team_stats[ref][pen["team"]]["calls"] += 1
                ref_team_stats[ref][pen["team"]]["pim"] += pen["minutes"]
                ref_infraction_stats[ref][inf_key]["calls"] += 1
                ref_infraction_stats[ref][inf_key]["pim"] += pen["minutes"]

                if pen["side"] == "H":
                    ref_side_stats[ref]["home_calls"] += 1
                    ref_side_stats[ref]["home_pim"] += pen["minutes"]
                else:
                    ref_side_stats[ref]["away_calls"] += 1
                    ref_side_stats[ref]["away_pim"] += pen["minutes"]

        time.sleep(0.25)

    if parsed_count == 0:
        print("No completed gamesheets were found. Check START_GAME_ID or connectivity.")
        return

    print(
        f"\nParsed {parsed_count} completed gamesheets "
        f"({len(penalty_log)} total penalty entries). "
        f"Last completed game: {last_completed_id} ({last_completed_date})."
    )
    if midseason_skipped_ids:
        print(f"Skipped mid-season unplayed/gap game IDs: {midseason_skipped_ids}")
    print()

    # Sort referees by Penalties / Game descending so the bar chart ranks cleanly
    sorted_refs_by_rate = sorted(
        ref_games,
        key=lambda r: (
            ref_total_calls[r] / ref_games[r] if ref_games[r] else 0.0,
            ref_total_calls[r],
        ),
        reverse=True,
    )

    summary_rows = []
    for ref in sorted_refs_by_rate:
        gp = ref_games[ref]
        calls = ref_total_calls[ref]
        pim = ref_total_pim[ref]
        inf_map = ref_infraction_stats[ref]

        if inf_map and calls > 0:
            (top_inf, _), top_stats = max(
                inf_map.items(), key=lambda item: item[1]["calls"]
            )
            top_calls = top_stats["calls"]
            top_pct = top_calls / calls
        else:
            top_inf, top_calls, top_pct = "", 0, 0.0

        summary_rows.append(
            [
                ref,
                gp,
                calls,
                calls / gp if gp else 0.0,
                fmt_num(pim),
                top_inf,
                top_calls,
                top_pct,
            ]
        )

    infraction_rows = []
    for ref in sorted_refs_by_rate:
        gp = ref_games[ref]
        total_calls = ref_total_calls[ref]
        print(
            f"{ref} - {gp} GP, {total_calls} penalties "
            f"({total_calls / gp:.2f}/G, {fmt_num(ref_total_pim[ref])} PIM)"
        )

        ranked_infractions = sorted(
            ref_infraction_stats[ref].items(),
            key=lambda item: (item[1]["calls"], item[1]["pim"]),
            reverse=True,
        )

        for idx, ((infraction, rule_code), stats) in enumerate(ranked_infractions):
            calls = stats["calls"]
            pct = (calls / total_calls) if total_calls else 0.0
            cpg = calls / gp if gp else 0.0

            infraction_rows.append(
                [
                    ref,
                    infraction,
                    rule_code,
                    calls,
                    pct,
                    cpg,
                    fmt_num(stats["pim"]),
                ]
            )

            if idx < TOP_N_INFRACTIONS:
                rule_tag = f" ({rule_code})" if rule_code else ""
                print(
                    f"   {idx + 1}. {infraction}{rule_tag}: "
                    f"{calls} calls ({pct * 100:.1f}%, {cpg:.2f}/G)"
                )

    team_rows = []
    for ref in sorted(ref_games):
        for team, stats in sorted(
            ref_team_stats[ref].items(),
            key=lambda item: item[1]["calls"],
            reverse=True,
        ):
            ppg = stats["calls"] / stats["games"] if stats["games"] else 0.0
            team_rows.append(
                [
                    ref,
                    team,
                    stats["games"],
                    stats["calls"],
                    ppg,
                    fmt_num(stats["pim"]),
                ]
            )

    # Home vs. Away split rows sorted from most Home-penalizing to most Away-penalizing
    home_away_rows = []
    for ref in ref_games:
        gp = ref_games[ref]
        side = ref_side_stats[ref]
        home_calls = side["home_calls"]
        away_calls = side["away_calls"]
        net_calls = home_calls - away_calls
        net_calls_pg = net_calls / gp if gp else 0.0
        total_calls = home_calls + away_calls
        home_pct = (home_calls / total_calls) if total_calls else 0.5
        home_pim = fmt_num(side["home_pim"])
        away_pim = fmt_num(side["away_pim"])
        net_pim = fmt_num(side["home_pim"] - side["away_pim"])

        home_away_rows.append(
            [
                ref,
                gp,
                home_calls,
                away_calls,
                net_calls,
                net_calls_pg,
                home_pct,
                home_pim,
                away_pim,
                net_pim,
            ]
        )

    home_away_rows.sort(key=lambda row: (row[5], row[4]), reverse=True)

    # Pre-compute most penalized skater/goalie per team for Team Totals
    top_player_by_team: Dict[str, str] = {}
    for team in team_totals:
        team_skaters = [
            (p_key, stats)
            for p_key, stats in player_totals.items()
            if p_key[1] == team and p_key[0] != "Team / Bench"
        ]
        if team_skaters:
            (p_name, _), p_st = max(
                team_skaters, key=lambda item: (item[1]["calls"], item[1]["pim"])
            )
            num_str = format_player_numbers(player_numbers[(p_name, team)])
            prefix = f"{num_str} " if num_str else ""
            top_player_by_team[team] = (
                f"{prefix}{p_name} ({p_st['calls']} pen, {fmt_num(p_st['pim'])} PIM)"
            )
        else:
            top_player_by_team[team] = ""

    # Combined Team Totals rows sorted by Total Penalties descending
    team_total_rows = []
    for team, stats in sorted(
        team_totals.items(),
        key=lambda item: (item[1]["calls"], item[1]["pim"]),
        reverse=True,
    ):
        gp = stats["games"]
        calls = stats["calls"]
        pim = stats["pim"]
        inf_counts = team_infractions[team]
        top_inf = max(inf_counts.items(), key=lambda x: x[1])[0] if inf_counts else ""
        team_total_rows.append(
            [
                team,
                gp,
                calls,
                calls / gp if gp else 0.0,
                fmt_num(pim),
                pim / gp if gp else 0.0,
                stats["home_calls"],
                stats["away_calls"],
                top_inf,
                top_player_by_team.get(team, ""),
            ]
        )

    # Player Totals (1 row per player + team) and Player Penalties (1 row per player + team + infraction)
    sorted_players = sorted(
        player_totals.keys(),
        key=lambda k: (player_totals[k]["calls"], player_totals[k]["pim"], k[0]),
        reverse=True,
    )

    player_total_rows = []
    player_penalty_rows = []

    for p_key in sorted_players:
        player_name, team_name = p_key
        p_num_str = format_player_numbers(player_numbers[p_key])
        p_calls = player_totals[p_key]["calls"]
        p_pim = fmt_num(player_totals[p_key]["pim"])

        ranked_p_inf = sorted(
            player_infractions[p_key].items(),
            key=lambda item: (item[1]["calls"], item[1]["pim"]),
            reverse=True,
        )

        top_penalty = ranked_p_inf[0][0][0] if ranked_p_inf else ""
        breakdown_str = "; ".join(
            f"{inf} ({st['calls']}x, {fmt_num(st['pim'])}m)"
            for (inf, _), st in ranked_p_inf
        )

        player_total_rows.append(
            [
                p_num_str,
                player_name,
                team_name,
                p_calls,
                p_pim,
                top_penalty,
                breakdown_str,
            ]
        )

        for (infraction, rule_code), st in ranked_p_inf:
            player_penalty_rows.append(
                [
                    p_num_str,
                    player_name,
                    team_name,
                    infraction,
                    rule_code,
                    st["calls"],
                    fmt_num(st["pim"]),
                    p_calls,
                    p_pim,
                ]
            )

    # Assemble formatted Excel workbook
    wb = Workbook()
    wb.remove(wb.active)

    summary_ws = write_formatted_sheet(
        wb=wb,
        title="Referee Summary",
        table_name="RefereeSummaryTbl",
        headers=[
            "Referee",
            "Games",
            "Total Penalties",
            "Penalties / Game",
            "Total PIM",
            "Top Infraction",
            "Top Infraction Calls",
            "Top Infraction %",
        ],
        rows=summary_rows,
        col_formats={2: "#,##0", 3: "#,##0", 4: "0.00", 5: "#,##0", 7: "#,##0", 8: "0.0%"},
        col_alignments={
            1: "left",
            2: "right",
            3: "right",
            4: "right",
            5: "right",
            6: "left",
            7: "right",
            8: "right",
        },
    )
    add_penalties_per_game_chart(summary_ws, len(summary_rows), anchor="J2")

    write_formatted_sheet(
        wb=wb,
        title="Team Totals",
        table_name="TeamTotalsTbl",
        headers=[
            "Team",
            "Games",
            "Total Penalties",
            "Penalties / Game",
            "Total PIM",
            "PIM / Game",
            "Home Penalties",
            "Away Penalties",
            "Top Infraction",
            "Most Penalized Player",
        ],
        rows=team_total_rows,
        col_formats={
            2: "#,##0",
            3: "#,##0",
            4: "0.00",
            5: "#,##0",
            6: "0.00",
            7: "#,##0",
            8: "#,##0",
        },
        col_alignments={
            1: "left",
            2: "right",
            3: "right",
            4: "right",
            5: "right",
            6: "right",
            7: "right",
            8: "right",
            9: "left",
            10: "left",
        },
    )

    write_formatted_sheet(
        wb=wb,
        title="Player Totals",
        table_name="PlayerTotalsTbl",
        headers=[
            "No.",
            "Player",
            "Team",
            "Total Penalties",
            "Total PIM",
            "Top Penalty",
            "Penalties & Minutes",
        ],
        rows=player_total_rows,
        col_formats={4: "#,##0", 5: "#,##0"},
        col_alignments={
            1: "center",
            2: "left",
            3: "left",
            4: "right",
            5: "right",
            6: "left",
            7: "left",
        },
        max_col_width=65,
    )

    write_formatted_sheet(
        wb=wb,
        title="Player Penalties",
        table_name="PlayerPenaltiesTbl",
        headers=[
            "No.",
            "Player",
            "Team",
            "Penalty",
            "Rule Code",
            "Times Called",
            "Penalty Minutes",
            "Player Total Penalties",
            "Player Total PIM",
        ],
        rows=player_penalty_rows,
        col_formats={6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0"},
        col_alignments={
            1: "center",
            2: "left",
            3: "left",
            4: "left",
            5: "center",
            6: "right",
            7: "right",
            8: "right",
            9: "right",
        },
    )

    write_formatted_sheet(
        wb=wb,
        title="Infraction Breakdown",
        table_name="InfractionBreakdownTbl",
        headers=[
            "Referee",
            "Infraction",
            "Rule Code",
            "Calls",
            "% of Ref Calls",
            "Calls / Game",
            "Total PIM",
        ],
        rows=infraction_rows,
        col_formats={4: "#,##0", 5: "0.0%", 6: "0.00", 7: "#,##0"},
        col_alignments={
            1: "left",
            2: "left",
            3: "center",
            4: "right",
            5: "right",
            6: "right",
            7: "right",
        },
    )

    write_formatted_sheet(
        wb=wb,
        title="Team Splits",
        table_name="TeamSplitsTbl",
        headers=[
            "Referee",
            "Team",
            "Games With Team",
            "Penalties Called",
            "Penalties / Game",
            "Total PIM",
        ],
        rows=team_rows,
        col_formats={3: "#,##0", 4: "#,##0", 5: "0.00", 6: "#,##0"},
        col_alignments={
            1: "left",
            2: "left",
            3: "right",
            4: "right",
            5: "right",
            6: "right",
        },
    )

    home_away_ws = write_formatted_sheet(
        wb=wb,
        title="Home vs Away Splits",
        table_name="HomeAwaySplitsTbl",
        headers=[
            "Referee",
            "Games",
            "Home Penalties",
            "Away Penalties",
            "Net Penalty Diff (H - A)",
            "Net Diff / Game",
            "Home % of Calls",
            "Home PIM",
            "Away PIM",
            "Net PIM Diff (H - A)",
        ],
        rows=home_away_rows,
        col_formats={
            2: "#,##0",
            3: "#,##0",
            4: "#,##0",
            5: "+#,##0;-#,##0;0",
            6: "+0.00;-0.00;0.00",
            7: "0.0%",
            8: "#,##0",
            9: "#,##0",
            10: "+#,##0;-#,##0;0",
        },
        col_alignments={
            1: "left",
            2: "right",
            3: "right",
            4: "right",
            5: "right",
            6: "right",
            7: "right",
            8: "right",
            9: "right",
            10: "right",
        },
    )

    # Apply symmetrical diverging color scales to the differential and Home % columns
    add_diverging_color_scale(
        home_away_ws,
        "E",
        len(home_away_rows),
        [r[4] for r in home_away_rows],
        midpoint=0.0,
        min_span=1.0,
    )
    add_diverging_color_scale(
        home_away_ws,
        "F",
        len(home_away_rows),
        [r[5] for r in home_away_rows],
        midpoint=0.0,
        min_span=0.5,
    )
    add_diverging_color_scale(
        home_away_ws,
        "G",
        len(home_away_rows),
        [r[6] for r in home_away_rows],
        midpoint=0.5,
        min_span=0.05,
    )
    add_diverging_color_scale(
        home_away_ws,
        "J",
        len(home_away_rows),
        [r[9] for r in home_away_rows],
        midpoint=0.0,
        min_span=2.0,
    )

    write_formatted_sheet(
        wb=wb,
        title="Penalty Log",
        table_name="PenaltyLogTbl",
        headers=[
            "Game ID",
            "Date",
            "Referees",
            "Period",
            "Team",
            "Side",
            "No.",
            "Player",
            "Minutes",
            "Infraction",
            "Rule Code",
            "Time",
        ],
        rows=penalty_log,
        col_formats={1: "0", 9: "#,##0"},
        col_alignments={
            1: "center",
            2: "left",
            3: "left",
            4: "center",
            5: "left",
            6: "center",
            7: "center",
            8: "left",
            9: "right",
            10: "left",
            11: "center",
            12: "center",
        },
    )

    wb.save(OUTPUT_XLSX)
    print(f"\nSaved formatted Excel workbook with 8 worksheets: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()