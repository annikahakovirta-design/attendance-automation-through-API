"""
MSX Junior Attendance Sheet Generator
Pulls camp registrations from ClubSpot and builds an Excel attendance workbook.

SETUP:
  1. Copy config.example.py → config.py and fill in your API_KEY and CLUB_ID.
  2. Run: python3 junior_attendance.py
  3. Saves: MSX_Junior_Attendance.xlsx (or directly to Google Drive if configured)

Camp: Junior '26 Tennis Program - Main Season
Classes (as named in ClubSpot):
  U10  | JR. Team 10&U - Weekly Sign-Up (Mon-Fri 1-2pm)
  U10  | JR. Pre-team Age 6-10 - Weekly Sign-Up (Mon-Fri 1-2pm)
  U12  | JR. Team 12&U - Weekly Sign-Up (Mon-Fri 3-4pm)
  U12  | JR. Pre-team Age 8-11 (Mon-Fri 4-5pm)          ← season-style (no "Weekly" in name)
  U17  | JR. Team 17&U - Weekly Sign-Up (Mon-Fri 2-3pm)
  ALL  | Junior Team Season Package                       ← appears on all 3 category sheets
"""

import re
import requests
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from config import API_KEY, CLUB_ID

WEEK1_START = date(2026, 6, 22)   # Monday of Week 1
NUM_WEEKS   = 6
CATEGORIES  = ["U10", "U12", "U17"]

# Camp name filter — only process registrations from this camp
CAMP_NAME = "Junior '26 Tennis Program  - Main Season"
CAMP_ID   = "aki4rFDIJE"   # from URL: /dashboard/camp/aki4rFDIJE/

# Exact class-name → category mapping (case-insensitive substring match)
CLASS_TO_CATEGORY = {
    "10&u":              "U10",
    "10 and under":      "U10",
    "pre-team age 6-10": "U10",
    "12&u":              "U12",
    "12 and under":      "U12",
    "pre-team age 8-11": "U12",
    "17&u":              "U17",
    "17 and under":      "U17",
}

# Classes that are season-style (attend every week).
# Any class whose name does NOT contain "weekly sign-up" and is not the
# catch-all season package is treated as season for its category.
SEASON_PACKAGE_NAME = "junior team season package"   # catch-all, all categories
WEEKLY_MARKER       = "weekly sign-up"               # present in weekly class names

# Week number extracted from session name, e.g. "Week 1", "Wk2", "Week 3 Package"
WEEKLY_PATTERN = re.compile(r"week\s*(\d)", re.IGNORECASE)

# Practice times per category (shown in sheet subtitle)
CATEGORY_TIMES = {
    "U10": "1:00 – 2:00 PM",
    "U12": "3:00 – 4:00 PM  |  Pre-team 4:00 – 5:00 PM",
    "U17": "2:00 – 3:00 PM",
}

# ── DATE HELPERS ──────────────────────────────────────────────────────────────

def week_dates(week_num):
    """Return list of 5 dates (Mon–Fri) for the given 1-indexed week."""
    monday = WEEK1_START + timedelta(weeks=week_num - 1)
    return [monday + timedelta(days=i) for i in range(5)]

def all_date_range():
    start = WEEK1_START
    end   = WEEK1_START + timedelta(weeks=NUM_WEEKS) - timedelta(days=1)
    # Add buffer
    start_ts = int(date(start.year, start.month, start.day).strftime("%s") if hasattr(date, 'strftime') else __import__('time').mktime(start.timetuple()))
    end_ts   = int(__import__('time').mktime(end.timetuple())) + 86400
    return start_ts, end_ts

# ── CLUBSPOT API ──────────────────────────────────────────────────────────────

def fetch_registrations():
    """Pull all camp registrations — wide date window to catch early signups."""
    import time
    # Wide window: Jan 1 2026 → Dec 31 2026 so we catch registrations
    # regardless of when they were created vs when sessions run.
    start_ts = int(time.mktime(date(2026, 1, 1).timetuple()))
    end_ts   = int(time.mktime(date(2026, 12, 31).timetuple()))

    headers = {"api-key": API_KEY}
    params  = {
        "club_id":    CLUB_ID,
        "start_date": start_ts,
        "end_date":   end_ts,
        "skip":       0,
    }

    all_regs = []
    while True:
        resp = requests.get(
            "https://api.theclubspot.com/api/v1/camp-registrations",
            headers=headers,
            params=params,
        )
        resp.raise_for_status()
        data = resp.json()["data"]
        all_regs.extend(data.get("camp_registrations", []))
        if not data.get("has_more"):
            break
        params["skip"] += 100

    print(f"  Fetched {len(all_regs)} registration(s) from ClubSpot.")
    return all_regs

# ── CLASSIFICATION ─────────────────────────────────────────────────────────────

def detect_category(reg):
    """
    Return 'U10', 'U12', 'U17', or 'ALL' (catch-all season package).
    Checks class name first, then session names as fallback.
    Returns None if unrecognised.
    """
    classes  = " ".join(c.get("name", "") for c in reg.get("classes", [])).lower()
    sessions = " ".join(s.get("name", "") for s in reg.get("sessions", [])).lower()
    combined = classes + " " + sessions

    if SEASON_PACKAGE_NAME in classes:
        # Try to find age category from session names before defaulting to ALL
        for keyword, cat in CLASS_TO_CATEGORY.items():
            if keyword in sessions:
                return cat
        return "ALL"  # only if sessions give no age clue

    for keyword, cat in CLASS_TO_CATEGORY.items():
        if keyword in combined:
            return cat

    return None

def is_season(reg):
    """True if this registration is a season (all-weeks) package."""
    classes = " ".join(c.get("name", "") for c in reg.get("classes", [])).lower()
    return WEEKLY_MARKER not in classes

def weeks_for_reg(reg):
    """
    For weekly registrations, return list of week numbers the player signed up for.
    Session names look like: 'Junior Pre-team Age 6-10 - Week 2 (Jun 29 - Jul 3)'
    For season registrations, returns all weeks [1..NUM_WEEKS].
    """
    if is_season(reg):
        return list(range(1, NUM_WEEKS + 1))

    weeks = []
    for session in reg.get("sessions", []):
        m = WEEKLY_PATTERN.search(session.get("name", ""))
        if m:
            w = int(m.group(1))
            if 1 <= w <= NUM_WEEKS and w not in weeks:
                weeks.append(w)
    return weeks

def player_name(reg):
    parts = reg.get("participants", [])
    if parts:
        p = parts[0]
        return f"{p.get('first_name', '')} {p.get('last_name', '')}".strip()
    m = reg.get("member", {})
    return f"{m.get('first_name', '')} {m.get('last_name', '')}".strip() or "Unknown"

# ── EXCEL BUILDER ──────────────────────────────────────────────────────────────

# Colours
HEADER_BG   = "1F4E79"   # dark blue
HEADER_FG   = "FFFFFF"
SEASON_BG   = "D6E4F0"   # light blue  – season package rows
WEEKLY_BG   = "FFFFFF"   # white       – weekly package rows
ALT_BG      = "EBF5FB"   # alternate row tint for weekly players
SUBHEAD_BG  = "2E86C1"   # section sub-header

DAY_NAMES   = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]

thin = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def cell_style(ws, row, col, value="", bold=False, bg=None, fg="000000",
               align="left", wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=bold, color=fg, name="Arial", size=10)
    if bg:
        c.fill = PatternFill("solid", start_color=bg)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    c.border = BORDER
    return c

def build_sheet(ws, category, week_num, season_players, weekly_players):
    dates   = week_dates(week_num)
    ws.freeze_panes = "A3"

    # ── Title row ──
    ws.merge_cells(f"A1:H1")
    time_str = CATEGORY_TIMES.get(category, "")
    t = ws.cell(row=1, column=1,
                value=f"MSX Junior Tennis  |  {category}  ({time_str})  |  Week {week_num}  "
                      f"({dates[0].strftime('%b %d')} – {dates[4].strftime('%b %d, %Y')})")
    t.font      = Font(bold=True, color=HEADER_FG, name="Arial", size=12)
    t.fill      = PatternFill("solid", start_color=HEADER_BG)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    # ── Column headers ──
    headers = ["#", "Player Name"] + [
        f"{DAY_NAMES[i]}\n{dates[i].strftime('%b %d')}" for i in range(5)
    ] + ["Notes"]
    col_widths = [4, 26, 12, 12, 12, 12, 12, 22]

    for col, (h, w) in enumerate(zip(headers, col_widths), start=1):
        c = cell_style(ws, 2, col, h, bold=True, bg=SUBHEAD_BG, fg=HEADER_FG,
                       align="center", wrap=True)
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[2].height = 30

    row = 3

    # ── Season package section ──
    if season_players:
        # Section label
        ws.merge_cells(f"A{row}:H{row}")
        c = ws.cell(row=row, column=1, value="SEASON PACKAGE")
        c.font = Font(bold=True, color="FFFFFF", name="Arial", size=9)
        c.fill = PatternFill("solid", start_color="1A5276")
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c.border = BORDER
        ws.row_dimensions[row].height = 16
        row += 1

        for i, name in enumerate(sorted(season_players), start=1):
            bg = SEASON_BG if i % 2 == 1 else "C2D9ED"
            cell_style(ws, row, 1, i, align="center", bg=bg)
            cell_style(ws, row, 2, name, bg=bg)
            for col in range(3, 8):
                cell_style(ws, row, col, "☐", align="center", bg=bg)
            cell_style(ws, row, 8, bg=bg)
            ws.row_dimensions[row].height = 18
            row += 1

    # ── Weekly package section ──
    if weekly_players:
        ws.merge_cells(f"A{row}:H{row}")
        c = ws.cell(row=row, column=1, value=f"WEEK {week_num} PACKAGE")
        c.font = Font(bold=True, color="FFFFFF", name="Arial", size=9)
        c.fill = PatternFill("solid", start_color="1E8BC3")
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c.border = BORDER
        ws.row_dimensions[row].height = 16
        row += 1

        for i, name in enumerate(weekly_players, start=1):
            bg = WEEKLY_BG if i % 2 == 1 else ALT_BG
            cell_style(ws, row, 1, i, align="center", bg=bg)
            cell_style(ws, row, 2, name, bg=bg)
            for col in range(3, 8):
                cell_style(ws, row, col, "☐", align="center", bg=bg)
            cell_style(ws, row, 8, bg=bg)
            ws.row_dimensions[row].height = 18
            row += 1

    if not season_players and not weekly_players:
        ws.merge_cells(f"A{row}:H{row}")
        ws.cell(row=row, column=1, value="No registrations found for this week.")
        ws.cell(row=row, column=1).font = Font(italic=True, color="888888", name="Arial")

# ── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    print("Fetching registrations from ClubSpot...")
    try:
        registrations = fetch_registrations()
    except requests.HTTPError as e:
        print(f"  API error: {e}\n  Check your API_KEY and CLUB_ID.")
        return

    # weekly[cat][week] = set of player names for that category+week
    by_week = {cat: {w: [] for w in range(1, NUM_WEEKS+1)} for cat in CATEGORIES}

    skipped = 0
    for reg in registrations:
        # Filter to Main Season tennis camp only
        camp = reg.get("camp", {})
        camp_id_reg  = camp.get("camp_id", "")
        camp_name_reg = camp.get("camp_name", "").lower()
        is_main_season = (
            camp_id_reg == CAMP_ID or
            ("tennis program" in camp_name_reg and "main season" in camp_name_reg)
        )
        if not is_main_season:
            continue

        cat = detect_category(reg)
        if not cat:
            skipped += 1
            print(f"  ⚠ Unknown category: {player_name(reg)} | "
                  f"{', '.join(c.get('name','') for c in reg.get('classes',[]))}")
            continue

        name  = player_name(reg)
        weeks = weeks_for_reg(reg)
        target_cats = CATEGORIES if cat == "ALL" else [cat]

        if not weeks:
            skipped += 1
            print(f"  ⚠ No weeks found: {name} | "
                  f"sessions: {[s.get('name','') for s in reg.get('sessions',[])]}")
            continue

        for c in target_cats:
            for w in weeks:
                if name not in by_week[c][w]:
                    by_week[c][w].append(name)

    if skipped:
        print(f"\n  {skipped} registration(s) skipped — see warnings above.")

    # Build workbook
    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    # Determine who attends ALL 6 weeks per category (treat as "season" for display)
    all_weeks_set = set(range(1, NUM_WEEKS + 1))
    season_players = {}
    for cat in CATEGORIES:
        full = [n for n in set(p for wk in by_week[cat].values() for p in wk)
                if all(n in by_week[cat][w] for w in range(1, NUM_WEEKS+1))]
        season_players[cat] = sorted(full)

    for cat in CATEGORIES:
        for week in range(1, NUM_WEEKS + 1):
            ws = wb.create_sheet(title=f"{cat} - Wk{week}")
            # Weekly players = those in this week but not full-season
            week_only = sorted(
                n for n in by_week[cat][week]
                if n not in season_players[cat]
            )
            build_sheet(
                ws,
                category=cat,
                week_num=week,
                season_players=season_players[cat],
                weekly_players=week_only,
            )

    out_path = "MSX_Junior_Attendance.xlsx"
    print(f"\n→ Saving to: {out_path}")

    wb.save(out_path)
    print(f"✓ Saved: {out_path}")
    print(f"  Sheets: {', '.join(wb.sheetnames)}")

if __name__ == "__main__":
    main()
