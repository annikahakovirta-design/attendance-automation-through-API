# MSX Junior Tennis — Automated Attendance Tracker

An end-to-end automation built for the Middlesex Club racquet division that pulls junior tennis program registrations from the ClubSpot CRM API and generates a weekly attendance workbook — then delivers it straight to Google Drive every Monday morning.

## What it does

- Fetches all registrations for the Junior Tennis Program from the ClubSpot REST API
- Categorizes players by age group (U10, U12, U17) and package type (season vs. weekly)
- Generates a formatted Excel workbook with 18 sheets (3 age groups × 6 weeks), each with a daily attendance grid
- Saves the file directly to Google Drive via macOS Google Drive for Desktop
- Runs automatically every Monday at 8am via a macOS `launchd` scheduled job

## Tech stack

- **Python 3** — data fetching and Excel generation
- **ClubSpot REST API** — registration data source
- **openpyxl** — Excel workbook creation with formatting, colors, and borders
- **macOS launchd** — native scheduling (no cron, no third-party tools)
- **Google Drive for Desktop** — automatic cloud sync

## Project structure

```
junior_attendance.py          # Main script — fetches data and builds the workbook
config.py                     # Your credentials (gitignored — see config.example.py)
config.example.py             # Template showing required credentials
run_attendance.sh             # Shell wrapper used by launchd
com.msx.junior-attendance.plist  # launchd job definition (runs every Monday 8am)
```

## Setup

### 1. Clone and configure

```bash
git clone https://github.com/YOUR_USERNAME/msx-junior-attendance.git
cd msx-junior-attendance
cp config.example.py config.py
# Edit config.py and add your ClubSpot API key and Club ID
```

### 2. Install dependencies

```bash
pip3 install requests openpyxl
```

### 3. Run manually

```bash
python3 junior_attendance.py
```

### 4. Set up weekly automation (macOS)

```bash
# Install the launchd job
cp com.msx.junior-attendance.plist ~/Library/LaunchAgents/
launchctl load ~/Library/LaunchAgents/com.msx.junior-attendance.plist
```

The script will run every Monday at 8am and save the updated workbook to your Google Drive.

> **Note:** Google Drive for Desktop must be installed and signed in for automatic cloud delivery. The script saves to `~/Library/CloudStorage/GoogleDrive-{email}/Oma Drive/` on macOS (Finnish locale) or `My Drive/` in English.

## Output

An Excel workbook (`MSX_Junior_Attendance.xlsx`) with one sheet per age group per week:

| Sheet | Contents |
|-------|----------|
| U10 - Wk1 | U10 players for Week 1, Mon–Fri attendance grid |
| U10 - Wk2 | U10 players for Week 2 |
| ... | ... |
| U17 - Wk6 | U17 players for Week 6 |

Each sheet separates season-package players from weekly sign-ups and includes a Notes column.

## Background

Built to replace a manual spreadsheet process for a club managing 500+ junior tennis registrations across a 6-week summer program. The previous workflow required staff to manually cross-reference ClubSpot exports each week — this automation eliminates that entirely.
