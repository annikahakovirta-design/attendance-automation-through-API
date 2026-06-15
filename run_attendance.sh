#!/bin/bash
# MSX Junior Attendance — weekly auto-run script
# Runs every Monday at 8am via launchd

PROJECT="/Users/annikahakovirta/Documents/Claude/Projects/MSX Summer 26 Streamlined"
LOG="$PROJECT/attendance_log.txt"

GDRIVE="$HOME/Library/CloudStorage/GoogleDrive-ahakovirta1@my.hpu.edu/Oma Drive"

echo "--- $(date) ---" >> "$LOG"

cd "$PROJECT" || { echo "ERROR: Could not cd to project dir" >> "$LOG"; exit 1; }

# Run the attendance script
for PY in /usr/bin/python3 /usr/local/bin/python3 /opt/homebrew/bin/python3; do
    if [ -x "$PY" ]; then
        echo "Using Python: $PY" >> "$LOG"
        "$PY" junior_attendance.py >> "$LOG" 2>&1
        EXIT_CODE=$?
        echo "Exit code: $EXIT_CODE" >> "$LOG"
        if [ $EXIT_CODE -ne 0 ]; then
            echo "ERROR: Script failed" >> "$LOG"
            exit 1
        fi
        break
    fi
done

# Copy xlsx to Google Drive
XLSX="$PROJECT/MSX_Junior_Attendance.xlsx"
if [ -f "$XLSX" ]; then
    if [ -d "$GDRIVE" ]; then
        cp "$XLSX" "$GDRIVE/MSX_Junior_Attendance.xlsx" && \
            echo "✓ Copied to Google Drive" >> "$LOG" || \
            echo "ERROR: Google Drive copy failed" >> "$LOG"
    else
        echo "WARNING: Google Drive folder not found, file saved locally only" >> "$LOG"
    fi
fi
