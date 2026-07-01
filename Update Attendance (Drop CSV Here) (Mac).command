#!/bin/bash
# ─────────────────────────────────────────────────────────────────────
#  TBS Attendance Updater
#  Drag-and-drop a Zoom CSV onto this file, or double-click to type path
# ─────────────────────────────────────────────────────────────────────

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"

echo "========================================"
echo "  TBS Attendance Updater"
echo "========================================"

if [ "$#" -ge 1 ]; then
    CSV_FILE="$1"
else
    echo ""
    echo "Drag a Zoom CSV file onto this script, OR"
    read -p "Enter the full path to your CSV file: " CSV_FILE
    CSV_FILE="${CSV_FILE%\"}"
    CSV_FILE="${CSV_FILE#\"}"
fi

echo ""
echo "Processing: $CSV_FILE"
echo ""

cd "$SCRIPT_DIR"
python3 "$SCRIPT_DIR/update_attendance.py" "$CSV_FILE"

echo ""
echo "Press ENTER to close..."
read
