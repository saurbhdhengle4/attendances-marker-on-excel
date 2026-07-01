#!/bin/bash
# ─────────────────────────────────────────────────────────────────────
#  TBS Attendance Manager — Double-click to launch
# ─────────────────────────────────────────────────────────────────────

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"

echo "========================================"
echo "  TBS Attendance Manager"
echo "  Starting server..."
echo "========================================"

# Kill any previous instance
pkill -f "attendance_web.py" 2>/dev/null
sleep 0.5

# Open browser after 1.5 seconds
(sleep 1.5 && open "http://localhost:5050") &

# Run from project folder so all files resolve correctly
cd "$SCRIPT_DIR"
python3 "$SCRIPT_DIR/attendance_web.py"
