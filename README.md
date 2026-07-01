# TBS Attendance Manager

Zoom-based attendance tracking system for **Mobile App Development** class.  
Upload a Zoom CSV → Excel updates automatically → View everything in the browser.

---

## Quick Start

1. Open the folder **`TBS Attendance Manager`** on your Desktop
2. Double-click **`Start App (Mac).command`** (macOS) or **`Start App (Windows).bat`** (Windows)
3. Browser opens at **http://localhost:5050**

> To stop the server, close the Terminal window that opened.

---

## Project Files

| File | Purpose |
|------|---------|
| `attendance_web.py` | Main Flask web app — run this |
| `attendance_builder.py` | One-time script to rebuild Excel from scratch |
| `update_attendance.py` | CLI tool to update Excel from a CSV (drag-and-drop) |
| `Attendance_Report.xlsx` | Main attendance register (P / A for every student) |
| `Cheating_Alert.xlsx` | Short-duration flags + session minutes per student |
| `names_extra.json` | Saved Zoom name → enrollment mappings (auto-managed) |
| `students_extra.json` | Extra students added via the web app (auto-managed) |
| `unmatched_candidates.json` | Pending unmatched Zoom names for review (auto-managed) |
| `Start App (Mac).command` | Double-click launcher (macOS) |
| `Start App (Windows).bat` | Double-click launcher (Windows) |
| `Update Attendance (Drop CSV Here) (Mac).command` | Drag-and-drop CSV updater (macOS) |
| `Update Attendance (Drop CSV Here) (Windows).bat` | Drag-and-drop CSV updater (Windows) |

---

## How to Add a New Session

### Option A — Web App (recommended)
1. Export CSV from Zoom: **Reports → Usage → Participants → Export**
2. Open the web app (`Start App (Mac).command` on macOS, `Start App (Windows).bat` on Windows)
3. Drag the CSV onto the upload box → click **Process & Update Excel**
4. Both Excel files update instantly

### Option B — Drag and Drop
1. Drag the Zoom CSV file onto **`Update Attendance (Drop CSV Here) (Mac).command`** (macOS) or **`Update Attendance (Drop CSV Here) (Windows).bat`** (Windows)
2. Done — Excel files update in the terminal window

---

## Attendance Rules

| Condition | Mark |
|-----------|------|
| Student joined Zoom for **≥ 1 minute** | **P** (Present) |
| Student **never joined** | **A** (Absent) |
| Saturday / Sunday / Holiday (added manually) | **H** (Holiday — not counted) |

**Cheating Alert** — any student who joined for **≤ 20 minutes** is flagged as suspicious (marked P but still flagged).

---

## Web App Tabs

### 📊 Attendance Register
- Full P / A table for all 139 students across all sessions
- **Click any P or A cell** to toggle it — saves to Excel immediately
- Search by name or enrollment number
- Sticky name/enrollment columns when scrolling right

### 🚨 Cheating Alert
- Lists students who joined Zoom for ≤ 20 minutes in any session
- Shows session date, minutes attended, and flag reason

### ⏱ Session Minutes
- Shows exact minutes each student was present per session
- Green ≥ 80 min · Yellow 20–79 min · Red 1–19 min · Grey = absent

### 📋 Report
- Summary cards: Total Students, Sessions, Avg Attendance %, Holidays, At-Risk, Perfect
- Session history table with attendance % and progress bars
- **At-Risk list** — students below 75%
- **Perfect Attendance list** — students at 100%
- Holidays listed with dates

---

## Adding Holidays

1. In the sidebar → **Mark Holiday** card
2. Pick the date (Saturday, Sunday, or any holiday)
3. Click **Add as Holiday**
4. All students get **H** for that date (doesn't affect totals)

---

## New / Unrecognised Students

**After upload — automatic popup:**  
If a Zoom participant (≥ 30 min) isn't matched to any student, a popup appears.

- 💡 A **suggested match** is shown if the system detects a possible spelling mistake
- Click **Use this ↗** to auto-fill the fields
- Enter **Full Name** and **Enrollment Number** → click **Add to Excel**
- If the enrollment already exists, only the Zoom name mapping is saved (no duplicate row)

**Anytime — sidebar card:**  
The **Unmatched Zoom Names** card shows all pending unmatched names from past sessions grouped by date. Click **Review & Add Students** to process them at any time.

---

## Re-uploading a CSV

If you upload a CSV for a date that **already exists** in the sheet, it **overwrites** that column with the updated data. No error, no duplicate — just an update.

---

## Student Count

**139 students** in the main list + any extra students added via the web app.

Enrollment numbers follow the pattern `24610930XXX` / `25610930XXX` / `26610930XXX`.

---

## Troubleshooting

| Problem | Fix |
|---------|-----|
| Port 5050 already in use | Open Terminal → `pkill -f attendance_web.py` → restart |
| Excel not found error | Make sure `Attendance_Report.xlsx` is inside this project folder |
| Zoom name not matching | Use the **Unmatched Names** card to add the mapping manually |
| openpyxl not installed | Run: `pip3 install openpyxl --break-system-packages` |
| `.command` file won't open | Right-click → Open → confirm in dialog |

---

## Tech Stack

- **Python 3** + **Flask** (web server)
- **openpyxl** (Excel read/write)
- **difflib** (fuzzy name matching)
- Single-file app with embedded HTML/CSS/JS — no build step needed

---

*TBS Attendance Manager — Mobile App Development, 2025–26*
# attendances-marker-on-excel
