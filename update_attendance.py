"""
Update Attendance Excel with a new Zoom CSV export.

Usage:
    python3 update_attendance.py <path_to_new_zoom_csv.csv>

The script will:
1. Parse the Zoom CSV to get participant durations
2. Open the existing Attendance_Report.xlsx on the Desktop
3. Add a new date column with P/A for each student
4. Re-save the file (keeps all previous data intact)

Also regenerates Cheating_Alert.xlsx to include the new session.
"""

import sys
import os
import csv
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

# ─── CONFIG ────────────────────────────────────────────────────────────────
BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
REPORT_PATH = os.path.join(BASE_DIR, "Attendance_Report.xlsx")
CHEAT_PATH  = os.path.join(BASE_DIR, "Cheating_Alert.xlsx")
PRESENT_THRESHOLD_PCT = 0.40   # 40% of meeting duration = Present
CHEAT_THRESHOLD = 20           # ≤ 20 minutes = suspicious

# ─── STUDENT MASTER LIST ───────────────────────────────────────────────────
STUDENTS = [
    (1,  "Sahil Naresh Khoche",              "23610930202"),
    (2,  "Vaibhav Sainath Waghadkar",         "23610930307"),
    (3,  "Aryan Dipak Thorat",               "24610930122"),
    (4,  "Akshada Navnath Adhav",            "24610930112"),
    (5,  "Rutusha Prashant Aher",            "24610930114"),
    (6,  "Ahire Daulatrao Pandharinath",     "24610930116"),
    (7,  "Tanmay Ajit Ambade",              "24610930118"),
    (8,  "Anarthe Sujal Sachin",            "24610930119"),
    (9,  "Argade Dipika Changdeo",           "24610930120"),
    (10, "Arya Ravindra Pawar",              "24610930121"),
    (11, "Atharva Rajesh Ashtekar",          "24610930123"),
    (12, "Sakshi Bapusaheb Avhad",           "24610930125"),
    (13, "Shruti Sachin Avhale",             "24610930126"),
    (14, "Tanika Sunil Badhe",               "24610930127"),
    (15, "Chaitali Uttam Bankar",            "24610930129"),
    (16, "Barguje Sajeri Krushna",           "24610930130"),
    (17, "Atharva sunil barhate",            "24610930131"),
    (18, "BARHATE DIVESH SANDIP",            "24610930132"),
    (19, "Bhagwat Siddhi Babasaheb",         "24610930133"),
    (20, "Bhosale Aditi Somnath",            "24610930138"),
    (21, "Shreya Sandeep Bidave",            "24610930139"),
    (22, "Aditya chavan",                    "24610930141"),
    (23, "Virajit Pradip Chavan",            "24610930143"),
    (24, "Roshan Ravindra Chine",            "24610930144"),
    (25, "Vaibhavi vilas chine",             "24610930146"),
    (26, "Mrunal Dambir",                    "24610930147"),
    (27, "Dawkhar Sakshi Mahesh",            "24610930153"),
    (28, "Sayali Sunil Deokar",              "24610930155"),
    (29, "Dhivar Harshada Hemant",           "24610930158"),
    (30, "Rutuja jagannath Dhule",           "24610930160"),
    (31, "Dongre Kaveri Ravindra",           "24610930164"),
    (32, "Vedika Babasaheb Gade",            "24610930165"),
    (33, "Gayatri Somnath Gawali",           "24610930169"),
    (34, "Samiksha Gawali",                  "24610930170"),
    (35, "Kanak Gorakh Gorde",               "24610930175"),
    (36, "Sanika Atul gorde",               "24610930176"),
    (37, "Jadhav Vaishnavi Sachin",          "24610930188"),
    (38, "Jagtap Komal Dattatray",           "24610930189"),
    (39, "Jawale Dnyaneshwari Babasaheb",    "24610930190"),
    (40, "Kakade Tanishka Dharmendra",       "24610930193"),
    (41, "Akshada Narayan Kulkarni",         "24610930208"),
    (42, "Jui Atul Kulkarni",               "24610930210"),
    (43, "Kurhe Tanvi Jitendra",            "24610930213"),
    (44, "Siddhi Vinodkumar Lad",           "24610930214"),
    (45, "Sanskar Pramod Lasankar",          "24610930215"),
    (46, "Lodhe Prasad Changdev",            "24610930216"),
    (47, "Lokhande Onkar Santosh",           "24610930218"),
    (48, "Vaibhavi Sandip Lokhande",         "24610930219"),
    (49, "Mahale snehal prasad",             "24610930221"),
    (50, "Sushant Sanjay Mali",             "24610930222"),
    (51, "Mate Ishwari Nandkishor",          "24610930224"),
    (52, "Ankit Balasaheb Matsagar",         "24610930225"),
    (53, "Chaitanya Pravin matsagar",        "24610930226"),
    (54, "Mhais Varsha Sunil",              "24610930228"),
    (55, "More Mansi Babasaheb",             "24610930235"),
    (56, "Gauri Adinath Musmade",            "24610930236"),
    (57, "Nagpure Kirti Jaywant",            "24610930238"),
    (58, "Sushant Rajesh Nalawade",          "24610930239"),
    (59, "Nikam Onkar Sandip",              "24610930243"),
    (60, "Paithankar Shravani Jagdish",      "24610930246"),
    (61, "Anushka Rajiv Patil",             "24610930247"),
    (62, "Aarti Pruthviraj Patole",         "24610930248"),
    (63, "Shruti Sangram Patole",           "24610930249"),
    (64, "Pawar Vaishnavi Sandip",          "24610930255"),
    (65, "Sakshi mahesh pekhale",           "24610930256"),
    (66, "Satpute Samruddhi Mininath",       "24610930267"),
    (67, "Yashika Pravin sharma",           "24610930272"),
    (68, "Pratiksha Rajendra Sudake",        "24610930285"),
    (69, "Komal Sanjay Sumb",              "24610930286"),
    (70, "Bhakti Sharad Suruse",            "24610930287"),
    (71, "Suryavanshi Dipali Digambar",     "24610930288"),
    (72, "Dhanashree Somnath Tambe",        "24610930289"),
    (73, "Gaurav Tele",                     "24610930291"),
    (74, "Ishwari Bhausaheb Thorat",        "24610930295"),
    (75, "Bhakare Vedant Parasram",         "24610930304"),
    (76, "Wagh Ankita",                     "24610930305"),
    (77, "Wagh Dharam Ambadas",             "24610930306"),
    (78, "Trupti Ganesh Waghmode",          "24610930308"),
    (79, "Kajal Kakasaheb Tupke",           "24910630299"),
    (80, "Vaishnavi Babasabeb Dube",        "25610930111"),
    (81, "Kokate Snehal Rajendra",          "25610930117"),
    (82, "Darshan Prakash Mhaise",          "25610930119"),
    (83, "Aman Mitthumiya patel",           "25610930120"),
    (84, "Lahoti Gauri Ganesh",             "25610930123"),
    (85, "Shravani harish lalsare",         "25610930124"),
    (86, "Pallavi jagannath pawar",         "25610930126"),
    (87, "Om Subhash Rajput",              "25610930127"),
    (88, "Chandani Premshankar Vishwakarma","25610930130"),
    (89, "Mohite Aryan Dadasaheb",         "26610930233"),
    (90, "Ketan ashok sawant",             "25610930122"),
    (91, "More Arjun Shankar",             "24610930234"),
    (92, "Khule Sanchita Sandip",          "24610930204"),
    (93, "Jadhav jaydeep",                 "24610930183"),
    (94, "Kalyani Rajendra Pawar",         "24610930250"),
    (95, "Shelke Ritesh Ramesh",           "24610930275"),
    (96, "Atharv Balasaheb Rokade",        "24610930313"),
    (97, "Darade Anaya Mohan",             "24610930150"),
    (98, "Mahajan Sakshi Madhav",          "24610930753"),
    (99, "Kashid priyanka Raosaheb",       "24610930197"),
    (100,"Bamhnavat Komal Ramesh",         "24610930128"),
    (101,"Aditya Rajendra Meherkhamb",     "25610930118"),
    (102,"Bhakti Ajay Khanapure",          "25610930116"),
    (103,"Kaveri Raut",                    "24610930262"),
    (104,"Lasankar Sejal Santosh",         "24610930268"),
    (105,"Omkar Mahesh Shelke",            "24610930274"),
    (106,"Aryan Surajsingh Rajput",        "24610930259"),
    (107,"MIRIKAR AMRUTA MAHENDRA",        "24610930230"),
    (108,"Misal Ajinkya Babasaheb",        "24610930314"),
    (109,"Vaishnavi kakasaheb Gobre",      "24610930174"),
    (110,"Shreyash Vikas Bhand",           "24610930135"),
    (111,"Vedant Anil Thorat",             "24610930303"),
    (112,"Mohit Manoj Jagtap",             "24610930232"),
    (113,"Matsagar Krushna Nitin",         "24610830227"),
    (114,"VAIDYA VEDARTH SANTOSH",         "24610930301"),
    (115,"Shinde Shruti Ganesh",           "24610930280"),
    (116,"Nabade Yash Rajendra",           "24610930237"),
    (117,"Gauri Bajirao Wakchaure",        "24610930309"),
    (118,"Vedika Kishor Raut",             "24610930447"),
    (119,"Chine Sakshi Vasant",            "24610930145"),
    (120,"Divate Saisha Sandip",           "24610930163"),
    (121,"Arati Sudam Gudaghe",            "24610930178"),
    (122,"Rohini Nanasaheb Pawar",         "24610930251"),
    (123,"Alawane Anjali Suresh",          "24610930117"),
    (124,"Gauri madhav Thube",             "24610930297"),
    (125,"Kaitake Siddhi Ramchandra",      "25610930115"),
    (126,"Shaikh Swaleha Mazhar",          "24610930271"),
    (127,"KSHIRSAGAR VAISHNAVI ANIL",      "25610930121"),
    (128,"Nighote Mayuri Arun",            "24610930242"),
    (129,"Om Sandip Wagh",                 "24610930307"),
    (130,"Piyush Sagar Borse",             "24610930140"),
    (131,"Shreya Mohan Valekar",           "24610930302"),
    (132,"Pratik Rajendra Aher",           "24610930113"),
    (133,"Dhongade Shweta Shashikant",     "24610930159"),
    (134,"Jadhav Snehal Anil",             "24610930185"),
    (135,"Danish Jabbar Shaikh",           "25610930128"),
    (136,"Pawar shruti kishor",            "24610930254"),
    (137,"Shelar Sakshi Shivling",         "25610930129"),
    (138,"Gaurav Omprakash mohare",        "24610930231"),
    (139,"Sahil Sunil Kolpe",              "24610930206"),
]

ENROLL_SET = {s[2] for s in STUDENTS}
SR_FROM_ENROLL = {s[2]: s[0] for s in STUDENTS}
NAME_FROM_ENROLL = {s[2]: s[1] for s in STUDENTS}

# ─── NAME MAP (zoom display name → enrollment) ─────────────────────────────
NAME_MAP = {
    "mrunal dambir": "24610930147",
    "vedant bhakare": "24610930304",
    "bhakare vedant parasram": "24610930304",
    "daulat ahire (lenovo)": "24610930116",
    "daulat ahire": "24610930116",
    "lenovo": "24610930116",
    "vaibhavi lokhande": "24610930219",
    "lokhande vaibhavi": "24610930219",
    "snehal mahale": "24610930221",
    "aryan rajput": "24610930259",
    "aryan surajsingh rajput": "24610930259",
    "dipali suryavanshi": "24610930288",
    "swaleha shaikh": "24610930271",
    "kaveri raut": "24610930262",
    "anaya darade": "24610930150",
    "gauri lahoti": "25610930123",
    "aarya pawar": "24610930121",
    "aarya pawar (aarya pawar)": "24610930121",
    "arya ravindra pawar": "24610930121",
    "pratik aher": "24610930113",
    "pratik rajendra aher": "24610930113",
    "tanishka": "24610930193",
    "mahajan sakshi": "24610930753",
    "mahajan sakshi madhav (mahajan sakshi)": "24610930753",
    "komal  bamhnavat": "24610930128",
    "komal bamhnavat": "24610930128",
    "vedika gade": "24610930165",
    "sakshi chine": "24610930145",
    "rutusha aher": "24610930114",
    "rutusha prashant aher": "24610930114",
    "rutusha aher (rutusha prashant aher)": "24610930114",
    "sejal lasankar": "24610930268",
    "arati gudaghe": "24610930178",
    "virajit chavan": "24610930143",
    "patole aarti": "24610930248",
    "aarti pruthviraj patole": "24610930248",
    "omkar shelke": "24610930274",
    "tanika badhe": "24610930127",
    "aditi bhosale": "24610930138",
    "shruti patole": "24610930249",
    "gauri musmade": "24610930236",
    "kajal tupke": "24910630299",
    "samruddhi satpute": "24610930267",
    "gaurav mohare": "24610930231",
    "sanika gorde": "24610930176",
    "yashika sharma": "24610930272",
    "shruti shinde": "24610930280",
    "shruti shinde (vaishnavi wayde)": "24610930280",
    "dhanashree tambe": "24610930289",
    "roshan chine": "24610930144",
    "sushant mali": "24610930222",
    "sujal anarthe": "24610930119",
    "snehal kokate": "25610930117",
    "snehal rajendra kokate": "25610930117",
    "danish shaikh": "25610930128",
    "darshan mhaise": "25610930119",
    "aman patel": "25610930120",
    "rohini pawar": "24610930251",
    "pawar vaishnavi": "24610930255",
    "shruti avhale": "24610930126",
    "om wagh": "24610930307",
    "komal jagtap": "24610930189",
    "mohit jagtap": "24610930232",
    "anjali alawane": "24610930117",
    "shruti pawar": "24610930254",
    "pawar shruti kishor (shruti pawar)": "24610930254",
    "pawar shruti kishor": "24610930254",
    "chandani premshankar vishwakarma": "25610930130",
    "chandani vishwakarma (chandani premshankar vishwakarma)": "25610930130",
    "chandani vishwakarma": "25610930130",
    "mansi more": "24610930235",
    "kirti nagpure": "24610930238",
    "divesh": "24610930132",
    "divesh barhate": "24610930132",
    "barhate divesh sandip": "24610930132",
    "arjun more": "24610930234",
    "onkar nikam": "24610930243",
    "atharv rokade": "24610930313",
    "sanchita khule": "24610930204",
    "sanskar lasankar": "24610930215",
    "aditya  meherkhamb": "25610930118",
    "saisha divate": "24610930163",
    "sahil kolpe": "24610930206",
    "vaishnavi jadhav": "24610930188",
    "vaishnavi sachin jadhav": "24610930188",
    "barguje sajeri": "24610930130",
    "chaitali bankar": "24610930129",
    "gauri wakchaure": "24610930309",
    "vaishnavi kshirsagar": "25610930121",
    "akshada navnath adhav": "24610930112",
    "akshada": "24610930112",
    "pratiksha sudake": "24610930285",
    "ishwari thorat09": "24610930295",
    "ishwari thorat": "24610930295",
    "onkar lokhande": "24610930218",
    "kanak gorde": "24610930175",
    "gauri thube": "24610930297",
    "shweta dhongade": "24610930159",
    "prasad lodhe": "24610930216",
    "atharva barhate": "24610930131",
    "tanmay": "24610930118",
    "tanmay ambade": "24610930118",
    "ankita wagh (admin)": "24610930305",
    "ankita wagh": "24610930305",
    "ketan sawant": "25610930122",
    "amruta mirikar": "24610930230",
    "kalyani pawar": "24610930250",
    "sakshi shelar": "25610930129",
    "siddhi lad": "24610930214",
    "ankit matsagar": "24610930225",
    "samiksha gawali": "24610930170",
    "vaibhavi chine": "24610930146",
    "vaibhavi chine (roshan chine)": "24610930146",
    "shravani paithankar": "24610930246",
    "priyanka kashid": "24610930197",
    "gaurav": "24610930291",
    "bhakti khanapure": "25610930116",
    "snehal jadhav": "24610930185",
    "om rajput": "25610930127",
    "vaishnavi dube": "25610930111",
    "267898aishnavi dube": "25610930111",
    "trupti waghmode": "24610930308",
    "dipika argade": "24610930120",
    "sakshi dawkhar": "24610930153",
    "vedant thorat": "24610930303",
    "shreyash bhand": "24610930135",
    "siddhi bhagwat": "24610930133",
    "sushant nalawade": "24610930239",
    "komal sumb": "24610930286",
    "rutuja dhule": "24610930160",
    "piyush borse": "24610930140",
    "vaibhav waghadkar": "23610930307",
    "shreya valekar": "24610930302",
    "vedika raut": "24610930447",
    "siddhi kaitake": "25610930115",
    "akshada kulkarni": "24610930208",
    "shreya bidave": "24610930139",
    "gayatri gawali": "24610930169",
    "anushka patil": "24610930247",
    "ritesh shelke": "24610930275",
    "yash nabade": "24610930237",
    "nabade yash": "24610930237",
    "shravani lalsare": "25610930124",
    "jui kulkarni": "24610930210",
    "ishwari mate": "24610930224",
    "dnyaneshwari jawale": "24610930190",
    "bhakti suruse": "24610930287",
    "sayali deokar": "24610930155",
    "atharva ashtekar": "24610930123",
    "mayuri nighote": "24610930242",
    "nighote mayuri": "24610930242",
    "kaveri dongare": "24610930164",
    "vaishnavi gobre": "24610930174",
    "pallavi pawar": "25610930126",
    "sakshi pekhale": "24610930256",
    "sakshi avhad": "24610930125",
    "tanvi kurhe": "24610930213",
    "tanvi": "24610930213",
    "krushna matsagar": "24610830227",
    "dharam wagh": "24610930306",
    "aryan thorat": "24610930122",
    "aryan mohite": "26610930233",
    "varsha mhais": "24610930228",
    "varsha mhais ": "24610930228",
    "chaitanya matsagar": "24610930226",
    "aditya chavan": "24610930141",
    "sudak": "24610930285",
    "gauri thube": "24610930297",
    "nighote mayuri": "24610930242",
    "aarya pawar": "24610930121",
}

# ─── HELPERS ────────────────────────────────────────────────────────────────

def make_fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def resolve_name(name: str):
    """Return enrollment number for a zoom display name, or None."""
    key = name.lower().strip()
    if key in NAME_MAP:
        return NAME_MAP[key]
    # try first two words
    parts = key.split()
    if len(parts) >= 2:
        short = parts[0] + " " + parts[1]
        if short in NAME_MAP:
            return NAME_MAP[short]
    return None

# ─── PARSE ZOOM CSV ─────────────────────────────────────────────────────────

def parse_zoom_csv(csv_path):
    """
    Returns:
        meeting_date_str  – e.g. "Mon 11-Jun-26"
        meeting_duration  – int, total meeting minutes
        dur_map           – {enrollment: total_minutes_attended}
    """
    with open(csv_path, newline='', encoding='utf-8-sig') as f:
        lines = f.readlines()

    # First non-empty line has: Topic,ID,Host,Duration,Start time,End time,Participants
    # Second non-empty line has the values.
    header_row = None
    data_row   = None
    for i, line in enumerate(lines):
        line = line.strip()
        if line.startswith("Topic,"):
            header_row = line
            # next non-blank line
            for j in range(i+1, len(lines)):
                if lines[j].strip():
                    data_row = lines[j].strip()
                    participant_start = j + 2  # skip blank + participant header
                    break
            break

    if not header_row or not data_row:
        raise ValueError("Could not find meeting header in CSV.")

    # Parse meeting meta
    import io
    meta_reader = csv.reader(io.StringIO(data_row))
    meta = next(meta_reader)
    # columns: Topic,ID,Host,Duration,Start time,End time,Participants
    topic    = meta[0].strip() if len(meta) > 0 else "Meeting"
    duration = int(meta[3].strip()) if len(meta) > 3 else 120
    start_ts = meta[4].strip() if len(meta) > 4 else ""

    # Parse date from start time e.g. "06/11/2026 06:47:33 AM"
    try:
        dt = datetime.strptime(start_ts, "%m/%d/%Y %I:%M:%S %p")
        meeting_date_str = dt.strftime("%a\n%d-%b-%y")
        meeting_date_label = dt.strftime("%a %d-%b-%y")
    except Exception:
        meeting_date_str = start_ts[:10]
        meeting_date_label = start_ts[:10]

    # Parse participants
    dur_map = {}
    raw_dur = {}

    # Find participant section header
    p_start = 0
    for i, line in enumerate(lines):
        if line.strip().startswith("Name (original name)"):
            p_start = i + 1
            break

    reader = csv.reader(lines[p_start:])
    for row in reader:
        if len(row) < 3:
            continue
        name = row[0].strip()
        try:
            minutes = int(row[2].strip())
        except (ValueError, IndexError):
            continue
        if not name:
            continue

        raw_dur[name] = raw_dur.get(name, 0) + minutes
        enroll = resolve_name(name)
        if enroll:
            dur_map[enroll] = dur_map.get(enroll, 0) + minutes

    return meeting_date_str, meeting_date_label, duration, dur_map, raw_dur

# ─── UPDATE ATTENDANCE_REPORT.XLSX ──────────────────────────────────────────

def update_report(csv_path):
    date_str, date_label, meeting_dur, dur_map, raw_dur = parse_zoom_csv(csv_path)
    threshold = meeting_dur * PRESENT_THRESHOLD_PCT

    print(f"\nMeeting date  : {date_label}")
    print(f"Meeting dur.  : {meeting_dur} min")
    print(f"Present thresh: {threshold:.0f} min ({PRESENT_THRESHOLD_PCT*100:.0f}%)")

    # ── Attendance for this session
    att_new = {}
    for s in STUDENTS:
        enroll = s[2]
        d = dur_map.get(enroll, 0)
        att_new[enroll] = "P" if d >= threshold else "A"

    present_count = sum(1 for v in att_new.values() if v == "P")
    absent_count  = len(STUDENTS) - present_count
    print(f"Present: {present_count}  Absent: {absent_count}")

    # ── Open workbook
    if not os.path.exists(REPORT_PATH):
        print(f"ERROR: {REPORT_PATH} not found. Run attendance_builder.py first.")
        sys.exit(1)

    wb = openpyxl.load_workbook(REPORT_PATH)
    ws = wb.active

    # ── Find next free attendance column (after Sr, Name, Enroll + existing dates)
    # Row 2 has headers. Columns 1=Sr, 2=Name, 3=Enroll, then date cols, then Total P, Total A, %
    # We need to insert before the summary columns.
    # Strategy: find the "Total P" column and insert before it.
    total_p_col = None
    for col in range(1, ws.max_column + 1):
        cell_val = ws.cell(row=2, column=col).value
        if cell_val and "Total P" in str(cell_val):
            total_p_col = col
            break

    if total_p_col is None:
        # fallback: append at end
        new_col = ws.max_column + 1
    else:
        # Insert new column before Total P
        ws.insert_cols(total_p_col)
        new_col = total_p_col

    # ── Write date header
    hcell = ws.cell(row=2, column=new_col, value=date_str)
    hcell.font  = Font(bold=True, color="FFFFFF", size=9)
    hcell.fill  = make_fill("2E75B6")
    hcell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    hcell.border = thin_border()
    ws.column_dimensions[get_column_letter(new_col)].width = 10

    C_ROW_ALT  = "EEF3FB"
    C_ROW_NORM = "FFFFFF"
    C_PRESENT  = "C6EFCE"
    C_ABSENT   = "FFC7CE"
    C_P_FONT   = "375623"
    C_A_FONT   = "9C0006"

    # ── Write attendance values
    for ri, s in enumerate(STUDENTS):
        enroll = s[2]
        att    = att_new[enroll]
        row_idx = ri + 3
        cell   = ws.cell(row=row_idx, column=new_col, value=att)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.font  = Font(bold=True,
                          color=C_P_FONT if att == "P" else C_A_FONT,
                          size=10)
        cell.fill  = make_fill(C_PRESENT if att == "P" else C_ABSENT)
        cell.border = thin_border()

    # ── Recalculate Total P / Total A / % for every student
    # Re-read all 'P'/'A' cells in row per student across date columns (cols 4 to total_p_col-1+1)
    C_TOTAL_BG = "FFF2CC"
    last_date_col = new_col  # just inserted
    first_date_col = 4
    total_p_col_new = new_col + 1  # shifted right
    total_a_col_new = new_col + 2
    pct_col_new     = new_col + 3

    for ri, s in enumerate(STUDENTS):
        row_idx = ri + 3
        enroll  = s[2]

        marks = []
        for c in range(first_date_col, last_date_col + 1):
            v = ws.cell(row=row_idx, column=c).value
            if v in ("P", "A"):
                marks.append(v)

        tp = marks.count("P")
        ta = marks.count("A")
        pct = round(tp / len(marks) * 100) if marks else 0

        for col_idx, val in [(total_p_col_new, tp), (total_a_col_new, ta), (pct_col_new, f"{pct}%")]:
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill  = make_fill(C_TOTAL_BG)
            cell.border = thin_border()
            if col_idx == total_p_col_new:
                cell.font = Font(bold=True, color="375623")
            elif col_idx == total_a_col_new:
                cell.font = Font(bold=True, color=C_A_FONT if ta > 0 else "375623")
            else:
                color = ("9C0006" if pct < 75 else ("375623" if pct == 100 else "7F6000"))
                cell.font = Font(bold=True, color=color)

    # ── Update Summary sheet
    if "Summary" in wb.sheetnames:
        ws2 = wb["Summary"]
        next_row = ws2.max_row + 1
        row_bg = "EEF3FB" if next_row % 2 == 0 else "FFFFFF"
        vals = [date_label, "", meeting_dur, present_count, absent_count,
                f"{round(present_count/len(STUDENTS)*100)}%"]
        for ci, v in enumerate(vals, 1):
            cell = ws2.cell(row=next_row, column=ci, value=v)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill  = make_fill(row_bg)
            cell.border = thin_border()

    wb.save(REPORT_PATH)
    print(f"Updated: {REPORT_PATH}")

    # ── Also update Cheating_Alert.xlsx
    update_cheat_report(date_label, dur_map, att_new)

    # ── Print unmatched names
    unmatched = [n for n in raw_dur if resolve_name(n) is None
                 and n.lower() not in ("admintbs",)]
    if unmatched:
        print(f"\nUnmatched Zoom names (not linked to any student):")
        for n in sorted(unmatched):
            print(f"  '{n}'  ({raw_dur[n]} min)")

# ─── UPDATE CHEATING_ALERT.XLSX ─────────────────────────────────────────────

def update_cheat_report(date_label, dur_map, att_new):
    """Append a new cheat-check sheet for this session."""
    if not os.path.exists(CHEAT_PATH):
        wb2 = openpyxl.Workbook()
        wb2.active.title = "Index"
        wb2.active["A1"] = "Cheating Alert Workbook"
    else:
        wb2 = openpyxl.load_workbook(CHEAT_PATH)

    sheet_name = date_label[:28]  # Excel sheet name max 31 chars
    if sheet_name in wb2.sheetnames:
        del wb2[sheet_name]

    ws_c = wb2.create_sheet(sheet_name)
    ws_c.merge_cells("A1:G1")
    tc = ws_c["A1"]
    tc.value = f"SHORT ATTENDANCE ALERT — {date_label}"
    tc.font  = Font(bold=True, size=12, color="FFFFFF")
    tc.fill  = make_fill("C00000")
    tc.alignment = Alignment(horizontal="center", vertical="center")

    headers = ["Sr.No","Full Name","Enrollment No","Minutes","Marked","Threshold","Flag"]
    widths  = [6, 32, 16, 10, 8, 10, 40]
    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws_c.cell(row=2, column=ci, value=h)
        cell.font  = Font(bold=True, color="FFFFFF")
        cell.fill  = make_fill("7B0000")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border()
        ws_c.column_dimensions[get_column_letter(ci)].width = w

    cheat_rows = []
    for s in STUDENTS:
        sr, name, enroll = s[0], s[1], s[2]
        minutes = dur_map.get(enroll, 0)
        marked  = att_new.get(enroll, "A")
        if marked == "A" and 0 < minutes <= CHEAT_THRESHOLD:
            flag = f"Joined briefly ({minutes} min) but marked Absent"
            cheat_rows.append((sr, name, enroll, minutes, marked, CHEAT_THRESHOLD, flag))
        elif marked == "P" and minutes <= CHEAT_THRESHOLD:
            flag = f"Marked Present but only {minutes} min!"
            cheat_rows.append((sr, name, enroll, minutes, marked, CHEAT_THRESHOLD, flag))

    C_ROW_ALT  = "EEF3FB"
    C_ROW_NORM = "FFFFFF"

    for ri, row in enumerate(cheat_rows, 3):
        bg = C_ROW_ALT if ri % 2 == 0 else C_ROW_NORM
        for ci, val in enumerate(row, 1):
            cell = ws_c.cell(row=ri, column=ci, value=val)
            cell.alignment = Alignment(
                horizontal="center" if ci != 2 else "left",
                vertical="center", wrap_text=(ci == 7))
            cell.border = thin_border()
            if ci == 4 and isinstance(val, int) and val <= CHEAT_THRESHOLD and val > 0:
                cell.fill = make_fill("FFC7CE")
                cell.font = Font(bold=True, color="9C0006")
            else:
                cell.fill = make_fill(bg)
                if ci == 7:
                    cell.font = Font(italic=True, color="7B0000", size=9)

    if not cheat_rows:
        ws_c.cell(row=3, column=1, value="No suspicious attendance found for this session.")

    wb2.save(CHEAT_PATH)
    print(f"Updated: {CHEAT_PATH}  (new sheet: '{sheet_name}', {len(cheat_rows)} flags)")

# ─── MAIN ───────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        print("\nERROR: Please provide the path to the Zoom CSV file.")
        print("Example:")
        print("  python3 update_attendance.py ~/Desktop/participants_xxx.csv")
        sys.exit(1)

    csv_path = os.path.expanduser(sys.argv[1])
    if not os.path.exists(csv_path):
        print(f"ERROR: File not found: {csv_path}")
        sys.exit(1)

    update_report(csv_path)
    print("\nDone! Open Attendance_Report.xlsx and Cheating_Alert.xlsx on your Desktop.")
