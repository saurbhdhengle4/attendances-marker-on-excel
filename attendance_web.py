"""
TBS Attendance Manager v2
Run: python3 attendance_web.py  →  open http://localhost:5050
"""
import os, csv, json, difflib
from datetime import datetime
from flask import Flask, request, jsonify, send_file, render_template_string
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

BASE_DIR       = os.path.dirname(os.path.abspath(__file__))
REPORT_PATH    = os.path.join(BASE_DIR, "Attendance_Report.xlsx")
CHEAT_PATH     = os.path.join(BASE_DIR, "Cheating_Alert.xlsx")
EXTRA_STU      = os.path.join(BASE_DIR, "students_extra.json")
EXTRA_NAMES    = os.path.join(BASE_DIR, "names_extra.json")
UNMATCHED_FILE = os.path.join(BASE_DIR, "unmatched_candidates.json")
PRESENT_PCT  = 0.40   # kept for legacy; actual rule below uses PRESENT_MIN_MIN
PRESENT_MIN_MIN = 1   # any student who joins (≥ 1 min) is marked Present
CHEAT_LIMIT  = 20
NEW_STU_MIN  = 30   # min duration to show unmatched as "new student candidate"

_last = {"dur_map":{}, "raw_dur":{}, "date_str":"", "date_label":"", "meeting_dur":0}

# ─── STUDENT LIST ─────────────────────────────────────────────────────────────
STUDENTS = [
    (1,"Sahil Naresh Khoche","23610930202"),(2,"Vaibhav Sainath Waghadkar","23610930307"),
    (3,"Aryan Dipak Thorat","24610930122"),(4,"Akshada Navnath Adhav","24610930112"),
    (5,"Rutusha Prashant Aher","24610930114"),(6,"Ahire Daulatrao Pandharinath","24610930116"),
    (7,"Tanmay Ajit Ambade","24610930118"),(8,"Anarthe Sujal Sachin","24610930119"),
    (9,"Argade Dipika Changdeo","24610930120"),(10,"Arya Ravindra Pawar","24610930121"),
    (11,"Atharva Rajesh Ashtekar","24610930123"),(12,"Sakshi Bapusaheb Avhad","24610930125"),
    (13,"Shruti Sachin Avhale","24610930126"),(14,"Tanika Sunil Badhe","24610930127"),
    (15,"Chaitali Uttam Bankar","24610930129"),(16,"Barguje Sajeri Krushna","24610930130"),
    (17,"Atharva sunil barhate","24610930131"),(18,"BARHATE DIVESH SANDIP","24610930132"),
    (19,"Bhagwat Siddhi Babasaheb","24610930133"),(20,"Bhosale Aditi Somnath","24610930138"),
    (21,"Shreya Sandeep Bidave","24610930139"),(22,"Aditya chavan","24610930141"),
    (23,"Virajit Pradip Chavan","24610930143"),(24,"Roshan Ravindra Chine","24610930144"),
    (25,"Vaibhavi vilas chine","24610930146"),(26,"Mrunal Dambir","24610930147"),
    (27,"Dawkhar Sakshi Mahesh","24610930153"),(28,"Sayali Sunil Deokar","24610930155"),
    (29,"Dhivar Harshada Hemant","24610930158"),(30,"Rutuja jagannath Dhule","24610930160"),
    (31,"Dongre Kaveri Ravindra","24610930164"),(32,"Vedika Babasaheb Gade","24610930165"),
    (33,"Gayatri Somnath Gawali","24610930169"),(34,"Samiksha Gawali","24610930170"),
    (35,"Kanak Gorakh Gorde","24610930175"),(36,"Sanika Atul gorde","24610930176"),
    (37,"Jadhav Vaishnavi Sachin","24610930188"),(38,"Jagtap Komal Dattatray","24610930189"),
    (39,"Jawale Dnyaneshwari Babasaheb","24610930190"),(40,"Kakade Tanishka Dharmendra","24610930193"),
    (41,"Akshada Narayan Kulkarni","24610930208"),(42,"Jui Atul Kulkarni","24610930210"),
    (43,"Kurhe Tanvi Jitendra","24610930213"),(44,"Siddhi Vinodkumar Lad","24610930214"),
    (45,"Sanskar Pramod Lasankar","24610930215"),(46,"Lodhe Prasad Changdev","24610930216"),
    (47,"Lokhande Onkar Santosh","24610930218"),(48,"Vaibhavi Sandip Lokhande","24610930219"),
    (49,"Mahale snehal prasad","24610930221"),(50,"Sushant Sanjay Mali","24610930222"),
    (51,"Mate Ishwari Nandkishor","24610930224"),(52,"Ankit Balasaheb Matsagar","24610930225"),
    (53,"Chaitanya Pravin matsagar","24610930226"),(54,"Mhais Varsha Sunil","24610930228"),
    (55,"More Mansi Babasaheb","24610930235"),(56,"Gauri Adinath Musmade","24610930236"),
    (57,"Nagpure Kirti Jaywant","24610930238"),(58,"Sushant Rajesh Nalawade","24610930239"),
    (59,"Nikam Onkar Sandip","24610930243"),(60,"Paithankar Shravani Jagdish","24610930246"),
    (61,"Anushka Rajiv Patil","24610930247"),(62,"Aarti Pruthviraj Patole","24610930248"),
    (63,"Shruti Sangram Patole","24610930249"),(64,"Pawar Vaishnavi Sandip","24610930255"),
    (65,"Sakshi mahesh pekhale","24610930256"),(66,"Satpute Samruddhi Mininath","24610930267"),
    (67,"Yashika Pravin sharma","24610930272"),(68,"Pratiksha Rajendra Sudake","24610930285"),
    (69,"Komal Sanjay Sumb","24610930286"),(70,"Bhakti Sharad Suruse","24610930287"),
    (71,"Suryavanshi Dipali Digambar","24610930288"),(72,"Dhanashree Somnath Tambe","24610930289"),
    (73,"Gaurav Tele","24610930291"),(74,"Ishwari Bhausaheb Thorat","24610930295"),
    (75,"Bhakare Vedant Parasram","24610930304"),(76,"Wagh Ankita","24610930305"),
    (77,"Wagh Dharam Ambadas","24610930306"),(78,"Trupti Ganesh Waghmode","24610930308"),
    (79,"Kajal Kakasaheb Tupke","24910630299"),(80,"Vaishnavi Babasabeb Dube","25610930111"),
    (81,"Kokate Snehal Rajendra","25610930117"),(82,"Darshan Prakash Mhaise","25610930119"),
    (83,"Aman Mitthumiya patel","25610930120"),(84,"Lahoti Gauri Ganesh","25610930123"),
    (85,"Shravani harish lalsare","25610930124"),(86,"Pallavi jagannath pawar","25610930126"),
    (87,"Om Subhash Rajput","25610930127"),(88,"Chandani Premshankar Vishwakarma","25610930130"),
    (89,"Mohite Aryan Dadasaheb","26610930233"),(90,"Ketan ashok sawant","25610930122"),
    (91,"More Arjun Shankar","24610930234"),(92,"Khule Sanchita Sandip","24610930204"),
    (93,"Jadhav jaydeep","24610930183"),(94,"Kalyani Rajendra Pawar","24610930250"),
    (95,"Shelke Ritesh Ramesh","24610930275"),(96,"Atharv Balasaheb Rokade","24610930313"),
    (97,"Darade Anaya Mohan","24610930150"),(98,"Mahajan Sakshi Madhav","24610930753"),
    (99,"Kashid priyanka Raosaheb","24610930197"),(100,"Bamhnavat Komal Ramesh","24610930128"),
    (101,"Aditya Rajendra Meherkhamb","25610930118"),(102,"Bhakti Ajay Khanapure","25610930116"),
    (103,"Kaveri Raut","24610930262"),(104,"Lasankar Sejal Santosh","24610930268"),
    (105,"Omkar Mahesh Shelke","24610930274"),(106,"Aryan Surajsingh Rajput","24610930259"),
    (107,"MIRIKAR AMRUTA MAHENDRA","24610930230"),(108,"Misal Ajinkya Babasaheb","24610930314"),
    (109,"Vaishnavi kakasaheb Gobre","24610930174"),(110,"Shreyash Vikas Bhand","24610930135"),
    (111,"Vedant Anil Thorat","24610930303"),(112,"Mohit Manoj Jagtap","24610930232"),
    (113,"Matsagar Krushna Nitin","24610830227"),(114,"VAIDYA VEDARTH SANTOSH","24610930301"),
    (115,"Shinde Shruti Ganesh","24610930280"),(116,"Nabade Yash Rajendra","24610930237"),
    (117,"Gauri Bajirao Wakchaure","24610930309"),(118,"Vedika Kishor Raut","24610930447"),
    (119,"Chine Sakshi Vasant","24610930145"),(120,"Divate Saisha Sandip","24610930163"),
    (121,"Arati Sudam Gudaghe","24610930178"),(122,"Rohini Nanasaheb Pawar","24610930251"),
    (123,"Alawane Anjali Suresh","24610930117"),(124,"Gauri madhav Thube","24610930297"),
    (125,"Kaitake Siddhi Ramchandra","25610930115"),(126,"Shaikh Swaleha Mazhar","24610930271"),
    (127,"KSHIRSAGAR VAISHNAVI ANIL","25610930121"),(128,"Nighote Mayuri Arun","24610930242"),
    (129,"Om Sandip Wagh","24610930307"),(130,"Piyush Sagar Borse","24610930140"),
    (131,"Shreya Mohan Valekar","24610930302"),(132,"Pratik Rajendra Aher","24610930113"),
    (133,"Dhongade Shweta Shashikant","24610930159"),(134,"Jadhav Snehal Anil","24610930185"),
    (135,"Danish Jabbar Shaikh","25610930128"),(136,"Pawar shruti kishor","24610930254"),
    (137,"Shelar Sakshi Shivling","25610930129"),(138,"Gaurav Omprakash mohare","24610930231"),
    (139,"Sahil Sunil Kolpe","24610930206"),
]

NAME_MAP = {
    "mrunal dambir":"24610930147","vedant bhakare":"24610930304","bhakare vedant parasram":"24610930304",
    "daulat ahire (lenovo)":"24610930116","daulat ahire":"24610930116","lenovo":"24610930116",
    "vaibhavi lokhande":"24610930219","lokhande vaibhavi":"24610930219",
    "snehal mahale":"24610930221","aryan rajput":"24610930259","aryan surajsingh rajput":"24610930259",
    "dipali suryavanshi":"24610930288","swaleha shaikh":"24610930271","kaveri raut":"24610930262",
    "anaya darade":"24610930150","gauri lahoti":"25610930123",
    "aarya pawar":"24610930121","aarya pawar (aarya pawar)":"24610930121",
    "pratik aher":"24610930113","tanishka":"24610930193","mahajan sakshi":"24610930753",
    "mahajan sakshi madhav (mahajan sakshi)":"24610930753",
    "komal  bamhnavat":"24610930128","komal bamhnavat":"24610930128",
    "vedika gade":"24610930165","sakshi chine":"24610930145",
    "rutusha aher":"24610930114","rutusha prashant aher":"24610930114",
    "rutusha aher (rutusha prashant aher)":"24610930114",
    "sejal lasankar":"24610930268","arati gudaghe":"24610930178","virajit chavan":"24610930143",
    "patole aarti":"24610930248","omkar shelke":"24610930274","tanika badhe":"24610930127",
    "aditi bhosale":"24610930138","shruti patole":"24610930249","gauri musmade":"24610930236",
    "kajal tupke":"24910630299","samruddhi satpute":"24610930267","gaurav mohare":"24610930231",
    "sanika gorde":"24610930176","yashika sharma":"24610930272","shruti shinde":"24610930280",
    "shruti shinde (vaishnavi wayde)":"24610930280","dhanashree tambe":"24610930289",
    "roshan chine":"24610930144","sushant mali":"24610930222","sujal anarthe":"24610930119",
    "snehal kokate":"25610930117","snehal rajendra kokate":"25610930117",
    "danish shaikh":"25610930128","darshan mhaise":"25610930119","aman patel":"25610930120",
    "rohini pawar":"24610930251","pawar vaishnavi":"24610930255","shruti avhale":"24610930126",
    "om wagh":"24610930307","komal jagtap":"24610930189","mohit jagtap":"24610930232",
    "anjali alawane":"24610930117","shruti pawar":"24610930254",
    "pawar shruti kishor (shruti pawar)":"24610930254","pawar shruti kishor":"24610930254",
    "chandani premshankar vishwakarma":"25610930130",
    "chandani vishwakarma (chandani premshankar vishwakarma)":"25610930130",
    "chandani vishwakarma":"25610930130","mansi more":"24610930235","kirti nagpure":"24610930238",
    "divesh":"24610930132","divesh barhate":"24610930132","barhate divesh sandip":"24610930132",
    "arjun more":"24610930234","onkar nikam":"24610930243","atharv rokade":"24610930313",
    "sanchita khule":"24610930204","sanskar lasankar":"24610930215",
    "aditya  meherkhamb":"25610930118","saisha divate":"24610930163","sahil kolpe":"24610930206",
    "vaishnavi jadhav":"24610930188","vaishnavi sachin jadhav":"24610930188",
    "barguje sajeri":"24610930130","chaitali bankar":"24610930129","gauri wakchaure":"24610930309",
    "vaishnavi kshirsagar":"25610930121","akshada navnath adhav":"24610930112","akshada":"24610930112",
    "pratiksha sudake":"24610930285","ishwari thorat09":"24610930295","ishwari thorat":"24610930295",
    "onkar lokhande":"24610930218","kanak gorde":"24610930175","gauri thube":"24610930297",
    "shweta dhongade":"24610930159","prasad lodhe":"24610930216","atharva barhate":"24610930131",
    "tanmay":"24610930118","tanmay ambade":"24610930118",
    "ankita wagh (admin)":"24610930305","ankita wagh":"24610930305",
    "ketan sawant":"25610930122","amruta mirikar":"24610930230","kalyani pawar":"24610930250",
    "sakshi shelar":"25610930129","siddhi lad":"24610930214","ankit matsagar":"24610930225",
    "samiksha gawali":"24610930170","vaibhavi chine":"24610930146",
    "vaibhavi chine (roshan chine)":"24610930146","shravani paithankar":"24610930246",
    "priyanka kashid":"24610930197","gaurav":"24610930291","bhakti khanapure":"25610930116",
    "snehal jadhav":"24610930185","om rajput":"25610930127","vaishnavi dube":"25610930111",
    "267898aishnavi dube":"25610930111","trupti waghmode":"24610930308",
    "dipika argade":"24610930120","sakshi dawkhar":"24610930153","vedant thorat":"24610930303",
    "shreyash bhand":"24610930135","siddhi bhagwat":"24610930133","sushant nalawade":"24610930239",
    "komal sumb":"24610930286","rutuja dhule":"24610930160","piyush borse":"24610930140",
    "vaibhav waghadkar":"23610930307","shreya valekar":"24610930302","vedika raut":"24610930447",
    "siddhi kaitake":"25610930115","akshada kulkarni":"24610930208","shreya bidave":"24610930139",
    "gayatri gawali":"24610930169","anushka patil":"24610930247","ritesh shelke":"24610930275",
    "yash nabade":"24610930237","nabade yash":"24610930237","shravani lalsare":"25610930124",
    "jui kulkarni":"24610930210","ishwari mate":"24610930224","dnyaneshwari jawale":"24610930190",
    "bhakti suruse":"24610930287","sayali deokar":"24610930155","atharva ashtekar":"24610930123",
    "mayuri nighote":"24610930242","nighote mayuri":"24610930242","kaveri dongare":"24610930164",
    "vaishnavi gobre":"24610930174","pallavi pawar":"25610930126","sakshi pekhale":"24610930256",
    "sakshi avhad":"24610930125","tanvi kurhe":"24610930213","tanvi":"24610930213",
    "krushna matsagar":"24610830227","dharam wagh":"24610930306","aryan thorat":"24610930122",
    "aryan mohite":"26610930233","varsha mhais":"24610930228","varsha mhais ":"24610930228",
    "chaitanya matsagar":"24610930226","aditya chavan":"24610930141","sudak":"24610930285",
}

# ─── HELPERS ──────────────────────────────────────────────────────────────────
def mf(c): return PatternFill("solid", fgColor=c)
def tb():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s,right=s,top=s,bottom=s)

def load_extra():
    stu  = json.load(open(EXTRA_STU))  if os.path.exists(EXTRA_STU)  else []
    nmap = json.load(open(EXTRA_NAMES)) if os.path.exists(EXTRA_NAMES) else {}
    return stu, nmap

def all_students():
    extras, _ = load_extra()
    return list(STUDENTS) + [(e["sr"],e["name"],e["enroll"]) for e in extras]

def resolve(name):
    _, extra_nmap = load_extra()
    k = name.lower().strip()
    if k in NAME_MAP: return NAME_MAP[k]
    if k in extra_nmap: return extra_nmap[k]
    parts = k.split()
    if len(parts)>=2 and parts[0]+" "+parts[1] in NAME_MAP:
        return NAME_MAP[parts[0]+" "+parts[1]]
    return None

def parse_zoom_csv(file_bytes):
    text  = file_bytes.decode("utf-8-sig")
    lines = text.splitlines()
    duration, date_str, date_label = 120, "", ""
    p_start = 0
    for i,line in enumerate(lines):
        if line.strip().startswith("Topic,"):
            for j in range(i+1,len(lines)):
                if lines[j].strip():
                    r = next(csv.reader([lines[j]]))
                    try: duration = int(r[3].strip())
                    except: pass
                    ts = r[4].strip() if len(r)>4 else ""
                    try:
                        dt = datetime.strptime(ts,"%m/%d/%Y %I:%M:%S %p")
                        date_str   = dt.strftime("%a\n%d-%b-%y")
                        date_label = dt.strftime("%a %d-%b-%y")
                    except:
                        date_label = ts[:10]; date_str = date_label
                    break
        if line.strip().startswith("Name (original name)"):
            p_start = i+1; break

    dur_map, raw_dur = {}, {}
    for row in csv.reader(lines[p_start:]):
        if len(row)<3: continue
        name = row[0].strip()
        try: mins = int(row[2].strip())
        except: continue
        if not name: continue
        raw_dur[name] = raw_dur.get(name,0) + mins
        enroll = resolve(name)
        if enroll: dur_map[enroll] = dur_map.get(enroll,0) + mins

    return date_str, date_label, duration, dur_map, raw_dur

# ─── EXCEL HELPERS ────────────────────────────────────────────────────────────
def find_total_col(ws):
    for col in range(1, ws.max_column+1):
        if "Total P" in str(ws.cell(2,col).value or ""):
            return col
    return None

def find_insert_col_for_date(ws, new_dt):
    """Return the column to insert so date columns stay in chronological order."""
    total_p_col = find_total_col(ws)
    end_col = total_p_col if total_p_col else ws.max_column + 1
    for col in range(4, end_col):
        h = str(ws.cell(2, col).value or "").replace("\n"," ").strip()
        try:
            if datetime.strptime(h, "%a %d-%b-%y") > new_dt:
                return col
        except: pass
    return end_col

def find_close_match(zoom_name):
    """Return best matching student for a Zoom display name (for suggestions)."""
    all_stu = all_students()
    z = zoom_name.lower().strip()
    z_words = set(z.split())
    # 1. Enrollment digits embedded in name
    digits = "".join(c for c in z if c.isdigit())
    if len(digits) >= 10:
        for s in all_stu:
            if digits in s[2]:
                return {"name":s[1],"enroll":s[2]}
    # 2. Two or more name words match
    for s in all_stu:
        sw = set(s[1].lower().split())
        if len(z_words & sw) >= 2:
            return {"name":s[1],"enroll":s[2]}
    # 3. Difflib fuzzy
    names = [s[1].lower() for s in all_stu]
    hits = difflib.get_close_matches(z, names, n=1, cutoff=0.55)
    if hits:
        s = all_stu[names.index(hits[0])]
        return {"name":s[1],"enroll":s[2]}
    return None

def update_duration_sheet(wb2, students, dur_map, date_label, date_dt):
    """Add/update a date column in 'All Students Duration' sheet."""
    if "All Students Duration" in wb2.sheetnames:
        ws_d = wb2["All Students Duration"]
    else:
        ws_d = wb2.create_sheet("All Students Duration")
        ws_d.merge_cells("A1:C1")
        tc = ws_d["A1"]
        tc.value = "ALL STUDENTS — SESSION DURATION (MINUTES)"
        tc.font=Font(bold=True,size=12,color="FFFFFF"); tc.fill=mf("1E3A5F")
        tc.alignment=Alignment(horizontal="center",vertical="center")
        for ci,(h,w) in enumerate([("Sr.No",6),("Full Name",32),("Enrollment No",16)],1):
            cell=ws_d.cell(2,ci,h); cell.font=Font(bold=True,color="FFFFFF")
            cell.fill=mf("0C1A2E")
            cell.alignment=Alignment(horizontal="center" if ci!=2 else "left",vertical="center")
            cell.border=tb(); ws_d.column_dimensions[get_column_letter(ci)].width=w
        for ri,s in enumerate(students,3):
            bg="EEF3FB" if ri%2==0 else "FFFFFF"
            for ci,val in enumerate([s[0],s[1],s[2]],1):
                c=ws_d.cell(ri,ci,val)
                c.alignment=Alignment(horizontal="center" if ci!=2 else "left",vertical="center")
                c.fill=mf(bg); c.border=tb()
    # Find existing column or insertion position
    dur_col = None
    for col in range(4, ws_d.max_column+1):
        h = str(ws_d.cell(2,col).value or "").replace(" Min","").strip()
        if date_label in h:
            dur_col = col; break
    if dur_col is None:
        dur_col = ws_d.max_column + 1
        if date_dt:
            for col in range(4, ws_d.max_column+1):
                h = str(ws_d.cell(2,col).value or "").replace(" Min","").strip()
                try:
                    if datetime.strptime(h, "%a %d-%b-%y") > date_dt:
                        ws_d.insert_cols(col); dur_col = col; break
                except: pass
    hdr=ws_d.cell(2,dur_col,date_label+" Min")
    hdr.font=Font(bold=True,color="FFFFFF",size=9); hdr.fill=mf("0C1A2E")
    hdr.alignment=Alignment(horizontal="center",vertical="center"); hdr.border=tb()
    ws_d.column_dimensions[get_column_letter(dur_col)].width=12
    enroll_to_row={str(ws_d.cell(ri,3).value or ""):ri
                   for ri in range(3,ws_d.max_row+1) if ws_d.cell(ri,3).value}
    for s in students:
        row_idx=enroll_to_row.get(s[2])
        if not row_idx: continue
        mins=dur_map.get(s[2],0)
        c=ws_d.cell(row_idx,dur_col,mins)
        c.alignment=Alignment(horizontal="center",vertical="center"); c.border=tb()
        if mins>=80: c.fill=mf("C6EFCE"); c.font=Font(bold=True,color="375623")
        elif mins>=20: c.fill=mf("FFEB9C"); c.font=Font(bold=True,color="9C5700")
        elif mins>0: c.fill=mf("FFC7CE"); c.font=Font(bold=True,color="9C0006")
        else:
            bg="EEF3FB" if row_idx%2==0 else "FFFFFF"
            c.fill=mf(bg); c.font=Font(color="AAAAAA")

def recalc_totals(ws, first_date_col, last_date_col):
    tp_col = last_date_col+1; ta_col = last_date_col+2; pct_col = last_date_col+3
    for ri in range(3, ws.max_row+1):
        marks = [ws.cell(ri,c).value for c in range(first_date_col, last_date_col+1)
                 if ws.cell(ri,c).value in ("P","A")]
        if not marks: continue
        tp=marks.count("P"); ta=marks.count("A")
        pct=round(tp/len(marks)*100)
        for col_i,val in [(tp_col,tp),(ta_col,ta),(pct_col,f"{pct}%")]:
            cell = ws.cell(ri,col_i,val)
            cell.alignment=Alignment(horizontal="center",vertical="center")
            cell.fill=mf("FFF2CC"); cell.border=tb()
            if col_i==tp_col:
                cell.font=Font(bold=True,color="375623")
            elif col_i==ta_col:
                cell.font=Font(bold=True,color="9C0006" if ta>0 else "375623")
            else:
                color="9C0006" if pct<75 else("375623" if pct==100 else "7F6000")
                cell.font=Font(bold=True,color=color)

def update_excels(date_str, date_label, meeting_dur, dur_map, raw_dur):
    if not os.path.exists(REPORT_PATH):
        return {"error":"Attendance_Report.xlsx not found on Desktop."}

    students  = all_students()
    att_new   = {s[2]:("P" if dur_map.get(s[2],0)>=PRESENT_MIN_MIN else "A") for s in students}

    wb = openpyxl.load_workbook(REPORT_PATH)
    ws = wb.active

    # Find existing col (re-upload → overwrite) or new insertion position
    existing_col = None
    for col in range(4, ws.max_column+1):
        v = str(ws.cell(2,col).value or "").replace("\n"," ")
        if date_label in v or date_str.replace("\n"," ") in v:
            existing_col = col; break
    try:
        date_dt = datetime.strptime(date_label, "%a %d-%b-%y")
    except:
        date_dt = None
    if existing_col:
        new_col = existing_col   # overwrite same date column
    else:
        new_col = find_insert_col_for_date(ws, date_dt) if date_dt else (find_total_col(ws) or ws.max_column+1)
        ws.insert_cols(new_col)

    hcell = ws.cell(2,new_col,date_str)
    hcell.font=Font(bold=True,color="FFFFFF",size=9)
    hcell.fill=mf("2E75B6")
    hcell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    hcell.border=tb()
    ws.column_dimensions[get_column_letter(new_col)].width=10

    enroll_to_row = {}
    for ri in range(3, ws.max_row+1):
        e = ws.cell(ri,3).value
        if e: enroll_to_row[str(e)] = ri

    for s in students:
        enroll=s[2]; att=att_new.get(enroll,"A")
        row_idx = enroll_to_row.get(enroll)
        if not row_idx: continue
        c=ws.cell(row_idx,new_col,att)
        c.alignment=Alignment(horizontal="center",vertical="center")
        c.font=Font(bold=True,color="375623" if att=="P" else "9C0006",size=10)
        c.fill=mf("C6EFCE" if att=="P" else "FFC7CE"); c.border=tb()

    last_dc = find_total_col(ws)
    recalc_totals(ws, 4, (last_dc-1) if last_dc else new_col)

    if "Summary" in wb.sheetnames:
        ws2=wb["Summary"]; nr=ws2.max_row+1
        bg="EEF3FB" if nr%2==0 else "FFFFFF"
        present=sum(1 for v in att_new.values() if v=="P")
        for ci,v in enumerate([date_label,"",meeting_dur,present,len(students)-present,
                                f"{round(present/len(students)*100)}%"],1):
            c=ws2.cell(nr,ci,v); c.alignment=Alignment(horizontal="center",vertical="center")
            c.fill=mf(bg); c.border=tb()

    wb.save(REPORT_PATH)

    # cheating
    if os.path.exists(CHEAT_PATH): wb2=openpyxl.load_workbook(CHEAT_PATH)
    else: wb2=openpyxl.Workbook(); wb2.active.title="Index"
    sname=date_label[:28]
    if sname in wb2.sheetnames: del wb2[sname]
    ws_c=wb2.create_sheet(sname)
    ws_c.merge_cells("A1:G1")
    tc=ws_c["A1"]; tc.value=f"SHORT ATTENDANCE ALERT — {date_label}"
    tc.font=Font(bold=True,size=12,color="FFFFFF"); tc.fill=mf("C00000")
    tc.alignment=Alignment(horizontal="center",vertical="center")
    heads=["Sr.No","Full Name","Enrollment No","Minutes","Marked","Threshold","Flag"]
    widths=[6,32,16,10,8,10,40]
    for ci,(h,w) in enumerate(zip(heads,widths),1):
        cell=ws_c.cell(2,ci,h); cell.font=Font(bold=True,color="FFFFFF")
        cell.fill=mf("7B0000"); cell.alignment=Alignment(horizontal="center",vertical="center")
        cell.border=tb(); ws_c.column_dimensions[get_column_letter(ci)].width=w
    cheat_rows=[]; flags_list=[]
    for s in students:
        sr,name,enroll=s[0],s[1],s[2]
        mins=dur_map.get(enroll,0); marked=att_new.get(enroll,"A")
        flag=""
        if marked=="A" and 0<mins<=CHEAT_LIMIT:
            flag=f"Joined briefly ({mins} min) but marked Absent"
        elif marked=="P" and mins<=CHEAT_LIMIT:
            flag=f"Marked Present but only {mins} min — suspicious!"
        if flag:
            cheat_rows.append((sr,name,enroll,mins,marked,CHEAT_LIMIT,flag))
            flags_list.append({"sr":sr,"name":name,"enroll":enroll,"mins":mins,"flag":flag})
    for ri,row in enumerate(cheat_rows,3):
        bg="EEF3FB" if ri%2==0 else "FFFFFF"
        for ci,val in enumerate(row,1):
            cell=ws_c.cell(ri,ci,val)
            cell.alignment=Alignment(horizontal="center" if ci!=2 else "left",
                                     vertical="center",wrap_text=(ci==7))
            cell.border=tb()
            if ci==4 and isinstance(val,int) and 0<val<=CHEAT_LIMIT:
                cell.fill=mf("FFC7CE"); cell.font=Font(bold=True,color="9C0006")
            else:
                cell.fill=mf(bg)
                if ci==7: cell.font=Font(italic=True,color="7B0000",size=9)
    if not cheat_rows: ws_c.cell(3,1,"No suspicious attendance found.")
    update_duration_sheet(wb2, students, dur_map, date_label, date_dt)
    wb2.save(CHEAT_PATH)

    present=sum(1 for v in att_new.values() if v=="P")
    unmatched=[]
    for n,m in raw_dur.items():
        if resolve(n) is not None or n.lower() in ("admintbs",) or m<NEW_STU_MIN:
            continue
        unmatched.append({"name":n,"mins":m,"suggestion":find_close_match(n)})

    # Persist unmatched names for later review
    try:
        existing_u = json.load(open(UNMATCHED_FILE)) if os.path.exists(UNMATCHED_FILE) else []
    except: existing_u = []
    exist_keys = {(u.get("date",""), u.get("name","").lower()) for u in existing_u}
    for u in unmatched:
        if (date_label, u["name"].lower()) not in exist_keys:
            existing_u.append({"date":date_label,"name":u["name"],
                                "mins":u["mins"],"suggestion":u.get("suggestion")})
    with open(UNMATCHED_FILE,"w") as f: json.dump(existing_u,f,indent=2)

    return {"date":date_label,"meeting_dur":meeting_dur,"present":present,
            "absent":len(students)-present,"pct":round(present/len(students)*100),
            "flags":flags_list,"new_candidates":unmatched,"total_students":len(students)}

def add_student_to_excel(zoom_name, full_name, enrollment):
    """Add student row, or just save name mapping if enrollment already exists."""
    extras, extra_nmap = load_extra()

    # Always save zoom name → enrollment mapping
    key = zoom_name.lower().strip()
    if key and key not in NAME_MAP and key not in extra_nmap:
        extra_nmap[key] = enrollment
        with open(EXTRA_NAMES,"w") as f: json.dump(extra_nmap,f,indent=2)

    # If enrollment already in sheet, only the name mapping was needed — done
    if any(s[2]==enrollment for s in STUDENTS) or any(e["enroll"]==enrollment for e in extras):
        return {"ok":True,"mapped_only":True,"sr":None,
                "name":full_name,"enrollment":enrollment,"att":None}

    next_sr = len(STUDENTS) + len(extras) + 1
    extras.append({"sr":next_sr,"name":full_name,"enroll":enrollment})
    with open(EXTRA_STU,"w") as f: json.dump(extras,f,indent=2)

    # 2. Add row to Excel
    if not os.path.exists(REPORT_PATH):
        return {"error":"Excel not found."}

    wb = openpyxl.load_workbook(REPORT_PATH)
    ws = wb.active
    new_row = ws.max_row + 1

    # Find column boundaries
    total_p_col = find_total_col(ws)
    last_date_col = (total_p_col - 1) if total_p_col else ws.max_column - 3

    # Find which column is the session that was just uploaded (last date col)
    # Determine P/A for the latest session
    mins = _last.get("raw_dur",{}).get(zoom_name, 0)
    current_att = "P" if mins >= PRESENT_MIN_MIN else "A"

    bg = "EEF3FB" if (new_row-2) % 2 == 0 else "FFFFFF"

    # Sr.No
    c=ws.cell(new_row,1,next_sr); c.alignment=Alignment(horizontal="center",vertical="center")
    c.fill=mf(bg); c.border=tb()
    # Name
    c=ws.cell(new_row,2,full_name); c.alignment=Alignment(horizontal="left",vertical="center")
    c.fill=mf(bg); c.border=tb()
    # Enrollment
    c=ws.cell(new_row,3,enrollment); c.alignment=Alignment(horizontal="center",vertical="center")
    c.fill=mf(bg); c.border=tb()

    # Date columns: "—" for old sessions, P/A for latest
    for col in range(4, last_date_col+1):
        is_latest = (col == last_date_col)
        val = current_att if is_latest else "—"
        c=ws.cell(new_row,col,val)
        c.alignment=Alignment(horizontal="center",vertical="center")
        if val in ("P","A"):
            c.font=Font(bold=True,color="375623" if val=="P" else "9C0006",size=10)
            c.fill=mf("C6EFCE" if val=="P" else "FFC7CE")
        else:
            c.fill=mf(bg); c.font=Font(color="64748b")
        c.border=tb()

    # Recalc totals for just this new row
    marks=[ws.cell(new_row,c).value for c in range(4,last_date_col+1)
           if ws.cell(new_row,c).value in ("P","A")]
    tp=marks.count("P"); ta=marks.count("A")
    pct=round(tp/len(marks)*100) if marks else 0
    for col_i,val in [(last_date_col+1,tp),(last_date_col+2,ta),(last_date_col+3,f"{pct}%")]:
        cell=ws.cell(new_row,col_i,val)
        cell.alignment=Alignment(horizontal="center",vertical="center")
        cell.fill=mf("FFF2CC"); cell.border=tb()
        if col_i==last_date_col+1: cell.font=Font(bold=True,color="375623")
        elif col_i==last_date_col+2: cell.font=Font(bold=True,color="9C0006" if ta>0 else "375623")
        else:
            color="9C0006" if pct<75 else("375623" if pct==100 else "7F6000")
            cell.font=Font(bold=True,color=color)

    wb.save(REPORT_PATH)
    return {"ok":True,"sr":next_sr,"name":full_name,"enrollment":enrollment,"att":current_att}

# ─── ROUTES ───────────────────────────────────────────────────────────────────
@app.route("/")
def index(): return render_template_string(HTML)

@app.route("/data")
def data():
    if not os.path.exists(REPORT_PATH):
        return jsonify({"error":"Excel not found"})
    wb = openpyxl.load_workbook(REPORT_PATH, read_only=True, data_only=True)
    ws = wb.active
    all_rows = list(ws.rows)   # materialise all rows (safe in read_only)
    if len(all_rows) < 2:
        wb.close(); return jsonify({"headers":[],"rows":[]})
    headers = [str(c.value or "").replace("\n"," ").strip() for c in all_rows[1]]
    rows=[]
    for row in all_rows[2:]:
        vals=[c.value for c in row]
        if any(v is not None for v in vals): rows.append(vals)
    wb.close()
    return jsonify({"headers":headers,"rows":rows})

@app.route("/upload", methods=["POST"])
def upload():
    if "csv" not in request.files: return jsonify({"error":"No file uploaded."})
    f = request.files["csv"]
    if not f.filename.endswith(".csv"): return jsonify({"error":"Please upload a .csv file."})
    try:
        date_str,date_label,dur,dur_map,raw_dur = parse_zoom_csv(f.read())
        _last.update({"dur_map":dur_map,"raw_dur":raw_dur,"date_str":date_str,
                      "date_label":date_label,"meeting_dur":dur})
        return jsonify(update_excels(date_str,date_label,dur,dur_map,raw_dur))
    except Exception as e:
        return jsonify({"error":str(e)})

@app.route("/add-students", methods=["POST"])
def add_students():
    items = request.json.get("students",[])
    results=[]
    for item in items:
        if not item.get("full_name") or not item.get("enrollment"):
            results.append({"error":"Missing name or enrollment","zoom_name":item.get("zoom_name","")})
            continue
        res = add_student_to_excel(item["zoom_name"], item["full_name"], item["enrollment"])
        res["zoom_name"] = item["zoom_name"]
        results.append(res)
    return jsonify({"results":results})

@app.route("/add-holiday", methods=["POST"])
def add_holiday():
    data = request.json or {}
    date_iso = str(data.get("date","")).strip()
    if not date_iso:
        return jsonify({"error":"No date provided"})
    if not os.path.exists(REPORT_PATH):
        return jsonify({"error":"Attendance_Report.xlsx not found"})
    try:
        dt = datetime.strptime(date_iso, "%Y-%m-%d")
    except:
        return jsonify({"error":"Invalid date format"})
    date_str   = dt.strftime("%a\n%d-%b-%y")
    date_label = dt.strftime("%a %d-%b-%y")
    wb = openpyxl.load_workbook(REPORT_PATH)
    ws = wb.active
    for col in range(4, ws.max_column+1):
        v = str(ws.cell(2,col).value or "").replace("\n"," ")
        if date_label in v or date_str.replace("\n"," ") in v:
            wb.close(); return jsonify({"error":f"'{date_label}' already exists"})
    new_col = find_insert_col_for_date(ws, dt)
    ws.insert_cols(new_col)
    hcell = ws.cell(2, new_col, date_str)
    hcell.font = Font(bold=True, color="FFFFFF", size=9)
    hcell.fill = mf("374151")
    hcell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    hcell.border = tb()
    ws.column_dimensions[get_column_letter(new_col)].width = 10
    enroll_to_row = {}
    for ri in range(3, ws.max_row+1):
        e = ws.cell(ri,3).value
        if e: enroll_to_row[str(e)] = ri
    for s in all_students():
        row_idx = enroll_to_row.get(s[2])
        if not row_idx: continue
        c = ws.cell(row_idx, new_col, "H")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.font = Font(bold=True, color="7DD3FC", size=10)
        c.fill = mf("1E3A5F"); c.border = tb()
    last_dc = find_total_col(ws)
    recalc_totals(ws, 4, (last_dc-1) if last_dc else new_col)
    wb.save(REPORT_PATH)
    return jsonify({"ok":True, "date":date_label})

@app.route("/update-cell", methods=["POST"])
def update_cell():
    data = request.json or {}
    enrollment = str(data.get("enrollment","")).strip()
    col_header  = str(data.get("col_header","")).strip()
    new_val     = str(data.get("new_value","")).strip().upper()
    if new_val not in ("P","A"):
        return jsonify({"error":"Value must be P or A"})
    if not enrollment or not col_header:
        return jsonify({"error":"Missing enrollment or column header"})
    if not os.path.exists(REPORT_PATH):
        return jsonify({"error":"Excel not found"})
    wb = openpyxl.load_workbook(REPORT_PATH)
    ws = wb.active
    target_col = None
    for col in range(1, ws.max_column+1):
        h = str(ws.cell(2, col).value or "").replace("\n"," ").strip()
        if col_header in h or h == col_header:
            target_col = col; break
    if not target_col:
        wb.close(); return jsonify({"error":f"Column '{col_header}' not found"})
    target_row = None
    for row in range(3, ws.max_row+1):
        if str(ws.cell(row, 3).value or "").strip() == enrollment:
            target_row = row; break
    if not target_row:
        wb.close(); return jsonify({"error":f"Enrollment '{enrollment}' not found"})
    c = ws.cell(target_row, target_col, new_val)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.font = Font(bold=True, color="375623" if new_val=="P" else "9C0006", size=10)
    c.fill = mf("C6EFCE" if new_val=="P" else "FFC7CE"); c.border = tb()
    total_p_col = find_total_col(ws)
    if total_p_col:
        first_dc, last_dc = 4, total_p_col-1
        marks = [ws.cell(target_row,cc).value for cc in range(first_dc, last_dc+1)
                 if ws.cell(target_row,cc).value in ("P","A")]
        if marks:
            tp=marks.count("P"); ta=marks.count("A"); pct=round(tp/len(marks)*100)
            for col_i,val in [(total_p_col,tp),(total_p_col+1,ta),(total_p_col+2,f"{pct}%")]:
                cell=ws.cell(target_row,col_i,val)
                cell.alignment=Alignment(horizontal="center",vertical="center")
                cell.fill=mf("FFF2CC"); cell.border=tb()
                if col_i==total_p_col: cell.font=Font(bold=True,color="375623")
                elif col_i==total_p_col+1: cell.font=Font(bold=True,color="9C0006" if ta>0 else "375623")
                else:
                    color="9C0006" if pct<75 else("375623" if pct==100 else "7F6000")
                    cell.font=Font(bold=True,color=color)
    wb.save(REPORT_PATH)
    return jsonify({"ok":True})

@app.route("/delete-column", methods=["POST"])
def delete_column():
    data = request.json or {}
    col_header = str(data.get("col_header","")).strip()
    if not col_header:
        return jsonify({"error":"No column header provided"})
    if not os.path.exists(REPORT_PATH):
        return jsonify({"error":"Excel not found"})
    wb = openpyxl.load_workbook(REPORT_PATH)
    ws = wb.active
    target_col = None
    for col in range(1, ws.max_column+1):
        h = str(ws.cell(2,col).value or "").replace("\n"," ").strip()
        if col_header in h or h == col_header:
            target_col = col; break
    if not target_col:
        wb.close(); return jsonify({"error":f"Column '{col_header}' not found"})
    ws.delete_cols(target_col)
    # Recalculate totals after deletion
    last_dc = find_total_col(ws)
    if last_dc and last_dc > 4:
        recalc_totals(ws, 4, last_dc-1)
    wb.save(REPORT_PATH)
    # Also remove same-date sheet from Cheating_Alert if it exists
    if os.path.exists(CHEAT_PATH):
        try:
            wb2 = openpyxl.load_workbook(CHEAT_PATH)
            for sname in list(wb2.sheetnames):
                if col_header[:10] in sname or sname in col_header:
                    del wb2[sname]
            wb2.save(CHEAT_PATH)
        except: pass
    return jsonify({"ok":True,"deleted":col_header})

@app.route("/unmatched-data")
def unmatched_data_route():
    if not os.path.exists(UNMATCHED_FILE):
        return jsonify({"entries":[],"count":0})
    try: entries = json.load(open(UNMATCHED_FILE))
    except: entries = []
    # Return only still-unresolved names; refresh their suggestions
    active = []
    for e in entries:
        if resolve(e.get("name","")) is None:
            e["suggestion"] = find_close_match(e.get("name",""))
            active.append(e)
    # Sort by date desc then name
    active.sort(key=lambda x: (x.get("date",""), x.get("name","")), reverse=True)
    return jsonify({"entries":active,"count":len(active)})

@app.route("/report-data")
def report_data():
    if not os.path.exists(REPORT_PATH):
        return jsonify({"error":"Excel not found"})
    wb = openpyxl.load_workbook(REPORT_PATH, read_only=True, data_only=True)
    ws = wb.active
    all_rows = list(ws.rows)
    wb.close()
    if len(all_rows) < 2:
        return jsonify({"sessions":[],"holidays":[],"at_risk":[],"perfect":[],
                        "total_students":0,"total_sessions":0,"total_holidays":0,"avg_pct":0})
    hdrs = [str(c.value or "").replace("\n"," ").strip() for c in all_rows[1]]
    date_cols = [i for i,h in enumerate(hdrs)
                 if i>=3 and h and "Total" not in h and h!="%"
                 and h not in ("Sr.No","Full Name","Enrollment No")]
    total_p_i = next((i for i,h in enumerate(hdrs) if "Total P" in h), None)
    total_a_i = next((i for i,h in enumerate(hdrs) if "Total A" in h), None)
    pct_i     = next((i for i,h in enumerate(hdrs) if h=="%"), None)
    data_rows = [[c.value for c in row] for row in all_rows[2:]
                 if any(c.value is not None for c in row)]
    session_cols, holiday_cols = [], []
    for ci in date_cols:
        vals = [r[ci] for r in data_rows if len(r)>ci]
        hc = sum(1 for v in vals if v=="H")
        (holiday_cols if vals and hc/len(vals)>0.5 else session_cols).append(ci)
    sessions = []
    for ci in session_cols:
        present = sum(1 for r in data_rows if len(r)>ci and r[ci]=="P")
        absent  = sum(1 for r in data_rows if len(r)>ci and r[ci]=="A")
        total   = present+absent
        sessions.append({"date":hdrs[ci],"present":present,"absent":absent,
                         "total":total,"pct":round(present/total*100) if total else 0})
    at_risk, perfect, all_pcts = [], [], []
    for r in data_rows:
        name   = r[1] if len(r)>1 else None
        enroll = r[2] if len(r)>2 else None
        if not name: continue
        try: pct=int(str(r[pct_i] if pct_i and len(r)>pct_i else "0").replace("%",""))
        except: pct=0
        tp=r[total_p_i] if total_p_i and len(r)>total_p_i else 0
        ta=r[total_a_i] if total_a_i and len(r)>total_a_i else 0
        if (tp or 0)+(ta or 0)==0: continue
        all_pcts.append(pct)
        e={"name":str(name),"enroll":str(enroll or ""),"tp":tp or 0,"ta":ta or 0,"pct":pct}
        if pct<75:  at_risk.append(e)
        if pct==100: perfect.append(e)
    avg_pct=round(sum(all_pcts)/len(all_pcts)) if all_pcts else 0
    return jsonify({"sessions":sessions,"holidays":[hdrs[i] for i in holiday_cols],
                    "total_students":len(all_pcts),"total_sessions":len(session_cols),
                    "total_holidays":len(holiday_cols),"avg_pct":avg_pct,
                    "at_risk":sorted(at_risk,key=lambda x:x["pct"]),"perfect":perfect})

@app.route("/download/<kind>")
def download(kind):
    paths={"attendance":REPORT_PATH,"cheating":CHEAT_PATH}
    names={"attendance":"Attendance_Report.xlsx","cheating":"Cheating_Alert.xlsx"}
    p=paths.get(kind)
    if not p or not os.path.exists(p): return "File not found",404
    return send_file(p,as_attachment=True,download_name=names[kind])

@app.route("/status")
def status():
    info={}
    for key,path in [("attendance",REPORT_PATH),("cheating",CHEAT_PATH)]:
        if os.path.exists(path):
            st=os.stat(path)
            d={"exists":True,"size":f"{st.st_size//1024} KB",
               "modified":datetime.fromtimestamp(st.st_mtime).strftime("%d %b %Y, %I:%M %p")}
            if key=="attendance":
                try:
                    wb=openpyxl.load_workbook(path,read_only=True); ws=wb.active
                    sc=sum(1 for c in range(4,ws.max_column+1)
                           if ws.cell(2,c).value and "Total" not in str(ws.cell(2,c).value))
                    d["sessions"]=sc; d["students"]=ws.max_row-2; wb.close()
                except: pass
            info[key]=d
        else: info[key]={"exists":False}
    return jsonify(info)

@app.route("/duration-data")
def duration_data():
    if not os.path.exists(CHEAT_PATH):
        return jsonify({"error":"Cheating_Alert.xlsx not found"})
    wb = openpyxl.load_workbook(CHEAT_PATH, read_only=True, data_only=True)
    result = []
    # Collect from "All Students Duration" sheet (original builder)
    if "All Students Duration" in wb.sheetnames:
        ws = wb["All Students Duration"]
        all_rows = list(ws.rows)
        if len(all_rows) >= 2:
            hdrs = [str(c.value or "").strip() for c in all_rows[1]]
            date_cols = hdrs[3:]  # column names after Sr/Name/Enroll
            for row in all_rows[2:]:
                vals = [c.value for c in row]
                while len(vals) < len(hdrs): vals.append(0)
                if not vals[1]: continue
                mins = [int(vals[3+i] or 0) for i in range(len(date_cols))]
                result.append({
                    "sr": vals[0], "name": vals[1], "enroll": vals[2],
                    "mins": mins
                })
            wb.close()
            return jsonify({"headers": date_cols, "rows": result})
    wb.close()
    return jsonify({"headers": [], "rows": []})

@app.route("/cheat-data")
def cheat_data():
    if not os.path.exists(CHEAT_PATH):
        return jsonify({"error":"Cheating_Alert.xlsx not found"})
    wb = openpyxl.load_workbook(CHEAT_PATH, read_only=True, data_only=True)
    combined = []
    SKIP_SHEETS = {"Index", "All Students Duration"}
    for sname in wb.sheetnames:
        if sname in SKIP_SHEETS: continue
        ws  = wb[sname]
        all_rows = list(ws.rows)
        if len(all_rows) < 3: continue

        # Detect sheet type by reading header row (row index 1)
        hdr = [str(c.value or "").strip() for c in all_rows[1]]
        while len(hdr) < 7: hdr.append("")
        # Per-session sheets have "Minutes" and "Marked" headers
        # Original sheet ("Suspicious Short Attendance") has date-named minute columns
        is_per_session = hdr[4] in ("Marked", "marked")

        for row in all_rows[2:]:
            vals = [c.value for c in row]
            while len(vals) < 7: vals.append(None)
            if not any(v is not None for v in vals): continue
            first = str(vals[0] or "").strip()
            if first.lower().startswith("no suspicious"): continue
            if first in ("Sr.No", "#", ""): continue

            if is_per_session:
                # cols: Sr, Name, Enroll, Minutes, Marked, Threshold, Flag
                combined.append({
                    "session": sname,
                    "sr":      vals[0],
                    "name":    vals[1],
                    "enroll":  vals[2],
                    "mins":    vals[3],
                    "marked":  vals[4],
                    "flag":    vals[6],
                })
            else:
                # Original format: Sr, Name, Enroll, Day1min, Day2min, Day3min, Flag
                # Summarise mins as the smallest non-zero value (most suspicious)
                day_mins = [v for v in vals[3:6] if isinstance(v,(int,float)) and v>0]
                mins_display = min(day_mins) if day_mins else 0
                combined.append({
                    "session": sname,
                    "sr":      vals[0],
                    "name":    vals[1],
                    "enroll":  vals[2],
                    "mins":    mins_display,
                    "marked":  "—",
                    "flag":    vals[6],
                })
    wb.close()
    # Sort by session then student name
    combined.sort(key=lambda x: (str(x["session"]), str(x["name"] or "")))
    return jsonify({"rows": combined})

# ─── HTML ─────────────────────────────────────────────────────────────────────
HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>TBS Attendance Manager</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'Segoe UI',system-ui,sans-serif;background:#0f172a;color:#e2e8f0;min-height:100vh}

/* ── Header ── */
.hdr{background:#0f172a;border-bottom:1px solid #1e3a5f;padding:0 28px;height:58px;
     display:flex;align-items:center;gap:16px;position:sticky;top:0;z-index:100;
     box-shadow:0 2px 16px rgba(0,0,0,.5)}
.hdr-logo{display:flex;align-items:center;gap:11px;text-decoration:none}
.hdr-icon{width:36px;height:36px;background:linear-gradient(135deg,#1a56db,#38bdf8);
          border-radius:9px;display:flex;align-items:center;justify-content:center;
          font-size:18px;flex-shrink:0;box-shadow:0 0 12px rgba(26,86,219,.4)}
.hdr h1{font-size:16px;font-weight:700;color:#f1f5f9;letter-spacing:-.01em}
.hdr-divider{width:1px;height:24px;background:#1e3a5f;margin:0 4px}
.hdr-sub{font-size:11px;color:#475569;font-weight:500}
.hdr-actions{margin-left:auto;display:flex;gap:8px;align-items:center}

/* ── Buttons ── */
.btn{display:inline-flex;align-items:center;gap:7px;padding:9px 18px;border-radius:8px;
     font-size:13px;font-weight:600;cursor:pointer;border:none;transition:all .15s;white-space:nowrap}
.btn-primary{background:#1a56db;color:#fff}.btn-primary:hover:not(:disabled){background:#1d4ed8}
.btn-green{background:#16a34a;color:#fff}.btn-green:hover{background:#15803d}
.btn-orange{background:#ea580c;color:#fff}.btn-orange:hover{background:#c2410c}
.btn-ghost{background:rgba(255,255,255,.1);color:#fff;border:1px solid rgba(255,255,255,.2)}
.btn-ghost:hover{background:rgba(255,255,255,.18)}
.btn:disabled{opacity:.5;cursor:not-allowed}
.btn-sm{padding:6px 13px;font-size:12px}

/* ── Layout ── */
.page{display:flex;height:calc(100vh - 62px)}
.sidebar{width:340px;flex-shrink:0;background:#1e293b;border-right:1px solid #334155;
         overflow-y:auto;padding:20px}
.sidebar::-webkit-scrollbar{width:4px}
.sidebar::-webkit-scrollbar-thumb{background:#334155;border-radius:2px}
.main{flex:1;overflow:hidden;display:flex;flex-direction:column}

/* ── Cards ── */
.card{background:#263447;border:1px solid #334155;border-radius:12px;padding:18px;margin-bottom:14px}
.card-title{font-size:11px;font-weight:700;color:#94a3b8;text-transform:uppercase;
            letter-spacing:.06em;margin-bottom:12px;display:flex;align-items:center;gap:6px}

/* ── File row ── */
.file-row{display:flex;align-items:center;gap:10px;padding:10px;background:#0f172a;
          border-radius:8px;margin-bottom:8px}
.file-row:last-child{margin-bottom:0}
.ficon{width:34px;height:34px;border-radius:7px;display:flex;align-items:center;
       justify-content:center;font-size:17px;flex-shrink:0}
.fg{background:rgba(22,163,74,.2)}.fo{background:rgba(234,88,12,.2)}
.finfo{flex:1;min-width:0}
.fname{font-size:12px;font-weight:600;color:#e2e8f0}
.fmeta{font-size:11px;color:#64748b;margin-top:2px;line-height:1.4}
.dot-g{color:#4ade80}.dot-r{color:#f87171}

/* ── Upload zone ── */
.drop-zone{border:2px dashed #334155;border-radius:10px;padding:24px 16px;text-align:center;
           cursor:pointer;transition:all .2s;position:relative;margin-bottom:10px}
.drop-zone:hover,.drop-zone.over{border-color:#1a56db;background:rgba(26,86,219,.07)}
.drop-zone input{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%}
.drop-zone h3{font-size:13px;font-weight:600;margin:8px 0 4px}
.drop-zone p{font-size:11px;color:#64748b}
.drop-icon{font-size:30px}
.chosen{display:none;align-items:center;gap:8px;background:#0f172a;border-radius:7px;
        padding:8px 10px;margin-bottom:10px;font-size:12px}
.chosen.show{display:flex}
.chosen span{color:#38bdf8;font-weight:500;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}

/* ── Status box ── */
.sbox{border-radius:8px;padding:11px 14px;font-size:12px;margin-top:10px;display:none;line-height:1.5}
.sbox.show{display:block}
.sbox-ok{background:rgba(22,163,74,.15);border:1px solid rgba(22,163,74,.3);color:#86efac}
.sbox-err{background:rgba(220,38,38,.15);border:1px solid rgba(220,38,38,.3);color:#fca5a5}
.sbox-wait{background:rgba(26,86,219,.15);border:1px solid rgba(26,86,219,.3);color:#93c5fd}

/* ── Stats strip ── */
.stats-strip{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px}
.chip{padding:5px 12px;border-radius:6px;font-size:12px;font-weight:600}
.ch-b{background:rgba(26,86,219,.2);color:#60a5fa;border:1px solid rgba(26,86,219,.25)}
.ch-g{background:rgba(22,163,74,.2);color:#4ade80;border:1px solid rgba(22,163,74,.25)}
.ch-r{background:rgba(220,38,38,.2);color:#f87171;border:1px solid rgba(220,38,38,.25)}
.ch-y{background:rgba(234,179,8,.15);color:#facc15;border:1px solid rgba(234,179,8,.2)}
.prog-wrap{background:#0f172a;border-radius:99px;height:8px;overflow:hidden}
.prog-bar{height:100%;border-radius:99px;background:linear-gradient(90deg,#1a56db,#38bdf8);transition:width .5s}
.prog-lbl{font-size:11px;color:#64748b;margin-top:5px}

/* ── Flags mini list ── */
.flag-list{max-height:130px;overflow-y:auto;margin-top:8px}
.flag-list::-webkit-scrollbar{width:3px}
.flag-list::-webkit-scrollbar-thumb{background:#334155}
.flag-item{display:flex;align-items:flex-start;gap:8px;padding:6px 0;
           border-bottom:1px solid #1e293b;font-size:11px}
.flag-item:last-child{border-bottom:none}
.badge-red{background:#7f1d1d;color:#fca5a5;padding:1px 6px;border-radius:4px;
           font-size:10px;font-weight:700;white-space:nowrap}

/* ── Table wrapper ── */
.tbar{display:flex;align-items:center;gap:0;padding:0 18px;
      border-bottom:1px solid #334155;background:#1a2744;flex-shrink:0;min-height:52px}
.tbar-meta{font-size:12px;color:#64748b}
.tabs{display:flex;gap:0;height:52px;align-items:stretch}
.tab{background:none;border:none;color:#64748b;font-size:13px;font-weight:600;
     padding:0 20px;cursor:pointer;border-bottom:3px solid transparent;
     transition:all .15s;white-space:nowrap;display:flex;align-items:center;gap:7px}
.tab:hover{color:#cbd5e1;background:rgba(255,255,255,.04)}
.tab.active{color:#60a5fa;border-bottom-color:#1a56db;background:rgba(26,86,219,.07)}
.search-wrap{margin-left:auto;position:relative}
.search-wrap input{background:#0f172a;border:1px solid #334155;border-radius:8px;
                   padding:7px 12px 7px 32px;color:#e2e8f0;font-size:12px;width:200px;outline:none}
.search-wrap input:focus{border-color:#1a56db}
.search-wrap::before{content:"🔍";position:absolute;left:9px;top:50%;transform:translateY(-50%);
                     font-size:13px;pointer-events:none}

.tbl-wrap{flex:1;overflow:auto;position:relative}
.tbl-wrap::-webkit-scrollbar{width:6px;height:6px}
.tbl-wrap::-webkit-scrollbar-track{background:#0f172a}
.tbl-wrap::-webkit-scrollbar-thumb{background:#334155;border-radius:3px}

table#at{border-collapse:collapse;width:max-content;min-width:100%}
table#at thead tr th{
  background:#1a2744;color:#94a3b8;font-size:11px;font-weight:700;
  text-transform:uppercase;padding:10px 14px;text-align:center;
  border-bottom:2px solid #334155;white-space:nowrap;position:sticky;z-index:10}
table#at thead tr.wk-row th{
  top:0;height:22px;box-sizing:border-box;padding:4px 14px;font-size:10px;
  color:#60a5fa;border-bottom:1px solid #334155;background:#16213a}
table#at thead tr.col-row th{top:23px}
table#at tbody tr:hover td{background:rgba(255,255,255,.03)!important}
table#at td{padding:8px 14px;border-bottom:1px solid #1e293b;font-size:12px;
            text-align:center;white-space:nowrap}

/* sticky first 3 cols */
table#at th:nth-child(1),table#at td:nth-child(1){position:sticky;left:0;z-index:5;min-width:52px}
table#at th:nth-child(2),table#at td:nth-child(2){position:sticky;left:52px;z-index:5;
  min-width:210px;text-align:left!important}
table#at th:nth-child(3),table#at td:nth-child(3){position:sticky;left:262px;z-index:5;min-width:130px}

/* thead sticky cols need higher z-index */
table#at thead th:nth-child(1),table#at thead th:nth-child(2),
table#at thead th:nth-child(3){z-index:20}

.cell-p{background:#14532d!important;color:#86efac;font-weight:700;border-radius:4px}
.cell-a{background:#450a0a!important;color:#fca5a5;font-weight:700;border-radius:4px}
.col-del-btn{position:absolute;bottom:3px;left:50%;transform:translateX(-50%);
             font-size:9px;color:#475569;cursor:pointer;padding:1px 5px;border-radius:3px;
             background:rgba(220,38,38,.0);transition:all .15s;white-space:nowrap}
.col-del-btn:hover{background:rgba(220,38,38,.8);color:#fff}
.cell-dash{color:#334155}
.cell-h{background:#1e3a5f!important;color:#7dd3fc;font-weight:700;border-radius:4px}
.editable-att{cursor:pointer;transition:filter .1s,transform .1s}
.editable-att:hover{filter:brightness(1.4);transform:scale(1.08)}
.pct-high{color:#4ade80;font-weight:700}
.pct-mid{color:#facc15;font-weight:700}
.pct-low{color:#f87171;font-weight:700}

.tbl-loading{display:flex;align-items:center;justify-content:center;height:200px;
             color:#64748b;font-size:14px;gap:10px}

/* ── Modal ── */
.modal-bg{position:fixed;inset:0;background:rgba(0,0,0,.7);z-index:200;
          display:flex;align-items:center;justify-content:center;padding:20px;
          opacity:0;pointer-events:none;transition:opacity .2s}
.modal-bg.open{opacity:1;pointer-events:all}
.modal{background:#1e293b;border:1px solid #334155;border-radius:16px;
       width:100%;max-width:620px;max-height:80vh;display:flex;flex-direction:column;
       transform:translateY(20px);transition:transform .2s}
.modal-bg.open .modal{transform:translateY(0)}
.modal-hdr{padding:20px 24px 16px;border-bottom:1px solid #334155;flex-shrink:0}
.modal-hdr h2{font-size:16px;font-weight:700;margin-bottom:4px}
.modal-hdr p{font-size:12px;color:#94a3b8}
.modal-body{flex:1;overflow-y:auto;padding:16px 24px}
.modal-body::-webkit-scrollbar{width:4px}
.modal-body::-webkit-scrollbar-thumb{background:#334155}
.modal-foot{padding:16px 24px;border-top:1px solid #334155;display:flex;
            gap:10px;justify-content:flex-end;flex-shrink:0}

.stu-card{background:#0f172a;border:1px solid #334155;border-radius:10px;
          padding:14px;margin-bottom:12px}
.stu-card:last-child{margin-bottom:0}
.stu-zoom{font-size:12px;color:#94a3b8;margin-bottom:10px}
.stu-zoom strong{color:#38bdf8}
.stu-zoom span{background:#1e293b;padding:2px 8px;border-radius:4px;font-size:11px}
.stu-inputs{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.stu-inputs label{display:flex;flex-direction:column;gap:5px;font-size:11px;
                  font-weight:600;color:#94a3b8;text-transform:uppercase;letter-spacing:.05em}
.stu-inputs input{background:#1e293b;border:1px solid #334155;border-radius:7px;
                  padding:8px 10px;color:#e2e8f0;font-size:13px;outline:none}
.stu-inputs input:focus{border-color:#1a56db}
.skip-check{display:flex;align-items:center;gap:6px;margin-top:8px;
            font-size:11px;color:#64748b;cursor:pointer}
.skip-check input{cursor:pointer}

/* ── Cheating table ── */
table#ct{border-collapse:collapse;width:100%}
table#ct thead th{background:#1a0a0a;color:#fca5a5;font-size:11px;font-weight:700;
  text-transform:uppercase;padding:10px 14px;text-align:left;
  border-bottom:2px solid #7f1d1d;white-space:nowrap;position:sticky;top:0;z-index:10}
table#ct tbody tr:hover td{background:rgba(255,50,50,.04)!important}
table#ct td{padding:9px 14px;border-bottom:1px solid #1e293b;font-size:12px}
.ct-session{background:#1e293b;color:#60a5fa;padding:2px 8px;border-radius:5px;
            font-size:11px;font-weight:600;white-space:nowrap}
.ct-mins{background:#7f1d1d;color:#fca5a5;padding:2px 8px;border-radius:5px;
         font-size:11px;font-weight:700;white-space:nowrap}
.ct-flag{color:#fbbf24;font-size:11px;font-style:italic}
.ct-absent{color:#64748b;font-size:11px}
.cheat-banner{display:flex;align-items:center;gap:12px;padding:12px 18px;
              background:rgba(127,29,29,.2);border-bottom:1px solid #7f1d1d;
              font-size:13px;color:#fca5a5;flex-shrink:0}
.cheat-count{background:#7f1d1d;color:#fca5a5;padding:3px 10px;border-radius:6px;
             font-weight:700;font-size:12px}

/* ── Duration table ── */
table#dt{border-collapse:collapse;width:max-content;min-width:100%}
table#dt thead th{background:#0c1a2e;color:#7dd3fc;font-size:11px;font-weight:700;
  text-transform:uppercase;padding:10px 14px;text-align:center;
  border-bottom:2px solid #1e3a5f;white-space:nowrap;position:sticky;top:0;z-index:10}
table#dt thead th:nth-child(1),table#dt td:nth-child(1){position:sticky;left:0;z-index:5;min-width:52px;background:inherit}
table#dt thead th:nth-child(2),table#dt td:nth-child(2){position:sticky;left:52px;z-index:5;min-width:210px;text-align:left!important;background:inherit}
table#dt thead th:nth-child(3),table#dt td:nth-child(3){position:sticky;left:262px;z-index:5;min-width:130px;background:inherit}
table#dt thead th:nth-child(1),table#dt thead th:nth-child(2),table#dt thead th:nth-child(3){z-index:20}
table#dt tbody tr:hover td{filter:brightness(1.15)}
table#dt td{padding:8px 14px;border-bottom:1px solid #1e293b;font-size:12px;text-align:center;white-space:nowrap}
.dur-high{background:#14532d!important;color:#86efac;font-weight:700;border-radius:4px}
.dur-mid{background:#713f12!important;color:#fde68a;font-weight:700;border-radius:4px}
.dur-low{background:#450a0a!important;color:#fca5a5;font-weight:700;border-radius:4px}
.dur-zero{color:#334155}
.dur-banner{display:flex;align-items:center;gap:12px;padding:10px 18px;
            background:rgba(14,42,71,.4);border-bottom:1px solid #1e3a5f;
            font-size:12px;color:#7dd3fc;flex-shrink:0}

/* ── Help modal styles ── */
.help-steps{padding:4px 0}
.help-step{display:flex;gap:16px;padding:16px 24px;border-bottom:1px solid #1e293b}
.help-step:last-child{border-bottom:none}
.step-num{width:30px;height:30px;border-radius:50%;background:linear-gradient(135deg,#1a56db,#38bdf8);
          color:#fff;font-size:13px;font-weight:800;display:flex;align-items:center;
          justify-content:center;flex-shrink:0;margin-top:2px}
.step-body{flex:1}
.step-title{font-size:14px;font-weight:700;color:#e2e8f0;margin-bottom:6px}
.step-desc{font-size:12px;color:#94a3b8;line-height:1.6}
.step-desc strong{color:#cbd5e1}
.step-desc code{background:#1e293b;padding:1px 6px;border-radius:4px;
                font-size:11px;color:#38bdf8;font-family:monospace}
.example-box{background:#0f172a;border:1px solid #334155;border-radius:8px;
             padding:10px 14px;margin:10px 0;font-size:12px;color:#94a3b8;line-height:1.8}
.help-grid{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:10px}
.help-grid-item{background:#0f172a;border:1px solid #334155;border-radius:8px;
                padding:10px 12px;font-size:12px;color:#94a3b8;line-height:1.5}
.hgi-icon{font-size:18px;display:block;margin-bottom:4px}
.tag-p{background:#14532d;color:#86efac;padding:1px 8px;border-radius:4px;
       font-weight:700;font-size:11px}
.tag-a{background:#450a0a;color:#fca5a5;padding:1px 8px;border-radius:4px;
       font-weight:700;font-size:11px}
.qref-grid{display:flex;flex-direction:column;gap:6px}
.qref-row{display:flex;gap:12px;align-items:center;font-size:12px}
.qref-key{color:#64748b;width:200px;flex-shrink:0}
.qref-val{color:#cbd5e1;font-weight:500}

/* ── Report tab ── */
.rep-grid{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.rep-card{background:#263447;border:1px solid #334155;border-radius:10px;
          padding:14px 18px;min-width:100px;text-align:center;flex:1}
.rep-card-val{font-size:28px;font-weight:800;color:#e2e8f0;line-height:1}
.rep-card-lbl{font-size:11px;color:#64748b;margin-top:4px;font-weight:500;text-transform:uppercase}
.rep-section{background:#1e293b;border:1px solid #334155;border-radius:10px;padding:16px}
.rep-section-title{font-size:11px;font-weight:700;color:#94a3b8;text-transform:uppercase;
                   letter-spacing:.06em;margin-bottom:12px}
.rep-tbl{width:100%;border-collapse:collapse}
.rep-tbl th{background:#0f172a;color:#64748b;font-size:10px;font-weight:700;text-transform:uppercase;
            padding:7px 10px;border-bottom:1px solid #334155;letter-spacing:.05em}
.rep-tbl td{padding:6px 10px;border-bottom:1px solid #1e293b;font-size:12px}
.rep-tbl tbody tr:hover td{background:rgba(255,255,255,.03)!important}
.rep-scroll{max-height:220px;overflow-y:auto}
.rep-scroll::-webkit-scrollbar{width:3px}
.rep-scroll::-webkit-scrollbar-thumb{background:#334155}
/* ── Suggestion box ── */
.sug-box{background:#0d2218;border:1px solid #166534;border-radius:8px;
         padding:10px 12px;margin-bottom:10px;display:flex;align-items:center;
         gap:8px;flex-wrap:wrap}
.sug-box-lbl{font-size:11px;font-weight:700;color:#4ade80}
.sug-name{color:#86efac;font-weight:600;font-size:13px}
.sug-enroll{color:#64748b;font-size:11px}
.sug-btn{background:#166534;color:#bbf7d0;border:none;border-radius:5px;
         padding:4px 12px;font-size:11px;cursor:pointer;font-weight:600;
         margin-left:auto;white-space:nowrap}
.sug-btn:hover{background:#15803d}

/* ── Spinner ── */
.spin{width:14px;height:14px;border:2px solid rgba(255,255,255,.3);
      border-top-color:#fff;border-radius:50%;animation:sp .7s linear infinite}
@keyframes sp{to{transform:rotate(360deg)}}

/* ── Toast ── */
.toast{position:fixed;bottom:20px;right:20px;background:#1e293b;border:1px solid #334155;
       border-radius:10px;padding:12px 16px;font-size:13px;color:#e2e8f0;
       box-shadow:0 8px 32px rgba(0,0,0,.5);transform:translateY(60px);opacity:0;
       transition:all .25s;z-index:300;max-width:300px}
.toast.show{transform:translateY(0);opacity:1}
.toast-ok{border-left:3px solid #4ade80}
.toast-err{border-left:3px solid #f87171}
</style>
</head>
<body>

<!-- HEADER -->
<div class="hdr">
  <div class="hdr-logo">
    <div class="hdr-icon">📋</div>
    <h1>TBS Attendance Manager</h1>
  </div>
  <div class="hdr-divider"></div>
  <span class="hdr-sub">Mobile App Development &nbsp;·&nbsp; Zoom Tracker</span>
  <div class="hdr-actions">
    <button class="btn btn-sm" style="background:#166534;color:#bbf7d0;border:1px solid #166534"
            onclick="dl('attendance')">⬇ Attendance</button>
    <button class="btn btn-sm" style="background:#7c2d12;color:#fed7aa;border:1px solid #7c2d12"
            onclick="dl('cheating')">⬇ Cheating</button>
    <button class="btn btn-sm" style="background:#1e293b;color:#94a3b8;border:1px solid #334155"
            onclick="openHelp()">❓ Help</button>
  </div>
</div>

<!-- PAGE -->
<div class="page">

  <!-- SIDEBAR -->
  <div class="sidebar">

    <!-- File status -->
    <div class="card">
      <div class="card-title">📁 Excel Files</div>
      <div class="file-row">
        <div class="ficon fg">📗</div>
        <div class="finfo">
          <div class="fname">Attendance_Report.xlsx</div>
          <div class="fmeta" id="attMeta">Loading…</div>
        </div>
      </div>
      <div class="file-row">
        <div class="ficon fo">📙</div>
        <div class="finfo">
          <div class="fname">Cheating_Alert.xlsx</div>
          <div class="fmeta" id="cheatMeta">Loading…</div>
        </div>
      </div>
    </div>

    <!-- Upload -->
    <div class="card">
      <div class="card-title">📤 Upload New CSV</div>
      <div class="drop-zone" id="dz">
        <input type="file" id="csvFile" accept=".csv" onchange="onFilePick(this)">
        <div class="drop-icon">☁️</div>
        <h3>Drag & drop Zoom CSV</h3>
        <p>or click to browse</p>
      </div>
      <div class="chosen" id="chosen">
        📄 <span id="fname">—</span>
        <span style="color:#64748b;margin-left:auto;flex-shrink:0" id="fsize">—</span>
      </div>
      <button class="btn btn-primary" style="width:100%;justify-content:center"
              id="upBtn" disabled onclick="doUpload()">
        <span id="upTxt">⚡ Process & Update Excel</span>
      </button>
      <div class="sbox" id="sbox"></div>
    </div>

    <!-- Holiday marker -->
    <div class="card">
      <div class="card-title">🏖 Mark Holiday</div>
      <div style="font-size:11px;color:#64748b;margin-bottom:10px;line-height:1.5">
        Saturday, Sunday or any holiday — all students get
        <span style="background:#1e3a5f;color:#7dd3fc;padding:1px 7px;border-radius:4px;font-weight:700;font-size:11px">H</span>
        (not counted as Absent)
      </div>
      <input type="date" id="holidayDate"
        style="width:100%;background:#0f172a;border:1px solid #334155;border-radius:8px;
               padding:8px 10px;color:#e2e8f0;font-size:13px;outline:none;margin-bottom:8px">
      <button class="btn btn-ghost" style="width:100%;justify-content:center" id="holBtn" onclick="doHoliday()">
        🏖 Add as Holiday
      </button>
      <div class="sbox" id="holBox"></div>
    </div>

    <!-- Unmatched names -->
    <div class="card">
      <div class="card-title" style="justify-content:space-between">
        👤 Unmatched Zoom Names
        <span id="unmBadge" style="display:none;background:#ef4444;color:#fff;
              border-radius:99px;padding:1px 8px;font-size:10px;font-weight:700"></span>
      </div>
      <div id="unmSummary" style="font-size:11px;color:#64748b;margin-bottom:10px;line-height:1.5">
        Loading…
      </div>
      <button class="btn btn-ghost btn-sm" style="width:100%;justify-content:center"
              id="reviewBtn" onclick="openUnmatched()">
        📋 Review &amp; Add Students
      </button>
    </div>

    <!-- Last upload stats -->
    <div class="card" id="statsCard" style="display:none">
      <div class="card-title">📈 Last Session</div>
      <div class="stats-strip" id="statsChips"></div>
      <div class="prog-wrap"><div class="prog-bar" id="progBar" style="width:0%"></div></div>
      <div class="prog-lbl" id="progLbl"></div>
      <div id="flagsArea" style="margin-top:12px"></div>
    </div>

  </div>

  <!-- MAIN TABLE -->
  <div class="main">
    <div class="tbar">
      <!-- Tabs -->
      <div class="tabs">
        <button class="tab active" id="tabAtt" onclick="switchTab('att')">📊 Attendance Register</button>
        <button class="tab" id="tabCheat" onclick="switchTab('cheat')">🚨 Cheating Alert</button>
        <button class="tab" id="tabDur" onclick="switchTab('dur')">⏱ Session Minutes</button>
        <button class="tab" id="tabRep" onclick="switchTab('rep')">📋 Report</button>
      </div>
      <div class="tbar-meta" id="tblMeta" style="margin-left:16px">Loading…</div>
      <div class="search-wrap" id="searchWrap">
        <input type="text" id="searchBox" placeholder="Search student name…" oninput="filterTable(this.value)">
      </div>
      <div class="search-wrap" id="cheatSearchWrap" style="display:none">
        <input type="text" id="cheatSearchBox" placeholder="Search student name…" oninput="filterCheat(this.value)">
      </div>
      <div class="search-wrap" id="durSearchWrap" style="display:none">
        <input type="text" id="durSearchBox" placeholder="Search student name…" oninput="filterDur(this.value)">
      </div>
    </div>

    <!-- Attendance table view -->
    <div id="viewAtt" class="tbl-wrap">
      <div class="tbl-loading" id="tblLoading">
        <div class="spin"></div> Loading attendance data…
      </div>
      <table id="at" style="display:none"></table>
    </div>

    <!-- Cheating alert view -->
    <div id="viewCheat" class="tbl-wrap" style="display:none">
      <div class="tbl-loading" id="cheatLoading">
        <div class="spin"></div> Loading cheating data…
      </div>
      <table id="ct" style="display:none"></table>
    </div>

    <!-- Duration / minutes view -->
    <div id="viewDur" class="tbl-wrap" style="display:none">
      <div class="tbl-loading" id="durLoading">
        <div class="spin"></div> Loading session minutes…
      </div>
      <table id="dt" style="display:none"></table>
    </div>

    <!-- Report view -->
    <div id="viewRep" class="tbl-wrap" style="display:none;overflow-y:auto">
      <div class="tbl-loading" id="repLoading">
        <div class="spin"></div> Generating report…
      </div>
      <div id="repContent" style="display:none;padding:20px"></div>
    </div>
  </div>

</div>

<!-- NEW STUDENT MODAL -->
<div class="modal-bg" id="modalBg">
  <div class="modal">
    <div class="modal-hdr">
      <h2>⚠️ New Students Detected</h2>
      <p>These names attended the session but are <strong>not in your student list</strong>. Fill in their details to add them — or skip.</p>
    </div>
    <div class="modal-body" id="modalBody"></div>
    <div class="modal-foot">
      <button class="btn btn-ghost btn-sm" onclick="closeModal()">Skip All</button>
      <button class="btn btn-primary btn-sm" id="addBtn" onclick="addStudents()">
        <span id="addTxt">✅ Add to Excel</span>
      </button>
    </div>
  </div>
</div>

<!-- HOW IT WORKS MODAL -->
<div class="modal-bg" id="helpBg">
  <div class="modal" style="max-width:680px">
    <div class="modal-hdr" style="background:linear-gradient(135deg,#1e3a5f,#1a56db);border-radius:14px 14px 0 0">
      <h2 style="color:#fff;font-size:18px">❓ How This App Works</h2>
      <p style="color:rgba(255,255,255,.7)">Complete guide — read once, use forever</p>
    </div>
    <div class="modal-body" style="padding:0">

      <!-- Step list -->
      <div class="help-steps">

        <div class="help-step">
          <div class="step-num">1</div>
          <div class="step-body">
            <div class="step-title">Export CSV from Zoom</div>
            <div class="step-desc">
              After every session, go to <strong>Zoom → Reports → Usage → Participants</strong>.
              Select the meeting date and click <strong>Export</strong>. You get a <code>.csv</code> file
              like <code>participants_XXXXXXXX_2026_06_11.csv</code>.
            </div>
          </div>
        </div>

        <div class="help-step">
          <div class="step-num">2</div>
          <div class="step-body">
            <div class="step-title">Upload the CSV here</div>
            <div class="step-desc">
              Drag the CSV file onto the upload box on the left, or click to browse.
              Then press <strong>"Process &amp; Update Excel"</strong>.
              The app reads the meeting date and each participant's duration automatically.
            </div>
          </div>
        </div>

        <div class="help-step">
          <div class="step-num">3</div>
          <div class="step-body">
            <div class="step-title">How attendance is decided (P / A)</div>
            <div class="step-desc">
              A student is marked <span class="tag-p">P Present</span> if they
              <strong>joined the session at all</strong> (even 1 minute counts).
              If they never joined, they are marked <span class="tag-a">A Absent</span>.
              <div class="example-box">
                Student joined for 2 min &nbsp;→&nbsp; <span class="tag-p">P</span>&nbsp;&nbsp;
                Student joined for 120 min &nbsp;→&nbsp; <span class="tag-p">P</span><br>
                Student never joined &nbsp;→&nbsp; <span class="tag-a">A</span>
              </div>
              Note: The <strong>Cheating Alert</strong> tab still flags anyone who joined
              for ≤ 20 minutes as suspicious.
            </div>
          </div>
        </div>

        <div class="help-step">
          <div class="step-num">4</div>
          <div class="step-body">
            <div class="step-title">What updates automatically</div>
            <div class="step-desc">
              <div class="help-grid">
                <div class="help-grid-item">
                  <span class="hgi-icon">📗</span>
                  <strong>Attendance_Report.xlsx</strong><br>
                  New date column added. Total P, Total A and % recalculated for every student.
                </div>
                <div class="help-grid-item">
                  <span class="hgi-icon">📙</span>
                  <strong>Cheating_Alert.xlsx</strong><br>
                  New sheet added listing students who joined for ≤ 20 minutes only.
                </div>
              </div>
            </div>
          </div>
        </div>

        <div class="help-step">
          <div class="step-num">5</div>
          <div class="step-body">
            <div class="step-title">⚠️ Cheating / Suspicious Alert</div>
            <div class="step-desc">
              If a student joined Zoom for <strong>20 minutes or less</strong> in a session,
              they are flagged. This means they may have joined just to mark themselves present
              without actually attending. You see them listed in the sidebar after every upload
              and in <strong>Cheating_Alert.xlsx</strong>.
            </div>
          </div>
        </div>

        <div class="help-step">
          <div class="step-num">6</div>
          <div class="step-body">
            <div class="step-title">🆕 New student joins the session</div>
            <div class="step-desc">
              If someone attends on Zoom who is <strong>not yet in your student list</strong>
              (and attended ≥ 30 min), a popup appears after upload.
              You can enter their <strong>Full Name</strong> and <strong>Enrollment Number</strong>
              and click <strong>"Add to Excel"</strong>.
              <br><br>
              They will be added as a new row at the bottom. Previous sessions are marked
              <code>—</code> (not enrolled yet). The current session is marked P or A based on
              their actual duration. They are remembered for all future uploads too.
            </div>
          </div>
        </div>

        <div class="help-step">
          <div class="step-num">7</div>
          <div class="step-body">
            <div class="step-title">Attendance Table on this page</div>
            <div class="step-desc">
              The big table on the right shows <strong>live data</strong> from the Excel file.
              <div class="help-grid">
                <div class="help-grid-item"><span class="tag-p" style="font-size:13px">P</span> &nbsp;Present (attended ≥ 40%)</div>
                <div class="help-grid-item"><span class="tag-a" style="font-size:13px">A</span> &nbsp;Absent</div>
                <div class="help-grid-item"><code>—</code> &nbsp;Not enrolled that day</div>
                <div class="help-grid-item">🔍 Search by name or enrollment number</div>
                <div class="help-grid-item"><span style="color:#4ade80;font-weight:700">90%+</span> &nbsp;High attendance</div>
                <div class="help-grid-item"><span style="color:#facc15;font-weight:700">75–89%</span> &nbsp;Average</div>
                <div class="help-grid-item"><span style="color:#f87171;font-weight:700">&lt;75%</span> &nbsp;Low — needs attention</div>
                <div class="help-grid-item">Scroll right → to see all sessions</div>
              </div>
            </div>
          </div>
        </div>

        <div class="help-step">
          <div class="step-num">8</div>
          <div class="step-body">
            <div class="step-title">Download updated Excel files</div>
            <div class="step-desc">
              Use the green <strong>"⬇️ Attendance Excel"</strong> and orange
              <strong>"⬇️ Cheating Alert"</strong> buttons in the top bar at any time.
              Files are always up to date — they update the moment you upload a CSV.
            </div>
          </div>
        </div>

      </div><!-- /help-steps -->

      <!-- Quick reference -->
      <div style="background:#0f172a;padding:16px 24px;border-top:1px solid #334155">
        <div style="font-size:11px;font-weight:700;color:#94a3b8;text-transform:uppercase;
                    letter-spacing:.06em;margin-bottom:10px">Quick Reference</div>
        <div class="qref-grid">
          <div class="qref-row"><span class="qref-key">Attendance rule</span><span class="qref-val">Joined ≥ 1 min → P &nbsp;|&nbsp; Never joined → A</span></div>
          <div class="qref-row"><span class="qref-key">Cheating threshold</span><span class="qref-val">≤ 20 minutes in session</span></div>
          <div class="qref-row"><span class="qref-key">New student min duration</span><span class="qref-val">≥ 30 min to show in popup</span></div>
          <div class="qref-row"><span class="qref-key">Files saved at</span><span class="qref-val">~/Desktop/</span></div>
          <div class="qref-row"><span class="qref-key">Duplicate upload</span><span class="qref-val">App will warn you, won't add duplicate</span></div>
          <div class="qref-row"><span class="qref-key">Extra students saved at</span><span class="qref-val">~/Desktop/students_extra.json</span></div>
        </div>
      </div>

    </div>
    <div class="modal-foot">
      <button class="btn btn-primary btn-sm" onclick="closeHelp()">Got it ✓</button>
    </div>
  </div>
</div>

<div class="toast" id="toast"></div>

<script>
// ── Drag & drop ───────────────────────────────────────────────────────────────
const dz = document.getElementById('dz');
dz.addEventListener('dragover', e=>{ e.preventDefault(); dz.classList.add('over'); });
dz.addEventListener('dragleave', ()=>dz.classList.remove('over'));
dz.addEventListener('drop', e=>{
  e.preventDefault(); dz.classList.remove('over');
  const f=e.dataTransfer.files[0];
  if(f&&f.name.endsWith('.csv')) setFile(f);
});

let selFile=null;
function onFilePick(inp){ if(inp.files[0]) setFile(inp.files[0]); }
function setFile(f){
  selFile=f;
  document.getElementById('chosen').classList.add('show');
  document.getElementById('fname').textContent=f.name;
  document.getElementById('fsize').textContent=(f.size/1024).toFixed(1)+' KB';
  document.getElementById('upBtn').disabled=false;
  document.getElementById('sbox').className='sbox';
  document.getElementById('statsCard').style.display='none';
}

// ── Upload ────────────────────────────────────────────────────────────────────
async function doUpload(){
  if(!selFile) return;
  const btn=document.getElementById('upBtn');
  const txt=document.getElementById('upTxt');
  const sbox=document.getElementById('sbox');
  btn.disabled=true;
  txt.innerHTML='<div class="spin"></div> Processing…';
  sbox.className='sbox sbox-wait show'; sbox.textContent='⏳ Reading CSV, updating Excel files…';
  const fd=new FormData(); fd.append('csv',selFile);
  try{
    const res=await fetch('/upload',{method:'POST',body:fd});
    const d=await res.json();
    if(d.error){
      sbox.className='sbox sbox-err show'; sbox.textContent='❌ '+d.error;
      toast(d.error,'err');
    } else {
      sbox.className='sbox sbox-ok show';
      sbox.innerHTML=`✅ Updated for <strong>${d.date}</strong> — ${d.present} present, ${d.absent} absent`;
      showStats(d);
      refreshStatus(); loadTable();
      cheatLoaded = false; durLoaded = false; reportLoaded = false;
      // Always refresh cheating + duration data in background after upload
      loadCheatTable();
      loadDurTable();
      toast('Excel updated successfully!','ok');
      refreshUnmatched();
      if(d.new_candidates && d.new_candidates.length) showModal(d.new_candidates, d.date);
    }
  }catch(e){
    sbox.className='sbox sbox-err show'; sbox.textContent='❌ '+e.message; toast(e.message,'err');
  }
  txt.textContent='⚡ Process & Update Excel'; btn.disabled=false;
}

// ── Stats ─────────────────────────────────────────────────────────────────────
function showStats(d){
  document.getElementById('statsCard').style.display='block';
  document.getElementById('statsChips').innerHTML=`
    <div class="chip ch-b">📅 ${d.date}</div>
    <div class="chip ch-b">⏱ ${d.meeting_dur} min</div>
    <div class="chip ch-g">✅ ${d.present} Present</div>
    <div class="chip ch-r">❌ ${d.absent} Absent</div>`;
  document.getElementById('progBar').style.width=d.pct+'%';
  document.getElementById('progLbl').textContent=`Attendance: ${d.pct}%`;
  const fa=document.getElementById('flagsArea');
  if(!d.flags||!d.flags.length){
    fa.innerHTML='<div style="font-size:11px;color:#4ade80">✅ No suspicious attendance.</div>';
  } else {
    fa.innerHTML=`<div style="font-size:11px;color:#f87171;margin-bottom:6px">
      ⚠️ ${d.flags.length} suspicious student${d.flags.length>1?'s':''}</div>
      <div class="flag-list">${d.flags.map(f=>`
        <div class="flag-item">
          <div style="flex:1;color:#cbd5e1">${f.sr}. ${f.name}</div>
          <span class="badge-red">${f.mins}m</span>
        </div>`).join('')}</div>`;
  }
}

// ── Table ─────────────────────────────────────────────────────────────────────
let tableData={headers:[],rows:[]};

async function loadTable(){
  document.getElementById('tblLoading').style.display='flex';
  document.getElementById('at').style.display='none';
  try{
    const res=await fetch('/data'); const d=await res.json();
    if(d.error){ document.getElementById('tblLoading').textContent='⚠ '+d.error; return; }
    tableData=d; renderTable(d.rows);
  }catch(e){ document.getElementById('tblLoading').textContent='Error loading data.'; }
}

function renderTable(rows){
  const tbl=document.getElementById('at');
  const h=tableData.headers;
  // Find column types
  const dateCols=new Set(), totalCols=new Set(), pctCols=new Set();
  h.forEach((v,i)=>{
    if(v==='%'||v.includes('%')) pctCols.add(i);
    else if(v.includes('Total')) totalCols.add(i);
    else if(i>=3 && v && !['Sr.No','Full Name','Enrollment No'].includes(v)) dateCols.add(i);
  });

  // Week row: group date columns into sequential 7-column blocks ("Week 1", "Week 2", ...)
  const dateColOrder=[...dateCols];
  const WEEK_SIZE=7;
  const weekOf={};
  dateColOrder.forEach((ci,pos)=>{ weekOf[ci]=Math.floor(pos/WEEK_SIZE)+1; });

  let weekHtml=`<tr class="wk-row">`;
  for(let i=0;i<h.length;){
    if(dateCols.has(i)){
      const wk=weekOf[i];
      let span=0,j=i;
      while(j<h.length && dateCols.has(j) && weekOf[j]===wk){ span++; j++; }
      weekHtml+=`<th colspan="${span}">Week ${wk}</th>`;
      i=j;
    } else {
      weekHtml+=`<th></th>`;
      i++;
    }
  }
  weekHtml+=`</tr>`;

  let html=`<thead>${weekHtml}<tr class="col-row">`;
  h.forEach((v,i)=>{
    if(dateCols.has(i)){
      html+=`<th style="position:relative;padding-bottom:18px">
        <span>${v||''}</span>
        <span class="col-del-btn" onclick="deleteColumn(event,'${(v||'').replace(/'/g,"\\'")}')" title="Delete this session column">✕</span>
      </th>`;
    } else {
      html+=`<th>${v||''}</th>`;
    }
  });
  html+=`</tr></thead><tbody>`;

  rows.forEach(row=>{
    const bg=(row[0]%2===0)?'#1a2744':'#1e293b';
    html+=`<tr>`;
    row.forEach((val,ci)=>{
      const v=val===null||val===undefined?'':val;
      let cls=''; let style=`background:${bg}`;
      if(dateCols.has(ci)){
        if(v==='P'){cls='cell-p';style='';}
        else if(v==='A'){cls='cell-a';style='';}
        else if(v==='H'){cls='cell-h';style='';}
        else if(v==='—'||v==='-'){cls='cell-dash';}
      } else if(pctCols.has(ci)){
        const n=parseInt(v);
        if(n>=90) cls='pct-high'; else if(n>=75) cls='pct-mid'; else cls='pct-low';
        style=`background:${bg}`;
      } else if(ci===1){ style=`background:${bg};text-align:left`; }
      if(dateCols.has(ci) && (v==='P'||v==='A')){
        html+=`<td class="${cls} editable-att" style="${style}" `+
              `data-enroll="${row[2]}" data-col="${h[ci]}" `+
              `onclick="cellClick(this)" title="Click to toggle P / A">${v}</td>`;
      } else {
        html+=`<td class="${cls}" style="${style}">${v}</td>`;
      }
    });
    html+=`</tr>`;
  });
  html+=`</tbody>`;
  tbl.innerHTML=html;
  document.getElementById('tblLoading').style.display='none';
  tbl.style.display='table';

  const dateCnt=dateCols.size;
  document.getElementById('tblMeta').textContent=
    `${rows.length} students · ${dateCnt} session${dateCnt!==1?'s':''}`;
}

function filterTable(q){
  q=q.toLowerCase();
  const rows=document.querySelectorAll('#at tbody tr');
  rows.forEach(tr=>{
    const name=(tr.cells[1]?.textContent||'').toLowerCase();
    const enroll=(tr.cells[2]?.textContent||'').toLowerCase();
    tr.style.display=(name.includes(q)||enroll.includes(q))?'':'none';
  });
}

// ── Status ────────────────────────────────────────────────────────────────────
async function refreshStatus(){
  try{
    const d=await (await fetch('/status')).json();
    const a=d.attendance, c=d.cheating;
    document.getElementById('attMeta').innerHTML=a.exists
      ?`<span class="dot-g">●</span> ${a.sessions||'?'} sessions · ${a.students||'?'} students · ${a.size} · ${a.modified}`
      :`<span class="dot-r">●</span> File not found`;
    document.getElementById('cheatMeta').innerHTML=c.exists
      ?`<span class="dot-g">●</span> ${c.size} · ${c.modified}`
      :`<span class="dot-r">●</span> File not found`;
  }catch(e){}
}

// ── Download ──────────────────────────────────────────────────────────────────
function dl(t){ window.location.href='/download/'+t; }

// ── New Student Modal ─────────────────────────────────────────────────────────
let currentCandidates=[];

function showModal(candidates, sessionDate=''){
  currentCandidates=candidates;
  const body=document.getElementById('modalBody');
  const dateTag = sessionDate
    ? `<span style="background:#1e3a5f;color:#7dd3fc;padding:2px 8px;border-radius:4px;font-size:11px;font-weight:600">📅 ${sessionDate}</span>`
    : '';
  document.querySelector('#modalBg .modal-hdr p').innerHTML =
    `${dateTag} These Zoom names are <strong>not in your student list</strong>. Fill details or use a suggested match.`;

  body.innerHTML=candidates.map((c,i)=>`
    <div class="stu-card" id="sc${i}">
      <div class="stu-zoom" style="display:flex;align-items:center;gap:6px;flex-wrap:wrap">
        Zoom: <strong>"${c.name}"</strong>
        <span style="color:#64748b">${c.mins} min</span>
        ${c.date?`<span style="background:#1e3a5f;color:#7dd3fc;padding:1px 8px;border-radius:4px;font-size:11px;font-weight:600;margin-left:auto">📅 ${c.date}</span>`:''}
      </div>
      ${c.suggestion ? `
      <div class="sug-box">
        <span class="sug-box-lbl">💡 Possible match:</span>
        <span class="sug-name">${c.suggestion.name}</span>
        <span class="sug-enroll">${c.suggestion.enroll}</span>
        <button class="sug-btn" onclick="useSuggestion(${i},'${c.suggestion.name.replace(/'/g,"\\'")}','${c.suggestion.enroll}')">Use this ↗</button>
      </div>` : ''}
      <div class="stu-inputs">
        <label>Full Name (as in register)
          <input type="text" id="sn${i}" placeholder="e.g. Rahul Anil Desai">
        </label>
        <label>Enrollment Number
          <input type="text" id="se${i}" placeholder="e.g. 24610930XXX">
        </label>
      </div>
      <label class="skip-check">
        <input type="checkbox" id="skip${i}"> Skip this student
      </label>
    </div>`).join('');
  document.getElementById('modalBg').classList.add('open');
}

function closeModal(){
  document.getElementById('modalBg').classList.remove('open');
}

async function addStudents(){
  const btn=document.getElementById('addBtn');
  const txt=document.getElementById('addTxt');
  btn.disabled=true; txt.innerHTML='<div class="spin"></div> Adding…';

  const toAdd=[];
  currentCandidates.forEach((c,i)=>{
    if(document.getElementById('skip'+i)?.checked) return;
    const name=document.getElementById('sn'+i)?.value.trim();
    const enroll=document.getElementById('se'+i)?.value.trim();
    if(name && enroll) toAdd.push({zoom_name:c.name, full_name:name, enrollment:enroll});
  });

  if(!toAdd.length){ closeModal(); btn.disabled=false; txt.textContent='✅ Add to Excel'; return; }

  try{
    const res=await fetch('/add-students',{method:'POST',
      headers:{'Content-Type':'application/json'},body:JSON.stringify({students:toAdd})});
    const d=await res.json();
    const added  = d.results.filter(r=>r.ok && !r.mapped_only).length;
    const mapped = d.results.filter(r=>r.ok &&  r.mapped_only).length;
    const err    = d.results.filter(r=>r.error).length;
    closeModal();
    if(added)  toast(`${added} student${added>1?'s':''} added to Excel!`,'ok');
    if(mapped) toast(`${mapped} Zoom name${mapped>1?'s':''} linked to existing student`,'ok');
    if(err)    toast(`${err} error(s)`,'err');
    if(added||mapped){ loadTable(); refreshStatus(); }
    refreshUnmatched();
  }catch(e){ toast('Error: '+e.message,'err'); }

  btn.disabled=false; txt.textContent='✅ Add to Excel';
}

// ── Toast ─────────────────────────────────────────────────────────────────────
function toast(msg,type='ok'){
  const t=document.getElementById('toast');
  t.textContent=(type==='ok'?'✅ ':'❌ ')+msg;
  t.className=`toast toast-${type} show`;
  setTimeout(()=>t.className='toast',3500);
}

// ── Tab switching ─────────────────────────────────────────────────────────────
let cheatLoaded  = false;
let durLoaded    = false;
let reportLoaded = false;

function switchTab(tab) {
  ['att','cheat','dur','rep'].forEach(t => {
    const tEl = document.getElementById('tab'+t.charAt(0).toUpperCase()+t.slice(1));
    const vEl = document.getElementById('view'+t.charAt(0).toUpperCase()+t.slice(1));
    if(tEl) tEl.classList.toggle('active', t===tab);
    if(vEl) vEl.style.display = (t===tab) ? 'block' : 'none';
  });
  document.getElementById('searchWrap').style.display      = tab==='att'   ? '' : 'none';
  document.getElementById('cheatSearchWrap').style.display = tab==='cheat' ? '' : 'none';
  document.getElementById('durSearchWrap').style.display   = tab==='dur'   ? '' : 'none';

  if (tab==='cheat' && !cheatLoaded)  loadCheatTable();
  if (tab==='dur'   && !durLoaded)    loadDurTable();
  if (tab==='rep'   && !reportLoaded) loadReportTab();

  if (tab==='att') {
    const rows = document.querySelectorAll('#at tbody tr');
    const cols = document.querySelectorAll('#at thead tr.col-row th').length - 3;
    document.getElementById('tblMeta').textContent =
      `${rows.length} students · ${Math.max(0,cols-3)} sessions`;
  }
  if (tab==='rep') {
    document.getElementById('tblMeta').textContent = 'Attendance Report';
  }
}

// ── Cheating table ────────────────────────────────────────────────────────────
let cheatData = [];

async function loadCheatTable() {
  document.getElementById('cheatLoading').style.display = 'flex';
  document.getElementById('ct').style.display = 'none';
  try {
    const res = await fetch('/cheat-data');
    const d   = await res.json();
    if (d.error) {
      document.getElementById('cheatLoading').textContent = '⚠ ' + d.error;
      return;
    }
    cheatData = d.rows;
    renderCheatTable(cheatData);
    cheatLoaded = true;
  } catch(e) {
    document.getElementById('cheatLoading').textContent = 'Error: ' + e.message;
  }
}

function renderCheatTable(rows) {
  const tbl = document.getElementById('ct');
  const meta = document.getElementById('tblMeta');

  // summary counts
  const sessions = [...new Set(rows.map(r=>r.session))];
  meta.textContent = `${rows.length} flag${rows.length!==1?'s':''} across ${sessions.length} session${sessions.length!==1?'s':''}`;

  // add banner
  const wrap = document.getElementById('viewCheat');
  let banner = document.getElementById('cheatBanner');
  if (!banner) {
    banner = document.createElement('div');
    banner.id = 'cheatBanner';
    banner.className = 'cheat-banner';
    wrap.insertBefore(banner, wrap.firstChild);
  }
  banner.innerHTML = `<span class="cheat-count">⚠️ ${rows.length} suspicious entries</span>
    Students who joined Zoom for <strong>20 minutes or less</strong> in a session.
    <span style="margin-left:auto;color:#64748b;font-size:11px">${sessions.length} session(s) checked</span>`;

  if (!rows.length) {
    document.getElementById('cheatLoading').style.display = 'none';
    tbl.style.display = 'none';
    banner.innerHTML = '<span style="color:#4ade80">✅ No suspicious attendance found across all sessions.</span>';
    return;
  }

  let html = `<thead><tr>
    <th>#</th><th>Name</th><th>Enrollment No</th>
    <th>Session</th><th>Minutes</th><th>Marked</th><th>Flag Reason</th>
  </tr></thead><tbody>`;

  rows.forEach((r, i) => {
    const bg = i % 2 === 0 ? '#1a0f0f' : '#1e1212';
    html += `<tr style="background:${bg}">
      <td style="color:#64748b;text-align:center">${r.sr||i+1}</td>
      <td style="color:#e2e8f0;font-weight:500">${r.name||'—'}</td>
      <td style="color:#94a3b8;text-align:center">${r.enroll||'—'}</td>
      <td><span class="ct-session">${r.session}</span></td>
      <td style="text-align:center"><span class="ct-mins">${r.mins??'—'} min</span></td>
      <td style="text-align:center">
        ${r.marked==='P'
          ? '<span style="background:#14532d;color:#86efac;padding:1px 8px;border-radius:4px;font-weight:700;font-size:11px">P</span>'
          : '<span style="background:#450a0a;color:#fca5a5;padding:1px 8px;border-radius:4px;font-weight:700;font-size:11px">A</span>'}
      </td>
      <td class="ct-flag">${r.flag||'—'}</td>
    </tr>`;
  });
  html += '</tbody>';
  tbl.innerHTML = html;

  document.getElementById('cheatLoading').style.display = 'none';
  tbl.style.display = 'table';
}

function filterCheat(q) {
  q = q.toLowerCase();
  const filtered = q
    ? cheatData.filter(r =>
        (r.name||'').toLowerCase().includes(q) ||
        (r.enroll||'').toLowerCase().includes(q) ||
        (r.session||'').toLowerCase().includes(q))
    : cheatData;
  renderCheatTable(filtered);
}

// ── Duration / Session Minutes tab ────────────────────────────────────────────
let durData = { headers:[], rows:[] };

async function loadDurTable() {
  document.getElementById('durLoading').style.display = 'flex';
  document.getElementById('dt').style.display = 'none';
  try {
    const res = await fetch('/duration-data');
    const d   = await res.json();
    if (d.error) {
      document.getElementById('durLoading').textContent = '⚠ ' + d.error; return;
    }
    durData = d;
    renderDurTable(d.rows);
    durLoaded = true;
  } catch(e) {
    document.getElementById('durLoading').textContent = 'Error: ' + e.message;
  }
}

function renderDurTable(rows) {
  const tbl = document.getElementById('dt');
  const hdrs = durData.headers;   // e.g. ["08-Jun Min","09-Jun Min","10-Jun Min"]
  const meta = document.getElementById('tblMeta');
  meta.textContent = `${rows.length} students · ${hdrs.length} session${hdrs.length!==1?'s':''}`;

  // Banner
  const wrap = document.getElementById('viewDur');
  let banner = document.getElementById('durBanner');
  if (!banner) {
    banner = document.createElement('div');
    banner.id = 'durBanner';
    banner.className = 'dur-banner';
    wrap.insertBefore(banner, wrap.firstChild);
  }

  // Legend thresholds  (approximate — shown as guide)
  banner.innerHTML = `
    <span>⏱ Minutes each student was present per session</span>
    <span style="display:flex;gap:8px;margin-left:auto">
      <span style="background:#14532d;color:#86efac;padding:2px 9px;border-radius:5px;font-size:11px;font-weight:700">≥ 80 min</span>
      <span style="background:#713f12;color:#fde68a;padding:2px 9px;border-radius:5px;font-size:11px;font-weight:700">20 – 79 min</span>
      <span style="background:#450a0a;color:#fca5a5;padding:2px 9px;border-radius:5px;font-size:11px;font-weight:700">1 – 19 min ⚠</span>
      <span style="color:#334155;padding:2px 9px;font-size:11px;font-weight:700">0 = absent</span>
    </span>`;

  // Table header
  let html = '<thead><tr><th>SR</th><th>Full Name</th><th>Enrollment No</th>';
  hdrs.forEach(h => html += `<th>${h}</th>`);
  html += '</tr></thead><tbody>';

  rows.forEach((r, i) => {
    const bg = i%2===0 ? '#0d1b2e' : '#111c2e';
    html += `<tr style="background:${bg}">
      <td style="color:#64748b">${r.sr}</td>
      <td style="text-align:left;color:#e2e8f0;font-weight:500">${r.name}</td>
      <td style="color:#94a3b8">${r.enroll}</td>`;
    r.mins.forEach(m => {
      let cls = 'dur-zero', val = m===0 ? '—' : m+' min';
      if (m >= 80)      cls = 'dur-high';
      else if (m >= 20) cls = 'dur-mid';
      else if (m > 0)   cls = 'dur-low';
      html += `<td><span class="${cls}" style="display:inline-block;padding:2px 10px;border-radius:4px">${val}</span></td>`;
    });
    html += '</tr>';
  });
  html += '</tbody>';
  tbl.innerHTML = html;
  document.getElementById('durLoading').style.display = 'none';
  tbl.style.display = 'table';
}

function filterDur(q) {
  q = q.toLowerCase();
  const filtered = q
    ? durData.rows.filter(r =>
        (r.name||'').toLowerCase().includes(q) ||
        (r.enroll||'').toLowerCase().includes(q))
    : durData.rows;
  renderDurTable(filtered);
}

// ── Delete column ─────────────────────────────────────────────────────────────
async function deleteColumn(event, colHeader) {
  event.stopPropagation();
  if (!confirm(`Delete session column "${colHeader}" from the Excel?\n\nThis cannot be undone.`)) return;
  try {
    const res = await fetch('/delete-column', {
      method:'POST',
      headers:{'Content-Type':'application/json'},
      body: JSON.stringify({col_header: colHeader})
    });
    const d = await res.json();
    if (d.error) { toast(d.error,'err'); return; }
    toast(`"${colHeader}" deleted`,'ok');
    loadTable(); refreshStatus(); reportLoaded=false;
    cheatLoaded=false; durLoaded=false;
  } catch(e) { toast('Error: '+e.message,'err'); }
}

// ── Unmatched names ───────────────────────────────────────────────────────────
async function refreshUnmatched() {
  try {
    const res = await fetch('/unmatched-data');
    const d   = await res.json();
    const badge   = document.getElementById('unmBadge');
    const summary = document.getElementById('unmSummary');
    if (d.count > 0) {
      badge.style.display = ''; badge.textContent = d.count;
      // Group by date for summary display
      const byDate = {};
      d.entries.forEach(e => { byDate[e.date] = (byDate[e.date]||0)+1; });
      const lines = Object.entries(byDate)
        .sort((a,b)=>b[0].localeCompare(a[0]))
        .map(([dt,n])=>`<div style="display:flex;justify-content:space-between;align-items:center;
                        padding:4px 0;border-bottom:1px solid #1e293b">
          <span style="color:#cbd5e1;font-size:12px">📅 ${dt}</span>
          <span style="background:#7f1d1d;color:#fca5a5;padding:1px 7px;border-radius:4px;
                font-size:11px;font-weight:700">${n} name${n>1?'s':''}</span>
        </div>`).join('');
      summary.innerHTML = lines +
        `<div style="margin-top:8px;color:#94a3b8;font-size:11px">${d.count} total unmatched — click Review to add</div>`;
    } else {
      badge.style.display = 'none';
      summary.innerHTML = '<span style="color:#4ade80">✅ All Zoom names matched.</span>';
    }
  } catch(e) { document.getElementById('unmSummary').textContent='—'; }
}

async function openUnmatched() {
  const btn = document.getElementById('reviewBtn');
  btn.disabled=true; btn.textContent='Loading…';
  try {
    const res = await fetch('/unmatched-data');
    const d   = await res.json();
    if (d.count === 0) {
      toast('No unmatched names — all resolved!','ok');
    } else {
      document.querySelector('#modalBg .modal-hdr h2').textContent='👤 Unmatched Zoom Names';
      document.querySelector('#modalBg .modal-hdr p').innerHTML=
        `<strong>${d.count}</strong> name${d.count>1?'s':''} from past sessions not matched to any student.
         Fill details or use a suggested match, then click <strong>Add to Excel</strong>.`;
      showModal(d.entries, '');
    }
  } catch(e) { toast('Error: '+e.message,'err'); }
  btn.disabled=false; btn.textContent='📋 Review & Add Students';
}

// ── Suggestion helper ─────────────────────────────────────────────────────────
function useSuggestion(i, name, enroll) {
  document.getElementById('sn'+i).value = name;
  document.getElementById('se'+i).value = enroll;
  toast('Filled from suggestion — confirm & click Add','ok');
}

// ── Report tab ────────────────────────────────────────────────────────────────
async function loadReportTab() {
  document.getElementById('repLoading').style.display='flex';
  document.getElementById('repContent').style.display='none';
  try {
    const res = await fetch('/report-data');
    const d   = await res.json();
    if (d.error) { document.getElementById('repLoading').textContent='⚠ '+d.error; return; }
    renderReport(d);
    reportLoaded = true;
  } catch(e) { document.getElementById('repLoading').textContent='Error: '+e.message; }
}

function renderReport(d) {
  const el  = document.getElementById('repContent');
  const meta = document.getElementById('tblMeta');
  meta.textContent = `${d.total_students} students · ${d.total_sessions} sessions`;

  const pctCol = p => p>=90?'#4ade80':p>=75?'#facc15':'#f87171';
  const bar    = p => `<div style="background:#0f172a;border-radius:99px;height:4px;margin-top:3px;overflow:hidden">
    <div style="width:${p}%;height:100%;background:${pctCol(p)};border-radius:99px;transition:width .5s"></div></div>`;

  // Overview cards
  let html = `<div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:20px">
    <div class="rep-card"><div class="rep-card-val">${d.total_students}</div><div class="rep-card-lbl">Students</div></div>
    <div class="rep-card"><div class="rep-card-val" style="color:#60a5fa">${d.total_sessions}</div><div class="rep-card-lbl">Sessions</div></div>
    <div class="rep-card"><div class="rep-card-val" style="color:${pctCol(d.avg_pct)}">${d.avg_pct}%</div><div class="rep-card-lbl">Avg Attend.</div></div>
    <div class="rep-card"><div class="rep-card-val" style="color:#7dd3fc">${d.total_holidays}</div><div class="rep-card-lbl">Holidays</div></div>
    <div class="rep-card"><div class="rep-card-val" style="color:#f87171">${d.at_risk.length}</div><div class="rep-card-lbl">At-Risk &lt;75%</div></div>
    <div class="rep-card"><div class="rep-card-val" style="color:#4ade80">${d.perfect.length}</div><div class="rep-card-lbl">Perfect 100%</div></div>
  </div>

  <div class="rep-grid">

    <!-- Session History -->
    <div class="rep-section">
      <div class="rep-section-title">📅 Session History</div>
      <table class="rep-tbl">
        <thead><tr><th style="text-align:left">Date</th><th>Present</th><th>Absent</th><th>Attendance</th></tr></thead>
        <tbody>
        ${d.sessions.map((s,i)=>`
          <tr style="background:${i%2===0?'#0d1b2e':'#111c2e'}">
            <td style="color:#e2e8f0">${s.date}</td>
            <td style="color:#4ade80;font-weight:700;text-align:center">${s.present}</td>
            <td style="color:${s.absent>0?'#f87171':'#4ade80'};font-weight:700;text-align:center">${s.absent}</td>
            <td style="text-align:center">
              <span style="color:${pctCol(s.pct)};font-weight:700">${s.pct}%</span>${bar(s.pct)}
            </td>
          </tr>`).join('')}
        </tbody>
      </table>
      ${d.holidays.length?`
      <div style="margin-top:14px">
        <div style="font-size:11px;font-weight:700;color:#7dd3fc;text-transform:uppercase;letter-spacing:.05em;margin-bottom:8px">🏖 Holidays (${d.holidays.length})</div>
        <div style="display:flex;gap:6px;flex-wrap:wrap">
          ${d.holidays.map(h=>`<span style="background:#1e3a5f;color:#7dd3fc;padding:3px 10px;border-radius:6px;font-size:11px;font-weight:600">${h}</span>`).join('')}
        </div>
      </div>` : ''}
    </div>

    <!-- Right: At-risk + Perfect -->
    <div style="display:flex;flex-direction:column;gap:14px">

      <div class="rep-section">
        <div class="rep-section-title">⚠️ At-Risk Students
          <span style="color:#f87171;font-weight:400;font-size:11px;text-transform:none"> — ${d.at_risk.length} below 75%</span>
        </div>
        ${d.at_risk.length===0
          ? '<div style="color:#4ade80;font-size:12px">✅ All students are above 75%!</div>'
          : `<div class="rep-scroll">
              <table class="rep-tbl" style="width:100%">
                <thead><tr><th style="text-align:left">Name</th><th>Enroll</th><th>P</th><th>A</th><th>%</th></tr></thead>
                <tbody>
                  ${d.at_risk.map((s,i)=>`
                  <tr style="background:${i%2===0?'#1a0f0f':'#1e1212'}">
                    <td style="color:#e2e8f0">${s.name}</td>
                    <td style="color:#64748b;font-size:11px">${s.enroll}</td>
                    <td style="color:#4ade80;font-weight:700;text-align:center">${s.tp}</td>
                    <td style="color:#f87171;font-weight:700;text-align:center">${s.ta}</td>
                    <td style="text-align:center"><span style="background:#7f1d1d;color:#fca5a5;padding:1px 8px;border-radius:4px;font-weight:700;font-size:11px">${s.pct}%</span></td>
                  </tr>`).join('')}
                </tbody>
              </table>
            </div>`}
      </div>

      <div class="rep-section">
        <div class="rep-section-title">🏆 Perfect Attendance
          <span style="color:#4ade80;font-weight:400;font-size:11px;text-transform:none"> — ${d.perfect.length} students</span>
        </div>
        ${d.perfect.length===0
          ? '<div style="color:#64748b;font-size:12px">No 100% attendance yet.</div>'
          : `<div class="rep-scroll">
              <table class="rep-tbl" style="width:100%">
                <thead><tr><th style="text-align:left">Name</th><th>Enroll</th><th>Sessions</th></tr></thead>
                <tbody>
                  ${d.perfect.map((s,i)=>`
                  <tr style="background:${i%2===0?'#0d2218':'#0f271d'}">
                    <td style="color:#e2e8f0">${s.name}</td>
                    <td style="color:#64748b;font-size:11px">${s.enroll}</td>
                    <td style="text-align:center"><span style="background:#14532d;color:#86efac;padding:1px 8px;border-radius:4px;font-weight:700;font-size:11px">${s.tp}/${s.tp}</span></td>
                  </tr>`).join('')}
                </tbody>
              </table>
            </div>`}
      </div>

    </div>
  </div>`;

  el.innerHTML = html;
  document.getElementById('repLoading').style.display='none';
  el.style.display='block';
}

// ── Help modal ───────────────────────────────────────────────────────────────
function openHelp(){ document.getElementById('helpBg').classList.add('open'); }
function closeHelp(){ document.getElementById('helpBg').classList.remove('open'); }
document.getElementById('helpBg').addEventListener('click', e=>{
  if(e.target===document.getElementById('helpBg')) closeHelp();
});

// ── Holiday ───────────────────────────────────────────────────────────────────
async function doHoliday(){
  const inp = document.getElementById('holidayDate');
  const hbox = document.getElementById('holBox');
  const dateVal = inp.value;
  if(!dateVal){ toast('Pick a date first','err'); return; }
  const btn = document.getElementById('holBtn');
  btn.disabled=true;
  hbox.className='sbox sbox-wait show'; hbox.textContent='⏳ Marking holiday…';
  try{
    const res=await fetch('/add-holiday',{method:'POST',
      headers:{'Content-Type':'application/json'},
      body:JSON.stringify({date:dateVal})});
    const d=await res.json();
    if(d.error){
      hbox.className='sbox sbox-err show'; hbox.textContent='❌ '+d.error;
      toast(d.error,'err');
    }else{
      hbox.className='sbox sbox-ok show';
      hbox.innerHTML=`✅ <strong>${d.date}</strong> added as Holiday`;
      toast(d.date+' marked as Holiday ✓','ok');
      inp.value=''; loadTable(); refreshStatus();
      cheatLoaded=false; durLoaded=false;
    }
  }catch(e){ hbox.className='sbox sbox-err show'; hbox.textContent='❌ '+e.message; }
  btn.disabled=false;
}

// ── Inline cell editing ───────────────────────────────────────────────────────
async function cellClick(cell) {
  if (cell.dataset.saving) return;
  const enroll    = cell.dataset.enroll;
  const colHeader = cell.dataset.col;
  const current   = cell.textContent.trim();
  const newVal    = current === 'P' ? 'A' : 'P';

  // Optimistic update
  cell.dataset.saving = '1';
  const oldClass = cell.className;
  cell.textContent = newVal;
  cell.className   = (newVal==='P' ? 'cell-p' : 'cell-a') + ' editable-att';
  cell.style       = '';
  cell.style.opacity = '0.6';

  try {
    const res = await fetch('/update-cell', {
      method: 'POST',
      headers: {'Content-Type':'application/json'},
      body: JSON.stringify({enrollment:enroll, col_header:colHeader, new_value:newVal})
    });
    const d = await res.json();
    if (d.error) {
      cell.textContent = current; cell.className = oldClass; cell.style = '';
      toast(d.error, 'err');
    } else {
      cell.style.opacity = '1';
      updateRowTotals(cell.closest('tr'));
      toast(`${enroll.slice(-6)}: ${current} → ${newVal}`, 'ok');
    }
  } catch(e) {
    cell.textContent = current; cell.className = oldClass; cell.style = '';
    toast('Save failed: ' + e.message, 'err');
  }
  delete cell.dataset.saving;
}

function updateRowTotals(tr) {
  const cells = [...tr.querySelectorAll('td')];
  const h = tableData.headers;
  const dCols = new Set();
  h.forEach((v,i) => {
    if(i>=3 && v && !v.includes('Total') && !v.includes('%') &&
       !['Sr.No','Full Name','Enrollment No'].includes(v)) dCols.add(i);
  });
  let tp=0, ta=0;
  cells.forEach((td,i) => {
    if(dCols.has(i)){
      const v = td.textContent.trim();
      if(v==='P') tp++; else if(v==='A') ta++;
    }
  });
  const total = tp+ta;
  const pct = total>0 ? Math.round(tp/total*100) : 0;
  const lastDC = [...dCols].reduce((a,b)=>Math.max(a,b), 0);
  const tpC = cells[lastDC+1], taC = cells[lastDC+2], pctC = cells[lastDC+3];
  if(tpC){ tpC.textContent=tp; tpC.style.color='#4ade80'; tpC.style.fontWeight='700'; }
  if(taC){ taC.textContent=ta; taC.style.color=ta>0?'#f87171':'#4ade80'; taC.style.fontWeight='700'; }
  if(pctC){
    pctC.textContent=pct+'%';
    pctC.className=pct>=90?'pct-high':(pct>=75?'pct-mid':'pct-low');
  }
}

// ── Init ──────────────────────────────────────────────────────────────────────
refreshStatus(); loadTable(); refreshUnmatched();
</script>
</body>
</html>"""

if __name__=="__main__":
    print("\n"+"="*55)
    print("  TBS Attendance Manager v2")
    print("  Open: http://localhost:5050")
    print("="*55+"\n")
    app.run(host="0.0.0.0",port=5050,debug=False)
