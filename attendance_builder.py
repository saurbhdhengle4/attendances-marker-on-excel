"""
Attendance builder: processes 3 Zoom CSV exports and generates
1. Attendance_Report.xlsx  – full attendance sheet (June 2–10)
2. Cheating_Alert.xlsx     – students who joined for < 20 min in any session
"""

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side, GradientFill
from openpyxl.utils import get_column_letter

# ─── STUDENT MASTER LIST ─────────────────────────────────────────────────────
# (Sr, Full Name, Enrollment, Jun2, Jun3, Jun4, Jun5)
STUDENTS = [
    (1,  "Sahil Naresh Khoche",              "23610930202", "P","P","P","P"),
    (2,  "Vaibhav Sainath Waghadkar",         "23610930307", "A","A","P","A"),
    (3,  "Aryan Dipak Thorat",               "24610930122", "P","P","P","P"),
    (4,  "Akshada Navnath Adhav",            "24610930112", "P","P","P","P"),
    (5,  "Rutusha Prashant Aher",            "24610930114", "P","P","P","P"),
    (6,  "Ahire Daulatrao Pandharinath",     "24610930116", "P","P","P","P"),
    (7,  "Tanmay Ajit Ambade",              "24610930118", "P","P","P","P"),
    (8,  "Anarthe Sujal Sachin",            "24610930119", "P","P","P","P"),
    (9,  "Argade Dipika Changdeo",           "24610930120", "P","P","P","P"),
    (10, "Arya Ravindra Pawar",              "24610930121", "P","P","P","P"),
    (11, "Atharva Rajesh Ashtekar",          "24610930123", "P","P","P","P"),
    (12, "Sakshi Bapusaheb Avhad",           "24610930125", "P","P","P","P"),
    (13, "Shruti Sachin Avhale",             "24610930126", "P","P","P","P"),
    (14, "Tanika Sunil Badhe",               "24610930127", "P","P","A","P"),
    (15, "Chaitali Uttam Bankar",            "24610930129", "P","P","P","P"),
    (16, "Barguje Sajeri Krushna",           "24610930130", "P","P","P","P"),
    (17, "Atharva sunil barhate",            "24610930131", "P","P","P","P"),
    (18, "BARHATE DIVESH SANDIP",            "24610930132", "P","P","P","P"),
    (19, "Bhagwat Siddhi Babasaheb",         "24610930133", "P","P","A","P"),
    (20, "Bhosale Aditi Somnath",            "24610930138", "P","P","P","P"),
    (21, "Shreya Sandeep Bidave",            "24610930139", "P","P","P","P"),
    (22, "Aditya chavan",                    "24610930141", "P","P","P","P"),
    (23, "Virajit Pradip Chavan",            "24610930143", "P","P","P","P"),
    (24, "Roshan Ravindra Chine",            "24610930144", "P","P","P","P"),
    (25, "Vaibhavi vilas chine",             "24610930146", "P","P","P","P"),
    (26, "Mrunal Dambir",                    "24610930147", "P","P","P","P"),
    (27, "Dawkhar Sakshi Mahesh",            "24610930153", "P","P","P","P"),
    (28, "Sayali Sunil Deokar",              "24610930155", "P","P","A","P"),
    (29, "Dhivar Harshada Hemant",           "24610930158", "P","A","P","P"),
    (30, "Rutuja jagannath Dhule",           "24610930160", "P","P","P","P"),
    (31, "Dongre Kaveri Ravindra",           "24610930164", "P","P","P","P"),
    (32, "Vedika Babasaheb Gade",            "24610930165", "P","P","P","P"),
    (33, "Gayatri Somnath Gawali",           "24610930169", "P","P","P","P"),
    (34, "Samiksha Gawali",                  "24610930170", "P","A","P","P"),
    (35, "Kanak Gorakh Gorde",               "24610930175", "P","P","P","P"),
    (36, "Sanika Atul gorde",               "24610930176", "A","P","P","A"),
    (37, "Jadhav Vaishnavi Sachin",          "24610930188", "P","P","P","P"),
    (38, "Jagtap Komal Dattatray",           "24610930189", "P","P","P","P"),
    (39, "Jawale Dnyaneshwari Babasaheb",    "24610930190", "P","P","P","P"),
    (40, "Kakade Tanishka Dharmendra",       "24610930193", "P","P","P","P"),
    (41, "Akshada Narayan Kulkarni",         "24610930208", "A","P","P","A"),
    (42, "Jui Atul Kulkarni",               "24610930210", "P","P","A","P"),
    (43, "Kurhe Tanvi Jitendra",            "24610930213", "P","A","P","P"),
    (44, "Siddhi Vinodkumar Lad",           "24610930214", "P","P","P","P"),
    (45, "Sanskar Pramod Lasankar",          "24610930215", "P","P","P","P"),
    (46, "Lodhe Prasad Changdev",            "24610930216", "P","P","P","P"),
    (47, "Lokhande Onkar Santosh",           "24610930218", "P","P","A","P"),
    (48, "Vaibhavi Sandip Lokhande",         "24610930219", "P","P","P","P"),
    (49, "Mahale snehal prasad",             "24610930221", "P","P","P","P"),
    (50, "Sushant Sanjay Mali",             "24610930222", "A","P","P","A"),
    (51, "Mate Ishwari Nandkishor",          "24610930224", "P","P","P","P"),
    (52, "Ankit Balasaheb Matsagar",         "24610930225", "P","P","P","P"),
    (53, "Chaitanya Pravin matsagar",        "24610930226", "P","P","P","P"),
    (54, "Mhais Varsha Sunil",              "24610930228", "P","P","P","P"),
    (55, "More Mansi Babasaheb",             "24610930235", "P","P","P","P"),
    (56, "Gauri Adinath Musmade",            "24610930236", "P","P","A","P"),
    (57, "Nagpure Kirti Jaywant",            "24610930238", "P","A","P","P"),
    (58, "Sushant Rajesh Nalawade",          "24610930239", "P","P","P","P"),
    (59, "Nikam Onkar Sandip",              "24610930243", "P","P","P","P"),
    (60, "Paithankar Shravani Jagdish",      "24610930246", "P","P","P","P"),
    (61, "Anushka Rajiv Patil",             "24610930247", "P","P","P","P"),
    (62, "Aarti Pruthviraj Patole",         "24610930248", "P","A","P","P"),
    (63, "Shruti Sangram Patole",           "24610930249", "P","P","P","P"),
    (64, "Pawar Vaishnavi Sandip",          "24610930255", "A","P","P","A"),
    (65, "Sakshi mahesh pekhale",           "24610930256", "P","P","P","P"),
    (66, "Satpute Samruddhi Mininath",       "24610930267", "P","P","P","P"),
    (67, "Yashika Pravin sharma",           "24610930272", "P","P","P","P"),
    (68, "Pratiksha Rajendra Sudake",        "24610930285", "P","P","P","P"),
    (69, "Komal Sanjay Sumb",              "24610930286", "A","P","P","A"),
    (70, "Bhakti Sharad Suruse",            "24610930287", "P","P","A","P"),
    (71, "Suryavanshi Dipali Digambar",     "24610930288", "P","A","P","P"),
    (72, "Dhanashree Somnath Tambe",        "24610930289", "P","P","P","P"),
    (73, "Gaurav Tele",                     "24610930291", "P","P","P","P"),
    (74, "Ishwari Bhausaheb Thorat",        "24610930295", "P","P","P","P"),
    (75, "Bhakare Vedant Parasram",         "24610930304", "P","P","A","P"),
    (76, "Wagh Ankita",                     "24610930305", "P","P","P","P"),
    (77, "Wagh Dharam Ambadas",             "24610930306", "P","P","P","P"),
    (78, "Trupti Ganesh Waghmode",          "24610930308", "A","P","P","A"),
    (79, "Kajal Kakasaheb Tupke",           "24910630299", "A","P","P","A"),
    (80, "Vaishnavi Babasabeb Dube",        "25610930111", "P","P","P","P"),
    (81, "Kokate Snehal Rajendra",          "25610930117", "P","P","P","P"),
    (82, "Darshan Prakash Mhaise",          "25610930119", "P","P","P","P"),
    (83, "Aman Mitthumiya patel",           "25610930120", "P","P","P","P"),
    (84, "Lahoti Gauri Ganesh",             "25610930123", "A","P","A","A"),
    (85, "Shravani harish lalsare",         "25610930124", "P","A","A","P"),
    (86, "Pallavi jagannath pawar",         "25610930126", "P","P","A","P"),
    (87, "Om Subhash Rajput",              "25610930127", "P","P","P","P"),
    (88, "Chandani Premshankar Vishwakarma","25610930130", "P","P","P","P"),
    (89, "Mohite Aryan Dadasaheb",         "26610930233", "P","P","P","P"),
    (90, "Ketan ashok sawant",             "25610930122", "P","A","P","P"),
    (91, "More Arjun Shankar",             "24610930234", "P","P","P","P"),
    (92, "Khule Sanchita Sandip",          "24610930204", "P","P","P","P"),
    (93, "Jadhav jaydeep",                 "24610930183", "A","P","P","A"),
    (94, "Kalyani Rajendra Pawar",         "24610930250", "A","P","P","A"),
    (95, "Shelke Ritesh Ramesh",           "24610930275", "P","P","P","P"),
    (96, "Atharv Balasaheb Rokade",        "24610930313", "P","P","P","P"),
    (97, "Darade Anaya Mohan",             "24610930150", "P","P","P","P"),
    (98, "Mahajan Sakshi Madhav",          "24610930753", "P","P","P","P"),
    (99, "Kashid priyanka Raosaheb",       "24610930197", "A","A","P","A"),
    (100,"Bamhnavat Komal Ramesh",         "24610930128", "P","A","A","P"),
    (101,"Aditya Rajendra Meherkhamb",     "25610930118", "P","P","P","P"),
    (102,"Bhakti Ajay Khanapure",          "25610930116", "P","P","P","P"),
    (103,"Kaveri Raut",                    "24610930262", "P","P","P","P"),
    (104,"Lasankar Sejal Santosh",         "24610930268", "P","P","P","P"),
    (105,"Omkar Mahesh Shelke",            "24610930274", "P","A","A","P"),
    (106,"Aryan Surajsingh Rajput",        "24610930259", "P","P","P","P"),
    (107,"MIRIKAR AMRUTA MAHENDRA",        "24610930230", "P","P","P","P"),
    (108,"Misal Ajinkya Babasaheb",        "24610930314", "A","P","P","A"),
    (109,"Vaishnavi kakasaheb Gobre",      "24610930174", "A","P","P","A"),
    (110,"Shreyash Vikas Bhand",           "24610930135", "P","P","P","P"),
    (111,"Vedant Anil Thorat",             "24610930303", "P","P","P","P"),
    (112,"Mohit Manoj Jagtap",             "24610930232", "P","P","P","P"),
    (113,"Matsagar Krushna Nitin",         "24610830227", "P","P","P","P"),
    (114,"VAIDYA VEDARTH SANTOSH",         "24610930301", "A","A","A","A"),
    (115,"Shinde Shruti Ganesh",           "24610930280", "P","A","A","P"),
    (116,"Nabade Yash Rajendra",           "24610930237", "P","P","P","P"),
    (117,"Gauri Bajirao Wakchaure",        "24610930309", "P","P","P","P"),
    (118,"Vedika Kishor Raut",             "24610930447", "P","P","P","P"),
    (119,"Chine Sakshi Vasant",            "24610930145", "P","P","P","P"),
    (120,"Divate Saisha Sandip",           "24610930163", "P","A","A","P"),
    (121,"Arati Sudam Gudaghe",            "24610930178", "P","P","P","P"),
    (122,"Rohini Nanasaheb Pawar",         "24610930251", "P","P","P","P"),
    (123,"Alawane Anjali Suresh",          "24610930117", "A","P","P","A"),
    (124,"Gauri madhav Thube",             "24610930297", "A","P","P","A"),
    (125,"Kaitake Siddhi Ramchandra",      "25610930115", "P","P","P","P"),
    (126,"Shaikh Swaleha Mazhar",          "24610930271", "P","P","P","P"),
    (127,"KSHIRSAGAR VAISHNAVI ANIL",      "25610930121", "P","P","P","P"),
    (128,"Nighote Mayuri Arun",            "24610930242", "P","P","P","P"),
    (129,"Om Sandip Wagh",                 "24610930307", "A","A","A","A"),
    (130,"Piyush Sagar Borse",             "24610930140", "P","A","A","P"),
    (131,"Shreya Mohan Valekar",           "24610930302", "P","A","A","P"),
    (132,"Pratik Rajendra Aher",           "24610930113", "P","A","A","P"),
    (133,"Dhongade Shweta Shashikant",     "24610930159", "P","A","A","P"),
    (134,"Jadhav Snehal Anil",             "24610930185", "P","P","P","P"),
    (135,"Danish Jabbar Shaikh",           "25610930128", "P","P","P","P"),
    (136,"Pawar shruti kishor",            "24610930254", "P","P","P","P"),
    (137,"Shelar Sakshi Shivling",         "25610930129", "P","P","P","P"),
    (138,"Gaurav Omprakash mohare",        "24610930231", "A","A","A","A"),
    (139,"Sahil Sunil Kolpe",              "24610930206", "A","A","A","A"),
]

# ─── ZOOM PARTICIPANT DATA (parsed from uploaded CSVs) ────────────────────────
# Format: {zoom_display_name: duration_minutes}
# Multiple rows for same person are summed.

RAW_CSV1 = """Mrunal Dambir,124
vedant Bhakare,119
Daulat Ahire (Lenovo),119
Vaibhavi Lokhande,119
Snehal Mahale,114
Aryan Rajput,103
Dipali Suryavanshi,118
swaleha shaikh,115
kaveri raut,120
Anaya Darade,120
Gauri Lahoti,111
AARYA PAWAR,119
Pratik Aher,119
Tanishka,120
gauri wakchaure,4
mahajan sakshi,118
komal  Bamhnavat,66
Vedika Gade,118
Chaitanya Matsagar,9
sakshi chine,108
Rutusha Aher,24
Sejal Lasankar,104
Arati Gudaghe,107
Varsha Mhais,5
virajit Chavan,106
tanvi kurhe,128
Misal Ajinkya,2
patole aarti,113
Omkar Shelke,119
Atharav Mhaske,98
Tanika Badhe,110
Aditi Bhosale,80
Shruti patole,111
Gauri Musmade,118
Kajal Tupke,114
realme,22
Samruddhi Satpute,112
gaurav mohare,90
sanika Gorde,114
yashika sharma,79
shruti shinde,113
Dhanashree Tambe,117
Roshan Chine,109
sanskar lasankar,14
Sushant Mali,117
Sujal Anarthe,113
Snehal Kokate,105
Danish Shaikh,46
Darshan Mhaise,78
Aman patel,69
Rohini Pawar,90
Pawar Vaishnavi,111
Shruti Avhale,116
OM WAGH,115
Komal jagtap,77
Mohit Jagtap,119
Rutusha Prashant Aher,21
Anjali Alawane,73
shruti pawar,122
chandani Premshankar Vishwakarma,117
Mansi More,115
kirti nagpure,111
divesh,37
Arjun More,127
Onkar Nikam,116
Atharv Rokade,114
Sanchita khule,114
Sanskar lasankar,99
Redmi 9A,89
Aditya  Meherkhamb,102
saisha divate,115
Sahil Kolpe,113
Vaishnavi Jadhav,114
Barguje Sajeri,118
Chaitali Bankar,118
Gauri wakchaure,112
vaishnavi kshirsagar,123
Akshada Navnath Adhav,11
Pratiksha Sudake,72
Ishwari Thorat09,12
Ishwari Thorat,111
Onkar Lokhande,121
AdminTBS,121
Kanak Gorde,86
Aryan Thorat,20
Gauri Thube,127
Shweta Dhongade,115
Prasad Lodhe,110
Atharva barhate,2
Tanmay,87
ankita wagh (admin),118
ketan sawant,119
amruta mirikar,124
Kalyani Pawar,105
Sakshi Shelar,83
Siddhi Lad,114
Ankit Matsagar,115
Samiksha Gawali,75
vivo V2506,104
vaishnavi wayde,114
Vaibhavi Chine,35
Shravani Paithankar,122
priyanka kashid,116
gaurav,20
Bhakti Khanapure,108
Snehal Jadhav,116
Om Rajput,74
Vaishnavi Dube,106
Trupti waghmode,114
Dipika Argade,119
Sakshi Dawkhar,116
Vedant Thorat,116
Shreyash Bhand,2
Snehal Rajendra Kokate,15
Vaibhavi Chine (Roshan Chine),77
Siddhi Bhagwat,114
Sushant Nalawade,110
akshada,15
Lokhande vaibhavi,6
Kanak Gorde,13
Aryan,82
Komal Sumb,115
Ankit Matsagar,112
Rutusha Aher,36
Rutuja Dhule,119
Piyush Borse,52
Vaibhav Waghadkar,116
shreya valekar,123
Vedika Raut,120
Siddhi Kaitake,115
Akshada Kulkarni,117
Shreya Bidave,118
Gayatri Gawali,23
Anushka Patil,114
Ritesh Shelke,112
Yash Nabade,118
shravani lalsare,101
Jui kulkarni,112
Ishwari Mate,109
Dnyaneshwari Jawale,114
Bhakti Suruse,125
DIVESH BARHATE,44
Sayali Deokar,101
Atharva Ashtekar,38
mayuri nighote,120
Kaveri Dongare,110
vaishnavi gobre,77
pallavi pawar,118
Sakshi Pekhale,110
Sakshi Avhad,102"""

RAW_CSV2 = """Mrunal Dambir,83
gauri thube,43
Nighote mayuri,20
vedant Bhakare,114
Vaibhavi Lokhande,118
Aditya,115
Krushna Matsagar,118
Snehal Mahale,115
Aryan Rajput,68
akshada navnath adhav,9
swaleha shaikh,109
Dipali Suryavanshi,51
Anaya Darade,122
kaveri raut,116
Gauri Lahoti,123
AARYA PAWAR,108
Pratik Aher,68
Tanishka,133
gauri wakchaure,1
mahajan sakshi,121
komal  Bamhnavat,95
Vedika Gade,114
sakshi chine,114
Rutusha Aher,11
komal Bamhnavat,5
Sejal Lasankar,119
Varsha Mhais,82
Arati Gudaghe,114
virajit Chavan,105
Misal Ajinkya,1
Omkar Shelke,124
Atharav Mhaske,105
Tanika Badhe,105
Tanmay Ambade,2
Aditi Bhosale,122
Dharam wagh,23
Shruti patole,117
Snehal Jadhav,116
Gauri Musmade,122
Kajal Tupke,122
Aryan Mohite,43
Samruddhi Satpute,114
Vedant Thorat,116
gaurav mohare,113
sanika Gorde,115
yashika sharma,80
shruti shinde,113
Dhanashree Tambe,117
Roshan Chine,99
Sujal Anarthe,105
Sushant Mali,59
Danish Shaikh,127
Snehal Kokate,119
Darshan Mhaise,119
Vaishnavi Sachin Jadhav,95
Aman patel,72
Ankita wagh,3
Pawar Vaishnavi,118
Rohini Pawar,116
Shruti Avhale,111
OM WAGH,116
Komal jagtap,34
Tanvi kurhe,126
Mohit Jagtap,127
Rutusha Aher (Rutusha Prashant Aher),109
Anjali Alawane,86
shruti pawar,96
chandani Vishwakarma (chandani Premshankar Vishwakarma),118
Mansi More,35
kirti nagpure,120
divesh,84
Arjun More,120
Onkar Nikam,115
Atharv Rokade,115
Sanchita khule,117
Sanskar lasankar,111
prasad lodhe,48
Nabade Yash,114
Redmi 9A,98
Aditya  Meherkhamb,78
saisha divate,120
Sahil Kolpe,119
ankita wagh,116
Varsha Mhais ,34
Barguje Sajeri,126
Chaitali Bankar,122
Gauri wakchaure,112
vaishnavi kshirsagar,122
Akshada Navnath Adhav,42
Pratiksha Sudake,110
Ishwari Thorat09,124
Onkar Lokhande,123
Patole Aarti,108
AdminTBS,123
Kanak Gorde,115
267898aishnavi Dube,1
Aryan Thorat,4
Gauri Thube,67
Shweta Dhongade,111
Prasad Lodhe,60
Atharva barhate,8
ketan sawant,121
Gayatri Gawali,120
Ankit Matsagar,118
amruta mirikar,125
Kalyani Pawar,116
Sakshi Shelar,112
Siddhi Lad,121
Samiksha Gawali,110
vivo V2506,95
shruti shinde (vaishnavi wayde),114
Vaibhavi Chine,115
Snehal Kokate,3
Shravani Paithankar,59
priyanka kashid,128
gaurav,117
Bhakti Khanapure,110
Om Rajput,67
Vaishnavi Dube,113
Trupti waghmode,120
Dipika Argade,121
Sakshi Dawkhar,125
shreya valekar,128
Siddhi Bhagwat,118
Sushant Nalawade,117
Komal Sumb,123
Ankit Matsagar,116
Rutuja Dhule,97
Piyush Borse,104
Vaibhav Waghadkar,119
Vedika Raut,119
Siddhi Kaitake,116
Akshada Kulkarni,111
Aarya pawar,10
Shreya Bidave,122
Anushka Patil,107
Ritesh Shelke,109
Vaishnavi Gobre,23
shravani lalsare,111
Dnyaneshwari Jawale,2
Jui kulkarni,116
Ishwari Mate,117
Dnyaneshwari Jawale,111
Bhakti Suruse,129
Sayali Deokar,100
Daulat Ahire,114
Kaveri Dongare,121
pallavi pawar,117
Sakshi Pekhale,115
Chaitanya Matsagar,117
Sakshi Avhad,116"""

RAW_CSV3 = """Mrunal Dambir,80
vedant Bhakare,109
Vaibhavi Lokhande,2
Aditya,8
Krushna Matsagar,112
Snehal Mahale,117
Aryan Rajput,115
swaleha shaikh,115
Anaya Darade,51
Gauri Lahoti,123
Aarya Pawar (AARYA PAWAR),112
Pratik Aher,109
Tanishka,123
mahajan sakshi madhav (mahajan sakshi),121
Siddhi Lad,23
komal  Bamhnavat,110
Vedika Gade,109
sakshi chine,115
Rutusha Aher,12
Sejal Lasankar,114
Arati Gudaghe,116
virajit Chavan,104
Misal Ajinkya,1
patole aarti,103
Omkar Shelke,122
Tanika Badhe,98
Tanmay Ambade,83
Aditi Bhosale,122
Dharam wagh,32
Snehal Jadhav,113
Shruti patole,102
Gauri Musmade,122
Kajal Tupke,121
Aryan Mohite,97
realme,88
Samruddhi Satpute,113
Vedant Thorat,118
gaurav mohare,117
sanika Gorde,121
yashika sharma,106
shruti shinde,114
Dhanashree Tambe,115
Roshan Chine,91
Sujal Anarthe,108
Snehal Kokate,119
sudak,115
Darshan Mhaise,121
Vaishnavi Sachin Jadhav,116
kaveri raut,114
Ankita wagh,112
Aman patel,89
Rohini Pawar,119
Pawar Vaishnavi,77
chandani Vishwakarma,120
OM WAGH,78
Shruti Avhale,119
Mohit Jagtap,116
Rutusha Prashant Aher,92
Anjali Alawane,86
Tanvi,119
Mansi More,121
pawar shruti kishor (shruti pawar),122
kirti nagpure,116
divesh,31
Onkar Nikam,117
Sanchita khule,104
Sanskar lasankar,112
prasad lodhe,91
Nabade Yash,117
Aditya  Meherkhamb,116
Redmi 9A,37
saisha divate,119
Sahil Kolpe,118
Varsha Mhais ,120
Barguje Sajeri,123
Chaitali Bankar,123
Gauri wakchaure,122
vaishnavi kshirsagar,123
Akshada Navnath Adhav,70
Ishwari Thorat09,122
sakshi shelar,43
Ankit Matsagar,81
Mohsin,4
Onkar Lokhande,124
Aditya chavan,16
AdminTBS,127
Kanak Gorde,116
Gauri Thube,120
Atharva barhate,112
Shweta Dhongade,110
Prasad Lodhe,2
Ritesh Shelke,117
ketan sawant,119
Gayatri Gawali,119
amruta mirikar,123
Kalyani Pawar,106
Sakshi Shelar,53
Siddhi Lad,117
Samiksha Gawali,78
vivo V2506,90
Hp,1
Vaibhavi Chine,93
Shravani Paithankar,119
priyanka kashid,124
gaurav,116
Bhakti Khanapure,109
Snehal Jadhav,2
Om Rajput,54
Vaishnavi Dube,111
Trupti waghmode,119
Dipika Argade,119
Sakshi Dawkhar,115
Dipali Suryavanshi,117
Shreyash Bhand,4
Atharav Mhaske,20
Siddhi Bhagwat,115
Pallavi Pawar,112
Lokhande vaibhavi,112
Sushant Mali,116
Komal Sumb,11
shruti shinde,114
Ankit Matsagar,75
Rutuja Dhule,101
Piyush Borse,64
Vaibhav Waghadkar,119
shreya valekar,123
Vedika Raut,120
Siddhi Kaitake,117
Akshada Kulkarni,120
Sushant Nalawade,114
Shreya Bidave,123
Arjun More,4
Anushka Patil,97
Vaishnavi Gobre,33
shravani lalsare,113
Jui kulkarni,123
Ishwari Mate,117
Lenovo,112
Dnyaneshwari Jawale,112
Bhakti Suruse,124
DIVESH BARHATE,78
Sayali Deokar,103
Daulat Ahire,117
Atharva Ashtekar,106
Kaveri Dongare,115
Sakshi Pekhale,117
Sakshi Avhad,116
Ankit Matsagar,119
Chaitanya Matsagar,88"""

# ─── NAME → ENROLLMENT MAPPING ───────────────────────────────────────────────
# Maps various Zoom display-name patterns to enrollment numbers.
# A single enrollment can have multiple zoom-name aliases.

NAME_MAP = {
    # key = zoom name lower-stripped, value = enrollment
    "mrunal dambir": "24610930147",
    "vedant bhakare": "24610930304",
    "bhakare vedant parasram": "24610930304",
    "daulat ahire (lenovo)": "24610930116",
    "daulat ahire": "24610930116",
    "lenovo": "24610930116",
    "vaibhavi lokhande": "24610930219",
    "lokhande vaibhavi": "24610930219",
    "snehal mahale": "24610930221",
    "mahale snehal prasad": "24610930221",
    "aryan rajput": "24610930259",
    "aryan surajsingh rajput": "24610930259",
    "dipali suryavanshi": "24610930288",
    "suryavanshi dipali digambar": "24610930288",
    "swaleha shaikh": "24610930271",
    "shaikh swaleha mazhar": "24610930271",
    "kaveri raut": "24610930262",
    "anaya darade": "24610930150",
    "darade anaya mohan": "24610930150",
    "gauri lahoti": "25610930123",
    "lahoti gauri ganesh": "25610930123",
    "aarya pawar": "24610930121",
    "aarya pawar (aarya pawar)": "24610930121",
    "arya ravindra pawar": "24610930121",
    "aarya pawar": "24610930121",
    "pratik aher": "24610930113",
    "pratik rajendra aher": "24610930113",
    "tanishka": "24610930193",
    "kakade tanishka dharmendra": "24610930193",
    "mahajan sakshi": "24610930753",
    "mahajan sakshi madhav (mahajan sakshi)": "24610930753",
    "komal  bamhnavat": "24610930128",
    "komal bamhnavat": "24610930128",
    "bamhnavat komal ramesh": "24610930128",
    "vedika gade": "24610930165",
    "vedika babasaheb gade": "24610930165",
    "sakshi chine": "24610930145",
    "chine sakshi vasant": "24610930145",
    "rutusha aher": "24610930114",
    "rutusha prashant aher": "24610930114",
    "rutusha aher (rutusha prashant aher)": "24610930114",
    "sejal lasankar": "24610930268",
    "lasankar sejal santosh": "24610930268",
    "arati gudaghe": "24610930178",
    "arati sudam gudaghe": "24610930178",
    "virajit chavan": "24610930143",
    "virajit pradip chavan": "24610930143",
    "patole aarti": "24610930248",
    "patole aarti": "24610930248",
    "aarti pruthviraj patole": "24610930248",
    "omkar shelke": "24610930274",
    "omkar mahesh shelke": "24610930274",
    "tanika badhe": "24610930127",
    "tanika sunil badhe": "24610930127",
    "aditi bhosale": "24610930138",
    "bhosale aditi somnath": "24610930138",
    "shruti patole": "24610930249",
    "shruti sangram patole": "24610930249",
    "gauri musmade": "24610930236",
    "gauri adinath musmade": "24610930236",
    "kajal tupke": "24910630299",
    "kajal kakasaheb tupke": "24910630299",
    "samruddhi satpute": "24610930267",
    "satpute samruddhi mininath": "24610930267",
    "gaurav mohare": "24610930231",
    "gaurav omprakash mohare": "24610930231",
    "sanika gorde": "24610930176",
    "sanika atul gorde": "24610930176",
    "yashika sharma": "24610930272",
    "yashika pravin sharma": "24610930272",
    "shruti shinde": "24610930280",
    "shruti shinde (vaishnavi wayde)": "24610930280",
    "shinde shruti ganesh": "24610930280",
    "dhanashree tambe": "24610930289",
    "dhanashree somnath tambe": "24610930289",
    "roshan chine": "24610930144",
    "roshan ravindra chine": "24610930144",
    "sushant mali": "24610930222",
    "sushant sanjay mali": "24610930222",
    "sujal anarthe": "24610930119",
    "anarthe sujal sachin": "24610930119",
    "snehal kokate": "25610930117",
    "snehal rajendra kokate": "25610930117",
    "kokate snehal rajendra": "25610930117",
    "danish shaikh": "25610930128",
    "danish jabbar shaikh": "25610930128",
    "darshan mhaise": "25610930119",
    "darshan prakash mhaise": "25610930119",
    "aman patel": "25610930120",
    "aman mitthumiya patel": "25610930120",
    "rohini pawar": "24610930251",
    "rohini nanasaheb pawar": "24610930251",
    "pawar vaishnavi": "24610930255",
    "pawar vaishnavi sandip": "24610930255",
    "shruti avhale": "24610930126",
    "shruti sachin avhale": "24610930126",
    "om wagh": "24610930307",
    "om sandip wagh": "24610930307",
    "komal jagtap": "24610930189",
    "jagtap komal dattatray": "24610930189",
    "mohit jagtap": "24610930232",
    "mohit manoj jagtap": "24610930232",
    "anjali alawane": "24610930117",
    "alawane anjali suresh": "24610930117",
    "shruti pawar": "24610930254",
    "pawar shruti kishor (shruti pawar)": "24610930254",
    "pawar shruti kishor": "24610930254",
    "chandani premshankar vishwakarma": "25610930130",
    "chandani vishwakarma (chandani premshankar vishwakarma)": "25610930130",
    "chandani vishwakarma": "25610930130",
    "mansi more": "24610930235",
    "more mansi babasaheb": "24610930235",
    "kirti nagpure": "24610930238",
    "nagpure kirti jaywant": "24610930238",
    "divesh": "24610930132",
    "divesh barhate": "24610930132",
    "barhate divesh sandip": "24610930132",
    "arjun more": "24610930234",
    "more arjun shankar": "24610930234",
    "onkar nikam": "24610930243",
    "nikam onkar sandip": "24610930243",
    "atharv rokade": "24610930313",
    "atharv balasaheb rokade": "24610930313",
    "sanchita khule": "24610930204",
    "khule sanchita sandip": "24610930204",
    "sanskar lasankar": "24610930215",
    "sanskar pramod lasankar": "24610930215",
    "aditya  meherkhamb": "25610930118",
    "aditya rajendra meherkhamb": "25610930118",
    "saisha divate": "24610930163",
    "divate saisha sandip": "24610930163",
    "sahil kolpe": "24610930206",
    "sahil sunil kolpe": "24610930206",
    "vaishnavi jadhav": "24610930188",
    "jadhav vaishnavi sachin": "24610930188",
    "vaishnavi sachin jadhav": "24610930188",
    "barguje sajeri": "24610930130",
    "barguje sajeri krushna": "24610930130",
    "chaitali bankar": "24610930129",
    "chaitali uttam bankar": "24610930129",
    "gauri wakchaure": "24610930309",
    "gauri bajirao wakchaure": "24610930309",
    "vaishnavi kshirsagar": "25610930121",
    "kshirsagar vaishnavi anil": "25610930121",
    "akshada navnath adhav": "24610930112",
    "akshada": "24610930112",
    "pratiksha sudake": "24610930285",
    "pratiksha rajendra sudake": "24610930285",
    "ishwari thorat09": "24610930295",
    "ishwari thorat": "24610930295",
    "onkar lokhande": "24610930218",
    "lokhande onkar santosh": "24610930218",
    "kanak gorde": "24610930175",
    "kanak gorakh gorde": "24610930175",
    "gauri thube": "24610930297",
    "gauri madhav thube": "24610930297",
    "shweta dhongade": "24610930159",
    "dhongade shweta shashikant": "24610930159",
    "prasad lodhe": "24610930216",
    "lodhe prasad changdev": "24610930216",
    "atharva barhate": "24610930131",
    "atharva sunil barhate": "24610930131",
    "tanmay": "24610930118",
    "tanmay ambade": "24610930118",
    "tanmay ajit ambade": "24610930118",
    "ankita wagh (admin)": "24610930305",
    "ankita wagh": "24610930305",
    "wagh ankita": "24610930305",
    "ketan sawant": "25610930122",
    "ketan ashok sawant": "25610930122",
    "amruta mirikar": "24610930230",
    "mirikar amruta mahendra": "24610930230",
    "kalyani pawar": "24610930250",
    "kalyani rajendra pawar": "24610930250",
    "sakshi shelar": "25610930129",
    "sakshi shelar": "25610930129",
    "shelar sakshi shivling": "25610930129",
    "siddhi lad": "24610930214",
    "siddhi vinodkumar lad": "24610930214",
    "ankit matsagar": "24610930225",
    "ankit balasaheb matsagar": "24610930225",
    "samiksha gawali": "24610930170",
    "vaibhavi chine": "24610930146",
    "vaibhavi chine (roshan chine)": "24610930146",
    "vaibhavi vilas chine": "24610930146",
    "shravani paithankar": "24610930246",
    "paithankar shravani jagdish": "24610930246",
    "priyanka kashid": "24610930197",
    "kashid priyanka raosaheb": "24610930197",
    "gaurav": "24610930291",
    "gaurav tele": "24610930291",
    "bhakti khanapure": "25610930116",
    "bhakti ajay khanapure": "25610930116",
    "snehal jadhav": "24610930185",
    "jadhav snehal anil": "24610930185",
    "om rajput": "25610930127",
    "om subhash rajput": "25610930127",
    "vaishnavi dube": "25610930111",
    "267898aishnavi dube": "25610930111",
    "vaishnavi babasabeb dube": "25610930111",
    "trupti waghmode": "24610930308",
    "trupti ganesh waghmode": "24610930308",
    "dipika argade": "24610930120",
    "argade dipika changdeo": "24610930120",
    "sakshi dawkhar": "24610930153",
    "dawkhar sakshi mahesh": "24610930153",
    "vedant thorat": "24610930303",
    "vedant anil thorat": "24610930303",
    "shreyash bhand": "24610930135",
    "shreyash vikas bhand": "24610930135",
    "siddhi bhagwat": "24610930133",
    "bhagwat siddhi babasaheb": "24610930133",
    "sushant nalawade": "24610930239",
    "sushant rajesh nalawade": "24610930239",
    "komal sumb": "24610930286",
    "komal sanjay sumb": "24610930286",
    "rutuja dhule": "24610930160",
    "rutuja jagannath dhule": "24610930160",
    "piyush borse": "24610930140",
    "piyush sagar borse": "24610930140",
    "vaibhav waghadkar": "23610930307",
    "vaibhav sainath waghadkar": "23610930307",
    "shreya valekar": "24610930302",
    "shreya mohan valekar": "24610930302",
    "vedika raut": "24610930447",
    "vedika kishor raut": "24610930447",
    "siddhi kaitake": "25610930115",
    "kaitake siddhi ramchandra": "25610930115",
    "akshada kulkarni": "24610930208",
    "akshada narayan kulkarni": "24610930208",
    "shreya bidave": "24610930139",
    "shreya sandeep bidave": "24610930139",
    "gayatri gawali": "24610930169",
    "gayatri somnath gawali": "24610930169",
    "anushka patil": "24610930247",
    "anushka rajiv patil": "24610930247",
    "ritesh shelke": "24610930275",
    "shelke ritesh ramesh": "24610930275",
    "yash nabade": "24610930237",
    "nabade yash": "24610930237",
    "nabade yash rajendra": "24610930237",
    "shravani lalsare": "25610930124",
    "shravani harish lalsare": "25610930124",
    "jui kulkarni": "24610930210",
    "jui atul kulkarni": "24610930210",
    "ishwari mate": "24610930224",
    "mate ishwari nandkishor": "24610930224",
    "dnyaneshwari jawale": "24610930190",
    "jawale dnyaneshwari babasaheb": "24610930190",
    "bhakti suruse": "24610930287",
    "bhakti sharad suruse": "24610930287",
    "sayali deokar": "24610930155",
    "sayali sunil deokar": "24610930155",
    "atharva ashtekar": "24610930123",
    "atharva rajesh ashtekar": "24610930123",
    "mayuri nighote": "24610930242",
    "nighote mayuri": "24610930242",
    "nighote mayuri arun": "24610930242",
    "kaveri dongare": "24610930164",
    "dongre kaveri ravindra": "24610930164",
    "vaishnavi gobre": "24610930174",
    "vaishnavi kakasaheb gobre": "24610930174",
    "pallavi pawar": "25610930126",
    "pallavi jagannath pawar": "25610930126",
    "sakshi pekhale": "24610930256",
    "sakshi mahesh pekhale": "24610930256",
    "sakshi avhad": "24610930125",
    "sakshi bapusaheb avhad": "24610930125",
    "tanvi kurhe": "24610930213",
    "tanvi": "24610930213",
    "kurhe tanvi jitendra": "24610930213",
    "krushna matsagar": "24610830227",
    "matsagar krushna nitin": "24610830227",
    "dharam wagh": "24610930306",
    "wagh dharam ambadas": "24610930306",
    "aryan thorat": "24610930122",
    "aryan dipak thorat": "24610930122",
    "aryan mohite": "26610930233",
    "mohite aryan dadasaheb": "26610930233",
    "varsha mhais": "24610930228",
    "varsha mhais ": "24610930228",
    "mhais varsha sunil": "24610930228",
    "chaitanya matsagar": "24610930226",
    "chaitanya pravin matsagar": "24610930226",
    "aditya chavan": "24610930141",
    "sudak": "24610930285",   # likely Pratiksha Sudake
    "sakshi shelar": "25610930129",
    "pallavi pawar": "25610930126",
}

# ─── PARSE CSV DATA ───────────────────────────────────────────────────────────

def parse_raw(raw):
    """Return dict {enrollment: total_minutes} and also raw {zoom_name: minutes}"""
    enroll_dur = {}
    raw_dur = {}
    for line in raw.strip().split("\n"):
        line = line.strip()
        if not line:
            continue
        parts = line.rsplit(",", 1)
        if len(parts) != 2:
            continue
        name_raw, dur_str = parts[0].strip(), parts[1].strip()
        try:
            dur = int(dur_str)
        except ValueError:
            continue
        name_key = name_raw.lower().strip()
        enroll = NAME_MAP.get(name_key)
        if enroll:
            enroll_dur[enroll] = enroll_dur.get(enroll, 0) + dur
        raw_dur[name_raw] = raw_dur.get(name_raw, 0) + dur
    return enroll_dur, raw_dur

dur1, raw1 = parse_raw(RAW_CSV1)
dur2, raw2 = parse_raw(RAW_CSV2)
dur3, raw3 = parse_raw(RAW_CSV3)

MTNG_DUR = {0: 130, 1: 135, 2: 127}   # total meeting minutes per session
PRES_THRESH = 0.40   # 40% of meeting = present
CHEAT_THRESH = 20    # ≤20 min = cheat/suspicious

def mark(dur_map, session_idx):
    """Return dict {enrollment: 'P'/'A'} for all students."""
    result = {}
    threshold = MTNG_DUR[session_idx] * PRES_THRESH
    for s in STUDENTS:
        enroll = s[2]
        dur = dur_map.get(enroll, 0)
        result[enroll] = "P" if dur >= threshold else "A"
    return result

att8  = mark(dur1, 0)   # June 8
att9  = mark(dur2, 1)   # June 9
att10 = mark(dur3, 2)   # June 10

# ─── BUILD EXCEL ──────────────────────────────────────────────────────────────

DATES = [
    "Tue, 3 Jun 2026",
    "Wed, 4 Jun 2026",
    "Thu, 5 Jun 2026",
    "Fri, 6 Jun 2026",
    "Mon, 9 Jun 2026",
    "Tue, 10 Jun 2026",
    "Wed, 11 Jun 2026",
]

# The user provided data for June 2-5. The CSVs cover June 8-10.
# We'll label columns as: Jun 2, Jun 3, Jun 4, Jun 5, Jun 8, Jun 9, Jun 10
DATE_LABELS = [
    "Tue\n02-Jun-26",
    "Wed\n03-Jun-26",
    "Thu\n04-Jun-26",
    "Fri\n05-Jun-26",
    "Mon\n08-Jun-26",
    "Tue\n09-Jun-26",
    "Wed\n10-Jun-26",
]
SESSION_NUMS = ["111","113","112","111","","",""]

# Colours
C_HEADER_BG   = "1F4E79"
C_HEADER_FG   = "FFFFFF"
C_DATE_BG     = "2E75B6"
C_DATE_FG     = "FFFFFF"
C_PRESENT     = "C6EFCE"
C_ABSENT      = "FFC7CE"
C_P_FONT      = "375623"
C_A_FONT      = "9C0006"
C_ROW_ALT     = "EEF3FB"
C_ROW_NORM    = "FFFFFF"
C_TOTAL_BG    = "FFF2CC"

def make_fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Attendance Jun 2-10"

# Title row
ws.merge_cells("A1:K1")
title_cell = ws["A1"]
title_cell.value = "MOBILE APP DEVELOPMENT — ATTENDANCE REGISTER (Jun 2 – Jun 10, 2026)"
title_cell.font = Font(bold=True, size=13, color=C_HEADER_FG)
title_cell.fill = make_fill(C_HEADER_BG)
title_cell.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 30

# Header row 2: column names
headers = ["Sr.No", "Full Name", "Enrollment No"] + DATE_LABELS + ["Total P", "Total A", "%"]
col_widths = [6, 32, 16] + [10]*7 + [8, 8, 7]

for ci, (h, w) in enumerate(zip(headers, col_widths), start=1):
    cell = ws.cell(row=2, column=ci, value=h)
    cell.font = Font(bold=True, color=C_DATE_FG, size=9)
    cell.fill = make_fill(C_DATE_BG)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border()
    ws.column_dimensions[get_column_letter(ci)].width = w

ws.row_dimensions[2].height = 36

# Data rows
att_maps = [None, None, None, None, att8, att9, att10]

enroll_to_student = {s[2]: s for s in STUDENTS}

for ri, s in enumerate(STUDENTS):
    sr, name, enroll = s[0], s[1], s[2]
    prev4 = list(s[3:7])   # Jun 2-5
    new3 = [att8.get(enroll,"A"), att9.get(enroll,"A"), att10.get(enroll,"A")]
    all7 = prev4 + new3

    row_idx = ri + 3
    bg = C_ROW_ALT if ri % 2 == 0 else C_ROW_NORM

    # Sr
    c = ws.cell(row=row_idx, column=1, value=sr)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.fill = make_fill(bg); c.border = thin_border()
    # Name
    c = ws.cell(row=row_idx, column=2, value=name)
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.fill = make_fill(bg); c.border = thin_border()
    # Enrollment
    c = ws.cell(row=row_idx, column=3, value=enroll)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.fill = make_fill(bg); c.border = thin_border()
    # Attendance columns
    for di, att in enumerate(all7):
        c = ws.cell(row=row_idx, column=4+di, value=att)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.font = Font(bold=True,
                      color=C_P_FONT if att=="P" else C_A_FONT,
                      size=10)
        c.fill = make_fill(C_PRESENT if att=="P" else C_ABSENT)
        c.border = thin_border()

    total_p = all7.count("P")
    total_a = all7.count("A")
    pct = round(total_p / 7 * 100)

    c = ws.cell(row=row_idx, column=11, value=total_p)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.fill = make_fill(C_TOTAL_BG); c.border = thin_border()
    c.font = Font(bold=True, color="375623")

    c = ws.cell(row=row_idx, column=12, value=total_a)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.fill = make_fill(C_TOTAL_BG); c.border = thin_border()
    c.font = Font(bold=True, color=C_A_FONT if total_a > 0 else "375623")

    c = ws.cell(row=row_idx, column=13, value=f"{pct}%")
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.fill = make_fill(C_TOTAL_BG); c.border = thin_border()
    c.font = Font(bold=True,
                  color="9C0006" if pct < 75 else ("375623" if pct == 100 else "7F6000"))

ws.freeze_panes = "D3"

# ─── SHEET 2: DAILY SUMMARY ──────────────────────────────────────────────────
ws2 = wb.create_sheet("Summary")
summary_headers = ["Date","Session","Meeting Duration (min)","Students Present","Students Absent","Attendance %"]
for ci, h in enumerate(summary_headers, 1):
    cell = ws2.cell(row=1, column=ci, value=h)
    cell.font = Font(bold=True, color=C_HEADER_FG)
    cell.fill = make_fill(C_HEADER_BG)
    cell.alignment = Alignment(horizontal="center", vertical="center")

ws2.column_dimensions["A"].width = 20
ws2.column_dimensions["B"].width = 10
ws2.column_dimensions["C"].width = 22
ws2.column_dimensions["D"].width = 20
ws2.column_dimensions["E"].width = 18
ws2.column_dimensions["F"].width = 16

days_info = [
    ("Tue 02-Jun-26","111",None,   [s[3] for s in STUDENTS]),
    ("Wed 03-Jun-26","113",None,   [s[4] for s in STUDENTS]),
    ("Thu 04-Jun-26","112",None,   [s[5] for s in STUDENTS]),
    ("Fri 05-Jun-26","111",None,   [s[6] for s in STUDENTS]),
    ("Mon 08-Jun-26","",  130,    [att8.get(s[2],"A") for s in STUDENTS]),
    ("Tue 09-Jun-26","",  135,    [att9.get(s[2],"A") for s in STUDENTS]),
    ("Wed 10-Jun-26","",  127,    [att10.get(s[2],"A") for s in STUDENTS]),
]
for ri, (date, sess, mtg_dur, marks) in enumerate(days_info, 2):
    present = marks.count("P")
    absent  = marks.count("A")
    total   = present + absent
    pct     = round(present/total*100) if total else 0
    row_bg  = C_ROW_ALT if ri % 2 == 0 else C_ROW_NORM

    vals = [date, sess, mtg_dur if mtg_dur else "—", present, absent, f"{pct}%"]
    for ci, v in enumerate(vals, 1):
        cell = ws2.cell(row=ri, column=ci, value=v)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = make_fill(row_bg)
        cell.border = thin_border()

path1 = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Attendance_Report.xlsx")
wb.save(path1)
print(f"Saved: {path1}")

# ─── EXCEL 2: CHEATING ALERT ─────────────────────────────────────────────────
# Students who joined for ≤ CHEAT_THRESH minutes in at least one of the 3 new sessions

wb2 = openpyxl.Workbook()
ws3 = wb2.active
ws3.title = "Suspicious Short Attendance"

ws3.merge_cells("A1:G1")
tc = ws3["A1"]
tc.value = "SUSPICIOUS / SHORT ATTENDANCE ALERT — Jun 8, 9, 10 Zoom Sessions"
tc.font = Font(bold=True, size=12, color="FFFFFF")
tc.fill = make_fill("C00000")
tc.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 28

headers3 = ["Sr.No","Full Name","Enrollment No",
            "08-Jun Min","09-Jun Min","10-Jun Min","Flag"]
col_w3   = [6, 32, 16, 12, 12, 12, 35]
for ci, (h, w) in enumerate(zip(headers3, col_w3), 1):
    cell = ws3.cell(row=2, column=ci, value=h)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = make_fill("7B0000")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border()
    ws3.column_dimensions[get_column_letter(ci)].width = w

cheat_rows = []
for s in STUDENTS:
    sr, name, enroll = s[0], s[1], s[2]
    m8  = dur1.get(enroll, 0)
    m9  = dur2.get(enroll, 0)
    m10 = dur3.get(enroll, 0)

    flags = []
    if att8[enroll] == "P" and m8 <= CHEAT_THRESH:
        flags.append(f"Jun 8: only {m8} min")
    if att9[enroll] == "P" and m9 <= CHEAT_THRESH:
        flags.append(f"Jun 9: only {m9} min")
    if att10[enroll] == "P" and m10 <= CHEAT_THRESH:
        flags.append(f"Jun 10: only {m10} min")

    # Also flag if marked absent but appeared briefly
    if att8[enroll] == "A" and 0 < m8 <= CHEAT_THRESH:
        flags.append(f"Jun 8: brief {m8} min (absent)")
    if att9[enroll] == "A" and 0 < m9 <= CHEAT_THRESH:
        flags.append(f"Jun 9: brief {m9} min (absent)")
    if att10[enroll] == "A" and 0 < m10 <= CHEAT_THRESH:
        flags.append(f"Jun 10: brief {m10} min (absent)")

    if flags:
        cheat_rows.append((sr, name, enroll, m8, m9, m10, "; ".join(flags)))

for ri, row in enumerate(cheat_rows, 3):
    bg = C_ROW_ALT if ri % 2 == 0 else C_ROW_NORM
    for ci, val in enumerate(row, 1):
        cell = ws3.cell(row=ri, column=ci, value=val)
        cell.alignment = Alignment(horizontal="center" if ci != 2 else "left",
                                   vertical="center", wrap_text=(ci==7))
        cell.border = thin_border()
        if ci in (4,5,6) and isinstance(val, int) and val <= CHEAT_THRESH and val > 0:
            cell.fill = make_fill("FFC7CE")
            cell.font = Font(bold=True, color="9C0006")
        else:
            cell.fill = make_fill(bg)
            if ci == 7:
                cell.font = Font(italic=True, color="7B0000", size=9)

ws3.row_dimensions[1].height = 28

# Sheet 2 in cheat workbook: full duration table for all students
ws4 = wb2.create_sheet("All Students Duration")
ws4.merge_cells("A1:F1")
tc2 = ws4["A1"]
tc2.value = "All Students — Zoom Duration (minutes) for Jun 8, 9, 10"
tc2.font = Font(bold=True, size=12, color="FFFFFF")
tc2.fill = make_fill(C_HEADER_BG)
tc2.alignment = Alignment(horizontal="center", vertical="center")

h4 = ["Sr.No","Full Name","Enrollment No","08-Jun Min","09-Jun Min","10-Jun Min"]
cw4 = [6, 32, 16, 12, 12, 12]
for ci, (h, w) in enumerate(zip(h4, cw4), 1):
    cell = ws4.cell(row=2, column=ci, value=h)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = make_fill(C_DATE_BG)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = thin_border()
    ws4.column_dimensions[get_column_letter(ci)].width = w

for ri, s in enumerate(STUDENTS, 3):
    sr, name, enroll = s[0], s[1], s[2]
    m8  = dur1.get(enroll, 0)
    m9  = dur2.get(enroll, 0)
    m10 = dur3.get(enroll, 0)
    bg  = C_ROW_ALT if ri % 2 == 0 else C_ROW_NORM
    for ci, val in enumerate([sr, name, enroll, m8, m9, m10], 1):
        cell = ws4.cell(row=ri, column=ci, value=val)
        cell.alignment = Alignment(horizontal="center" if ci != 2 else "left",
                                   vertical="center")
        cell.border = thin_border()
        if ci in (4,5,6) and isinstance(val, int):
            if val == 0:
                cell.fill = make_fill("FFC7CE")
                cell.font = Font(color="9C0006")
            elif val <= CHEAT_THRESH:
                cell.fill = make_fill("FFEB9C")
                cell.font = Font(bold=True, color="7F6000")
            else:
                cell.fill = make_fill(C_PRESENT)
                cell.font = Font(color=C_P_FONT)
        else:
            cell.fill = make_fill(bg)

path2 = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Cheating_Alert.xlsx")
wb2.save(path2)
print(f"Saved: {path2}")
print(f"\nSuspicious students found: {len(cheat_rows)}")
print("\nSample (first 10):")
for r in cheat_rows[:10]:
    print(f"  {r[0]:3}. {r[1]:<35} {r[6]}")
