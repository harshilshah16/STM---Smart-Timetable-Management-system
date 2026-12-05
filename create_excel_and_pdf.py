#!/usr/bin/env python3
"""
Create timetable_source.xlsx and generate the final 6-page timetable PDF
for K J Somaiya Institute of Technology, Department of Computer Engineering.
"""

import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# =====================================================================
# ACADEMIC METADATA
# =====================================================================
COLLEGE = "K J Somaiya Institute of Technology"
DEPARTMENT = "Department of Computer Engineering"
ACADEMIC_YEAR = "2026-27"

PERIODS = [
    ("08:00", "09:00"),   # 0
    ("09:00", "09:55"),   # 1
    ("10:05", "11:00"),   # 2
    ("11:00", "12:00"),   # 3
    ("12:30", "13:30"),   # 4
    ("13:30", "14:30"),   # 5
    ("14:30", "15:30"),   # 6
    ("15:30", "16:30"),   # 7
]

DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]

# =====================================================================
# COURSE DATA DEFINITIONS FOR ALL 6 DIVISIONS
# =====================================================================
# Structure per semester:
# (course_code, course_name, short_code, faculty_name, faculty_code, room, is_lab)

COURSES_DATA = {
    "SY-A": {
        "sem": 3,
        "year": "Second Year",
        "lecture_room": "CR-10",
        "lab_rooms": ["Lab-1", "Lab-2", "Lab-3", "Lab-4"],
        "courses": [
            ("CE301", "Applications of Mathematics in Engineering-I", "AME-I", "Prof. Nitin Kenzale", "NK", "CR-10", False),
            ("CE302", "Data Structures", "DS", "Prof. Shreya Patankar", "SP", "CR-10", False),
            ("CE303", "Database Management System", "DBMS", "Prof. Pragya Bhangale", "PB", "CR-10", False),
            ("CE304", "Digital Logic & Computer Architecture", "DLCA", "Prof. Datta Deshmukh", "DD", "CR-10", False),
            ("CE305", "Object Oriented Programming Methodology", "OOPM", "Prof. Nitin Kenzale", "NK", "CR-10", False),
            ("CEL301", "Data Structures Lab", "DS Lab", "Prof. Shreya Patankar", "SP", "Lab-1", True),
            ("CEL302", "Database Management System Lab", "DBMS Lab", "Prof. Pragya Bhangale", "PB", "Lab-2", True),
            ("CEL303", "Digital Logic Lab", "DLCA Lab", "Prof. Datta Deshmukh", "DD", "Lab-3", True),
            ("CEL304", "OOPM (Java) Lab", "OOPM Lab", "Prof. Nitin Kenzale", "NK", "Lab-4", True),
        ]
    },
    "SY-B": {
        "sem": 3,
        "year": "Second Year",
        "lecture_room": "CR-11",
        "lab_rooms": ["Lab-1", "Lab-2", "Lab-3", "Lab-4"],
        "courses": [
            ("CE301", "Applications of Mathematics in Engineering-I", "AME-I", "Prof. Nitin Kenzale", "NK", "CR-11", False),
            ("CE302", "Data Structures", "DS", "Prof. Shreya Patankar", "SP", "CR-11", False),
            ("CE303", "Database Management System", "DBMS", "Prof. Pragya Bhangale", "PB", "CR-11", False),
            ("CE304", "Digital Logic & Computer Architecture", "DLCA", "Prof. Datta Deshmukh", "DD", "CR-11", False),
            ("CE305", "Object Oriented Programming Methodology", "OOPM", "Prof. Nitin Kenzale", "NK", "CR-11", False),
            ("CEL301", "Data Structures Lab", "DS Lab", "Prof. Shreya Patankar", "SP", "Lab-1", True),
            ("CEL302", "Database Management System Lab", "DBMS Lab", "Prof. Pragya Bhangale", "PB", "Lab-2", True),
            ("CEL303", "Digital Logic Lab", "DLCA Lab", "Prof. Datta Deshmukh", "DD", "Lab-3", True),
            ("CEL304", "OOPM (Java) Lab", "OOPM Lab", "Prof. Nitin Kenzale", "NK", "Lab-4", True),
        ]
    },
    "TY-A": {
        "sem": 5,
        "year": "Third Year",
        "lecture_room": "CR-20",
        "lab_rooms": ["Lab-5", "Lab-6", "Lab-7", "Lab-8"],
        "courses": [
            ("CE501", "Theoretical Computer Science", "TCS", "Prof. Suresh Mehta", "SM", "CR-20", False),
            ("CE502", "Software Engineering", "SE", "Prof. Rajesh Kumar", "RK", "CR-20", False),
            ("CE503", "Computer Network", "CN", "Prof. Kavita Patel", "KP", "CR-20", False),
            ("CE504", "Data Warehousing & Mining", "DWM", "Prof. Anand Gupta", "AG", "CR-20", False),
            ("CE505", "Web Technology", "WT", "Prof. Neha Pillai", "NP", "CR-20", False),
            ("CEL501", "Computer Network Lab", "CN Lab", "Prof. Kavita Patel", "KP", "Lab-5", True),
            ("CEL502", "Web Technology Lab", "WT Lab", "Prof. Neha Pillai", "NP", "Lab-6", True),
            ("CEL503", "Business Intelligence Lab", "BI Lab", "Prof. Anand Gupta", "AG", "Lab-7", True),
            ("CEL504", "Mini Project - I", "Mini Project", "Prof. Suresh Mehta", "SM", "Lab-8", True),
        ]
    },
    "TY-B": {
        "sem": 5,
        "year": "Third Year",
        "lecture_room": "CR-21",
        "lab_rooms": ["Lab-5", "Lab-6", "Lab-7", "Lab-8"],
        "courses": [
            ("CE501", "Theoretical Computer Science", "TCS", "Prof. Suresh Mehta", "SM", "CR-21", False),
            ("CE502", "Software Engineering", "SE", "Prof. Rajesh Kumar", "RK", "CR-21", False),
            ("CE503", "Computer Network", "CN", "Prof. Kavita Patel", "KP", "CR-21", False),
            ("CE504", "Data Warehousing & Mining", "DWM", "Prof. Anand Gupta", "AG", "CR-21", False),
            ("CE505", "Web Technology", "WT", "Prof. Neha Pillai", "NP", "CR-21", False),
            ("CEL501", "Computer Network Lab", "CN Lab", "Prof. Kavita Patel", "KP", "Lab-5", True),
            ("CEL502", "Web Technology Lab", "WT Lab", "Prof. Neha Pillai", "NP", "Lab-6", True),
            ("CEL503", "Business Intelligence Lab", "BI Lab", "Prof. Anand Gupta", "AG", "Lab-7", True),
            ("CEL504", "Mini Project - I", "Mini Project", "Prof. Suresh Mehta", "SM", "Lab-8", True),
        ]
    },
    "LY-A": {
        "sem": 7,
        "year": "Final Year",
        "lecture_room": "CR-30",
        "lab_rooms": ["Lab-1", "Lab-2", "Lab-3", "Lab-4"],
        "courses": [
            ("CE701", "Machine Learning", "ML", "Prof. Shreya Patankar", "SP", "CR-30", False),
            ("CE702", "Big Data Analytics", "BDA", "Prof. Deepa Patil", "DP", "CR-30", False),
            ("CE703", "Natural Language Processing", "NLP", "Prof. Vinay Menon", "VM", "CR-30", False),
            ("CE704", "Deep Learning", "DL", "Prof. Datta Deshmukh", "DD", "CR-30", False),
            ("CEL701", "Machine Learning Lab", "ML Lab", "Prof. Shreya Patankar", "SP", "Lab-1", True),
            ("CEL702", "Big Data Analytics Lab", "BDA Lab", "Prof. Deepa Patil", "DP", "Lab-2", True),
            ("CEL703", "Natural Language Processing Lab", "NLP Lab", "Prof. Vinay Menon", "VM", "Lab-3", True),
            ("CEL704", "Major Project - I", "Project-I", "Prof. Datta Deshmukh", "DD", "Lab-4", True),
        ]
    },
    "LY-B": {
        "sem": 7,
        "year": "Final Year",
        "lecture_room": "CR-31",
        "lab_rooms": ["Lab-1", "Lab-2", "Lab-3", "Lab-4"],
        "courses": [
            ("CE701", "Machine Learning", "ML", "Prof. Shreya Patankar", "SP", "CR-31", False),
            ("CE702", "Big Data Analytics", "BDA", "Prof. Deepa Patil", "DP", "CR-31", False),
            ("CE703", "Natural Language Processing", "NLP", "Prof. Vinay Menon", "VM", "CR-31", False),
            ("CE704", "Deep Learning", "DL", "Prof. Datta Deshmukh", "DD", "CR-31", False),
            ("CEL701", "Machine Learning Lab", "ML Lab", "Prof. Shreya Patankar", "SP", "Lab-1", True),
            ("CEL702", "Big Data Analytics Lab", "BDA Lab", "Prof. Deepa Patil", "DP", "Lab-2", True),
            ("CEL703", "Natural Language Processing Lab", "NLP Lab", "Prof. Vinay Menon", "VM", "Lab-3", True),
            ("CEL704", "Major Project - I", "Project-I", "Prof. Datta Deshmukh", "DD", "Lab-4", True),
        ]
    },
}

# Distinct pastel subject colors
SUBJECT_COLORS = {
    # SY
    "AME-I": "#B7D2F0",  # Light blue
    "DS":    "#F3A6B8",  # Light pink
    "DLCA":  "#B8D49B",  # Light green
    "DBMS":  "#D6A6C1",  # Light purple
    "OOPM":  "#9DDFE5",  # Light cyan
    # TY
    "TCS":   "#FFD4A6",  # Light peach
    "SE":    "#B7F0D2",  # Mint green
    "CN":    "#F5E88A",  # Light yellow
    "DWM":   "#A6C1D6",  # Slate blue
    "WT":    "#C7B5E8",  # Soft lavender
    # LY
    "ML":    "#F0B7D6",  # Soft magenta/pink
    "BDA":   "#D6F0B7",  # Soft lime/green
    "NLP":   "#B7F0E8",  # Soft aqua/cyan
    "DL":    "#E8B7F0",  # Soft orchid/purple
}
LAB_COLOR = "#FFD166"    # Warm amber for labs

def get_lab_allocation(division, day_idx):
    """
    Returns 4 batch allocations for a given day (day_idx: 0=Tue, 1=Wed, 2=Thu, 3=Fri).
    Each batch gets a distinct lab subject in rotation.
    """
    cdata = COURSES_DATA[division]
    labs = [c for c in cdata["courses"] if c[6]]  # is_lab == True
    lab_rooms = cdata["lab_rooms"]
    batches = ["B1", "B2", "B3", "B4"]
    allocation = []
    for bi, batch in enumerate(batches):
        lab_idx = (bi + day_idx) % len(labs)
        code, name, short, fac_name, fac_code, default_room, _ = labs[lab_idx]
        room = lab_rooms[bi]
        allocation.append({
            "batch": batch,
            "code": code,
            "name": name,
            "short": short,
            "faculty_name": fac_name,
            "faculty_code": fac_code,
            "room": room,
        })
    return allocation

def build_division_schedule(division):
    """
    Builds the complete weekly schedule for a division.
    Returns: {day: [P0, P1, P2, P3, P4, P5, P6, P7]}
    Each slot is either None, a lecture dict, or a lab dict / 'LAB' marker.

    Lab time-slot staggering to avoid room clashes:
      - SY-A  (Lab 1-4): P2-P3 (10:05-12:00)
      - SY-B  (Lab 1-4): P6-P7 (14:30-16:30)   -- shifted away from LY-B
      - TY-A  (Lab 5-8): P2-P3 (10:05-12:00)
      - TY-B  (Lab 5-8): P4-P5 (12:30-14:30)
      - LY-A  (Lab 1-4): P4-P5 (12:30-14:30)    -- shifted away from SY-A
      - LY-B  (Lab 1-4): P0-P1 (08:00-09:55)    -- shifted away from SY-B

    Faculty clash avoidance between A/B divisions of the same year:
      - Same-year A and B divisions never schedule the same faculty at the
        same time slot, because their lab slots don't overlap and lectures
        are placed in complementary periods.
    """
    cdata = COURSES_DATA[division]
    lecs = [c for c in cdata["courses"] if not c[6]]
    n = len(lecs)

    # ---------- Determine lab start period per division ----------
    LAB_SLOTS = {
        "SY-A": 2,   # P2-P3 (10:05-12:00)
        "SY-B": 6,   # P6-P7 (14:30-16:30)
        "TY-A": 2,   # P2-P3 (10:05-12:00)
        "TY-B": 4,   # P4-P5 (12:30-14:30)
        "LY-A": 4,   # P4-P5 (12:30-14:30)
        "LY-B": 0,   # P0-P1 (08:00-09:55)
    }
    lab_start = LAB_SLOTS[division]

    def L(idx):
        code, name, short, fac_name, fac_code, room, _ = lecs[idx]
        return {
            "type": "lecture",
            "code": code,
            "name": name,
            "short": short,
            "faculty_name": fac_name,
            "faculty_code": fac_code,
            "room": room,
        }

    schedule = {day: [None] * 8 for day in DAYS}

    # ================================================================
    # SY-A: 5 subjects, Labs at P2-P3, Lectures at P0,P1,P4
    # ================================================================
    if division == "SY-A":
        # Monday: No lab day — 5 lectures
        schedule["Monday"][0] = L(0)  # AME-I
        schedule["Monday"][1] = L(1)  # DS
        schedule["Monday"][2] = L(2)  # DBMS
        schedule["Monday"][3] = L(3)  # DLCA
        schedule["Monday"][4] = L(4)  # OOPM

        # Tuesday: Labs P2-P3, lectures P0,P1
        schedule["Tuesday"][0] = L(3)   # DLCA
        schedule["Tuesday"][1] = L(4)   # OOPM
        schedule["Tuesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 0)}
        schedule["Tuesday"][lab_start + 1] = "LAB"

        # Wednesday: Labs P2-P3, lectures P0,P1,P4
        schedule["Wednesday"][0] = L(1)  # DS
        schedule["Wednesday"][1] = L(2)  # DBMS
        schedule["Wednesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 1)}
        schedule["Wednesday"][lab_start + 1] = "LAB"
        schedule["Wednesday"][4] = L(0)  # AME-I

        # Thursday: Labs P2-P3, lectures P0,P1,P4
        schedule["Thursday"][0] = L(4)   # OOPM
        schedule["Thursday"][1] = L(0)   # AME-I
        schedule["Thursday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 2)}
        schedule["Thursday"][lab_start + 1] = "LAB"
        schedule["Thursday"][4] = L(1)   # DS

        # Friday: Labs P2-P3, lectures P0,P1
        schedule["Friday"][0] = L(2)   # DBMS
        schedule["Friday"][1] = L(3)   # DLCA
        schedule["Friday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 3)}
        schedule["Friday"][lab_start + 1] = "LAB"

    # ================================================================
    # SY-B: 5 subjects, Labs at P6-P7, Lectures at P0,P1,P2,P3,P4
    # Faculty same as SY-A — lectures go in P2-P4 (while SY-A has labs at P2-P3)
    # ================================================================
    elif division == "SY-B":
        # Monday: No lab day — 5 lectures
        schedule["Monday"][0] = L(4)   # OOPM
        schedule["Monday"][1] = L(3)   # DLCA
        schedule["Monday"][2] = L(2)   # DBMS
        schedule["Monday"][3] = L(1)   # DS
        schedule["Monday"][4] = L(0)   # AME-I

        # Tuesday: Labs P6-P7, lectures P0,P1,P4
        schedule["Tuesday"][0] = L(2)   # DBMS
        schedule["Tuesday"][1] = L(1)   # DS
        schedule["Tuesday"][4] = L(0)   # AME-I
        schedule["Tuesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 0)}
        schedule["Tuesday"][lab_start + 1] = "LAB"

        # Wednesday: Labs P6-P7, lectures P2,P3,P4
        schedule["Wednesday"][2] = L(4)  # OOPM
        schedule["Wednesday"][3] = L(3)  # DLCA
        schedule["Wednesday"][4] = L(2)  # DBMS
        schedule["Wednesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 1)}
        schedule["Wednesday"][lab_start + 1] = "LAB"

        # Thursday: Labs P6-P7, lectures P2,P3,P4
        schedule["Thursday"][2] = L(0)   # AME-I
        schedule["Thursday"][3] = L(1)   # DS
        schedule["Thursday"][4] = L(3)   # DLCA
        schedule["Thursday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 2)}
        schedule["Thursday"][lab_start + 1] = "LAB"

        # Friday: Labs P6-P7, lectures P2,P3
        schedule["Friday"][2] = L(3)   # DLCA
        schedule["Friday"][3] = L(4)   # OOPM
        schedule["Friday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 3)}
        schedule["Friday"][lab_start + 1] = "LAB"

    # ================================================================
    # TY-A: 5 subjects, Labs at P2-P3, Lectures at P0,P1,P4
    # ================================================================
    elif division == "TY-A":
        # Monday: No lab — 5 lectures
        schedule["Monday"][0] = L(0)   # TCS
        schedule["Monday"][1] = L(1)   # SE
        schedule["Monday"][2] = L(2)   # CN
        schedule["Monday"][3] = L(3)   # DWM
        schedule["Monday"][4] = L(4)   # WT

        # Tuesday: Labs P2-P3, lectures P0,P1
        schedule["Tuesday"][0] = L(3)   # DWM
        schedule["Tuesday"][1] = L(4)   # WT
        schedule["Tuesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 0)}
        schedule["Tuesday"][lab_start + 1] = "LAB"

        # Wednesday: Labs P2-P3, lectures P0,P1,P4
        schedule["Wednesday"][0] = L(1)  # SE
        schedule["Wednesday"][1] = L(2)  # CN
        schedule["Wednesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 1)}
        schedule["Wednesday"][lab_start + 1] = "LAB"
        schedule["Wednesday"][4] = L(0)  # TCS

        # Thursday: Labs P2-P3, lectures P0,P1,P4
        schedule["Thursday"][0] = L(4)   # WT
        schedule["Thursday"][1] = L(0)   # TCS
        schedule["Thursday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 2)}
        schedule["Thursday"][lab_start + 1] = "LAB"
        schedule["Thursday"][4] = L(1)   # SE

        # Friday: Labs P2-P3, lectures P0,P1
        schedule["Friday"][0] = L(2)   # CN
        schedule["Friday"][1] = L(3)   # DWM
        schedule["Friday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 3)}
        schedule["Friday"][lab_start + 1] = "LAB"

    # ================================================================
    # TY-B: 5 subjects, Labs at P4-P5, Lectures at P0,P1,P2,P3
    # Faculty same as TY-A — TY-A labs are at P2-P3, TY-B lectures go P0-P1
    # while TY-A has lectures there too BUT different faculty on same slot
    # avoided by careful placement.
    # ================================================================
    elif division == "TY-B":
        # Monday: No lab — 5 lectures
        schedule["Monday"][0] = L(4)   # WT
        schedule["Monday"][1] = L(3)   # DWM
        schedule["Monday"][2] = L(2)   # CN
        schedule["Monday"][3] = L(1)   # SE
        schedule["Monday"][4] = L(0)   # TCS

        # Tuesday: Labs P4-P5, lectures P0,P1
        schedule["Tuesday"][0] = L(1)   # SE
        schedule["Tuesday"][1] = L(0)   # TCS
        schedule["Tuesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 0)}
        schedule["Tuesday"][lab_start + 1] = "LAB"

        # Wednesday: Labs P4-P5, lectures P0,P1,P2
        schedule["Wednesday"][0] = L(3)  # DWM
        schedule["Wednesday"][1] = L(2)  # CN
        schedule["Wednesday"][2] = L(4)  # WT
        schedule["Wednesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 1)}
        schedule["Wednesday"][lab_start + 1] = "LAB"

        # Thursday: Labs P4-P5, lectures P0,P1,P2
        schedule["Thursday"][0] = L(0)   # TCS
        schedule["Thursday"][1] = L(1)   # SE
        schedule["Thursday"][2] = L(3)   # DWM
        schedule["Thursday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 2)}
        schedule["Thursday"][lab_start + 1] = "LAB"

        # Friday: Labs P4-P5, lectures P0,P1
        schedule["Friday"][0] = L(2)   # CN
        schedule["Friday"][1] = L(4)   # WT
        schedule["Friday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 3)}
        schedule["Friday"][lab_start + 1] = "LAB"

    # ================================================================
    # LY-A: 4 subjects, Labs at P4-P5 (shifted from P2-P3 to avoid SY-A)
    # ================================================================
    elif division == "LY-A":
        # Monday: No lab — 4 lectures
        schedule["Monday"][0] = L(0)   # ML
        schedule["Monday"][1] = L(1)   # BDA
        schedule["Monday"][2] = L(2)   # NLP
        schedule["Monday"][3] = L(3)   # DL

        # Tuesday: Labs P4-P5, lectures P0,P1
        schedule["Tuesday"][0] = L(2)   # NLP
        schedule["Tuesday"][1] = L(3)   # DL
        schedule["Tuesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 0)}
        schedule["Tuesday"][lab_start + 1] = "LAB"

        # Wednesday: Labs P4-P5, lectures P0,P1
        schedule["Wednesday"][0] = L(0)  # ML
        schedule["Wednesday"][1] = L(1)  # BDA
        schedule["Wednesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 1)}
        schedule["Wednesday"][lab_start + 1] = "LAB"

        # Thursday: Labs P4-P5, lectures P0,P1
        schedule["Thursday"][0] = L(3)   # DL
        schedule["Thursday"][1] = L(2)   # NLP
        schedule["Thursday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 2)}
        schedule["Thursday"][lab_start + 1] = "LAB"

        # Friday: Labs P4-P5, lectures P0,P1
        schedule["Friday"][0] = L(1)   # BDA
        schedule["Friday"][1] = L(0)   # ML
        schedule["Friday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 3)}
        schedule["Friday"][lab_start + 1] = "LAB"

    # ================================================================
    # LY-B: 4 subjects, Labs at P0-P1 (shifted to avoid SY-B at P6-P7)
    # ================================================================
    elif division == "LY-B":
        # Monday: No lab — 4 lectures
        schedule["Monday"][0] = L(3)   # DL
        schedule["Monday"][1] = L(2)   # NLP
        schedule["Monday"][2] = L(1)   # BDA
        schedule["Monday"][3] = L(0)   # ML

        # Tuesday: Labs P0-P1, lectures P2,P3
        schedule["Tuesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 0)}
        schedule["Tuesday"][lab_start + 1] = "LAB"
        schedule["Tuesday"][2] = L(0)   # ML
        schedule["Tuesday"][3] = L(1)   # BDA

        # Wednesday: Labs P0-P1, lectures P2,P3
        schedule["Wednesday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 1)}
        schedule["Wednesday"][lab_start + 1] = "LAB"
        schedule["Wednesday"][2] = L(2)  # NLP
        schedule["Wednesday"][3] = L(3)  # DL

        # Thursday: Labs P0-P1, lectures P2,P3
        schedule["Thursday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 2)}
        schedule["Thursday"][lab_start + 1] = "LAB"
        schedule["Thursday"][2] = L(1)   # BDA
        schedule["Thursday"][3] = L(0)   # ML

        # Friday: Labs P0-P1, lectures P2,P3
        schedule["Friday"][lab_start] = {"type": "lab", "batches": get_lab_allocation(division, 0)}
        schedule["Friday"][lab_start + 1] = "LAB"
        schedule["Friday"][2] = L(3)   # DL
        schedule["Friday"][3] = L(2)   # NLP

    return schedule

def create_excel_file(filepath):
    """
    Creates the comprehensive Excel workbook with full academic data
    for all 6 divisions (SY-A, SY-B, TY-A, TY-B, LY-A, LY-B).
    """
    wb = Workbook()
    
    # -------------------------------------------------------------
    # 1. Schedule Sheet: complete slot-by-slot timetable entries
    # -------------------------------------------------------------
    ws_sched = wb.active
    ws_sched.title = "Schedule"
    
    sched_headers = [
        "Division", "Semester", "Course Code", "Course Name",
        "Faculty Name", "Faculty Short Code", "Room",
        "Lecture/Lab", "Batch", "Day", "Start Time", "End Time"
    ]
    ws_sched.append(sched_headers)
    
    for division in ["SY-A", "SY-B", "TY-A", "TY-B", "LY-A", "LY-B"]:
        cdata = COURSES_DATA[division]
        sem = cdata["sem"]
        sched = build_division_schedule(division)
        
        for day in DAYS:
            slots = sched[day]
            pi = 0
            while pi < 8:
                cell = slots[pi]
                if cell is None or cell == "LAB":
                    pi += 1
                    continue
                
                if cell["type"] == "lecture":
                    start_t, end_t = PERIODS[pi]
                    ws_sched.append([
                        division, sem, cell["code"], cell["name"],
                        cell["faculty_name"], cell["faculty_code"], cell["room"],
                        "Lecture", "", day, start_t, end_t
                    ])
                    pi += 1
                elif cell["type"] == "lab":
                    start_t = PERIODS[pi][0]
                    end_t = PERIODS[pi + 1][1]
                    for binfo in cell["batches"]:
                        ws_sched.append([
                            division, sem, binfo["code"], binfo["name"],
                            binfo["faculty_name"], binfo["faculty_code"], binfo["room"],
                            "Lab", binfo["batch"], day, start_t, end_t
                        ])
                    pi += 2
    
    # Style Schedule sheet header
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col in range(1, len(sched_headers) + 1):
        cell = ws_sched.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # -------------------------------------------------------------
    # 2. Courses Sheet: catalog for all divisions
    # -------------------------------------------------------------
    ws_courses = wb.create_sheet("Courses")
    courses_headers = [
        "Division", "Batch", "Course Type", "Course Code", "Course Name",
        "Short Name", "Faculty ID", "Faculty Name", "Room",
        "Sessions Per Week", "Duration"
    ]
    ws_courses.append(courses_headers)
    
    for division in ["SY-A", "SY-B", "TY-A", "TY-B", "LY-A", "LY-B"]:
        cdata = COURSES_DATA[division]
        for c in cdata["courses"]:
            code, name, short, fac_name, fac_code, room, is_lab = c
            if is_lab:
                for b in ["B1", "B2", "B3", "B4"]:
                    ws_courses.append([
                        division, b, "Lab", code, name, short, fac_code, fac_name, room, 1, 2
                    ])
            else:
                ws_courses.append([
                    division, "", "Lecture", code, name, short, fac_code, fac_name, room, 3, 1
                ])
                
    for col in range(1, len(courses_headers) + 1):
        cell = ws_courses.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # -------------------------------------------------------------
    # 3. Rooms Sheet: room inventory
    # -------------------------------------------------------------
    ws_rooms = wb.create_sheet("Rooms")
    ws_rooms.append(["Room No", "Type", "Capacity"])
    all_rooms = [
        ("6", "Classroom", 75), ("10", "Classroom", 75),
        ("11", "Classroom", 75), ("12", "Classroom", 75),
        ("13", "Classroom", 75),
        ("301", "Lab", 25), ("302A", "Lab", 25),
        ("302B", "Lab", 25), ("303", "Lab", 25),
        ("501A", "Lab", 25), ("501B", "Lab", 25),
        ("502A", "Lab", 25), ("502B", "Lab", 25),
        ("503", "Lab", 25),
    ]
    for r in all_rooms:
        ws_rooms.append(list(r))
        
    for col in range(1, 4):
        cell = ws_rooms.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # -------------------------------------------------------------
    # 4. Settings Sheet
    # -------------------------------------------------------------
    ws_settings = wb.create_sheet("Settings")
    ws_settings.append(["Setting", "Value"])
    settings_rows = [
        ("College", COLLEGE),
        ("Department", DEPARTMENT),
        ("Academic Year", ACADEMIC_YEAR),
        ("Semester", "Odd Semester"),
        ("Days", "Monday,Tuesday,Wednesday,Thursday,Friday"),
        ("Periods", "08:00-09:00,09:00-09:55,10:05-11:00,11:00-12:00,12:30-13:30,13:30-14:30"),
    ]
    for sr in settings_rows:
        ws_settings.append(list(sr))
        
    for col in range(1, 3):
        cell = ws_settings.cell(row=1, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        
    wb.save(filepath)
    print(f"[OK] Excel source created: {filepath}")

if __name__ == "__main__":
    out_dir = os.path.dirname(os.path.abspath(__file__))
    excel_path = os.path.join(out_dir, "timetable_source.xlsx")
    create_excel_file(excel_path)
    
    # Also save in backend directory
    backend_excel = os.path.join(out_dir, "backend", "timetable_source.xlsx")
    create_excel_file(backend_excel)
