#!/usr/bin/env python3
import io
import os
import re
import uuid
import csv
from html import escape
from collections import defaultdict
from datetime import datetime, timezone
from itertools import permutations

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook, load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


app = FastAPI(title="STM Timetable API", version="1.0.0")
app.add_middleware(
	CORSMiddleware,
	allow_origins=["*"],
	allow_credentials=True,
	allow_methods=["*"],
	allow_headers=["*"],
)

# Serve the frontend at http://localhost:8000
_FRONTEND_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "frontenf")
if os.path.isdir(_FRONTEND_DIR):
	app.mount("/ui", StaticFiles(directory=_FRONTEND_DIR, html=True), name="frontend")

@app.get("/", include_in_schema=False)
def root():
	index = os.path.join(_FRONTEND_DIR, "index.html")
	if os.path.exists(index):
		return FileResponse(
			index,
			headers={
				"Cache-Control": "no-cache, no-store, must-revalidate",
				"Pragma": "no-cache",
				"Expires": "0",
			},
		)
	return {"status": "ok", "docs": "/docs"}

DEFAULT_DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
DEFAULT_PERIODS = [
	("08:00", "09:00"),
	("09:00", "09:55"),
	("10:05", "11:00"),
	("11:00", "12:00"),
	("12:30", "13:30"),
	("13:30", "14:30"),
]
DEFAULT_CLASSROOMS = ["6", "10", "11", "12", "13"]
DEFAULT_LAB_ROOMS = ["301", "302A", "302B", "303", "501A", "501B", "502A", "502B", "503"]
PREFERRED_END_TIME = "12:00"
DIVISIONS = {"SY A", "SY B", "TY A", "TY B", "LY A", "LY B"}
DIVISION_ORDER = ["SY A", "SY B", "TY A", "TY B", "LY A", "LY B"]
DIVISION_ACADEMICS = {
	"SY A": ("3", "Second Year"),
	"SY B": ("3", "Second Year"),
	"TY A": ("5", "Third Year"),
	"TY B": ("5", "Third Year"),
	"LY A": ("7", "Final Year"),
	"LY B": ("7", "Final Year"),
	"SY-A": ("3", "Second Year"),
	"SY-B": ("3", "Second Year"),
	"TY-A": ("5", "Third Year"),
	"TY-B": ("5", "Third Year"),
	"LY-A": ("7", "Final Year"),
	"LY-B": ("7", "Final Year"),
}


def clean(value):
	return re.sub(r"\s+", " ", str(value or "").strip())


def key(value):
	return re.sub(r"[^a-z0-9]", "", clean(value).lower())


def first_value(row, names, default=""):
	values = {key(name): value for name, value in row.items()}
	for name in names:
		value = values.get(key(name), "")
		if clean(value):
			return clean(value)
	return default


def integer(value, default):
	try:
		return max(1, int(float(str(value).strip())))
	except (TypeError, ValueError):
		return default


def normalize_division(value):
	value = clean(value).upper().replace("SECTION", "").strip()
	value = re.sub(r"\s+", " ", value)
	aliases = {"SY-A": "SY A", "SY-B": "SY B", "TY-A": "TY A", "TY-B": "TY B", "LY-A": "LY A", "LY-B": "LY B"}
	return aliases.get(value, value)


def normalize_room_code(value):
	room = clean(value).upper()
	return re.sub(r"^(?:CR|LAB)\s*[-:]?\s*", "", room)


def read_settings(workbook):
	settings = {}
	if "Settings" in workbook.sheetnames:
		for row in workbook["Settings"].iter_rows(values_only=True):
			if len(row) >= 2 and clean(row[0]):
				settings[key(row[0])] = clean(row[1])
	days = [clean(item) for item in settings.get("days", "Monday,Tuesday,Wednesday,Thursday,Friday").split(",") if clean(item)]
	period_text = settings.get("periods", "")
	periods = []
	for item in period_text.split(","):
		parts = [clean(part) for part in item.split("-")]
		if len(parts) == 2 and parts[0] and parts[1] and parts[1] <= "14:30":
			periods.append((parts[0], parts[1]))
	return days or DEFAULT_DAYS, periods or DEFAULT_PERIODS, settings


def read_rooms(workbook, room_type, default_rooms):
	if "Rooms" not in workbook.sheetnames:
		return [{"code": room} for room in default_rooms]
	rows = list(workbook["Rooms"].iter_rows(values_only=True))
	if not rows:
		return [{"code": room} for room in default_rooms]
	headers = [clean(value) for value in rows[0]]
	rooms = []
	for values in rows[1:]:
		if not any(clean(value) for value in values):
			continue
		raw = dict(zip(headers, values))
		code = normalize_room_code(first_value(raw, ["Room No", "Room Number", "Lab Code", "Room Code", "Room", "Code"]))
		kind = first_value(raw, ["Type", "Room Type"], "Lab").lower()
		if code and room_type in kind and code not in {room["code"] for room in rooms}:
			rooms.append({"code": code})
	return rooms or [{"code": room} for room in default_rooms]


def get_short_name(name, code, is_lab=False):
	n = clean(name).lower()
	c = clean(code).upper()
	if is_lab:
		if "network" in n or "501" in c: return "CN LAB"
		if "machine" in n or "502" in c: return "ML LAB"
		if "comm" in n or "ethic" in n or "511" in c: return "BCE LAB"
		if "graphical" in n or "pgm" in n or "5044" in c: return "PGM LAB"
		if "security" in n or "ws" in n or "5043" in c: return "WS LAB"
		if "data structure" in n or "ds" in n or "302" in c: return "DS LAB"
		if "database" in n or "dbms" in n or "303" in c: return "DBMS LAB"
		if "digital logic" in n or "dlca" in n or "304" in c: return "DLCA LAB"
		if "skill" in n or "oopm" in n or "java" in n or "xs" in c: return "JAVA LAB"
		if "blockchain" in n or "7042" in c: return "BT LAB"
		if "big data" in n or "bda" in n or "701" in c: return "BDA LAB"
		if "data vis" in n or "7041" in c: return "DV LAB"
		if "vision" in n or "cv" in n or "7031" in c: return "CV LAB"
		if "advance" in n or re.search(r"\bai\b", n) or "702" in c: return "AAI LAB"
		return f"{code} LAB" if not code.endswith("LAB") else code
	else:
		if "network" in n: return "CN"
		if "machine" in n: return "ML"
		if "software" in n: return "SE"
		if "internet" in n or "iot" in n: return "IOT"
		if "comm" in n or "ethic" in n: return "BCE"
		if "graphical" in n or "pgm" in n: return "PGM"
		if "security" in n or "ws" in n: return "WS"
		if "mathematics" in n: return "AME-I"
		if "data structure" in n: return "DS"
		if "database" in n: return "DBMS"
		if "digital logic" in n: return "DLCA"
		if "discrete" in n or "graph theory" in n: return "DSGT"
		if "blockchain" in n or "7042" in c: return "BT"
		if "big data" in n: return "BDA"
		if "advanced ai" in n or re.search(r"\bai\b", n) or "702" in c: return "AAI"
		if "vision" in n: return "CV"
		if "environmental" in n: return "EM"
		if "finance" in n: return "FM"
		if "data vis" in n: return "DV"
		return code


def read_courses(workbook):
	# 1. Prefer Schedule sheet if populated with course/lab requirements
	if "Schedule" in workbook.sheetnames:
		s_rows = list(workbook["Schedule"].iter_rows(values_only=True))
		if len(s_rows) > 1:
			s_headers = [clean(v) for v in s_rows[0]]
			s_avail = {key(v) for v in s_headers}
			if "division" in s_avail and ("coursecode" in s_avail or "lecturelab" in s_avail):
				courses = []
				lec_counts = defaultdict(int)
				lec_info = {}
				elec_courses = {}
				lab_courses = []

				for r_vals in s_rows[1:]:
					if not any(clean(v) for v in r_vals):
						continue
					raw = dict(zip(s_headers, r_vals))
					raw_div = clean(first_value(raw, ["Division", "Class", "Section"]))
					div = normalize_division(raw_div)
					if div not in DIVISIONS:
						continue
					ltype = clean(first_value(raw, ["Lecture/Lab", "Course Type", "Type"], "Lecture")).lower()
					batch = clean(first_value(raw, ["Batch", "Lab Batch", "Batch Name"]))
					code = clean(first_value(raw, ["Course Code", "Subject Code", "Code"]))
					name = clean(first_value(raw, ["Course Name", "Subject", "Course"], code))
					fname = clean(first_value(raw, ["Faculty Name", "Instructor Name", "Teacher Name"]))
					fcode = clean(first_value(raw, ["Faculty Short Code", "Faculty ID", "Instructor ID", "Faculty", "Instructor"]))
					if not fcode and fname:
						fcode = "".join(part[0].upper() for part in fname.split() if part.isalnum())

					if "elec" in ltype:
						k = (div, code)
						if k not in elec_courses:
							sname = get_short_name(name, code, False)
							pref_rm = "CR-12" if "security" in name.lower() or "5043" in code else "CR-11"
							elec_courses[k] = {
								"id": str(uuid.uuid4()),
								"division": div,
								"course_code": code,
								"course_name": name,
								"short_name": sname,
								"faculty_id": fcode,
								"faculty_name": fname,
								"room": pref_rm,
								"sessions_per_week": 3,
								"duration": 1,
								"course_type": "elective",
								"is_elective": True,
								"elective_group": "ELEC",
								"batch": "",
								"room_options": [pref_rm],
							}
					elif "lab" in ltype or batch:
						sname = get_short_name(name, code, True)
						pref_rm = "503"
						if "network" in name.lower() or "501" in code: pref_rm = "501A"
						elif "machine" in name.lower() or "502" in code: pref_rm = "502B"
						elif "comm" in name.lower() or "ethic" in name.lower() or "511" in code: pref_rm = "302B"
						elif "302" in code: pref_rm = "302A"
						elif "303" in code: pref_rm = "301"
						elif "304" in code: pref_rm = "501B"

						lab_courses.append({
							"id": str(uuid.uuid4()),
							"division": div,
							"course_code": code,
							"course_name": name,
							"short_name": sname,
							"faculty_id": fcode,
							"faculty_name": fname,
							"room": pref_rm,
							"sessions_per_week": 1,
							"duration": 2,
							"course_type": "lab",
							"is_elective": False,
							"batch": batch,
							"lab_group": code,
							"room_options": [pref_rm],
						})
					else:
						k = (div, code)
						lec_counts[k] += 1
						if k not in lec_info:
							sname = get_short_name(name, code, False)
							pref_rm = "CR-12" if "TY A" in div else ("CR-11" if "TY B" in div else ("CR-10" if "SY A" in div else ("CR-13" if "SY B" in div else "CR-6")))
							lec_info[k] = {
								"id": str(uuid.uuid4()),
								"division": div,
								"course_code": code,
								"course_name": name,
								"short_name": sname,
								"faculty_id": fcode,
								"faculty_name": fname,
								"room": pref_rm,
								"duration": 1,
								"course_type": "lecture",
								"is_elective": False,
								"batch": "",
								"room_options": [pref_rm],
							}

				for k, c in lec_info.items():
					c["sessions_per_week"] = lec_counts[k]
					courses.append(c)
				for c in elec_courses.values():
					courses.append(c)
				for c in lab_courses:
					courses.append(c)

				if courses:
					return courses

	# 2. Fallback to Courses sheet
	sheet_name = "Courses" if "Courses" in workbook.sheetnames else workbook.sheetnames[0]
	sheet = workbook[sheet_name]
	rows = list(sheet.iter_rows(values_only=True))
	if not rows:
		raise ValueError("The workbook has no course rows")
	headers = [clean(value) for value in rows[0]]
	required = {"division", "coursecode", "facultyid"}
	available = {key(value) for value in headers}
	if not required.issubset(available):
		raise ValueError("Courses sheet must include Division, Course Code, and Faculty ID columns")
	courses = []
	for row_number, values in enumerate(rows[1:], start=2):
		if not any(clean(value) for value in values):
			continue
		raw = dict(zip(headers, values))
		raw_div = clean(first_value(raw, ["Division", "Class", "Section"])).upper()
		target_divisions = []
		if raw_div in {"TY", "TY COMBINED", "TY A & B", "TY-COMBINED"}:
			target_divisions = ["TY A", "TY B"]
		elif raw_div in {"LY", "LY COMBINED", "LY A & B", "LY-COMBINED"}:
			target_divisions = ["LY A", "LY B"]
		elif raw_div in {"SY", "SY COMBINED", "SY A & B", "SY-COMBINED"}:
			target_divisions = ["SY A", "SY B"]
		else:
			norm_div = normalize_division(raw_div)
			if norm_div not in DIVISIONS:
				raise ValueError(f"Row {row_number}: Division must be one of {', '.join(sorted(DIVISIONS))}")
			target_divisions = [norm_div]

		course_type_raw = first_value(raw, ["Course Type", "Type", "Lecture/Lab"], "Lecture").lower()
		is_elec = "elec" in course_type_raw or "elective" in course_type_raw
		course_type = "elective" if is_elec else course_type_raw
		room_value = first_value(raw, ["Room", "Room Preference", "Room Preferences"], "Any")
		room_options = [
			normalize_room_code(room) if room.lower() not in {"any", "lab", "labs", "any lab"} else room
			for room in room_value.split(",") if clean(room)
		]
		batch_val = first_value(raw, ["Batch", "Lab Batch", "Batch Name"])
		lab_default = "lab" in course_type or bool(batch_val) or room_value.lower() in {"lab", "labs", "any lab"}
		sessions_default = 3 if is_elec else 1
		duration_default = 2 if lab_default else 1
		code_val = first_value(raw, ["Course Code", "Subject Code", "Code"])
		name_val = first_value(raw, ["Course Name", "Subject", "Course"], "Untitled course")
		short_name_val = first_value(raw, ["Short Name", "Subject Short Name", "Abbreviation"]) or get_short_name(name_val, code_val, lab_default)
		group_val = first_value(raw, ["Elective Group", "Group", "Lab Group", "Lab Subject", "Course Code", "Subject Code", "Code"])

		for division in target_divisions:
			courses.append({
				"id": str(uuid.uuid4()),
				"division": division,
				"course_code": code_val,
				"course_name": name_val,
				"short_name": short_name_val,
				"faculty_id": first_value(raw, ["Faculty ID", "Instructor ID", "Faculty", "Instructor"]),
				"faculty_name": first_value(raw, ["Faculty Name", "Instructor Name", "Teacher Name", "Faculty"]),
				"room": room_value,
				"sessions_per_week": integer(first_value(raw, ["Sessions Per Week", "Weekly Sessions", "Sessions"]), sessions_default),
				"duration": integer(first_value(raw, ["Duration", "Duration (Periods)"], ""), duration_default),
				"preferred_day": first_value(raw, ["Preferred Day", "Day"]),
				"preferred_period": first_value(raw, ["Preferred Period", "Period"]),
				"room_options": room_options,
				"course_type": "elective" if is_elec else ("lab" if lab_default else course_type),
				"batch": batch_val,
				"lab_group": group_val,
				"is_elective": is_elec,
				"elective_group": first_value(raw, ["Elective Group", "Group"], "ELEC"),
			})
	if not courses:
		raise ValueError("The workbook has no usable course rows")
	return courses


def read_lab_rooms(workbook):
	return read_rooms(workbook, "lab", DEFAULT_LAB_ROOMS)


def read_classrooms(workbook):
	return read_rooms(workbook, "classroom", DEFAULT_CLASSROOMS)


def overlaps(slots, day, period_index, duration):
	return any(slot["day"] == day and period_index < slot["period_index"] + slot["duration"] and slot["period_index"] < period_index + duration for slot in slots)


def display_subject(course):
	if course.get("short_name"):
		return course["short_name"]
	normalized = re.sub(r"[^a-z0-9]", "", course["course_name"].lower())
	known_names = {
		"datastructureslab": "DS",
		"datastructures": "DS",
		"dbmslab": "DBMS",
		"databasemanagementsystemlab": "DBMS",
		"dlcalab": "DLCA",
		"digitallogicandcomputerarchitecturelab": "DLCA",
		"oopmlab": "OOPM",
		"objectorientedprogramminglab": "OOPM",
		"applicationsofmathematics": "AME-I",
	}

def build_batch_tracks(b_map, batches, max_sessions=4):
	freq = defaultdict(int)
	for b in batches:
		for c in b_map[b]:
			freq[c["course_code"]] += 1

	common_codes = [code for code, count in sorted(freq.items(), key=lambda x: -x[1]) if count == len(batches)]

	# Standard uniform 4-batch 4-lab case:
	if len(batches) == 4 and len(common_codes) >= 4 and all(len(b_map[b]) == 4 for b in batches):
		batch_tracks = {}
		for bi, b in enumerate(batches):
			ordered = [None] * 4
			b_c_list = list(b_map[b])
			for idx, cc in enumerate(common_codes[:4]):
				match = next((c for c in b_c_list if c["course_code"] == cc), None)
				if match:
					ordered[idx] = match
					b_c_list.remove(match)
			for idx in range(4):
				if ordered[idx] is None and b_c_list:
					ordered[idx] = b_c_list.pop(0)
			# Cyclic rotation offset by batch index
			batch_tracks[b] = [ordered[(bi + s) % 4] for s in range(4)]
		return batch_tracks

	# Balanced 4-batch 3-lab case (like LY-A and LY-B): Exactly 3 batches per session!
	if len(batches) == 4 and all(len(b_map[b]) == 3 for b in batches):
		b0, b1, b2, b3 = batches
		b0_labs, b1_labs, b2_labs, b3_labs = b_map[b0], b_map[b1], b_map[b2], b_map[b3]
		for empty_perm in permutations(range(4)):
			b0_active = [s for s in range(4) if s != empty_perm[0]]
			b1_active = [s for s in range(4) if s != empty_perm[1]]
			b2_active = [s for s in range(4) if s != empty_perm[2]]
			b3_active = [s for s in range(4) if s != empty_perm[3]]
			for p0 in permutations(b0_labs):
				t0 = [None] * 4
				for s, c in zip(b0_active, p0): t0[s] = c
				for p1 in permutations(b1_labs):
					t1 = [None] * 4
					for s, c in zip(b1_active, p1): t1[s] = c
					if any(t0[s] and t1[s] and t0[s].get('faculty_id') and t0[s]['faculty_id'] == t1[s]['faculty_id'] for s in range(4)):
						continue
					for p2 in permutations(b2_labs):
						t2 = [None] * 4
						for s, c in zip(b2_active, p2): t2[s] = c
						ok = True
						for s in range(4):
							facs = [c['faculty_id'] for c in [t0[s], t1[s], t2[s]] if c and c.get('faculty_id')]
							if len(facs) != len(set(facs)):
								ok = False; break
						if not ok: continue
						for p3 in permutations(b3_labs):
							t3 = [None] * 4
							for s, c in zip(b3_active, p3): t3[s] = c
							ok = True
							for s in range(4):
								facs = [c['faculty_id'] for c in [t0[s], t1[s], t2[s], t3[s]] if c and c.get('faculty_id')]
								if len(facs) != len(set(facs)):
									ok = False; break
							if ok:
								return {b0: t0, b1: t1, b2: t2, b3: t3}

	# General / Elective case:
	options_per_batch = {}
	for b in batches:
		opts = []
		blabs = b_map[b]
		k = len(blabs)
		if k == max_sessions:
			for p in permutations(blabs):
				opts.append(list(p))
		else:
			from itertools import combinations
			for filled_slots in combinations(range(max_sessions), k):
				for p in permutations(blabs):
					track = [None] * max_sessions
					for s_idx, course in zip(filled_slots, p):
						track[s_idx] = course
					opts.append(track)
		options_per_batch[b] = opts

	result = {}
	def backtrack(batch_idx):
		if batch_idx == len(batches):
			return True
		b = batches[batch_idx]
		for opt in options_per_batch[b]:
			ok = True
			for s in range(max_sessions):
				cur = opt[s]
				if not cur or not cur.get("faculty_id"):
					continue
				for prev_b in batches[:batch_idx]:
					prev_c = result[prev_b][s]
					if prev_c and prev_c.get("faculty_id") and prev_c["faculty_id"] == cur["faculty_id"]:
						ok = False
						break
				if not ok:
					break
			if ok:
				result[b] = opt
				if backtrack(batch_idx + 1):
					return True
				del result[b]
		return False

	if backtrack(0):
		return result

	# Fallback if strict no-faculty-overlap failed: assign straightforwardly
	fallback = {}
	for bi, b in enumerate(batches):
		blabs = list(b_map[b])
		track = [None] * max_sessions
		for s in range(len(blabs)):
			track[(bi + s) % max_sessions] = blabs[s]
		fallback[b] = track
	return fallback


def _generate_once(courses, days, periods, labs, classrooms=None, variation=0):
	scheduled = []
	conflicts = []
	classrooms = classrooms or [{"code": room} for room in DEFAULT_CLASSROOMS]
	occupied_division = defaultdict(list)
	occupied_faculty = defaultdict(list)
	occupied_room = defaultdict(list)
	occupied_division_slots = defaultdict(set)
	division_day_courses = defaultdict(set)
	division_day_course_slots = defaultdict(set)
	division_afternoon_theory_count = defaultdict(int)
	faculty_day_load = defaultdict(int)

	def overlaps(slots, day, period_index, duration):
		return any(
			slot["day"] == day and
			period_index < slot["period_index"] + slot["duration"] and
			slot["period_index"] < period_index + duration
			for slot in slots
		)

	def free_for(course, candidate, room, batch=""):
		division_key = f'{course["division"]}|{batch}' if batch else course["division"]
		division_busy = occupied_division[division_key]
		if batch:
			division_busy = division_busy + occupied_division[course["division"]]
		else:
			for key_name, slots in occupied_division.items():
				if key_name.startswith(f'{course["division"]}|'):
					division_busy = division_busy + slots
		
		if overlaps(division_busy, **candidate):
			return False
		if course["faculty_id"] and overlaps(occupied_faculty[course["faculty_id"]], **candidate):
			return False
		if room.lower() != "any" and overlaps(occupied_room[room.lower()], **candidate):
			return False
		return True

	def add_entry(course, session, candidate, duration, room, batch=""):
		item = {
			"id": course["id"],
			"division": course["division"],
			"course_code": course["course_code"],
			"course_name": course["course_name"],
			"short_name": course.get("short_name") or course["course_code"],
			"faculty_id": course["faculty_id"],
			"faculty_name": course["faculty_name"],
			"room": room,
			"batch": batch,
			"session": session,
			"day": candidate["day"],
			"period_index": candidate["period_index"],
			"start_time": periods[candidate["period_index"]][0],
			"end_time": periods[candidate["period_index"] + duration - 1][1],
			"duration": duration,
		}
		scheduled.append(item)
		division_key = f'{course["division"]}|{batch}' if batch else course["division"]
		occupied_division[division_key].append(candidate)
		if course["faculty_id"]:
			occupied_faculty[course["faculty_id"]].append(candidate)
			faculty_day_load[(course["faculty_id"], candidate["day"])] += duration
		if room.lower() != "any":
			occupied_room[room.lower()].append(candidate)
		
		for po in range(duration):
			occupied_division_slots[(course["division"], candidate["day"])].add(candidate["period_index"] + po)
		if not batch:
			division_day_courses[(course["division"], candidate["day"])].add(course["course_code"])
			division_day_course_slots[(course["division"], candidate["day"], course["course_code"])].add(candidate["period_index"])
			if candidate["period_index"] >= 4:
				division_afternoon_theory_count[course["division"]] += 1
		return item

	# 1. Group lab courses by division and batch, then build 4 balanced tracks
	lab_courses = [c for c in courses if "lab" in c["course_type"].lower() or c["batch"]]
	div_batch_labs = defaultdict(lambda: defaultdict(list))
	for c in lab_courses:
		div_batch_labs[c["division"]][c["batch"]].append(c)

	all_divs = sorted(set(c["division"] for c in courses), key=lambda d: (DIVISION_ORDER.index(d) if d in DIVISION_ORDER else 99))
	division_lab_days = defaultdict(set)

	# Starts: 0 (08:00-09:55), 2 (10:05-12:00), 4 (12:30-14:30)
	# Balanced 2-afternoon-lab patterns so all divisions get their fair share of afternoon slots
	lab_slot_patterns = [
		[4, 0, 4, 0],
		[0, 4, 0, 4],
		[4, 4, 0, 0],
		[0, 0, 4, 4],
		[4, 0, 0, 4],
		[0, 4, 4, 0],
	]

	interleaved = ['TY A', 'SY A', 'LY A', 'TY B', 'SY B', 'LY B']
	interleaved_divs = [d for d in interleaved if d in all_divs]
	rot = variation % len(interleaved_divs) if interleaved_divs else 0
	div_order_for_labs = interleaved_divs[rot:] + interleaved_divs[:rot]

	for div_idx, division in enumerate(div_order_for_labs):
		b_map = div_batch_labs[division]
		batches = sorted(b_map.keys())
		if not batches or len(labs) < 2:
			continue

		batch_tracks = build_batch_tracks(b_map, batches, 4)
		pref_pattern = lab_slot_patterns[(all_divs.index(division) + variation) % len(lab_slot_patterns)]

		for session_idx in range(4):
			target_p = pref_pattern[session_idx % len(pref_pattern)]
			assignments = []
			for batch in batches:
				course = batch_tracks[batch][session_idx]
				if course:
					assignments.append((batch, course))
			if not assignments:
				continue

			p_order = [target_p] + [p for p in [4, 0, 2] if p != target_p]
			day_order = ["Tuesday", "Wednesday", "Thursday", "Friday", "Monday"]
			if (div_idx + variation) % 2 == 1:
				day_order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]

			placed = False
			for p in p_order:
				for d in day_order:
					if d in division_lab_days[division]:
						continue
					candidate = {"day": d, "period_index": p, "duration": 2}
					# Try to assign rooms
					lab_codes = [r["code"] for r in labs]
					for lab_perm in permutations(lab_codes, len(assignments)):
						if all(free_for(c, candidate, r, b) for (b, c), r in zip(assignments, lab_perm)):
							for (b, c), r in zip(assignments, lab_perm):
								add_entry(c, session_idx + 1, candidate, 2, r, b)
							division_lab_days[division].add(d)
							placed = True
							break
						if placed: break
					if placed: break
				if placed: break
			if not placed:
				conflicts.append({
					"division": division,
					"session": session_idx + 1,
					"reason": f"Could not schedule lab session {session_idx+1} for {division}"
				})

	# 2. Schedule Electives (Simultaneous Multi-Room Sessions for Parallel Tracks)
	elective_courses = [c for c in courses if c.get("is_elective") or "elec" in c["course_type"].lower()]
	if elective_courses:
		clusters = defaultdict(list)
		for c in elective_courses:
			div = c["division"]
			year = "TY" if "TY" in div else ("LY" if "LY" in div else ("SY" if "SY" in div else div))
			clusters[(year, c.get("elective_group", "ELEC"))].append(c)

		for (year, gname), cluster_c in clusters.items():
			divs_in_c = sorted(set(c["division"] for c in cluster_c), key=lambda d: all_divs.index(d) if d in all_divs else 99)
			tracks_by_code = {}
			for c in cluster_c:
				t_code = c["course_code"] or c.get("short_name")
				if t_code not in tracks_by_code:
					tracks_by_code[t_code] = c

			sessions_needed = max(c["sessions_per_week"] for c in cluster_c)
			used_days = set()

			for s_idx in range(sessions_needed):
				best_slot = None
				best_cost = float("inf")
				c_rooms = [r["code"] for r in classrooms]
				day_order = ["Monday", "Wednesday", "Friday", "Tuesday", "Thursday"]
				if variation % 2 == 1:
					day_order = ["Tuesday", "Thursday", "Monday", "Wednesday", "Friday"]
				rot = (s_idx + variation) % len(day_order)
				day_order = day_order[rot:] + day_order[:rot]

				for d in day_order:
					if d in used_days:
						continue
					for p in range(len(periods)):
						cand = {"day": d, "period_index": p, "duration": 1}
						div_ok = True
						for div in divs_in_c:
							if p in occupied_division_slots[(div, d)]:
								div_ok = False
								break
							if overlaps(occupied_division[div], **cand):
								div_ok = False
								break
							for k, slots in occupied_division.items():
								if k.startswith(f"{div}|") and overlaps(slots, **cand):
									div_ok = False
									break
							if not div_ok:
								break
						if not div_ok:
							continue

						fac_ok = True
						for t_code, tc in tracks_by_code.items():
							if tc["faculty_id"] and overlaps(occupied_faculty[tc["faculty_id"]], **cand):
								fac_ok = False
								break
						if not fac_ok:
							continue

						assigned = {}
						used_r = set()
						for t_code, tc in tracks_by_code.items():
							pref = normalize_room_code(tc.get("room", "Any"))
							chosen = None
							if pref.lower() != "any" and pref not in used_r and not overlaps(occupied_room[pref.lower()], **cand):
								chosen = pref
							else:
								for rc in c_rooms:
									if rc not in used_r and not overlaps(occupied_room[rc.lower()], **cand):
										chosen = rc
										break
							if chosen:
								assigned[t_code] = chosen
								used_r.add(chosen)
							else:
								break
						if len(assigned) < len(tracks_by_code):
							continue

						cost = 0
						if p >= 4:
							cost += 250000 + (p - 4) * 80000
						elif p == 0:
							cost += 500
						elif p == 1:
							cost += 200
						elif p == 2 or p == 3:
							cost += 400

						for div in divs_in_c:
							curr_s = occupied_division_slots[(div, d)]
							new_s = curr_s | {p}
							m_s = sorted([x for x in new_s if x < 4])
							m_g = (m_s[-1] - m_s[0] + 1) - len(m_s) if m_s else 0
							cost += m_g * 150000

						if cost < best_cost:
							best_cost = cost
							best_slot = (d, p, assigned, cand)

				if best_slot:
					d, p, assigned, cand = best_slot
					used_days.add(d)
					for div in divs_in_c:
						for t_code, tc in tracks_by_code.items():
							c_for_div = next((c for c in cluster_c if c["division"] == div and (c["course_code"] == t_code or c.get("short_name") == t_code)), None)
							if not c_for_div:
								c_for_div = dict(tc)
								c_for_div["division"] = div
							r_room = assigned[t_code]
							room_display = r_room if r_room.upper().startswith("CR") or r_room.upper().startswith("LAB") else f"CR-{r_room}"
							item = {
								"id": c_for_div["id"],
								"division": div,
								"course_code": c_for_div["course_code"],
								"course_name": c_for_div["course_name"],
								"short_name": c_for_div.get("short_name") or c_for_div["course_code"],
								"faculty_id": c_for_div["faculty_id"],
								"faculty_name": c_for_div["faculty_name"],
								"room": room_display,
								"batch": "",
								"session": s_idx + 1,
								"day": d,
								"period_index": p,
								"start_time": periods[p][0],
								"end_time": periods[p][1],
								"duration": 1,
								"is_elective": True,
								"elective_group": gname,
							}
							scheduled.append(item)
							division_day_courses[(div, d)].add(c_for_div["course_code"])
							division_day_course_slots[(div, d, c_for_div["course_code"])].add(p)
						occupied_division[div].append(cand)
						occupied_division_slots[(div, d)].add(p)
						if p >= 4:
							division_afternoon_theory_count[div] += 1

					for t_code, tc in tracks_by_code.items():
						if tc["faculty_id"]:
							occupied_faculty[tc["faculty_id"]].append(cand)
							faculty_day_load[(tc["faculty_id"], d)] += 1
						occupied_room[assigned[t_code].lower()].append(cand)
				else:
					for div in divs_in_c:
						for t_code, tc in tracks_by_code.items():
							conflicts.append({
								"course_code": tc["course_code"],
								"course_name": tc["course_name"],
								"division": div,
								"faculty_id": tc["faculty_id"],
								"session": s_idx + 1,
								"reason": "Could not schedule elective without conflict",
							})

	# 3. Schedule Lectures with Strict Gap-Free Scoring
	normal_courses = [c for c in courses if "lab" not in c["course_type"].lower() and not c["batch"] and not (c.get("is_elective") or "elec" in c["course_type"].lower())]
	courses_by_div = defaultdict(list)
	for c in normal_courses:
		courses_by_div[c["division"]].append(c)

	units = []
	max_sess = max((c["sessions_per_week"] for c in normal_courses), default=0)
	for s_idx in range(max_sess):
		for d_idx, div in enumerate(all_divs):
			div_c = [c for c in courses_by_div[div] if c["sessions_per_week"] > s_idx]
			rot = (s_idx + d_idx + variation) % len(div_c) if div_c else 0
			div_c = div_c[rot:] + div_c[:rot]
			units.extend((c, s_idx + 1) for c in div_c)

	fac_load = defaultdict(int)
	for c in normal_courses:
		if c["faculty_id"]:
			fac_load[c["faculty_id"]] += c["sessions_per_week"]
	units.sort(key=lambda u: (-fac_load[u[0]["faculty_id"]], u[1], all_divs.index(u[0]["division"]) if u[0]["division"] in all_divs else 0))

	def evaluate_candidate(course, day, period_index, room):
		div = course["division"]
		curr_slots = occupied_division_slots[(div, day)]
		new_slots = curr_slots | {period_index}
		
		m_slots = sorted([p for p in new_slots if p < 4])
		a_slots = sorted([p for p in new_slots if p >= 4])
		
		has_lab = (day in division_lab_days[div])
		has_morning_lab = (0 in curr_slots and 1 in curr_slots)
		has_afternoon_lab = (4 in curr_slots or 5 in curr_slots or 4 in new_slots or 5 in new_slots)
		
		# 1. HARD GAP PENALTY (Morning internal gaps & starting gaps)
		gap_penalty = 0
		if m_slots:
			# Internal gap between morning periods (e.g. [0, 2] or [1, 3] or [0, 2, 3])
			m_gaps = (m_slots[-1] - m_slots[0] + 1) - len(m_slots)
			gap_penalty += m_gaps * 2500000

			# On days with NO morning lab:
			if not has_morning_lab:
				# If day has NO lab at all: MUST start at 08:00 (period 0)
				if not has_afternoon_lab:
					if 0 not in m_slots:
						gap_penalty += m_slots[0] * 1200000
				else:
					# If day has afternoon lab (periods 4, 5):
					# Morning lectures MUST extend to period 3 (11:00-12:00) so there is NO gap before lunch!
					if m_slots[-1] < 3:
						gap_penalty += (3 - m_slots[-1]) * 1500000
			else:
				# If day has morning lab (0, 1): theory lectures MUST be in 2, 3
				if 2 not in m_slots:
					gap_penalty += 800000

		# 2. AFTERNOON ISOLATED SLOT 5 PENALTY
		if 5 in a_slots and 4 not in a_slots:
			gap_penalty += 1500000
			
		# 3. LUNCH BRIDGE PENALTY
		if has_afternoon_lab:
			if m_slots:
				if m_slots[-1] < 3:
					gap_penalty += (3 - m_slots[-1]) * 3000000 # Critical: no gap before lunch!
			else:
				gap_penalty += 1500000

		# 4. SAME COURSE ON SAME DAY & BACK-TO-BACK PENALTY
		rep_penalty = 0
		existing_slots = division_day_course_slots.get((div, day, course["course_code"]), set())
		if existing_slots:
			rep_penalty += 300000
			if (period_index - 1 in existing_slots) or (period_index + 1 in existing_slots):
				rep_penalty += 1500000
		
		# 5. STRICT AFTERNOON THEORY RESTRICTION (After 12:30, P4-P5)
		# User requirement: "less no of lecs after 12 30 max 2 for one div it fine sometimes if labs are given after 12 30"
		afternoon_theory_penalty = 0
		if period_index >= 4:
			cnt = division_afternoon_theory_count[div]
			if cnt >= 2:
				afternoon_theory_penalty = 10000000 # Strict block on > 2 afternoon theory per division!
			elif cnt == 1:
				afternoon_theory_penalty = 250000
			else:
				afternoon_theory_penalty = 80000
		
		# 6. DAILY LOAD BALANCE (User Requirement: at least 3 lectures on days without lab, 2-3 on lab days)
		curr_theory_periods = len(division_day_courses[(div, day)])
		new_theory_periods = curr_theory_periods + (1 if course["course_code"] not in division_day_courses[(div, day)] else 0)

		daily_load_penalty = 0
		if not has_lab:
			# Target: AT LEAST 3 lectures on days without lab (user: "3 or more then three lecs in day theroy")
			# Reward reaching 1, 2, and 3 lectures strongly so the day is never starved!
			if new_theory_periods == 1:
				daily_load_penalty = -300000
			elif new_theory_periods == 2:
				daily_load_penalty = -350000
			elif new_theory_periods == 3:
				daily_load_penalty = -400000 # REWARD: Met requirement of at least 3 lectures!
			elif new_theory_periods == 4:
				daily_load_penalty = -100000 # Good: fills 4 morning slots
			else:
				daily_load_penalty = 400000  # Avoid > 4 lectures
		else:
			# Has lab (2 periods). Target: 2 or 3 theory lectures
			if new_theory_periods == 1:
				daily_load_penalty = -150000
			elif new_theory_periods == 2:
				daily_load_penalty = -200000 # Sweet spot: 1 lab + 2 theory (4 periods)
			elif new_theory_periods == 3:
				daily_load_penalty = -100000 # Sweet spot: 1 lab + 3 theory (5 periods)
			elif new_theory_periods >= 4:
				daily_load_penalty = 300000  # Strongly avoid 4th theory when day already has lab

		if len(new_slots) > 6:
			daily_load_penalty += 400000
			
		# 7. FACULTY LOAD BALANCE
		fac_day_penalty = (faculty_day_load[(course["faculty_id"], day)] if course["faculty_id"] else 0) * 100

		time_pref = 0
		if period_index == 5:
			time_pref += 5000
			
		return gap_penalty + rep_penalty + afternoon_theory_penalty + daily_load_penalty + fac_day_penalty + time_pref

	for course, session in units:
		div = course["division"]
		duration = 1
		best = None
		
		for d in days:
			for p in range(len(periods)):
				candidate = {"day": d, "period_index": p, "duration": duration}
				c_rooms = [r["code"] for r in classrooms]
				if course.get("room") and course["room"].lower() != "any":
					c_rooms = [course["room"]] + [r for r in c_rooms if r != course["room"]]
				
				for r in c_rooms:
					if free_for(course, candidate, r):
						score = evaluate_candidate(course, d, p, r)
						if best is None or score < best[0]:
							best = (score, candidate, r, d)
						break

		if best:
			_, candidate, r, d = best
			add_entry(course, session, candidate, duration, r)
		else:
			conflicts.append({
				"course_code": course["course_code"],
				"course_name": course["course_name"],
				"division": course["division"],
				"faculty_id": course["faculty_id"],
				"session": session,
				"reason": "Could not schedule without conflict"
			})

	return scheduled, conflicts


def generate(courses, days, periods, labs, classrooms=None):
	best_schedule = None
	best_score = -float('inf')
	for variation in range(32):
		scheduled, conflicts = _generate_once(
			courses,
			days,
			periods,
			labs,
			classrooms,
			variation,
		)
		total_gaps = 0
		div_day_slots = defaultdict(set)
		for e in scheduled:
			for po in range(e["duration"]):
				div_day_slots[(e["division"], e["day"])].add(e["period_index"] + po)
				
		for (div, d), occupied in div_day_slots.items():
			m_slots = sorted([p for p in occupied if p < 4])
			a_slots = sorted([p for p in occupied if p >= 4])
			div_lab_days = {e["day"] for e in scheduled if e["division"] == div and e.get("batch")}
			has_lab = (d in div_lab_days)
			has_a_lab = (4 in a_slots or 5 in a_slots)
			has_m_lab = (0 in m_slots and 1 in m_slots)
			if m_slots:
				total_gaps += (m_slots[-1] - m_slots[0] + 1) - len(m_slots)
				if not has_lab and 0 not in m_slots:
					total_gaps += m_slots[0]
				if has_a_lab and m_slots[-1] < 3:
					total_gaps += (3 - m_slots[-1])
			elif has_a_lab:
				total_gaps += 4
			if 5 in a_slots and 4 not in a_slots:
				total_gaps += 1

		total_afternoon_theory = sum(1 for e in scheduled if not e.get("batch") and e["period_index"] >= 4)
		excess_afternoon_theory = 0
		for div in DIVISION_ORDER:
			div_aft = sum(1 for e in scheduled if e["division"] == div and not e.get("batch") and e["period_index"] >= 4)
			if div_aft > 2:
				excess_afternoon_theory += (div_aft - 2) * 5000000

		total_back_to_back = 0
		div_day_course_map = defaultdict(list)
		for e in scheduled:
			if not e.get("batch"):
				div_day_course_map[(e["division"], e["day"], e["course_code"])].append(e["period_index"])
		for plist in div_day_course_map.values():
			if len(plist) > 1:
				plist.sort()
				for i in range(len(plist) - 1):
					if plist[i+1] - plist[i] == 1:
						total_back_to_back += 1

		underloaded_no_lab = 0
		for div in DIVISION_ORDER:
			div_lab_days = {e["day"] for e in scheduled if e["division"] == div and e.get("batch")}
			for d in days:
				th_periods = len(set(e["period_index"] for e in scheduled if e["division"] == div and e["day"] == d and not e.get("batch")))
				if d not in div_lab_days:
					if th_periods < 3:
						underloaded_no_lab += (3 - th_periods)

		score = (len(scheduled) * 1000) - (len(conflicts) * 2000000) - (underloaded_no_lab * 500000) - (total_gaps * 500000) - (total_afternoon_theory * 10000) - excess_afternoon_theory - (total_back_to_back * 40000) - variation
		if score > best_score:
			best_schedule = scheduled, conflicts
			best_score = score
		if len(conflicts) == 0 and total_gaps == 0 and len(scheduled) >= len(courses) and underloaded_no_lab == 0 and excess_afternoon_theory == 0 and total_back_to_back == 0:
			break
	return best_schedule


def build_result(workbook):
	days, periods, settings = read_settings(workbook)
	courses = read_courses(workbook)
	labs = read_lab_rooms(workbook)
	classrooms = read_classrooms(workbook)
	scheduled, conflicts = generate(courses, days, periods, labs, classrooms)
	by_division = defaultdict(list)
	for item in scheduled:
		by_division[item["division"]].append(item)
		by_division[item["division"].replace(" ", "-")].append(item)
		by_division[item["division"].replace("-", " ")].append(item)
	return {
		"generated_at": datetime.now(timezone.utc).isoformat(),
		"days": days,
		"periods": [{"start": start, "end": end} for start, end in periods],
		"settings": settings,
		"labs": labs,
		"classrooms": classrooms,
		"courses": courses,
		"divisions": by_division,
		"entries": scheduled,
		"conflicts": conflicts,
		"summary": {"courses": len(courses), "scheduled_sessions": len(scheduled), "unscheduled_sessions": len(conflicts)},
	}


def sample_workbook():
	source_path = os.path.join(os.path.dirname(__file__), "timetable_source.xlsx")
	if not os.path.exists(source_path):
		source_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "timetable_source.xlsx")
	if os.path.exists(source_path):
		workbook = load_workbook(source_path)
		rooms = workbook["Rooms"] if "Rooms" in workbook.sheetnames else workbook.create_sheet("Rooms")
		rooms.delete_rows(1, rooms.max_row)
		rooms.append(["Room No", "Type"])
		for room in DEFAULT_LAB_ROOMS:
			rooms.append([room, "Lab"])
		for room in DEFAULT_CLASSROOMS:
			rooms.append([room, "Classroom"])

		if "Settings" not in workbook.sheetnames:
			settings = workbook.create_sheet("Settings")
			settings.append(["Setting", "Value"])
		else:
			settings = workbook["Settings"]
		setting_values = {
			key(row[0]): row[1]
			for row in settings.iter_rows(min_row=2, values_only=True)
			if len(row) >= 2 and clean(row[0])
		}
		setting_values["periods"] = ",".join(f"{start}-{end}" for start, end in DEFAULT_PERIODS)
		for row_index in range(settings.max_row, 1, -1):
			settings.delete_rows(row_index)
		for setting, value in setting_values.items():
			settings.append([setting.replace("_", " ").title(), value])

		if "Instructions" not in workbook.sheetnames:
			instructions = workbook.create_sheet("Instructions")
		else:
			instructions = workbook["Instructions"]
			instructions.delete_rows(1, instructions.max_row)
		instructions.append(["Computer Engineering timetable template"])
		instructions.append(["Morning classes run from 08:00 to 12:00; use 12:30 to 14:30 only when needed."])
		instructions.append(["Each lab block schedules all four division batches at the same time in separate labs."])
		instructions.append(["Allowed classrooms: " + ", ".join(DEFAULT_CLASSROOMS)])
		instructions.append(["Allowed labs: " + ", ".join(DEFAULT_LAB_ROOMS)])
		return workbook

	workbook = Workbook()
	courses = workbook.active
	courses.title = "Courses"
	courses.append(["Division", "Batch", "Course Type", "Course Code", "Course Name", "Faculty ID", "Room", "Sessions Per Week", "Duration", "Preferred Day", "Preferred Period"])
	lecture_rows = [
		["SY A", "", "Lecture", "C301", "Applications of Mathematics", "F001", "CR-10", 3, 1, "", ""],
		["SY A", "", "Lecture", "C302", "Data Structures", "F002", "CR-10", 3, 1, "", ""],
		["SY A", "", "Lecture", "C303", "Digital Logic and Computer Architecture", "F003", "CR-10", 3, 1, "", ""],
	]
	for row in lecture_rows:
		courses.append(row)
	for lab_code, lab_name, faculty_prefix in [("L301", "Data Structures Lab", "DS"), ("L302", "DBMS Lab", "DBMS"), ("L303", "DLCA Lab", "DLCA"), ("L304", "OOPM Lab", "OOPM")]:
		for batch in ["B1", "B2", "B3", "B4"]:
			courses.append(["SY A", batch, "Lab", lab_code, lab_name, f"{faculty_prefix}-{batch}", "Lab", 1, 2, "", ""])
	rooms = workbook.create_sheet("Rooms")
	rooms.append(["Room No", "Type"])
	for room in DEFAULT_LAB_ROOMS:
		rooms.append([room, "Lab"])
	for room in DEFAULT_CLASSROOMS:
		rooms.append([room, "Classroom"])
	settings = workbook.create_sheet("Settings")
	settings.append(["Setting", "Value"])
	settings.append(["College", "K J Somaiya Institute of Technology"])
	settings.append(["Department", "Department of Computer Engineering"])
	settings.append(["Academic Year", "2026-27"])
	settings.append(["Days", "Monday,Tuesday,Wednesday,Thursday,Friday"])
	settings.append(["Periods", ",".join(f"{start}-{end}" for start, end in DEFAULT_PERIODS)])
	instructions = workbook.create_sheet("Instructions")
	instructions.append(["Computer Engineering timetable template"])
	instructions.append(["Morning classes run from 08:00 to 12:00; use 12:30 to 14:30 only when needed."])
	instructions.append(["Every lab block schedules all four batches together at the same time in separate labs."])
	instructions.append(["Allowed classrooms: " + ", ".join(DEFAULT_CLASSROOMS)])
	instructions.append(["Allowed labs: " + ", ".join(DEFAULT_LAB_ROOMS)])
	return workbook


@app.get("/health")
def health():
	return {"status": "ok", "service": "timetable-generator"}


@app.get("/api/timetable/sample.xlsx")
def download_sample_workbook():
	output = io.BytesIO()
	sample_workbook().save(output)
	output.seek(0)
	return StreamingResponse(output, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": "attachment; filename=timetable-sample.xlsx"})


@app.get("/api/timetable/demo")
def get_demo_timetable():
	source_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "timetable_source.xlsx")
	if not os.path.exists(source_path):
		source_path = os.path.join(os.path.dirname(__file__), "timetable_source.xlsx")
	if os.path.exists(source_path):
		wb = load_workbook(source_path, data_only=True)
		return build_result(wb)
	return build_result(sample_workbook())


@app.get("/api/timetable/demo.pdf")
def get_demo_pdf():
	source_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "timetable_source.xlsx")
	if not os.path.exists(source_path):
		source_path = os.path.join(os.path.dirname(__file__), "timetable_source.xlsx")
	if os.path.exists(source_path):
		wb = load_workbook(source_path, data_only=True)
	else:
		wb = sample_workbook()
	result = build_result(wb)
	pdf_file = render_timetable_pdf(result)
	return StreamingResponse(
		pdf_file,
		media_type="application/pdf",
		headers={"Content-Disposition": "attachment; filename=Somaiya_Timetable.pdf"},
	)


@app.get("/api/timetable/demo.xlsx")
def get_demo_xlsx():
	source_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "timetable_source.xlsx")
	if not os.path.exists(source_path):
		source_path = os.path.join(os.path.dirname(__file__), "timetable_source.xlsx")
	if os.path.exists(source_path):
		wb = load_workbook(source_path, data_only=True)
	else:
		wb = sample_workbook()
	result = build_result(wb)
	workbook = Workbook()
	sheet = workbook.active
	sheet.title = "Timetable"
	headers = ["Division", "Semester", "Year", "Batch", "Course Code", "Course Name", "Faculty ID", "Faculty Name", "Room", "Day", "Start", "End", "Duration", "Session"]
	fields = ["division", "semester", "year", "batch", "course_code", "course_name", "faculty_id", "faculty_name", "room", "day", "start_time", "end_time", "duration", "session"]
	sheet.append(headers)
	for entry in result["entries"]:
		semester_number, year_name = DIVISION_ACADEMICS[entry["division"]]
		sheet.append([
			entry["division"], semester_number, year_name,
			*[entry[field] for field in fields[3:]],
		])
	output = io.BytesIO()
	workbook.save(output)
	output.seek(0)
	return StreamingResponse(output, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": "attachment; filename=Somaiya_Timetable.xlsx"})


def render_timetable_pdf(result):
	output = io.BytesIO()
	doc = SimpleDocTemplate(
		output,
		pagesize=landscape(A4),
		rightMargin=6 * mm,
		leftMargin=6 * mm,
		topMargin=5 * mm,
		bottomMargin=4 * mm,
	)
	styles = getSampleStyleSheet()
	college_style = ParagraphStyle(
		"TimetableCollege",
		parent=styles["Normal"],
		fontName="Helvetica-Bold",
		fontSize=10.5,
		leading=13,
		alignment=1,
		spaceAfter=0,
	)
	department_style = ParagraphStyle(
		"TimetableDepartment",
		parent=styles["Normal"],
		fontSize=8,
		leading=10,
		alignment=1,
		spaceAfter=0,
	)
	heading_style = ParagraphStyle(
		"TimetableHeading",
		parent=styles["Normal"],
		fontName="Helvetica-Bold",
		fontSize=8.5,
		leading=11,
		alignment=1,
		spaceAfter=0,
	)
	class_style = ParagraphStyle(
		"TimetableClass",
		parent=styles["Normal"],
		fontName="Helvetica-Bold",
		fontSize=8,
		leading=10,
		spaceAfter=0,
	)
	cell_style = ParagraphStyle(
		"TimetableCell",
		parent=styles["BodyText"],
		fontName="Helvetica-Bold",
		fontSize=6.2,
		leading=7.6,
		alignment=1,
		wordWrap="CJK",
	)
	lab_style = ParagraphStyle(
		"TimetableLabCell",
		parent=cell_style,
		fontSize=5.6,
		leading=7.1,
		alignment=0,
	)
	elective_cell_style = ParagraphStyle(
		"TimetableElectiveCell",
		parent=cell_style,
		fontName="Helvetica-Bold",
		fontSize=5.6,
		leading=6.9,
		alignment=1,
	)
	header_style = ParagraphStyle(
		"TimetableHeader",
		parent=cell_style,
		textColor=colors.white,
		fontSize=5.8,
		leading=7,
	)
	time_style = ParagraphStyle(
		"TimetableTime",
		parent=cell_style,
		fontSize=5.4,
		leading=6.5,
	)
	break_style = ParagraphStyle(
		"TimetableBreak",
		parent=header_style,
		fontSize=4.8,
		leading=5.4,
		textColor=colors.HexColor("#777777"),
	)
	days = result["days"]
	periods = [
		(index, period) for index, period in enumerate(result["periods"])
		if period["end"] <= "14:30"
	]
	break_after = {1, 3}
	palette = [
		"#B7D2F0", "#F3A6B8", "#B8D49B", "#D6A6C1", "#9DDFE5",
		"#FFD4A6", "#B7F0D2", "#F5E88A", "#A6C1D6", "#C7B5E8",
		"#F0B7D6", "#D6F0B7", "#B7F0E8", "#E8B7F0",
	]
	subjects = sorted({
		display_subject(entry) for entry in result["entries"] if not entry["batch"]
	})
	subject_fills = {
		subject: colors.HexColor(palette[index % len(palette)])
		for index, subject in enumerate(subjects)
	}
	entries_by_division = defaultdict(list)
	for entry in result.get("entries", []):
		div = entry.get("division", "")
		entries_by_division[div].append(entry)
		norm_div = div.replace("-", " ")
		if norm_div != div:
			entries_by_division[norm_div].append(entry)
		hyphen_div = div.replace(" ", "-")
		if hyphen_div != div:
			entries_by_division[hyphen_div].append(entry)
	story = []
	settings = result.get("settings", {})
	college = settings.get("college", "")
	if "somaiya" in college.lower():
		college = ""
	department = settings.get("department", "Department of Computer Engineering")
	academic_year = settings.get("academicyear", "2026-27")
	semester = settings.get("semester", "")

	for division_index, division in enumerate(DIVISION_ORDER):
		if division_index:
			story.append(PageBreak())
		if college:
			story.append(Paragraph(escape(college), college_style))
			story.append(Spacer(1, 0.4 * mm))
		story.append(Paragraph(escape(department), department_style))
		story.append(Spacer(1, 0.8 * mm))
		heading_text = f"TIME TABLE FOR ACADEMIC YEAR: {escape(academic_year)}"
		if semester and "odd" not in semester.lower():
			heading_text += f" ({escape(semester)})"
		story.append(Paragraph(
			heading_text,
			heading_style,
		))
		story.append(Spacer(1, 0.6 * mm))
		semester_number, year_name = DIVISION_ACADEMICS[division]
		story.append(Paragraph(
			f"<b>Class:</b> {escape(division)}"
			f"&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<b>Semester:</b> {semester_number}"
			f"&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<b>Year:</b> {escape(year_name)}",
			class_style,
		))
		story.append(Spacer(1, 1.8 * mm))

		division_entries = defaultdict(list)
		for entry in entries_by_division[division]:
			division_entries[(entry["day"], entry["period_index"])].append(entry)

		col_headers = [Paragraph("Day / Time", header_style)]
		column_widths = [17 * mm]
		period_columns = {}
		for period_index, period in periods:
			period_columns[period_index] = len(col_headers)
			col_headers.append(Paragraph(
				f"{escape(period['start'])}<br/>{escape(period['end'])}",
				header_style,
			))
			column_widths.append(1)
			if period_index in break_after:
				col_headers.append(Paragraph("B<br/>R<br/>E<br/>A<br/>K", break_style))
				column_widths.append(6 * mm)

		page_width = landscape(A4)[0] - doc.leftMargin - doc.rightMargin
		period_width = (
			page_width - column_widths[0] - sum(width for width in column_widths if width != 1)
		) / len(periods)
		column_widths = [period_width if width == 1 else width for width in column_widths]
		table_rows = [col_headers]
		division_conflicts = [
			conflict for conflict in result["conflicts"] if conflict["division"] == division
		]
		table_styles = [
			("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F766E")),
			("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
			("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#444444")),
			("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
			("ALIGN", (0, 0), (-1, -1), "CENTER"),
		]
		for column_index, width in enumerate(column_widths):
			if width == 6 * mm:
				table_styles.append((
					"BACKGROUND", (column_index, 0), (column_index, len(days)),
					colors.HexColor("#FFFDE7"),
				))
		row_heights = [10.5 * mm]
		for day in days:
			row_index = len(table_rows)
			row_cells = [Paragraph(escape(day), cell_style)]
			skip_periods = set()
			has_lab = any(
				entry["batch"] and entry["day"] == day
				for entry in entries_by_division[division]
			)
			for period_index, period in periods:
				if period_index in skip_periods:
					row_cells.append("")
				else:
					entries = division_entries.get((day, period_index), [])
					if entries and entries[0]["batch"]:
						lines = [
							f"<b>{escape(entry['batch'])} – {escape(display_subject(entry))}</b>"
							f" / {escape(entry['faculty_id'])} / {escape(entry['room'])}"
							for entry in sorted(entries, key=lambda item: item["batch"])
						]
						row_cells.append(Paragraph("<br/>".join(lines), lab_style))
						table_styles.append((
							"BACKGROUND",
							(period_columns[period_index], row_index),
							(period_columns[period_index] + entries[0]["duration"] - 1, row_index),
							colors.HexColor("#FFD166"),
						))
						for span_offset in range(1, entries[0]["duration"]):
							skip_periods.add(period_index + span_offset)
						if entries[0]["duration"] > 1:
							table_styles.append((
								"SPAN",
								(period_columns[period_index], row_index),
								(period_columns[period_index] + entries[0]["duration"] - 1, row_index),
							))
					elif len(entries) > 1 or any(e.get("is_elective") for e in entries):
						lines = []
						for e in sorted(entries, key=lambda item: (item.get("short_name") or item.get("course_code"))):
							subj = display_subject(e)
							fac = e.get("faculty_id", "")
							rm = e.get("room", "")
							if rm and not rm.upper().startswith("CR") and not rm.upper().startswith("LAB"):
								rm = f"CR-{rm}"
							lines.append(f"<b>{escape(subj)} &nbsp; {escape(fac)}</b>")
							lines.append(f"<b>{escape(rm)}</b>")
						text = "<br/>".join(lines)
						row_cells.append(Paragraph(text, elective_cell_style))
						table_styles.append((
							"BACKGROUND",
							(period_columns[period_index], row_index),
							(period_columns[period_index], row_index),
							colors.HexColor("#E2D9F3"),
						))
					elif entries:
						entry = entries[0]
						subject = display_subject(entry)
						text = (
							f"<b>{escape(subject)}</b><br/>"
							f"{escape(entry['faculty_id'])}<br/>{escape(entry['room'])}"
						)
						row_cells.append(Paragraph(text, cell_style))
						fill = subject_fills.get(subject, colors.HexColor("#B7D2F0"))
						table_styles.append((
							"BACKGROUND",
							(period_columns[period_index], row_index),
							(period_columns[period_index], row_index),
							fill,
						))
					else:
						row_cells.append("")
				if period_index in break_after:
					row_cells.append("")
			table_rows.append(row_cells)
			row_heights.append(19 * mm if has_lab else 13.5 * mm)

		if division_conflicts:
			reasons = list(dict.fromkeys(conflict["reason"] for conflict in division_conflicts))
			conflict_text = (
				f"<b>UNSCHEDULED ({len(division_conflicts)}):</b> "
				+ "<br/>".join(escape(reason) for reason in reasons)
			)
			conflict_row = len(table_rows)
			table_rows.append([
				Paragraph(conflict_text, ParagraphStyle(
					"TimetableConflict",
					parent=styles["Normal"],
					fontName="Helvetica",
					fontSize=6,
					leading=8,
					textColor=colors.HexColor("#7F1D1D"),
					alignment=0,
				))
			] + [""] * (len(col_headers) - 1))
			table_styles.extend([
				("SPAN", (0, conflict_row), (-1, conflict_row)),
				("BACKGROUND", (0, conflict_row), (-1, conflict_row), colors.HexColor("#FEE2E2")),
				("BOX", (0, conflict_row), (-1, conflict_row), 0.6, colors.HexColor("#DC2626")),
				("LEFTPADDING", (0, conflict_row), (-1, conflict_row), 5),
				("RIGHTPADDING", (0, conflict_row), (-1, conflict_row), 5),
				("TOPPADDING", (0, conflict_row), (-1, conflict_row), 4),
				("BOTTOMPADDING", (0, conflict_row), (-1, conflict_row), 4),
			])
			row_heights.append(max(8 * mm, 5 * mm + 4 * mm * len(reasons)))

		table = Table(table_rows, colWidths=column_widths, rowHeights=row_heights)
		table.setStyle(TableStyle(table_styles))
		story.append(table)

		division_courses = {}
		for course in result.get("courses", []):
			if course["division"] != division:
				continue
			course_key = (
				course["course_code"],
				course["course_name"],
				course["faculty_id"],
				course["faculty_name"],
			)
			division_courses.setdefault(course_key, course)
		assigned_rooms = defaultdict(set)
		for entry in entries_by_division[division]:
			course_key = (
				entry["course_code"],
				entry["course_name"],
				entry["faculty_id"],
				entry["faculty_name"],
			)
			if course_key not in division_courses:
				division_courses[course_key] = {
					"course_code": entry["course_code"],
					"course_name": entry["course_name"],
					"faculty_id": entry["faculty_id"],
					"faculty_name": entry["faculty_name"],
					"batch": entry.get("batch", ""),
					"room_options": [entry.get("room", "")],
				}
			assigned_rooms[course_key].add(entry["room"])
		if division_courses:
			story.append(Spacer(1, 1.5 * mm))
			reference_header_style = ParagraphStyle(
				"CourseReferenceHeader",
				parent=header_style,
				fontSize=5.5,
				leading=6.4,
			)
			reference_cell_style = ParagraphStyle(
				"CourseReferenceCell",
				parent=styles["Normal"],
				fontSize=5.2,
				leading=6,
				wordWrap="CJK",
			)
			reference_rows = [[
				Paragraph("Course Code", reference_header_style),
				Paragraph("Course Name", reference_header_style),
				Paragraph("Faculty", reference_header_style),
				Paragraph("Room", reference_header_style),
			]]
			for course_key, course in sorted(
				division_courses.items(),
				key=lambda item: (item[1]["course_code"], item[1]["batch"]),
			):
				room_list = sorted(assigned_rooms.get(course_key, set()))
				if not room_list:
					room_list = [
						normalize_room_code(room)
						for room in course["room_options"]
						if room.lower() not in {"any", "lab", "labs", "any lab"}
					]
				faculty_name = course["faculty_name"] or course["faculty_id"]
				if course["faculty_name"] and course["faculty_id"]:
					faculty_name = f"{course['faculty_name']} ({course['faculty_id']})"
				reference_rows.append([
					Paragraph(escape(course["course_code"]), reference_cell_style),
					Paragraph(escape(course["course_name"]), reference_cell_style),
					Paragraph(escape(faculty_name), reference_cell_style),
					Paragraph(escape(", ".join(room_list)), reference_cell_style),
				])
			reference_widths = [
				22 * mm,
				page_width - 22 * mm - 82 * mm - 18 * mm,
				82 * mm,
				18 * mm,
			]
			reference_table = Table(
				reference_rows,
				colWidths=reference_widths,
				rowHeights=[5.5 * mm] + [4.8 * mm] * (len(reference_rows) - 1),
			)
			reference_table.setStyle(TableStyle([
				("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F766E")),
				("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
				("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#777777")),
				("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
				("ALIGN", (0, 0), (0, -1), "CENTER"),
				("ALIGN", (1, 1), (2, -1), "LEFT"),
				("ALIGN", (3, 1), (3, -1), "CENTER"),
				("LEFTPADDING", (0, 0), (-1, -1), 3),
				("RIGHTPADDING", (0, 0), (-1, -1), 3),
			]))
			story.append(reference_table)

	doc.build(story)
	output.seek(0)
	return output


def render_faculty_timetable_pdf(result, faculty_id=None, faculty_name=None):
	output = io.BytesIO()
	doc = SimpleDocTemplate(
		output,
		pagesize=landscape(A4),
		rightMargin=6 * mm,
		leftMargin=6 * mm,
		topMargin=5 * mm,
		bottomMargin=4 * mm,
	)
	styles = getSampleStyleSheet()
	department_style = ParagraphStyle(
		"TimetableDepartment",
		parent=styles["Normal"],
		fontSize=8,
		leading=10,
		alignment=1,
		spaceAfter=0,
	)
	heading_style = ParagraphStyle(
		"TimetableHeading",
		parent=styles["Normal"],
		fontName="Helvetica-Bold",
		fontSize=9,
		leading=11,
		alignment=1,
		spaceAfter=0,
	)
	faculty_style = ParagraphStyle(
		"TimetableFaculty",
		parent=styles["Normal"],
		fontName="Helvetica-Bold",
		fontSize=8.5,
		leading=11,
		spaceAfter=0,
	)
	cell_style = ParagraphStyle(
		"TimetableCell",
		parent=styles["BodyText"],
		fontName="Helvetica-Bold",
		fontSize=6.5,
		leading=8,
		alignment=1,
		wordWrap="CJK",
	)
	lab_style = ParagraphStyle(
		"TimetableLabCell",
		parent=cell_style,
		fontSize=6.2,
		leading=7.8,
		alignment=1,
	)
	header_style = ParagraphStyle(
		"TimetableHeader",
		parent=cell_style,
		textColor=colors.white,
		fontSize=6,
		leading=7.5,
	)
	time_style = ParagraphStyle(
		"TimetableTime",
		parent=cell_style,
		fontSize=5.5,
		leading=6.8,
	)
	break_style = ParagraphStyle(
		"TimetableBreak",
		parent=header_style,
		fontSize=4.8,
		leading=5.4,
		textColor=colors.HexColor("#777777"),
	)

	days = result["days"]
	periods = [
		(index, period) for index, period in enumerate(result["periods"])
		if period["end"] <= "14:30"
	]
	break_after = {1, 3}

	all_entries = result.get("entries", [])
	if faculty_id and faculty_id.upper() != "ALL":
		target_faculties = [(faculty_id, faculty_name or faculty_id)]
	else:
		fac_dict = {}
		for e in all_entries:
			fid = (e.get("faculty_id") or "").strip()
			fname = (e.get("faculty_name") or fid).strip()
			if fid and fid not in fac_dict:
				fac_dict[fid] = fname
		target_faculties = sorted(fac_dict.items(), key=lambda x: x[1])
		if not target_faculties:
			target_faculties = [("ALL", "Faculty")]

	story = []
	settings = result.get("settings", {})
	department = settings.get("department", "Department of Computer Engineering")
	academic_year = settings.get("academicyear", "2026-27")
	semester = settings.get("semester", "")

	palette = [
		"#B7D2F0", "#F3A6B8", "#B8D49B", "#D6A6C1", "#9DDFE5",
		"#FFD4A6", "#B7F0D2", "#F5E88A", "#A6C1D6", "#C7B5E8",
		"#F0B7D6", "#D6F0B7", "#B7F0E8", "#E8B7F0",
	]

	for page_idx, (curr_fid, curr_fname) in enumerate(target_faculties):
		if page_idx > 0:
			story.append(PageBreak())

		fac_entries = [
			e for e in all_entries
			if (e.get("faculty_id") or "").strip().lower() == curr_fid.strip().lower()
			or (curr_fname and (e.get("faculty_name") or "").strip().lower() == curr_fname.strip().lower())
		]

		resolved_fid = curr_fid
		resolved_fname = curr_fname or curr_fid
		if fac_entries:
			resolved_fname = fac_entries[0].get("faculty_name") or resolved_fname
			resolved_fid = fac_entries[0].get("faculty_id") or resolved_fid

		theory_count = sum(1 for e in fac_entries if not e.get("batch"))
		lab_count = sum(1 for e in fac_entries if e.get("batch"))
		total_hours = theory_count + lab_count * 2
		divisions_taught = sorted(list(set(e.get("division", "") for e in fac_entries if e.get("division"))))

		subjects = sorted({e.get("short_name") or e.get("course_code") for e in fac_entries})
		subject_fills = {
			subj: colors.HexColor(palette[idx % len(palette)])
			for idx, subj in enumerate(subjects)
		}

		story.append(Paragraph(escape(department), department_style))
		story.append(Spacer(1, 0.8 * mm))
		fac_heading = f"FACULTY INDIVIDUAL TIME TABLE: {escape(academic_year)}"
		if semester and "odd" not in semester.lower():
			fac_heading += f" ({escape(semester)})"
		story.append(Paragraph(
			fac_heading,
			heading_style,
		))
		story.append(Spacer(1, 1.2 * mm))
		story.append(Paragraph(
			f"<b>Faculty Name:</b> {escape(resolved_fname)}"
			f"&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<b>Faculty ID:</b> {escape(resolved_fid)}"
			f"&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<b>Teaching Load:</b> {total_hours} Hours/Week ({theory_count} Th, {lab_count} Lab)"
			f"&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<b>Classes:</b> {escape(', '.join(divisions_taught))}",
			faculty_style,
		))
		story.append(Spacer(1, 2.0 * mm))

		grid = defaultdict(list)
		for e in fac_entries:
			grid[(e["day"], e["period_index"])].append(e)

		col_headers = [Paragraph("Day / Time", header_style)]
		column_widths = [17 * mm]
		period_columns = {}
		for period_index, period in periods:
			period_columns[period_index] = len(col_headers)
			col_headers.append(Paragraph(
				f"{escape(period['start'])}<br/>{escape(period['end'])}",
				header_style,
			))
			column_widths.append(1)
			if period_index in break_after:
				col_headers.append(Paragraph("B<br/>R<br/>E<br/>A<br/>K", break_style))
				column_widths.append(6 * mm)

		page_width = landscape(A4)[0] - doc.leftMargin - doc.rightMargin
		period_width = (
			page_width - column_widths[0] - sum(width for width in column_widths if width != 1)
		) / len(periods)
		column_widths = [period_width if width == 1 else width for width in column_widths]

		table_rows = [col_headers]
		table_styles = [
			("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F766E")),
			("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
			("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#444444")),
			("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
			("ALIGN", (0, 0), (-1, -1), "CENTER"),
		]
		for column_index, width in enumerate(column_widths):
			if width == 6 * mm:
				table_styles.append((
					"BACKGROUND", (column_index, 0), (column_index, len(days)),
					colors.HexColor("#FFFDE7"),
				))

		row_heights = [10.5 * mm]
		for day in days:
			row_index = len(table_rows)
			row_cells = [Paragraph(escape(day), cell_style)]
			skip_periods = set()
			for period_index, period in periods:
				if period_index in skip_periods:
					row_cells.append("")
				else:
					cell_e = grid.get((day, period_index), [])
					if cell_e:
						entry = cell_e[0]
						subj = entry.get("short_name") or entry.get("course_code")
						room = entry.get("room") or "CR"
						div = entry.get("division", "")
						batch = entry.get("batch", "")
						dur = entry.get("duration", 1)

						if batch:
							text = f"<b>{escape(subj)}</b><br/>{escape(div)} ({escape(batch)})<br/>{escape(room)}"
							row_cells.append(Paragraph(text, lab_style))
							table_styles.append((
								"BACKGROUND",
								(period_columns[period_index], row_index),
								(period_columns[period_index] + dur - 1, row_index),
								colors.HexColor("#FFD166"),
							))
							if dur > 1:
								table_styles.append((
									"SPAN",
									(period_columns[period_index], row_index),
									(period_columns[period_index] + dur - 1, row_index),
								))
								for span_offset in range(1, dur):
									skip_periods.add(period_index + span_offset)
						elif entry.get("is_elective"):
							text = f"<b>{escape(subj)} (ELEC)</b><br/>{escape(div)}<br/>{escape(room)}"
							row_cells.append(Paragraph(text, cell_style))
							table_styles.append((
								"BACKGROUND",
								(period_columns[period_index], row_index),
								(period_columns[period_index], row_index),
								colors.HexColor("#E2D9F3"),
							))
						else:
							text = f"<b>{escape(subj)}</b><br/>{escape(div)}<br/>{escape(room)}"
							row_cells.append(Paragraph(text, cell_style))
							fill = subject_fills.get(subj, colors.HexColor("#B7D2F0"))
							table_styles.append((
								"BACKGROUND",
								(period_columns[period_index], row_index),
								(period_columns[period_index], row_index),
								fill,
							))
					else:
						row_cells.append(Paragraph("<font color='#888888'>— Free —</font>", cell_style))
				if period_index in break_after:
					row_cells.append("")
			table_rows.append(row_cells)
			row_heights.append(15.5 * mm)

		table = Table(table_rows, colWidths=column_widths, rowHeights=row_heights)
		table.setStyle(TableStyle(table_styles))
		story.append(table)

		# Course reference table
		story.append(Spacer(1, 2.5 * mm))
		course_header_style = ParagraphStyle("CHead", parent=header_style, fontSize=6, leading=7)
		course_cell_style = ParagraphStyle("CCell", parent=styles["Normal"], fontSize=5.5, leading=7)

		c_rows = [[
			Paragraph("Course Code", course_header_style),
			Paragraph("Course Name", course_header_style),
			Paragraph("Division / Batch", course_header_style),
			Paragraph("Type", course_header_style),
			Paragraph("Assigned Room", course_header_style),
			Paragraph("Weekly Hours", course_header_style),
		]]

		fac_courses = defaultdict(lambda: {'name': '', 'divs': set(), 'type': '', 'rooms': set(), 'hours': 0})
		for e in fac_entries:
			code = e.get("course_code") or e.get("short_name")
			fc = fac_courses[code]
			fc['name'] = e.get("course_name") or code
			b = f"{e.get('division')} ({e.get('batch')})" if e.get('batch') else e.get('division')
			if b: fc['divs'].add(b)
			fc['type'] = "Lab" if e.get('batch') else ("Elective" if e.get('is_elective') else "Lecture")
			if e.get('room'): fc['rooms'].add(e.get('room'))
			fc['hours'] += e.get('duration', 1)

		for code, fc in sorted(fac_courses.items()):
			c_rows.append([
				Paragraph(escape(code), course_cell_style),
				Paragraph(escape(fc['name']), course_cell_style),
				Paragraph(escape(", ".join(sorted(fc['divs']))), course_cell_style),
				Paragraph(escape(fc['type']), course_cell_style),
				Paragraph(escape(", ".join(sorted(fc['rooms']))), course_cell_style),
				Paragraph(f"{fc['hours']} hrs", course_cell_style),
			])

		if len(c_rows) > 1:
			c_widths = [22 * mm, 65 * mm, 50 * mm, 25 * mm, 35 * mm, 22 * mm]
			c_table = Table(c_rows, colWidths=c_widths)
			c_table.setStyle(TableStyle([
				("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0F766E")),
				("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
				("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CCCCCC")),
				("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
				("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F9FAFB")]),
			]))
			story.append(c_table)

	doc.build(story)
	output.seek(0)
	return output




@app.post("/api/timetable/generate")
async def generate_timetable(file: UploadFile = File(...)):
	if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm", ".csv")):
		raise HTTPException(status_code=400, detail="Upload an .xlsx, .xlsm, or .csv file")
	try:
		contents = await file.read()
		if file.filename.lower().endswith(".csv"):
			workbook = Workbook()
			sheet = workbook.active
			for row in csv.reader(io.StringIO(contents.decode("utf-8-sig"))):
				sheet.append(row)
		else:
			workbook = load_workbook(io.BytesIO(contents), data_only=True)
		return build_result(workbook)
	except ValueError as error:
		raise HTTPException(status_code=422, detail=str(error)) from error
	except Exception as error:
		raise HTTPException(status_code=400, detail=f"Could not read workbook: {error}") from error


@app.post("/api/timetable/generate.xlsx")
async def generate_timetable_xlsx(file: UploadFile = File(...)):
	result = await generate_timetable(file)
	workbook = Workbook()
	sheet = workbook.active
	sheet.title = "Timetable"
	headers = ["Division", "Semester", "Year", "Batch", "Course Code", "Course Name", "Faculty ID", "Faculty Name", "Room", "Day", "Start", "End", "Duration", "Session"]
	fields = ["division", "semester", "year", "batch", "course_code", "course_name", "faculty_id", "faculty_name", "room", "day", "start_time", "end_time", "duration", "session"]
	sheet.append(headers)
	for entry in result["entries"]:
		semester_number, year_name = DIVISION_ACADEMICS[entry["division"]]
		sheet.append([
			entry["division"], semester_number, year_name,
			*[entry[field] for field in fields[3:]],
		])
	output = io.BytesIO()
	workbook.save(output)
	output.seek(0)
	return StreamingResponse(output, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": "attachment; filename=timetable.xlsx"})


@app.post("/api/timetable/generate.pdf")
async def generate_timetable_pdf(file: UploadFile = File(...)):
	if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm", ".csv")):
		raise HTTPException(status_code=400, detail="Upload an .xlsx, .xlsm, or .csv file")
	contents = await file.read()
	if file.filename.lower().endswith(".csv"):
		workbook = Workbook()
		sheet = workbook.active
		for row in csv.reader(io.StringIO(contents.decode("utf-8-sig"))):
			sheet.append(row)
	else:
		workbook = load_workbook(io.BytesIO(contents), data_only=True)
	result = build_result(workbook)
	pdf_file = render_timetable_pdf(result)
	return StreamingResponse(
		pdf_file,
		media_type="application/pdf",
		headers={"Content-Disposition": "attachment; filename=timetable.pdf"},
	)


@app.post("/api/timetable/export.pdf")
async def export_custom_pdf(payload: dict):
	try:
		pdf_file = render_timetable_pdf(payload)
		return StreamingResponse(
			pdf_file,
			media_type="application/pdf",
			headers={"Content-Disposition": "attachment; filename=Timetable_Schedule_Updated.pdf"},
		)
	except Exception as e:
		raise HTTPException(status_code=400, detail=f"PDF export failed: {e}")


@app.post("/api/timetable/export.xlsx")
async def export_custom_xlsx(payload: dict):
	try:
		workbook = Workbook()
		sheet = workbook.active
		sheet.title = "Timetable"
		headers = ["Division", "Semester", "Year", "Batch", "Course Code", "Course Name", "Faculty ID", "Faculty Name", "Room", "Day", "Start", "End", "Duration", "Session"]
		fields = ["division", "semester", "year", "batch", "course_code", "course_name", "faculty_id", "faculty_name", "room", "day", "start_time", "end_time", "duration", "session"]
		sheet.append(headers)
		for entry in payload.get("entries", []):
			div = entry.get("division", "SY A")
			academics = DIVISION_ACADEMICS.get(div, DIVISION_ACADEMICS.get(div.replace("-", " "), ("3", "Second Year")))
			semester_number, year_name = academics
			sheet.append([
				div, semester_number, year_name,
				*[entry.get(field, "") for field in fields[3:]],
			])
		output = io.BytesIO()
		workbook.save(output)
		output.seek(0)
		return StreamingResponse(
			output,
			media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
			headers={"Content-Disposition": "attachment; filename=Timetable_Schedule_Updated.xlsx"},
		)
	except Exception as e:
		raise HTTPException(status_code=400, detail=f"Excel export failed: {e}")


@app.post("/api/timetable/faculty/export.pdf")
async def export_faculty_timetable_pdf(payload: dict):
	try:
		faculty_id = payload.get("faculty_id")
		faculty_name = payload.get("faculty_name")
		data = payload.get("result", payload)
		pdf_file = render_faculty_timetable_pdf(data, faculty_id=faculty_id, faculty_name=faculty_name)
		target_name = faculty_id or faculty_name or "Faculty"
		fname_safe = re.sub(r"[^a-zA-Z0-9_\-]", "_", target_name)
		return StreamingResponse(
			pdf_file,
			media_type="application/pdf",
			headers={"Content-Disposition": f"attachment; filename=Faculty_Timetable_{fname_safe}.pdf"},
		)
	except Exception as e:
		raise HTTPException(status_code=400, detail=f"Faculty PDF export failed: {e}")


@app.get("/api/timetable/faculty/{faculty_id}.pdf")
async def get_demo_faculty_pdf(faculty_id: str):
	source_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "timetable_source.xlsx")
	if not os.path.exists(source_path):
		source_path = os.path.join(os.path.dirname(__file__), "timetable_source.xlsx")
	if os.path.exists(source_path):
		wb = load_workbook(source_path, data_only=True)
	else:
		wb = sample_workbook()
	result = build_result(wb)
	pdf_file = render_faculty_timetable_pdf(result, faculty_id=faculty_id)
	fname_safe = re.sub(r"[^a-zA-Z0-9_\-]", "_", faculty_id)
	return StreamingResponse(
		pdf_file,
		media_type="application/pdf",
		headers={"Content-Disposition": f"attachment; filename=Faculty_Timetable_{fname_safe}.pdf"},
	)


if __name__ == "__main__":
	import uvicorn
	uvicorn.run(app, host=os.getenv("HOST", "0.0.0.0"), port=int(os.getenv("PORT", "8000")))
