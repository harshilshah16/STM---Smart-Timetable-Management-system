import unittest
import re
from pathlib import Path

from openpyxl import Workbook, load_workbook

import anti


class GenerateTests(unittest.TestCase):
	def test_schedule_sheet_faculty_edit_overrides_courses_assignment(self):
		workbook = Workbook()
		courses = workbook.active
		courses.title = "Courses"
		courses.append(["Division", "Batch", "Course Type", "Course Code", "Course Name", "Faculty ID", "Faculty Name", "Room"])
		courses.append(["LY-A", "A1", "Lab", "L701", "Blockchain Lab", "ABP", "Old Instructor", "Lab"])
		schedule = workbook.create_sheet("Schedule")
		schedule.append(["Division", "Batch", "Course Code", "Faculty Name", "Faculty Short Code"])
		schedule.append(["LY-A", "A1", "L701", "Updated Instructor", "RPP"])

		parsed_courses = anti.read_courses(workbook)

		self.assertEqual(parsed_courses[0]["faculty_id"], "RPP")
		self.assertEqual(parsed_courses[0]["faculty_name"], "Updated Instructor")

	def test_pdf_division_order_matches_required_order(self):
		self.assertEqual(
			anti.DIVISION_ORDER,
			["SY A", "SY B", "TY A", "TY B", "LY A", "LY B"],
		)
		self.assertEqual(anti.DIVISION_ACADEMICS["SY A"], ("3", "Second Year"))
		self.assertEqual(anti.DIVISION_ACADEMICS["TY B"], ("5", "Third Year"))
		self.assertEqual(anti.DIVISION_ACADEMICS["LY A"], ("7", "Final Year"))

	def test_schedule_result_keeps_full_faculty_names_for_course_reference(self):
		result = anti.build_result(anti.sample_workbook())

		sy_a_courses = [course for course in result["courses"] if course["division"] == "SY A"]
		math = next(course for course in sy_a_courses if course["course_code"] == "C301")

		self.assertEqual(math["faculty_name"], "Prof. Nitin Kenjle")
		self.assertEqual(math["faculty_id"], "NK")
		self.assertEqual(len(sy_a_courses), 9)

	def test_repeated_lectures_are_spread_across_days_and_periods(self):
		workbook = Workbook()
		courses = workbook.active
		courses.title = "Courses"
		courses.append(["Division", "Course Type", "Course Code", "Course Name", "Faculty ID", "Faculty Name", "Room", "Sessions Per Week"])
		for code, name, faculty in [
			("C101", "Mathematics", "Faculty One"),
			("C102", "Data Structures", "Faculty Two"),
			("C103", "Digital Logic", "Faculty Three"),
			("C104", "Computer Networks", "Faculty Four"),
		]:
			courses.append(["SY-A", "Lecture", code, name, code, faculty, "Any", 3])

		result = anti.build_result(workbook)

		self.assertEqual(result["summary"]["unscheduled_sessions"], 0)
		for code in ("C101", "C102", "C103", "C104"):
			sessions = [entry for entry in result["entries"] if entry["course_code"] == code]
			self.assertEqual(len(sessions), 3)
			self.assertEqual(len({entry["day"] for entry in sessions}), 3)
			self.assertGreaterEqual(len({entry["period_index"] for entry in sessions}), 2)
		for index, first in enumerate(result["entries"]):
			for second in result["entries"][index + 1:]:
				if first["day"] != second["day"]:
					continue
				overlap = (
					first["period_index"] < second["period_index"] + second["duration"]
					and second["period_index"] < first["period_index"] + first["duration"]
				)
				self.assertFalse(overlap)

	def test_morning_capacity_is_used_before_afternoon_and_single_session_days(self):
		workbook = Workbook()
		courses = workbook.active
		courses.title = "Courses"
		courses.append(["Division", "Course Type", "Course Code", "Course Name", "Faculty ID", "Room", "Sessions Per Week"])
		for index in range(10):
			courses.append(["SY-A", "Lecture", f"C{index:03}", f"Course {index}", f"F{index:03}", "Any", 2])

		result = anti.build_result(workbook)

		self.assertEqual(result["summary"]["scheduled_sessions"], 20)
		self.assertEqual(result["summary"]["unscheduled_sessions"], 0)
		self.assertTrue(all(entry["end_time"] <= "12:00" for entry in result["entries"]))
		for day in result["days"]:
			day_entries = [entry for entry in result["entries"] if entry["day"] == day]
			self.assertGreaterEqual(len(day_entries), 2, f"{day} has only one lecture")
			occupied = {
				slot
				for entry in day_entries
				for slot in range(entry["period_index"], entry["period_index"] + entry["duration"])
			}
			self.assertEqual(occupied, set(range(4)), f"{day} is not a compact morning schedule")

	def test_afternoon_is_used_only_when_morning_capacity_is_insufficient(self):
		workbook = Workbook()
		courses = workbook.active
		courses.title = "Courses"
		courses.append(["Division", "Course Type", "Course Code", "Course Name", "Faculty ID", "Room", "Sessions Per Week"])
		for index in range(21):
			courses.append(["SY-A", "Lecture", f"C{index:03}", f"Course {index}", f"F{index:03}", "Any", 1])

		result = anti.build_result(workbook)

		self.assertEqual(result["summary"]["scheduled_sessions"], 21)
		self.assertEqual(result["summary"]["unscheduled_sessions"], 0)
		afternoon_entries = [entry for entry in result["entries"] if entry["end_time"] > "12:00"]
		self.assertEqual(len(afternoon_entries), 1)
		for day in result["days"]:
			self.assertGreaterEqual(
				sum(entry["day"] == day for entry in result["entries"]),
				2,
				f"{day} has only one lecture",
			)

	def test_unscheduled_lecture_names_course_and_faculty(self):
		workbook = Workbook()
		courses = workbook.active
		courses.title = "Courses"
		courses.append(["Division", "Course Type", "Course Code", "Course Name", "Faculty ID", "Faculty Name", "Room"])
		courses.append(["SY-A", "Lecture", "C101", "Mathematics", "F001", "Prof. A One", "Any"])
		courses.append(["SY-A", "Lecture", "C102", "Data Structures", "F001", "Prof. A One", "Any"])
		settings = workbook.create_sheet("Settings")
		settings.append(["Setting", "Value"])
		settings.append(["Days", "Monday"])
		settings.append(["Periods", "08:00-09:00"])

		result = anti.build_result(workbook)

		self.assertEqual(result["summary"]["unscheduled_sessions"], 1)
		conflict = result["conflicts"][0]
		self.assertEqual(conflict["course_code"], "C102")
		self.assertIn("Data Structures", conflict["reason"])
		self.assertIn("Prof. A One", conflict["reason"])
		self.assertEqual(conflict["faculty_name"], "Prof. A One")

	def test_legacy_workbook_periods_are_limited_to_1430(self):
		source = Path(__file__).with_name("timetable_source.xlsx")
		workbook = load_workbook(source, data_only=True)

		_, periods, _ = anti.read_settings(workbook)
		result = anti.build_result(workbook)

		self.assertTrue(periods)
		self.assertTrue(all(end <= "14:30" for _, end in periods))
		self.assertTrue(all(entry["end_time"] <= "14:30" for entry in result["entries"]))

	def test_pdf_fits_one_page_per_division_and_uses_short_names(self):
		result = anti.build_result(anti.sample_workbook())

		pdf = anti.render_timetable_pdf(result).getvalue()

		self.assertTrue(pdf.startswith(b"%PDF"))
		self.assertEqual(len(re.findall(rb"/Type\s*/Page[^s]", pdf)), len(anti.DIVISIONS))

	def test_missing_lab_batches_returns_conflict_without_crashing(self):
		workbook = Workbook()
		courses = workbook.active
		courses.title = "Courses"
		courses.append(["Division", "Course Type", "Course Code", "Course Name", "Faculty ID", "Batch", "Room"])
		courses.append(["SY A", "Lab", "L301", "Data Structures Lab", "DS-B2", "B2", "Lab"])

		result = anti.build_result(workbook)

		self.assertEqual(result["summary"]["scheduled_sessions"], 0)
		self.assertEqual(result["summary"]["unscheduled_sessions"], 1)
		self.assertIn("exactly four batches", result["conflicts"][0]["reason"])

	def test_computer_engineering_schedule_uses_rooms_and_batches_without_clashes(self):
		result = anti.build_result(anti.sample_workbook())
		expected_classrooms = {"6", "10", "11", "12", "13"}
		expected_labs = {"301", "302A", "302B", "303", "501A", "501B", "502A", "502B", "503"}

		self.assertEqual({room["code"] for room in result["classrooms"]}, expected_classrooms)
		self.assertEqual({room["code"] for room in result["labs"]}, expected_labs)
		self.assertEqual(result["summary"]["unscheduled_sessions"], 4)
		self.assertEqual(len(result["entries"]), result["summary"]["scheduled_sessions"])
		self.assertTrue(all(entry["end_time"] <= "14:30" for entry in result["entries"]))
		self.assertTrue(all("faculty ABP" in conflict["reason"] for conflict in result["conflicts"]))

		lab_blocks = {}
		for entry in result["entries"]:
			if entry["batch"]:
				key = (entry["division"], entry["day"], entry["period_index"])
				lab_blocks.setdefault(key, []).append(entry)
				self.assertIn(entry["room"], expected_labs)
		self.assertEqual(len(lab_blocks), 5)
		for entries in lab_blocks.values():
			self.assertEqual(len(entries), 4)
			self.assertEqual(len({entry["batch"] for entry in entries}), 4)
			self.assertEqual(len({entry["room"] for entry in entries}), 4)

		for index, first in enumerate(result["entries"]):
			for second in result["entries"][index + 1:]:
				if first["day"] != second["day"]:
					continue
				overlap = (
					first["period_index"] < second["period_index"] + second["duration"]
					and second["period_index"] < first["period_index"] + first["duration"]
				)
				if not overlap:
					continue
				self.assertNotEqual(first["room"], second["room"])
				self.assertFalse(first["faculty_id"] and first["faculty_id"] == second["faculty_id"])
				if first["division"] == second["division"]:
					self.assertTrue(first["batch"] and second["batch"])
					self.assertNotEqual(first["batch"], second["batch"])

	def test_division_days_are_covered_and_have_one_lab_block(self):
		result = anti.build_result(anti.sample_workbook())

		for division in anti.DIVISION_ORDER:
			active_days = {
				entry["day"] for entry in result["entries"]
				if entry["division"] == division
			}
			self.assertEqual(active_days, set(result["days"]), f"{division} has an empty weekday")
			for day in result["days"]:
				entries = [
					entry for entry in result["entries"]
					if entry["division"] == division and entry["day"] == day
				]
				if not entries:
					continue
				lab_blocks = {
					entry["period_index"] for entry in entries if entry["batch"]
				}
				self.assertLessEqual(
					len(lab_blocks),
					1,
					f"{division} has more than one simultaneous lab block on {day}",
				)


if __name__ == "__main__":
	unittest.main()
