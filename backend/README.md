# Timetable backend

This API generates timetables for the Computer Engineering divisions `SY A`, `SY B`, `TY A`, `TY B`, `LY A`, and `LY B` from an Excel workbook.

The Computer Engineering room inventory is fixed for now:

- Classrooms: `6`, `10`, `11`, `12`, `13`
- Labs: `301`, `302A`, `302B`, `303`, `501A`, `501B`, `502A`, `502B`, `503`

Classes are scheduled between 08:00 and 12:00 where possible. The 12:30-14:30 periods are used only when morning capacity or clash constraints require them. Every lab block schedules all four batches of a division at the same time in separate labs; the generated PDF groups all four batch assignments in the same timetable cell.

If the source assigns one faculty member to multiple batches in the same simultaneous lab block, that block is reported as unscheduled rather than double-booking the instructor. Correct the faculty assignment in the `Courses` sheet and upload it again.

The PDF is generated in `SY A`, `SY B`, `TY A`, `TY B`, `LY A`, `LY B` order. Each division page includes its semester/year, a course-to-faculty reference table with full instructor names, and a timetable. Its landscape layout uses pastel subject cells, amber lab blocks, teal period headers, and break columns; unscheduled-session details appear in a footer row only on the affected division's page. The Excel export also includes each session's semester, year, and faculty name.

Lecture sessions are interleaved across divisions and courses and balanced across weekdays. The scheduler prioritizes periods ending by 12:00, using afternoon periods only when morning placements cannot fit the sessions without clashes. It also avoids single-session division-days and prefers compact schedules without internal gaps when those goals can be met together. Each division is limited to one simultaneous four-batch lab block per day. If a lecture cannot be placed without a clash, the conflict identifies the lecture and the faculty member's full name.

## Run

```powershell
cd backend
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
py anti.py
```

The API is available at `http://localhost:8000`. Interactive API documentation is at `http://localhost:8000/docs`.

## Excel format

Use a sheet named `Courses` with the first row containing these required columns. Download a working template from `GET /api/timetable/sample.xlsx`. CSV uploads use the same header row and do not need a sheet name.

| Division | Batch | Course Type | Course Code | Course Name | Faculty ID | Room | Sessions Per Week | Duration |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| SY A | A1 | Lab | L301 | Data Structures Lab | DS-B1 | Lab | 1 | 2 |

Optional columns are `Preferred Day` and `Preferred Period`. `Room` can be `Any`, a named classroom, a comma-separated list of classroom choices, or `Lab`. Classroom choices are allocated from the Computer Engineering inventory above. Lab rows require a `Batch` value; each section must include all four batches. A `Rooms` sheet may list the room inventory; if omitted, the Computer Engineering rooms above are used.

When a workbook has both `Schedule` and `Courses` sheets, consistent faculty changes in `Schedule` (`Faculty Short Code`/`Faculty ID` and `Faculty Name`) are applied to the matching `Courses` row using division, batch, and course code. This lets faculty edits in the schedule sheet take effect without leaving stale faculty assignments in the course sheet.

| Room No | Type |
| --- | --- |
| 6 | Classroom |
| 301 | Lab |

If each lab subject has a row for every batch, the subjects rotate across the batches so every batch completes each lab. `Duration` may be left blank for lab rows because labs default to two consecutive periods. The PDF and Excel outputs show the batch, subject, faculty, and allocated room. Each course row is expanded into the requested number of weekly sessions, repeated sessions of the same subject are separated by at least one teaching period, and faculty and room clashes are checked globally across divisions. An optional `Settings` sheet can contain `Days`, `Periods`, `College`, `Department`, `Academic Year`, and `Semester` rows. The default timetable has five weekdays, a 09:55-10:05 break, a 12:00-12:30 lunch break, and ends at 14:30.

## Endpoints

- `GET /health`
- `GET /api/timetable/sample.xlsx` downloads a complete example workbook.
- `POST /api/timetable/generate` with multipart field `file`; accepts `.xlsx`, `.xlsm`, or `.csv` and returns JSON grouped by division.
- `POST /api/timetable/generate.xlsx` with multipart field `file`; downloads the generated timetable as Excel.
- `POST /api/timetable/generate.pdf` with multipart field `file`; downloads the generated timetable as PDF.

The generator prevents clashes for the same division, faculty member, or named room. Sessions that cannot be placed are returned in `conflicts` instead of being silently dropped.