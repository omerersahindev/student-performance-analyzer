# Student Performance Analyzer – Academic Management Suite

## Modules
- Dashboard: academic KPIs and grade distribution
- Students: add, edit, delete, search, and view student profile
- Courses: create and delete courses with code, instructor and credits
- Attendance: record Present, Absent or Late attendance per student/course/date
- Exam Schedule: schedule Midterm, Final, Quiz and Make-up exams
- Analytics: course average and pass/fail analysis
- Data tools: import student data from Excel/CSV, export student data, and export a full workbook

## Grade calculation
Final Grade = Midterm * 40% + Final * 60%.
Passing mark = 50.
Letter grades: AA (90+), BA (85+), BB (80+), CB (75+), CC (70+), DC (65+), DD (60+), FD (50+), FF (below 50).

## Requirements
Python 3.10+ recommended. Tkinter should be included with Python.
Install packages:
    pip install -r requirements.txt

Run:
    python main.py

## Student import format
The imported Excel/CSV file must contain these columns exactly:
Student ID, Name, Course, Midterm, Final

## Storage
The application stores separate Excel workbooks in data/:
students.xlsx, courses.xlsx, attendance.xlsx, exams.xlsx.
Back up the data folder before replacing project files.


PRELOADED SAMPLE DATA
- Students: 25 records
- Courses: 12 courses
- Attendance: 125 attendance records
- Exam Schedule: 12 scheduled exams
- All sample data is stored in the data folder as Excel workbooks.

ATTENDANCE POLICY
- Semester length: 14 weeks x 3 class hours per week = 42 total hours per course.
- Unexcused absence is counted in class hours. Present and Excused entries do not add to absence hours.
- 30% of 42 hours is 12.6 hours. Therefore, 12 missed hours are within the limit; the 13th missed hour exceeds it and marks the student FAILED - ABSENCE for that course.
- Attendance form allows recording 1, 2 or 3 class hours per entry.
- Enter a Student ID in Attendance to see each enrolled course's absence total and result.

ATTENDANCE SCREEN UPDATE
- Student absence report is at the top. Enter an ID and press Enter or View Student.
- The table lists all courses registered to that student, absence hours, total course hours, percentage and result.
- Attendance entry is a compact single-row form with Student ID, Course, Date, Status and Class hours.
- Sample data contains 1-13 absence hours for most students and 14-18 hours for selected students to demonstrate failure due to absence.

STUDENT COURSE ENROLLMENTS
- Students: 25 unique students.
- Courses in catalog: 12.
- Student-course enrollment rows: 300 (every student is enrolled in every listed course).
- Attendance records: 2641 across all student-course combinations.
- Student-course combinations over the 30% absence threshold: 62.
- Student Profile now shows all 12 course enrollment records for the selected Student ID.
- Attendance lookup by Student ID lists all courses in the catalog for that student.

STUDENT MANAGEMENT UI UPDATE
- The Students page now shows one row per unique student (Student ID, Name, course count, average grade).
- Selecting a student displays all of that student's enrolled courses in a compact detail table below.
- Edit Course Grade edits a selected course from the lower table.
- Delete Student removes the student's complete course enrollment list and attendance history.
