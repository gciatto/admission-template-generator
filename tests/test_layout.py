import re
import subprocess
import tempfile
import unittest
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
import yaml
from test_generate import CONFIG, SOFFICE

from tools.build_layout import OVERALL_GRADE, QUALIFICATIONS, REFERENCE_CELL, wrapped_height
from tools.generate import build, convert_ods


def headers(ws, row=9):
    return {str(c.value).removesuffix(" *"): c.column_letter for c in ws[row] if c.value}


class LayoutTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def recalculate(self, *paths):
        out = self.root / "out"
        subprocess.run(
            [
                str(SOFFICE),
                f"-env:UserInstallation={(self.root / 'profile').as_uri()}",
                "--headless",
                "--convert-to",
                "xlsx",
                "--outdir",
                str(out),
                *(str(path) for path in paths),
            ],
            check=True,
            capture_output=True,
            timeout=300,
        )
        return out

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_long_free_text_survives_xlsx_and_ods(self):
        xlsx = build(CONFIG, self.root / "input")
        workbook = openpyxl.load_workbook(xlsx)
        work = workbook["Work experience"]
        relevance = headers(work)["Role / why relevant"]
        inputs = [
            ("Degrees", "W10", "Published grading guidance. " * 15),
            ("Work experience", f"{relevance}10", "Documented project contribution. " * 15),
            ("Applicant info & summary", "B8", "Synthetic given name " * 15),
        ]
        workbook["Degrees"]["B10"] = "Example degree"
        work["B10"] = "Example role"
        for sheet_name, address, value in inputs:
            sheet = workbook[sheet_name]
            self.assertFalse(any(address in rule for rule in sheet.data_validations.dataValidation))
            sheet[address] = value
        self.assertNotIn("characters", work[f"{relevance}8"].value)
        workbook.save(xlsx)
        workbook.close()
        ods = convert_ods(xlsx, SOFFICE)
        ods = ods.rename(self.root / "from-ods.ods")
        output = self.recalculate(xlsx, ods)
        for filename in (xlsx.name, "from-ods.xlsx"):
            result = openpyxl.load_workbook(output / filename, data_only=True)
            for sheet, address, value in inputs:
                self.assertEqual(result[sheet][address].value, value)
            result.close()

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_optional_exam_date_remains_an_iso_date(self):
        xlsx = build(CONFIG, self.root / "input")
        workbook = openpyxl.load_workbook(xlsx)
        exams = workbook["Exams"]
        cases = (
            None,
            datetime(2026, 2, 12),
            datetime(2026, 2, 28),
            datetime(2026, 6, 30),
            datetime(2026, 8, 31),
            "unknown",
        )
        for row, value in enumerate(cases, 10):
            exams[f"B{row}"] = "Example exam"
            exams[f"D{row}"] = value
            self.assertEqual(exams[f"D{row}"].number_format, "yyyy-mm-dd")
        self.assertIn("academic year", exams["D8"].value)
        self.assertIn("Optional", exams["D8"].value)
        workbook.save(xlsx)
        workbook.close()
        result = openpyxl.load_workbook(self.recalculate(xlsx) / xlsx.name, data_only=True)
        for row, value in enumerate(cases, 10):
            with self.subTest(value=value):
                self.assertEqual(result["Exams"][f"D{row}"].value, value)
                warning = result["Exams"][f"O{row}"].value
                self.assertNotIn("Missing Exam date", warning)
                self.assertEqual("Invalid date: Exam date" in warning, value == "unknown")
        result.close()

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_native_declaration_requires_no_levels_or_evidence(self):
        config = yaml.safe_load(CONFIG.read_text())
        scenarios = []
        for mode, name in (("english", "English proficiency"), ("all", "Language skills")):
            for assessment in (False, True):
                config["programme"].update(
                    language_skills=mode, language_self_assessment=assessment
                )
                source = self.root / "programme.yml"
                source.write_text(yaml.safe_dump(config))
                xlsx = build(source, self.root / f"{mode}-{assessment}")
                xlsx = xlsx.rename(xlsx.with_name(f"{mode}-{assessment}.xlsx"))
                workbook = openpyxl.load_workbook(xlsx)
                sheet = workbook[name]
                fields = headers(sheet)
                for row in range(10, 15):
                    sheet[f"B{row}"] = "English"
                    sheet[f"C{row}"] = "No" if row == 14 else "Yes"
                route = fields["Evidence route"]
                sheet[f"{route}11"] = "Native declaration"
                sheet[f"{route}12"] = sheet[f"{route}13"] = "Language certificate"
                sheet[f"{fields['Certificate type']}13"] = "Cambridge"
                sheet[f"{fields['Issuer']}13"] = "Example institution"
                sheet[f"{fields['Certificate date']}13"] = datetime(2026, 1, 1)
                sheet[f"{fields['Certified CEFR']}13"] = "B2"
                workbook.save(xlsx)
                workbook.close()
                scenarios.append((xlsx, name, fields["Check"]))
        output = self.recalculate(*(path for path, _, _ in scenarios))
        for path, name, check in scenarios:
            with self.subTest(path=path.name):
                result = openpyxl.load_workbook(output / path.name, data_only=True)
                sheet = result[name]
                for row in (10, 11, 13):
                    self.assertFalse(sheet[f"{check}{row}"].value)
                self.assertIn("Add certificate type, issuer and date", sheet[f"{check}12"].value)
                self.assertIn("Missing Certified CEFR", sheet[f"{check}14"].value)
                self.assertIn("Missing Evidence route", sheet[f"{check}14"].value)
                result.close()

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_summary_displays_status_actions_and_warning_actions_together(self):
        config = yaml.safe_load(CONFIG.read_text(encoding="utf-8"))
        config["programme"]["language_skills"] = "english"
        source = self.root / "programme.yml"
        source.write_text(yaml.safe_dump(config), encoding="utf-8")
        xlsx = build(source, self.root / "input")
        workbook = openpyxl.load_workbook(xlsx)
        workbook["Degrees"]["B10"] = "Degree missing details"
        workbook["Exams"]["B5"] = "Completed"
        workbook["Exams"]["B10"] = "Exam missing details"
        workbook["Work experience"]["B5"] = "Completed"
        workbook["Training"]["B5"] = "Deliberately empty"
        workbook["Training"]["B10"] = "Course missing details"
        workbook["Other activities"]["B5"] = "Deliberately empty"
        workbook["English proficiency"]["B5"] = "Completed"
        workbook["English proficiency"]["B10"] = "English"
        workbook["English proficiency"]["C10"] = "Yes"
        workbook.save(xlsx)
        workbook.close()
        result = openpyxl.load_workbook(self.recalculate(xlsx) / xlsx.name, data_only=True)
        summary = result["Applicant info & summary"]
        rows = {cell.value: cell.row for cell in summary["A"] if cell.value}
        cases = {
            "Degrees": ("Mark the section", "Review red Check cells"),
            "Exams": ("Review red Check cells",),
            "Work experience": ("Add rows",),
            "Training": ("conflicts", "Review red Check cells"),
            "Other activities": ("Review evidence before submission",),
            "English proficiency": ("Review evidence before submission",),
        }
        for sheet, actions in cases.items():
            with self.subTest(sheet=sheet):
                message = summary[f"E{rows[sheet]}"].value
                self.assertEqual(len(message.splitlines()), len(actions))
                for action in actions:
                    self.assertIn(action, message)
        result.close()

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_summary_surfaces_formula_errors_even_without_row_warnings(self):
        xlsx = build(CONFIG, self.root / "input")
        workbook = openpyxl.load_workbook(xlsx)
        exams = workbook["Exams"]
        exams["B5"] = "Completed"
        exams["B10"] = "Exam with broken formulas"
        exams["O10"] = "=1/0"
        exams["F10"] = "=1/0"
        workbook.save(xlsx)
        workbook.close()
        ods_dir = self.root / "ods"
        ods_dir.mkdir()
        subprocess.run(
            [
                str(SOFFICE),
                f"-env:UserInstallation={(self.root / 'ods-profile').as_uri()}",
                "--headless",
                "--convert-to",
                "ods:calc8",
                "--outdir",
                ods_dir,
                xlsx,
            ],
            check=True,
            capture_output=True,
            timeout=180,
        )
        ods = ods_dir / xlsx.with_suffix(".ods").name
        ods = ods.rename(self.root / "broken.xlsx.ods")
        output = self.recalculate(xlsx, ods)
        for filename in (xlsx.name, "broken.xlsx.xlsx"):
            result = openpyxl.load_workbook(output / filename, data_only=True)
            self.assertEqual(result["Applicant info & summary"]["D22"].value, 0)
            self.assertIn("Formula error", result["Applicant info & summary"]["E22"].value)
            result.close()

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_partial_rows_have_ids_checks_and_summary_counts(self):
        xlsx = build(CONFIG, self.root / "input")
        workbook = openpyxl.load_workbook(xlsx)
        workbook["Degrees"]["W10"] = "Degree notes only"
        exams = workbook["Exams"]
        exams["N10"] = "Exam notes only"
        exams["C11"] = "D001"
        exams["E12"] = 0
        exams["I13"] = 0
        exams["B15"] = "Ordinary exam"
        exams["B16"] = "Then cleared"
        exams["B16"] = None
        workbook.save(xlsx)
        workbook.close()
        result = openpyxl.load_workbook(self.recalculate(xlsx) / xlsx.name, data_only=True)
        self.assertEqual(result["Degrees"]["A10"].value, "D001")
        self.assertIn("Missing Degree title", result["Degrees"]["X10"].value)
        exams = result["Exams"]
        for row in (10, 11, 12, 13):
            self.assertEqual(exams[f"A{row}"].value, f"EX{row - 9:03}")
            self.assertIn("Missing Exam title", exams[f"O{row}"].value)
        self.assertIn("linked degree", exams["O11"].value)
        for row in (14, 16):
            self.assertFalse(exams[f"A{row}"].value)
            self.assertFalse(exams[f"O{row}"].value)
        self.assertEqual(exams["A15"].value, "EX006")
        self.assertEqual(result["Applicant info & summary"]["C22"].value, 5)
        self.assertEqual(result["Applicant info & summary"]["D22"].value, 5)
        result.close()

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_degree_grades_are_required_but_accept_explicit_none(self):
        path = build(CONFIG, self.root / "input")
        wb = openpyxl.load_workbook(path)
        degrees, exams = wb["Degrees"], wb["Exams"]
        d, e = headers(degrees), headers(exams)
        degrees[f"{d['Degree title']}10"] = "Title only"
        complete = {
            "Degree title": "Doctorate without grades",
            "Qualification level": "Other",
            "Institution": "Example University",
            "Enrolment date": datetime(2017, 11, 1),
            "Status": "Graduated",
            "Graduation date": datetime(2021, 11, 1),
            "Formal duration (months)": 48,
            "Degree type": "Other",
            "Hours per credit": 10,
            "Total credits in the programme": 40,
            "Total credits acquired by the candidate": 40,
            "Weighted average (GPA) or final grade": "None",
            "Overall grade scale minimum": "N/A",
            "Overall grade pass threshold": "None",
            "Overall grade scale maximum": "None",
            "Exam grading system": "None",
            "Exam scale minimum": "None",
            "Exam pass threshold": "N/A",
            "Exam scale maximum": "None",
        }
        for field, value in complete.items():
            degrees[f"{d[field]}11"] = value
        degrees[f"{d['Weighted average (GPA) or final grade']}12"] = "Unknown"
        exams[f"{e['Exam title']}10"] = "Exam of a degree without exam defaults"
        exams[f"{e['Degree ID']}10"] = "D002"
        wb.save(path)
        wb.close()
        result = openpyxl.load_workbook(self.recalculate(path) / path.name, data_only=True)
        degrees, exams = result["Degrees"], result["Exams"]
        missing = degrees[f"{d['Check']}10"].value
        for field in (
            "Qualification level",
            "Weighted average (GPA) or final grade",
            "Overall grade scale maximum",
            "Exam grading system",
            "Exam scale minimum",
        ):
            self.assertIn(f"Missing {field};", missing)
        # Explicit None answers satisfy the requirement; Other still needs Other details.
        self.assertEqual(degrees[f"{d['Check']}11"].value, "Specify Other; ")
        self.assertIn("Invalid number: Weighted average", degrees[f"{d['Check']}12"].value)
        # Exams never inherit an explicit None, and Honours defaults to No.
        for field in ("Grading system", "Scale minimum", "Pass threshold", "Scale maximum"):
            self.assertFalse(exams[f"{e[field]}10"].value, field)
        self.assertEqual(exams[f"{e['Honours']}10"].value, "No")
        self.assertFalse(exams[f"{e['Honours']}11"].value)
        result.close()

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_creditless_programmes_and_awards_do_not_require_inapplicable_periods(self):
        path = build(CONFIG, self.root / "input")
        wb = openpyxl.load_workbook(path)
        wb["Applicant info & summary"][REFERENCE_CELL] = datetime(2025, 7, 13)
        degrees, others = wb["Degrees"], wb["Other activities"]
        d, o = headers(degrees), headers(others)
        cases = [
            (QUALIFICATIONS[3], None, None, "Programme without a credit system", False),
            (QUALIFICATIONS[3], None, None, None, True),
            (QUALIFICATIONS[0], None, None, "Programme without credits", False),
            (QUALIFICATIONS[0], None, None, None, True),
            (QUALIFICATIONS[3], None, 40, "Required total unknown", True),
            (QUALIFICATIONS[0], 120, 132, None, False),
            (QUALIFICATIONS[0], 120, 0, None, False),
        ]
        for row, (qualification, total, acquired, details, _) in enumerate(cases, 10):
            values = {
                "Degree title": "Test qualification",
                "Qualification level": qualification,
                "Total credits in the programme": total,
                "Total credits acquired by the candidate": acquired,
                "Other details": details,
            }
            for field, value in values.items():
                degrees[f"{d[field]}{row}"] = value
        exams = wb["Exams"]
        exams["B10"], exams["C10"], exams["E10"] = "One listed exam", "D006", 6
        activities = [
            ("Competition / award", None, "Award year 2025", "No"),
            ("Competition / award", datetime(2025, 6, 4), "Award dated June 2025", "No"),
            ("Other", None, "Activity year 2025", "No"),
            ("Competition / award", None, None, "No"),
            ("Open-source contribution", datetime(2020, 1, 1), "Ongoing project", "Yes"),
        ]
        for row, (kind, start, details, ongoing) in enumerate(activities, 10):
            values = {
                "Activity title": "Test activity",
                "Activity type": kind,
                "Start date": start,
                "End date": None,
                "Ongoing?": ongoing,
                "Other details": details,
            }
            for field, value in values.items():
                others[f"{o[field]}{row}"] = value
        wb.save(path)
        output = self.recalculate(path)
        result = openpyxl.load_workbook(output / path.name, data_only=True)
        for row, case in enumerate(cases, 10):
            check = result["Degrees"][f"{d['Check']}{row}"].value or ""
            self.assertEqual("Missing Total credits" in check, case[-1])
            self.assertNotIn("Acquired credits exceed total", check)
            for field, expected in zip(
                ("Total credits in the programme", "Total credits acquired by the candidate"),
                case[1:3],
            ):
                self.assertEqual(result["Degrees"][f"{d[field]}{row}"].value, expected)
        self.assertEqual(result["Exams"]["E10"].value, 6)
        for row in (10, 11):
            check = result["Other activities"][f"{o['Check']}{row}"].value or ""
            self.assertNotIn("Start date", check)
            self.assertNotIn("end date", check)
            self.assertIn(
                result["Other activities"][f"{o['Duration (months)']}{row}"].value, (None, "")
            )
        for row in (12, 13):
            check = result["Other activities"][f"{o['Check']}{row}"].value or ""
            self.assertIn("Missing Start date", check)

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_grading_systems_and_score_scale_recalculate(self):
        config = CONFIG.with_name("computer-science-engineering-ies.yml")
        path = build(config, self.root / "input")
        wb = openpyxl.load_workbook(path)
        exams, languages, degrees = (wb[n] for n in ("Exams", "Language skills", "Degrees"))
        e, l, d = headers(exams), headers(languages), headers(degrees)
        degrees["B10"], degrees["B11"], degrees["B12"] = "Test degree", "Zero hours", "No hours"
        degrees[d["Hours per credit"] + "10"] = 25
        degrees[d["Hours per credit"] + "11"] = 0
        degrees[d["Hours per credit"] + "12"] = None
        degrees["B13"], degrees[d["Other details"] + "13"] = "Grade only", "Institutional GPA"
        degrees["L13"] = None
        degrees["B14"], degrees["L14"], degrees["W14"] = "Unavailable", "Unavailable", "No source"
        degrees["B15"], degrees["L15"], degrees["W15"] = (
            "Creditless",
            "No credit system",
            "No credits",
        )
        degrees["B16"], degrees["L16"] = "Unrecognised answer", "Not given"
        cases = [
            ("Numeric (higher is better)", 28, 0, 18, 30, ""),
            ("Numeric (lower is better)", 2, 1, 4, 5, ""),
            ("Numeric (higher is better)", 31, 0, 18, 30, "Grade outside range"),
            ("Numeric (higher is better)", "A", 0, 18, 30, "Grade must be numeric"),
            ("Numeric (higher is better)", 28, 30, 18, 0, "Invalid numeric scale"),
            ("Numeric (higher is better)", 28, 0, 31, 30, "Invalid numeric scale"),
            ("Numeric (higher is better)", 28, None, 18, 30, "Complete numeric scale"),
            ("Numeric (higher is better)", 17, 0, 18, 30, ""),
            ("Numeric (lower is better)", 5, 1, 4, 5, ""),
            ("Pass/fail", "Pass", "N/A", "None", "N/A", ""),
            ("Pass/fail", "Pass", None, "N/A", "N/A", "Enter N/A or None as scale"),
            ("Pass/fail", 1, "N/A", "N/A", "N/A", "Grade must be Pass or Fail"),
            ("Pass/fail", "Pass", 0, 1, 1, "Enter N/A or None as scale"),
            ("Pass/fail", "Fail", "N/A", "N/A", "N/A", ""),
            ("Letter grade", "A+", "E", None, "A+", "maximum as text"),
            ("Letter grade", "A+", 0, 2, 4, "maximum as text"),
            ("Letter grade", "A+", "E", "C", "A+", ""),
            ("Letter grade", "W", "F", "D", "A", ""),
            ("Letter grade", "F", "F", "D", "A", ""),
            ("Letter grade", "28", "F", "D", "A", "Grade must be a letter grade"),
            ("Attendance only", "Attended", "N/A", "N/A", "N/A", ""),
            ("Attendance only", "Attended", None, None, None, "Enter N/A or None as scale"),
            ("Attendance only", "A", "N/A", "N/A", "N/A", "Grade must be Attended"),
            ("Other", "Distinction", "Poor", "Fair", "Distinction", ""),
            ("Other", "Distinction", 1, 2, 3, ""),
            ("Other", "Distinction", 1, "Fair", "N/A", ""),
            ("Other", "Distinction", 1, None, 3, "Enter scale minimum, threshold and maximum;"),
            ("Numeric (higher is better)", 0, -10, 0, 10, ""),
            ("Numeric (higher is better)", 30, 0, 18, 30, ""),
            ("Numeric (lower is better)", 4, 1, 4, 5, ""),
            ("Numeric (lower is better)", 1, 7, 4, 1, ""),
            ("Numeric (lower is better)", 8, 7, 4, 1, "Grade outside range"),
            ("Numeric (lower is better)", 1, 7, 8, 1, "Invalid numeric scale"),
            ("Numeric (lower is better)", 1, 1, 1, 1, "Invalid numeric scale"),
            ("Numeric (higher is better)", 28, "zero", 18, 30, "Complete numeric scale"),
        ]
        for r, (system, grade, low, threshold, high, _expected) in enumerate(cases, 10):
            values = {
                "Exam title": "Test exam",
                "Degree ID": "D001",
                "Exam date": datetime(2026, 1, 1),
                "Credits": 6,
                "Grading system": system,
                "Grade": grade,
                "Scale minimum": low,
                "Pass threshold": threshold,
                "Scale maximum": high,
                "Exam type": "Computer Science or Engineering",
                "Other details": "Test classification",
            }
            for h, value in values.items():
                exams[f"{e[h]}{r}"] = value
        scale_cases = [
            ("0-9", 0, False),
            ("80-230", 175, False),
            ("0 - 4.5", 3, False),
            ("0-4,5", 3, False),
            ("80;230", 175, True),
            ("0–9", 5, True),
            ("a-b", 5, True),
            ("9-0", 5, True),
            ("0-9-10", 5, True),
            ("-9", 5, True),
            ("", 5, True),
            ("", None, False),
            ("0-0", 0, True),
        ]
        for r, (scale, score, _) in enumerate(scale_cases, 10):
            for h, value in {
                "Language": "English",
                "Native?": "No",
                "Certified CEFR": "B2",
                "Speaking self-assessment": "B2",
                "Reading self-assessment": "B2",
                "Writing self-assessment": "B2",
                "Listening self-assessment": "B2",
                "Evidence route": "Self-assessment only",
                "Score": score,
                "Score scale": scale,
            }.items():
                languages[f"{l[h]}{r}"] = value
        exams["B40"], exams["C40"] = "Zero lookup", "D002"
        exams["B41"], exams["C41"] = "Blank lookup", "D003"
        exams["B42"], exams["C42"] = "Unknown lookup", "D999"
        exams["B43"], exams["C43"] = "Declared unavailable", "D005"
        exams["B44"], exams["C44"] = "No credit system", "D006"
        wb.save(path)
        result = openpyxl.load_workbook(self.recalculate(path) / path.name, data_only=True)
        for r, case in enumerate(cases, 10):
            with self.subTest(case=case):
                actual = result["Exams"][f"{e['Check']}{r}"].value or ""
                if case[-1]:
                    self.assertIn(case[-1], actual)
                else:
                    self.assertEqual(actual, "")
        for r, (scale, _, invalid) in enumerate(scale_cases, 10):
            with self.subTest(scale=scale):
                actual = result["Language skills"][f"{l['Check']}{r}"].value or ""
                self.assertEqual("Score scale:" in actual, invalid)
        self.assertEqual(result["Exams"][f"{e['Hours per credit']}40"].value, 0)
        self.assertIn(result["Exams"][f"{e['Hours per credit']}41"].value, (None, ""))
        self.assertIn("Unknown degree ID", result["Exams"][f"{e['Check']}42"].value)
        self.assertEqual(result["Exams"]["F43"].value, "Unavailable")
        self.assertEqual(result["Exams"]["F44"].value, "No credit system")
        checks = [result["Degrees"][f"{d['Check']}{r}"].value or "" for r in (12, 13)]
        self.assertIn("hours per credit", checks[0].lower())
        self.assertIn("hours per credit", checks[1].lower())
        self.assertNotIn("hours per credit", result["Degrees"]["X14"].value)
        self.assertNotIn("hours per credit", result["Degrees"]["X15"].value)
        self.assertIn("hours per credit", result["Degrees"]["X16"].value)
        for ws in result:
            for row in ws:
                for cell in row:
                    self.assertNotEqual(
                        cell.data_type, "e", (ws.title, cell.coordinate, cell.value)
                    )

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_overall_grade_scale_is_checked_and_never_used_for_exam_defaults(self):
        path = build(CONFIG, self.root / "input")
        wb = openpyxl.load_workbook(path)
        degree, exam = wb["Degrees"], wb["Exams"]
        d, e = headers(degree), headers(exam)
        cases = [
            (3.6, 0, 2, 4, "Institutional GPA, official transcript; higher is better", ""),
            (5, 0, 2, 4, "Institutional GPA", "Overall grade outside range"),
            (3, 4, 2, 0, "Institutional GPA", "Invalid overall grade scale"),
            (3, None, 2, 4, "Institutional GPA", "Complete overall grade scale"),
            (3, 0, 5, 4, "Institutional GPA", "Invalid overall grade pass threshold"),
            (3, 0, 2, 4, "", "Identify overall grade measure"),
            (0, -1, 0, 1, "Weighted average", ""),
            (1.3, 5, 4, 1, "Lower is better", ""),
            (2, 1, None, 5, "Lower is better; passing threshold not documented", ""),
        ]
        for r, (grade, low, threshold, high, details, _) in enumerate(cases, 10):
            values = {
                "Degree title": "Test degree",
                "Qualification level": QUALIFICATIONS[(r - 10) % len(QUALIFICATIONS)],
                "Institution": "Example University",
                "Enrolment date": datetime(2020, 9, 1),
                "Status": "Graduated",
                "Graduation date": datetime(2023, 9, 1),
                "Formal duration (months)": 36,
                "Degree type": "Computer Science or Engineering",
                "Hours per credit": 25,
                "Total credits in the programme": 180,
                "Total credits acquired by the candidate": 180,
                OVERALL_GRADE: grade,
                "Overall grade scale minimum": low,
                "Overall grade pass threshold": threshold,
                "Overall grade scale maximum": high,
                "Exam scale minimum": 0,
                "Exam pass threshold": 18,
                "Exam scale maximum": 30,
                "Exam grading system": "Numeric (lower is better)"
                if details == "Lower is better"
                else "Numeric (higher is better)",
                "Other details": details,
            }
            for field, value in values.items():
                degree[f"{d[field]}{r}"] = value
        exam["B10"], exam["C10"] = "Test exam", "D001"
        exam["B11"], exam["C11"] = "Exam of the last degree", "D009"
        degree["C18"] = "Not a qualification"
        wb.save(path)
        result = openpyxl.load_workbook(self.recalculate(path) / path.name, data_only=True)
        for r, case in enumerate(cases, 10):
            actual = result["Degrees"][f"{d['Check']}{r}"].value or ""
            if r == 18:
                self.assertIn("Invalid choice: Qualification level", actual)
                continue
            self.assertNotIn("Invalid choice: Qualification level", actual)
            if case[-1]:
                self.assertIn(case[-1], actual)
            else:
                self.assertEqual(actual, "")
        self.assertEqual(result["Exams"][f"{e['Scale maximum']}10"].value, 30)
        self.assertEqual(result["Exams"][f"{e['Pass threshold']}10"].value, 18)
        self.assertEqual(result["Exams"][f"{e['Hours per credit']}11"].value, 25)
        self.assertNotIn("degree", result["Exams"][f"{e['Check']}11"].value)

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_formulas_recalculate_as_designed(self):
        # Port of the original builder's self-checks, evaluated by LibreOffice.
        layout = build(CONFIG, self.root / "layout")

        def scenario(name, override):
            wb = openpyxl.load_workbook(layout)
            deg, ex, work = wb["Degrees"], wb["Exams"], wb["Work experience"]
            d, e = headers(deg), headers(ex)
            deg["B10"], deg[d["Status"] + "10"] = "Test degree", "Graduated"
            deg[d["Enrolment date"] + "10"], deg[d["Graduation date"] + "10"] = (
                datetime(2021, 9, 1),
                datetime(2024, 9, 1),
            )
            deg[d["Degree type"] + "10"] = "Computer Science or Engineering"
            deg[d["Hours per credit"] + "10"] = 25
            deg[d["Exam scale minimum"] + "10"], deg[d["Exam scale maximum"] + "10"] = 0, 110
            deg[d["Exam grading system"] + "10"] = "Numeric (higher is better)"
            deg["B11"], deg["B12"] = "Second degree", "Third degree"
            ex["B10"], ex["C10"] = "Test exam", "D001"
            ex[e["Exam type"] + "10"] = "Computer Science or Engineering"
            ex[e["Scale minimum"] + "10"], ex[e["Scale maximum"] + "10"] = 0, 30
            ex["B11"] = "Second exam"
            ex["B12"], ex["G12"] = "One pass/fail exam", "Pass/fail"
            ex["B13"], ex["G13"] = "Back to numeric", "Numeric (higher is better)"
            for row in range(16, 20):
                ex[f"B{row}"] = "Scale override and restore"
            ex["C16"], ex["K16"], ex["K18"] = "D001", 50, 110
            self.assertFalse(ex["K19"].protection.locked)
            wb["Applicant info & summary"][REFERENCE_CELL] = datetime(2026, 11, 20)
            work["B10"], work["F10"] = "Test role", datetime(2026, 1, 1)
            work["G10"], work["H10"] = datetime(2026, 3, 31), "No"
            if override:
                deg[d["Exam scale maximum"] + "11"] = 100
                ex["C11"] = "D002"
                work["G10"], work["H10"] = None, "Yes"
            path = self.root / f"{name}.xlsx"
            wb.save(path)
            return path, d, e

        base, d, e = scenario("base", override=False)
        changed, _, _ = scenario("changed", override=True)
        out = self.recalculate(base, changed)
        wb = openpyxl.load_workbook(out / "base.xlsx", data_only=True)
        deg, ex, work = wb["Degrees"], wb["Exams"], wb["Work experience"]
        self.assertEqual(deg["A10"].value, "D001")
        self.assertEqual(ex["A10"].value, "EX001")
        self.assertAlmostEqual(deg[d["Actual duration (months)"] + "10"].value, 36, delta=0.2)
        self.assertEqual(ex[e["Hours per credit"] + "10"].value, 25)
        self.assertNotIn("Unknown degree", str(ex[e["Check"] + "10"].value))
        self.assertNotIn("Invalid choice: Degree type", str(deg[d["Check"] + "10"].value))
        # Defaults stay blank in unused rows, preserve zero and propagate.
        self.assertIn(deg[d["Exam scale maximum"] + "13"].value, (None, ""))
        self.assertEqual(deg[d["Exam scale minimum"] + "11"].value, 0)
        self.assertEqual(deg[d["Exam scale maximum"] + "12"].value, 110)
        self.assertEqual(ex["C11"].value, "D001")
        self.assertEqual(ex[e["Scale maximum"] + "11"].value, 30)
        self.assertEqual(ex[e["Grading system"] + "10"].value, "Numeric (higher is better)")
        for field in ("Scale minimum", "Pass threshold", "Scale maximum"):
            self.assertEqual(ex[e[field] + "12"].value, "N/A")
        self.assertEqual(ex[e["Scale minimum"] + "13"].value, 0)
        self.assertEqual(ex[e["Scale maximum"] + "13"].value, 110)
        self.assertEqual(ex["K17"].value, 50)
        self.assertEqual(ex["K19"].value, 110)
        self.assertAlmostEqual(work["I10"].value, 3, delta=0.1)

        wb = openpyxl.load_workbook(out / "changed.xlsx", data_only=True)
        deg, ex, work = wb["Degrees"], wb["Exams"], wb["Work experience"]
        self.assertEqual(deg[d["Exam scale maximum"] + "12"].value, 100)  # override propagates
        # Degree change: grading defaults come from the new degree, zero included.
        self.assertEqual(ex[e["Scale maximum"] + "11"].value, 100)
        self.assertEqual(ex[e["Scale minimum"] + "11"].value, 0)
        self.assertEqual(ex[e["Grading system"] + "11"].value, "Numeric (higher is better)")
        self.assertGreater(work["I10"].value, 10)  # ongoing: runs to reference date

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_cut_rows_report_broken_formulas_at_both_ends(self):
        # Rewrite references as Excel does when B10:E10 is cut and pasted onto B12:E12.
        path = build(CONFIG, self.root / "input")
        wb = openpyxl.load_workbook(path)
        exams = wb["Exams"]
        exams["B12"], exams["C12"], exams["B14"] = "Moved exam", "D001", "Untouched exam"

        def moved(match):
            if match[2] == "12":
                return "#REF!"
            return f"{match[1]}12" if match[2] == "10" else match[0]

        for row in exams.iter_rows(min_row=10, max_row=209):
            for cell in row:
                if cell.data_type == "f":
                    # Text literals, such as the names the Check looks for, stay as they are.
                    parts = cell.value.split('"')
                    parts[::2] = [
                        re.sub(r"(?<![A-Z!$])(\$?[B-E])(\d+)\b", moved, x) for x in parts[::2]
                    ]
                    cell.value = '"'.join(parts)
        wb.save(path)
        result = openpyxl.load_workbook(self.recalculate(path) / path.name, data_only=True)
        for row in (10, 12):
            self.assertIn("Broken formulas in this row", result["Exams"][f"O{row}"].value)
        self.assertNotIn("Broken", result["Exams"]["O14"].value)
        self.assertFalse(result["Exams"]["O11"].value)
        self.assertIn("Formula error", result["Applicant info & summary"]["E22"].value)

    def test_conditional_formats_flag_missing_inputs_and_broken_formulas(self):
        wb = openpyxl.load_workbook(build(CONFIG, self.root))
        for name, required, optional in (
            ("Degrees", ("Institution", "Graduation date", "Expected graduation"), ()),
            ("Exams", ("Degree ID", "Honours"), ("Exam date",)),
            ("Work experience", ("City", "End date"), ()),
        ):
            sheet = wb[name]
            h = headers(sheet)
            rules = {
                str(area.sqref).split(":")[0]: [r.formula[0] for r in found]
                for area, found in sheet.conditional_formatting._cf_rules.items()
            }
            for field in required:
                self.assertTrue(any(f'{h[field]}10=""' in f for f in rules[f"{h[field]}10"]), field)
            for field in optional:
                self.assertFalse(any('=""' in f for f in rules[f"{h[field]}10"]), field)
            for field in ("ID", "Check"):
                self.assertIn("ISFORMULA", rules[f"{h[field]}10"][0])

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_grading_systems_decide_what_the_scale_and_honours_require(self):
        path = build(CONFIG, self.root / "input")
        wb = openpyxl.load_workbook(path)
        degrees, exams = wb["Degrees"], wb["Exams"]
        d, e = headers(degrees), headers(exams)
        for r, system in ((10, "Other"), (11, "Numeric (higher is better)")):
            degrees[f"B{r}"], degrees[f"{d['Exam grading system']}{r}"] = "Degree", system
        scale = ("Exam scale minimum", "Exam pass threshold", "Exam scale maximum")
        for field in scale:
            degrees[f"{d[field]}11"] = None
        systems = ("Pass/fail", "Letter grade", "Letter grade", "Attendance only")
        for r, system in enumerate(systems, 12):
            degrees[f"B{r}"], degrees[f"{d['Exam grading system']}{r}"] = "Degree", system
        for field, value in zip(scale, ("F", "D", "A")):
            degrees[f"{d[field]}14"] = value
            degrees[f"{d[field]}15"] = 1
            degrees[f"{d[field]}16"] = 7
        for r in (16, 17):
            degrees[f"B{r}"], degrees[f"{d['Exam grading system']}{r}"] = "Degree", "Other"
        # An Other exam ignores a numeric degree's scale, then carries its own numbers forward.
        exam_scale = [e[k] for k in ("Scale minimum", "Pass threshold", "Scale maximum")]
        for r, degree in ((15, "D002"), (16, "D002"), (17, "D002"), (18, "D007")):
            exams[f"B{r}"], exams[f"C{r}"] = "Exam", degree
            exams[f"{e['Grading system']}{r}"] = "Other"
        degrees[f"{d['Exam scale maximum']}11"] = 30
        for c in exam_scale:
            exams[f"{c}16"] = 5
        exams["B19"], exams[f"{e['Grading system']}19"] = "Exam", "Attendance only"
        honours = e["Honours"]
        for r, system in ((10, "Pass/fail"), (11, "Pass/fail"), (12, "Pass/fail")):
            exams[f"B{r}"], exams[f"{e['Grading system']}{r}"] = "Exam", system
        exams["B13"], exams[f"{e['Grading system']}13"] = "Exam", "Numeric (higher is better)"
        exams[f"{honours}11"], exams[f"{honours}12"] = None, "Yes"
        exams[f"{honours}13"] = None
        exams["B14"] = "Exam"
        wb.save(path)
        result = openpyxl.load_workbook(self.recalculate(path) / path.name, data_only=True)
        degrees, exams = result["Degrees"], result["Exams"]
        self.assertIn("Missing Exam scale minimum", degrees[f"{d['Check']}10"].value)
        # No scale: N/A by default. It is not carried forward to a system that has a scale.
        self.assertEqual([degrees[f"{d[f]}12"].value for f in scale], ["N/A"] * 3)
        self.assertFalse(any(degrees[f"{d[f]}13"].value for f in scale))
        checks = {r: degrees[f"{d['Check']}{r}"].value for r in range(12, 16)}
        self.assertNotIn("Exam scale", checks[12])
        self.assertIn("Missing Exam scale minimum", checks[13])
        for r in (12, 14):
            self.assertNotIn("scale minimum, threshold", checks[r])
        self.assertIn("Enter N/A or None as scale", checks[15])
        self.assertEqual([degrees[f"{d[f]}17"].value for f in scale], [7] * 3)
        self.assertNotIn(
            "scale minimum",
            degrees[f"{d['Check']}16"].value.lower().replace("overall grade scale minimum", ""),
        )
        self.assertFalse(any(exams[f"{c}15"].value for c in exam_scale))
        self.assertIn("Enter scale minimum", exams[f"{e['Check']}15"].value)
        self.assertEqual([exams[f"{c}17"].value for c in exam_scale], [5] * 3)
        self.assertEqual([exams[f"{c}18"].value for c in exam_scale], [7] * 3)
        self.assertFalse(exams["C10"].value)  # N/A needs no degree
        for r in (10, 19):
            self.assertEqual([exams[f"{c}{r}"].value for c in exam_scale], ["N/A"] * 3)
        self.assertNotIn("Enter scale", exams[f"{e['Check']}17"].value)
        self.assertIn("Missing Exam scale minimum", degrees[f"{d['Check']}11"].value)
        self.assertEqual(exams[f"{honours}10"].value, "N/A")
        self.assertEqual(exams[f"{honours}14"].value, "No")
        for r in (10, 11, 12):
            self.assertNotIn("Honours", exams[f"{e['Check']}{r}"].value)
        self.assertIn("Missing Honours", exams[f"{e['Check']}13"].value)

    def test_incomplete_status_is_highlighted_as_an_error(self):
        wb = openpyxl.load_workbook(build(CONFIG, self.root))
        for sheet in wb:
            if sheet.tables:
                rules = sheet.conditional_formatting["B5"]
                self.assertIn('B5="Incomplete"', rules[0].formula[0])
                self.assertEqual(rules[0].dxf.fill.bgColor.rgb, "FFFCE3E3")

    def test_frozen_headers_leave_room_for_input_rows(self):
        for config in (CONFIG, CONFIG.with_name("computer-science-engineering-ies.yml")):
            for sheet in openpyxl.load_workbook(build(config, self.root)):
                if sheet.tables:
                    frozen = sum(sheet.row_dimensions[r].height or 15 for r in range(1, 10))
                    # At 85% zoom, about 310 px of the 450 px a small laptop shows.
                    self.assertLess(frozen, 275, sheet.title)
                    # Excel fits a little less text per line than estimated.
                    for cell in sheet[8]:
                        width = sheet.column_dimensions[cell.column_letter].width * 0.95
                        needed = wrapped_height(str(cell.value or ""), width, 10)
                        self.assertLessEqual(needed, sheet.row_dimensions[8].height, cell)

    def test_example_dates_follow_the_academic_year(self):
        wb = openpyxl.load_workbook(build(CONFIG, self.root))
        degrees = wb["Degrees"]
        example = {k: degrees[f"{c}7"].value for k, c in headers(degrees).items()}
        self.assertEqual(example["Status"], "Graduated")
        self.assertEqual(example["Enrolment date"], "2023-09-15")
        self.assertEqual(example["Graduation date"], "2026-07-15")
        self.assertIsNone(example["Expected graduation"])
        for sheet in wb:
            for row in sheet:
                for cell in row:
                    self.assertNotIn("{year", str(cell.value))
            for rule in sheet.data_validations.dataValidation:
                self.assertNotIn("{year", str(rule.prompt))

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_sheets_link_to_their_instruction_steps(self):
        path = build(CONFIG.with_name("computer-science-engineering-ies.yml"), self.root / "input")
        converted = self.recalculate(convert_ods(path, SOFFICE)) / path.name
        for book in (path, converted):
            wb = openpyxl.load_workbook(book)
            for sheet in wb:
                if sheet.title in ("Instructions", "Lists"):
                    continue
                row = 5 if sheet.title.startswith("Legend") else 6
                links = [c for c in sheet[row] if c.hyperlink and re.match(r"B\d", c.value)]
                self.assertTrue(links, sheet.title)
                for cell in links:
                    target = cell.hyperlink.location.replace("'", "")
                    self.assertEqual(target, f"Instructions!{cell.value}")
                    self.assertTrue(wb["Instructions"][cell.value].value)
            grading = [c.value for c in wb["Degrees"][6] if c.hyperlink]
            titles = [wb["Instructions"][f"A{v[1:]}"].value for v in grading]
            self.assertTrue(any("grading system" in t for t in titles))

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_sheet_names_in_texts_are_links(self):
        path = build(CONFIG.with_name("computer-science-engineering-ies.yml"), self.root / "input")
        converted = self.recalculate(convert_ods(path, SOFFICE)) / path.name
        for book in (path, converted):
            wb = openpyxl.load_workbook(book)
            for sheet in wb:
                for row in sheet:
                    for cell in row:
                        if cell.hyperlink:
                            target = cell.hyperlink.location.replace("'", "").split("!")[0]
                            self.assertIn(target, wb.sheetnames)

            def targets(sheet, *refs, wb=wb):
                links = [wb[sheet][ref].hyperlink for ref in refs]
                return [x and x.location.replace("'", "") for x in links]

            self.assertEqual(targets("Instructions", "A3"), ["Applicant info & summary!A1"])
            self.assertEqual(
                targets("Instructions", "F15", "G15", "H15", "I15"),
                ["Degrees!A1", "Exams!A1", "Legend - Exam types!A1", "Legend - Degree types!A1"],
            )
            self.assertIn("Language skills!A1", targets("Instructions", "F21", "G21", "H21", "I21"))
            self.assertEqual(targets("Degrees", "A3", "K8"), ["Legend - Degree types!A1"] * 2)
            self.assertEqual(targets("Degrees", "L8"), ["Instructions!B16"])
            self.assertEqual(targets("Exams", "C8", "F8"), ["Degrees!A1"] * 2)
            self.assertRegex(
                wb["Applicant info & summary"]["A21"].value, r"=HYPERLINK\(\"#'Degrees'[!.]A1"
            )
            self.assertEqual(
                {t for t in targets("Training", *(f"{c}6" for c in "CDEFGH"), "A3") if t}
                & {"Exams!A1", "Work experience!A1"},
                {"Exams!A1", "Work experience!A1"},
            )
            self.assertTrue(wb["Degrees"]["K8"].value.startswith("See Legend - Degree types:"))
        with zipfile.ZipFile(path.with_suffix(".ods")) as archive:
            content = archive.read("content.xml").decode()
        self.assertRegex(
            content, r"<text:p>See <text:a [^>]*>Legend - Degree types</text:a>: cluster"
        )


if __name__ == "__main__":
    unittest.main()
