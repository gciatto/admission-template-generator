"""Synthetic regression inputs and checks on the user-authorized extracted fixture."""

import tempfile
import unittest
from copy import deepcopy
from datetime import date
from pathlib import Path
from unittest.mock import patch

import openpyxl
import yaml
from test_generate import CONFIG, SOFFICE

from tools import validate as validation
from tools.build_layout import (
    DEGREE_ROWS,
    INSTRUCTIONS,
    OVERALL_GRADE,
    QUALIFICATIONS,
    STRINGS,
    Builder,
)
from tools.generate import build, convert_ods, load_config
from tools.populate import load_applicant, populate, table_fields, workbook_paths
from tools.populate import main as populate_main
from tools.validate import main as validate_main
from tools.validate import validate


def applicant():
    return {
        "personal": {
            "First name(s)": "Test",
            "Surname(s)": "Applicant",
            "Birth date": date(2000, 1, 2),
            "Birth place": "Example City",
            "Citizenship": "IT — Italy",
        },
        "reference_date": date(2025, 1, 31),
        "sections": {
            "Degrees": [
                {
                    "Degree title": "Test degree",
                    "Qualification level": QUALIFICATIONS[0],
                    "Institution": "Example University",
                    "Enrolment date": date(2020, 9, 1),
                    "Status": "Graduated",
                    "Graduation date": date(2023, 9, 1),
                    "Formal duration (months)": 36,
                    "Degree type": "Computer Science or Engineering",
                    "Hours per credit": 0,
                    "Total credits in the programme": 180,
                    "Total credits acquired by the candidate": 180,
                    "Weighted average (GPA) or final grade": 27,
                    "Overall grade scale minimum": 0,
                    "Overall grade pass threshold": 18,
                    "Overall grade scale maximum": 30,
                    "Exam grading system": "Numeric (higher is better)",
                    "Exam scale minimum": 0,
                    "Exam pass threshold": 18,
                    "Exam scale maximum": 30,
                    "Other details": "Weighted exam average; synthetic transcript.",
                    "_source": "Synthetic regression fixture",
                }
            ],
            "Exams": [
                {
                    "Exam title": "Numeric exam",
                    "Degree ID": "D001",
                    "Exam date": date(2023, 6, 1),
                    "Credits": 6,
                    "Grading system": "Numeric (higher is better)",
                    "Grade": 0,
                    "Scale minimum": -1,
                    "Pass threshold": 0,
                    "Scale maximum": 1,
                    "Exam type": "Computer Science or Engineering",
                    "Honours": "No",
                },
                {
                    "Exam title": "Pass/fail exam",
                    "Degree ID": "D001",
                    "Exam date": date(2023, 6, 2),
                    "Credits": 3,
                    "Grading system": "Pass/fail",
                    "Grade": "Pass",
                    "Scale minimum": "N/A",
                    "Pass threshold": "N/A",
                    "Scale maximum": "None",
                    "Exam type": "Other",
                    "Other details": "Non-numeric proficiency assessment",
                    "Honours": "No",
                },
            ],
            "Work experience": [
                {
                    "Position": "Test role",
                    "Employer": "Example Ltd",
                    "Country": "IT — Italy",
                    "City": "Example City",
                    "Start date": date(2025, 1, 1),
                    "End date": date(2025, 1, 31),
                    "Ongoing?": "No",
                    "Activity type": "Employment",
                    "Hours per week": 20,
                    "Role / why relevant": "Test software development",
                }
            ],
            "Language skills": [
                {
                    "Language": "English",
                    "Native?": "No",
                    "Certified CEFR": "Not assessed",
                    "Speaking self-assessment": "C1",
                    "Reading self-assessment": "C1",
                    "Writing self-assessment": "C1",
                    "Listening self-assessment": "C1",
                    "Evidence route": "Self-assessment only",
                }
            ],
        },
    }


class PopulationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(cls.temp.cleanup)
        cls.root = Path(cls.temp.name)
        cls.templates = [
            build(config, cls.root / "templates")
            for config in (CONFIG, CONFIG.with_name("computer-science-engineering-ies.yml"))
        ]

    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.output = Path(temp.name)

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_submission_preflight_compares_effective_controls(self):
        template = self.templates[0]
        clean, _ = populate(template, applicant(), self.output)
        clean_ods = convert_ods(clean, SOFFICE)
        template_ods = convert_ods(template, SOFFICE)
        for blank, submission in ((template, clean), (template_ods, clean_ods)):
            self.assertEqual(validation.preflight(blank, submission, SOFFICE)["errors"], [])

        workbook = openpyxl.load_workbook(clean)
        sheet = workbook["Exams"]
        sheet["D10"].number_format = "General"
        sheet["E10"].protection = openpyxl.styles.Protection(locked=True)
        sheet["A10"] = '="EX001"'
        sheet.data_validations.dataValidation = [
            rule for rule in sheet.data_validations.dataValidation if "C10" not in rule
        ]
        workbook.save(clean)
        workbook.close()
        for blank, submission in ((template, clean), (template_ods, convert_ods(clean, SOFFICE))):
            errors = "\n".join(validation.preflight(blank, submission, SOFFICE)["errors"])
            for address, problem in (
                ("A10", "protected formula"),
                ("C10", "validation"),
                ("D10", "format"),
                ("E10", "lock"),
            ):
                self.assertIn(f"Exams!{address}: {problem}", errors)

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_pilot_fixtures_validate_with_warnings_only_for_untitled_rows(self):
        fixtures = sorted(Path(__file__).with_name("fixtures").glob("pilot-*-applicant.yml"))
        self.assertTrue(fixtures)
        checks = INSTRUCTIONS["summary"]["checks"]
        failed = set()
        for fixture in fixtures:
            with self.subTest(fixture.name):
                data = load_applicant(fixture)
                done = set()
                # Recorded unsuccessful attempts (#13) must not raise warnings either.
                for exam in data["sections"]["Exams"]:
                    system, threshold = exam.get("Grading system"), exam.get("Pass threshold")
                    if system == "Numeric (higher is better)" and "numeric" not in done:
                        exam["Grade"] = max(exam["Scale minimum"], threshold - 1)
                    elif system == "Pass/fail" and "pass/fail" not in done:
                        exam["Grade"] = "Fail"
                    else:
                        continue
                    done.add("numeric" if system != "Pass/fail" else "pass/fail")
                    exam["Other details"] = " ".join(
                        filter(
                            None, [exam.get("Other details"), "Failed attempt; no credits earned."]
                        )
                    )
                failed |= done
                programme = data["provenance"]["programme"]
                template = next(t for t in self.templates if t.name.startswith(programme))
                target, _ = populate(template, data, self.output / fixture.stem)
                report = validate(template, target, data, SOFFICE)
                self.assertEqual(report["errors"], [])
                # Only untitled, partly filled rows (#11) are flagged, for their missing title.
                exams = data["sections"]["Exams"]
                untitled = [("Exams", r) for r, e in enumerate(exams, 10) if "Exam title" not in e]
                warned = [(w["sheet"], w["row"]) for w in report["warnings"]]
                self.assertEqual(warned, untitled)
                for warning in report["warnings"]:
                    self.assertIn("Missing Exam title", warning["message"])
                self.assertEqual(validation.preflight(template, target, SOFFICE)["errors"], [])
                cached = validation.recalculate(
                    target, self.output / f"{fixture.stem}-calc", SOFFICE
                )
                summary = {
                    row[0].value: row[4].value
                    for row in cached["Applicant info & summary"].iter_rows(min_col=1, max_col=5)
                    if row[0].value in report["sections"]
                }
                cached.close()
                self.assertEqual(summary.keys(), report["sections"].keys())
                for section, message in summary.items():
                    counts = report["sections"][section]
                    expected = (
                        "warnings"
                        if counts["rows_with_warnings"]
                        else "ok"
                        if counts["rows"]
                        else "not_started"
                    )
                    self.assertEqual(message, checks[expected], section)
        self.assertEqual(failed, {"numeric", "pass/fail"})

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_submission_preflight_accepts_excel_save_rewrites(self):
        template = self.templates[0]
        clean, _ = populate(template, applicant(), self.output)
        workbook = openpyxl.load_workbook(clean)
        # Rewrites seen after a plain save in desktop Excel.
        for sheet in workbook:
            for rule in sheet.data_validations.dataValidation:
                if rule.operator == "between":
                    rule.operator = None
                rule.errorStyle = None
            for row in sheet:
                for cell in row:
                    if isinstance(cell.value, str) and cell.data_type == "f":
                        cell.value = cell.value.replace("'Degrees'!", "Degrees!")
                    elif cell.data_type == "f":  # ArrayFormula
                        cell.value.text = cell.value.text.replace("'Degrees'!", "Degrees!")
                    cell.number_format = cell.number_format.replace("yyyy-mm-dd", r"yyyy\-mm\-dd")
        workbook["Exams"]["A10"] = '="EX001"'
        workbook.save(clean)
        workbook.close()
        errors = validation.preflight(template, clean, SOFFICE)["errors"]
        self.assertEqual(errors, ["Exams!A10: protected formula changed"])

    def test_population_preserves_formulas_zero_dates_and_optional_language(self):
        data = applicant()
        data["sections"]["Exams"][0]["Exam type"] = "Mathematics"
        data["sections"]["Work experience"][0]["Employer"] = '=HYPERLINK("https://example.invalid")'
        for template in self.templates:
            with self.subTest(template=template.name):
                target, notices = populate(template, data, self.output)
                self.assertEqual(target.name, f"example-{template.name}")
                original, result = openpyxl.load_workbook(template), openpyxl.load_workbook(target)
                fields, _, _ = table_fields(result["Exams"])
                self.assertEqual(result["Exams"].cell(10, fields["Grade"]).value, 0)
                self.assertEqual(result["Exams"].cell(11, fields["Scale maximum"]).value, "None")
                self.assertEqual(
                    result["Applicant info & summary"]["B10"].value.date(), date(2000, 1, 2)
                )
                self.assertEqual(
                    result["Applicant info & summary"]["B10"].number_format, "yyyy-mm-dd"
                )
                self.assertGreater(
                    result["Work experience"].row_dimensions[10].height,
                    original["Work experience"].sheet_format.defaultRowHeight,
                )
                self.assertEqual(result["Work experience"]["C10"].data_type, "s")
                self.assertTrue(result["Work experience"]["C10"].value.startswith("="))
                expected = "Other" if "digital-transformation" in template.name else "Mathematics"
                self.assertEqual(result["Exams"].cell(10, fields["Exam type"]).value, expected)
                self.assertEqual(
                    "Language skills" in result.sheetnames,
                    "digital-transformation" not in template.name,
                )
                for sheet in original:
                    for row in sheet:
                        for cell in row:
                            actual = result[sheet.title][cell.coordinate]
                            self.assertEqual(
                                (actual.protection.locked, actual.protection.hidden),
                                (cell.protection.locked, cell.protection.hidden),
                            )
                            if cell.protection.locked:
                                self.assertEqual(
                                    validation.normalized(actual.value),
                                    validation.normalized(cell.value),
                                )
                if expected == "Other":
                    self.assertTrue(any("mapped to Other" in n for n in notices))

    def test_population_omits_either_language_section_without_a_language_sheet(self):
        data = applicant()
        data["sections"]["English proficiency"] = data["sections"]["Language skills"]
        _, notices = populate(self.templates[0], data, self.output)
        for name in ("Language skills", "English proficiency"):
            self.assertIn(f"{name}: omitted by this programme", notices)

    def test_english_only_population_omits_other_languages_and_disabled_self_assessments(self):
        config = load_config(CONFIG)
        config["programme"].update(language_skills="english", language_self_assessment=False)
        template = self.output / "english.xlsx"
        Builder(config).build().save(template)
        data = applicant()
        data["sections"]["Language skills"].append({"Language": "French", "Certified CEFR": "B1"})
        target, notices = populate(template, data, self.output / "filled")
        wb = openpyxl.load_workbook(target)
        ws = wb["English proficiency"]
        fields, _, _ = table_fields(ws)
        self.assertEqual(ws.cell(10, fields["Language"]).value, "English")
        self.assertIsNone(ws.cell(11, fields["Language"]).value)
        self.assertNotIn("Speaking self-assessment", fields)
        self.assertTrue(any("non-English" in notice for notice in notices))
        self.assertTrue(any("Speaking self-assessment omitted" in notice for notice in notices))
        self.assertTrue(ws["A10"].protection.locked)

    def test_population_rejects_bad_fields_types_capacities_and_source_overwrite(self):
        variants = []
        bad = applicant()
        bad["sections"]["Degrees"][0]["ID"] = "D999"
        variants.append(bad)
        bad = applicant()
        bad["sections"]["Degrees"][0]["Misspelt field"] = 1
        variants.append(bad)
        bad = applicant()
        bad["sections"]["Degrees"] *= DEGREE_ROWS + 1
        variants.append(bad)
        bad = applicant()
        bad["sections"]["Degrees"][0]["Enrolment date"] = "2020-09"
        variants.append(bad)
        bad = applicant()
        bad["sections"]["Degrees"][0]["Hours per credit"] = True
        variants.append(bad)
        bad = applicant()
        bad["sections"]["Instructions"] = [{}]
        variants.append(bad)
        for data in variants:
            with self.subTest(data=data), self.assertRaises((ValueError, KeyError)):
                populate(self.templates[0], data, self.output)
        with self.assertRaises(ValueError):
            populate(self.templates[0], applicant(), self.templates[0].parent)
        target, _ = populate(self.templates[0], applicant(), self.output)
        with self.assertRaises(ValueError):
            populate(target, applicant(), self.output / "nested")

    def test_validation_cli_matches_prefixed_example_to_original_template(self):
        data = applicant()
        fixture = self.output / "synthetic.yml"
        fixture.write_text(yaml.safe_dump(data), encoding="utf-8")
        template = self.templates[0]
        target, _ = populate(template, data, self.output)
        report = self.output / "validation.yml"
        argv = [
            "validate",
            str(fixture),
            str(target),
            "--templates-dir",
            str(template.parent),
            "--report",
            str(report),
        ]
        result = {"status": "needs_review", "errors": [], "warnings": ["Missing source data"]}
        with (
            patch("sys.argv", argv),
            patch("tools.validate.validate", return_value=result) as check,
            self.assertRaises(SystemExit) as exit_status,
        ):
            validate_main()
        self.assertEqual(exit_status.exception.code, 0)
        check.assert_called_once_with(template, target, data, None)
        self.assertEqual(yaml.safe_load(report.read_text())["workbooks"], [result])

    def test_example_clis_keep_one_tagged_set_per_applicant(self):
        template = self.templates[0]
        programme = template.name.removesuffix("-ay27-28-applicant-template.xlsx")
        fixtures = []
        for tag, extra in (("one", {"provenance": {"programme": programme}}), ("two", {})):
            path = self.output / f"{tag}-applicant.yml"
            path.write_text(yaml.safe_dump({**applicant(), **extra}), encoding="utf-8")
            fixtures.append(path)
        populated = self.output / "populated"
        argv = ["populate", *map(str, fixtures), "--templates-dir", str(template.parent)]
        with patch("sys.argv", [*argv, "--output-dir", str(populated)]):
            populate_main()
        names = sorted(p.name for p in populated.glob("example-*.xlsx"))
        self.assertEqual(
            names,
            sorted(
                [f"example-one-{template.name}"] + [f"example-two-{t.name}" for t in self.templates]
            ),
        )
        argv = [
            "validate",
            *map(str, fixtures),
            "--templates-dir",
            str(template.parent),
            "--populated-dir",
            str(populated),
            "--report",
            str(self.output / "validation.yml"),
        ]
        result = {"status": "passed", "errors": [], "warnings": []}
        with (
            patch("sys.argv", argv),
            patch("tools.validate.validate", return_value=result) as check,
            self.assertRaises(SystemExit),
        ):
            validate_main()
        calls = sorted((c.args[0].name, c.args[1].name) for c in check.call_args_list)
        self.assertEqual(calls, sorted((name.split("-", 2)[2], name) for name in names))

    def test_self_certified_fixture_reconciles_component_credits_and_cgpa(self):
        data = load_applicant(Path(__file__).parent / "fixtures/gc-applicant.yml")
        degrees = data["sections"]["Degrees"]
        exams = data["sections"]["Exams"]
        for index, degree in enumerate(degrees, 1):
            if "_certification_source" not in degree:
                continue
            rows = [r for r in exams if r["Degree ID"] == f"D{index:03}"]
            total = sum(r["Credits"] for r in rows) + degree["_final_assessment"]["credits"]
            self.assertEqual(degree["Total credits in the programme"], total)
            self.assertEqual(degree["Total credits acquired by the candidate"], total)
            numeric = [r for r in rows if isinstance(r["Grade"], int)]
            average = sum(r["Grade"] * r["Credits"] for r in numeric) / sum(
                r["Credits"] for r in numeric
            )
            self.assertAlmostEqual(degree[OVERALL_GRADE], average, delta=0.006)
            for row in rows:
                sectors = row["_scientific_sectors"]
                if sectors:
                    self.assertEqual(sum(s["credits"] for s in sectors), row["Credits"])
                self.assertLessEqual(row["Exam date"], degree["Graduation date"])
        networks = next(
            r for r in exams if r["Degree ID"] == "D001" and r["_course_code"] == "31962"
        )
        self.assertEqual(networks["Exam type"], "Other")
        self.assertEqual(
            {s["code"]: s["credits"] for s in networks["_scientific_sectors"]},
            {"ING-INF/05": 6, "ING-INF/03": 6},
        )

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_tutorial_uses_every_option_and_warns_only_where_declared(self):
        data = load_applicant(Path(__file__).parent / "fixtures/tutorial-applicant.yml")
        # CEFR levels, languages and countries are plain values, not situations to explain.
        plain = {"Language", "Country", "Host country", "Certified CEFR"}
        for section in STRINGS.values():
            records = data["sections"].get(section.get("name"), [])
            for spec in section.get("columns", {}).values():
                if not records or spec["header"] in plain or "{skill}" in spec["header"]:
                    continue
                if spec["header"] == "Exam grading system":
                    continue  # the same options are covered by the single exams
                used = {record.get(spec["header"]) for record in records}
                self.assertLessEqual(set(spec.get("options", [])), used, spec["header"])
        declared = [
            (name, row)
            for name, records in data["sections"].items()
            for row, record in enumerate(records, 10)
            if record.get("_warning")
        ]
        for template in self.templates:
            with self.subTest(template=template.name):
                target, _ = populate(template, data, self.output)
                report = validate(template, target, data, SOFFICE)
                self.assertEqual(report["errors"], [])
                self.assertEqual([(w["sheet"], w["row"]) for w in report["warnings"]], declared)
                self.assertEqual(validation.preflight(template, target, SOFFICE)["errors"], [])
                workbook = openpyxl.load_workbook(target)
                for name, records in data["sections"].items():
                    if name in workbook.sheetnames:
                        for row, record in enumerate(records, 10):
                            self.assertEqual(
                                workbook[name][f"B{row}"].comment.text, record["_note"]
                            )

    def test_workbook_discovery_ignores_excel_owner_files(self):
        template = self.templates[0]
        (self.output / template.name).touch()
        (self.output / ("~$" + template.name)).touch()
        self.assertEqual(workbook_paths(self.output), [self.output / template.name])

    def test_yaml_loading_and_missing_fields(self):
        path = self.output / "synthetic.yml"
        data = applicant()
        data["personal"]["Birth place"] = None
        path.write_text(yaml.safe_dump(data), encoding="utf-8")
        loaded = load_applicant(path)
        self.assertIsNone(loaded["personal"]["Birth place"])
        self.assertEqual(loaded["personal"]["Birth date"], date(2000, 1, 2))
        path.write_text("sections: []", encoding="utf-8")
        with self.assertRaises(ValueError):
            load_applicant(path)

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_award_periods_remain_valid_when_both_dates_are_provided(self):
        data = applicant()
        data["sections"]["Other activities"] = [
            {
                "Activity title": "Test award",
                "Activity type": "Competition / award",
                "Organisation / context": "Example conference",
                "Country": "IT — Italy",
                "Start date": date(2024, 1, 1),
                "End date": date(2024, 1, 31),
                "Ongoing?": "No",
                "Role / why relevant": "Research award",
                "Other details": "Event dates, not a continuous work period",
            }
        ]
        target, _ = populate(self.templates[0], data, self.output)
        report = validate(self.templates[0], target, data, SOFFICE)
        self.assertEqual(report["errors"], [])

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_overlapping_work_experiences_do_not_trigger_warnings(self):
        data = applicant()
        work = data["sections"]["Work experience"]
        work.extend(
            [
                {**work[0], "Position": "Concurrent role", "End date": None, "Ongoing?": "Yes"},
                {**work[0], "Position": "Invalid dates", "End date": date(2024, 12, 31)},
            ]
        )
        target, _ = populate(self.templates[0], data, self.output)
        report = validate(self.templates[0], target, data, SOFFICE)
        self.assertEqual(report["errors"], [])
        self.assertEqual(
            [(w["sheet"], w["row"]) for w in report["warnings"]], [("Work experience", 12)]
        )
        self.assertIn("End before start", report["warnings"][0]["message"])

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_validator_recalculates_both_programmes_and_reports_tampering(self):
        for template in self.templates:
            data = applicant()
            target, _ = populate(template, data, self.output)
            report = validate(template, target, data, SOFFICE)
            self.assertTrue(report["recalculated"])
            self.assertEqual(report["errors"], [])
            self.assertEqual(report["warnings"], [])
        original = deepcopy(data)
        wb = openpyxl.load_workbook(target)
        fields, _, _ = table_fields(wb["Exams"])
        wb["Exams"].cell(10, fields["Grade"]).value = 100
        wb["Degrees"]["A10"] = "=1/0"
        wb["Degrees"]["B10"].protection = openpyxl.styles.Protection(locked=True)
        wb.save(target)
        report = validate(template, target, original, SOFFICE)
        self.assertEqual(report["status"], "failed")
        self.assertTrue(any("formula error" in e for e in report["errors"]))
        self.assertTrue(any("style/protection" in e for e in report["errors"]))
        self.assertTrue(any("Grade outside range" in w["message"] for w in report["warnings"]))

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_validator_distinguishes_evidence_gaps_from_technical_errors(self):
        data = applicant()
        data["personal"]["Birth place"] = None
        data["sections"]["Work experience"][0]["Start date"] = None
        target, _ = populate(self.templates[0], data, self.output)
        report = validate(self.templates[0], target, data, SOFFICE)
        self.assertEqual(report["errors"], [])
        self.assertEqual(report["status"], "needs_review")
        self.assertTrue(any("Missing Start date" in w["message"] for w in report["warnings"]))


if __name__ == "__main__":
    unittest.main()
