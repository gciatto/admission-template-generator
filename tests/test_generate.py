import shutil
import tempfile
import unittest
import zipfile
from copy import deepcopy
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
import yaml
from openpyxl.worksheet.formula import ArrayFormula

from tools.build_layout import (
    INSTRUCTIONS,
    PERSONAL_CHECK_CELL,
    PERSONAL_START,
    QUALIFICATIONS,
    REFERENCE_CELL,
    SUMMARY_HEADER,
    TEXT,
    Builder,
    readable,
    section_link,
    wrapped_height,
)
from tools.generate import ROOT, build, convert_ods, load_config, verify_ods

CONFIG = ROOT / "programmes/digital-transformation-management.yml"
SOFFICE = shutil.which("libreoffice") or shutil.which("soffice")
if not SOFFICE and Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").exists():
    SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"


class GeneratorTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.config = load_config(CONFIG)

    def write_config(self, config):
        path = self.root / "custom.yml"
        path.write_text(yaml.safe_dump(config, allow_unicode=True), encoding="utf-8")
        return path

    @staticmethod
    def check_rules(sheet):
        """Conditional formats of the Check column: broken formulas, then warnings."""
        check = next(c.column_letter for c in sheet[9] if c.value == "Check")
        rules = {str(k.sqref): v for k, v in sheet.conditional_formatting._cf_rules.items()}
        return next(v for k, v in rules.items() if k.startswith(f"{check}10:"))

    def test_preserve_all_formulas_and_cell_protection(self):
        base = Builder(self.config).build()
        result = openpyxl.load_workbook(build(CONFIG, self.root))
        for sheet in base:
            if sheet.title.startswith("Legend - "):
                continue
            for row in sheet:
                for cell in row:
                    actual = result[sheet.title][cell.coordinate]
                    self.assertEqual(
                        (cell.protection.locked, cell.protection.hidden),
                        (actual.protection.locked, actual.protection.hidden),
                    )
                    if cell.data_type == "f":
                        text = lambda v: getattr(v, "text", v)
                        self.assertEqual(text(cell.value), text(actual.value))

    def test_section_summary_wears_tab_colours_with_readable_text(self):
        cfg = deepcopy(self.config)
        cfg.setdefault("colors", {}).setdefault("tabs", {})["Degrees"] = "#FDE68A"
        wb = openpyxl.load_workbook(build(self.write_config(cfg), self.root))
        ins = wb["Applicant info & summary"]
        names = {section_link(n): n for n in wb.sheetnames}
        cells = {names[c.value]: c for c in ins["A"][SUMMARY_HEADER + 1 :] if c.value in names}
        self.assertIn("Exams", cells)
        for name, cell in cells.items():
            tab = wb[name].sheet_properties.tabColor.rgb
            self.assertEqual(cell.fill.fgColor.rgb[-6:], tab[-6:])
        self.assertEqual(cells["Degrees"].font.color.rgb[-6:], TEXT)
        self.assertEqual(cells["Exams"].font.color.rgb[-6:], "FFFFFF")
        self.assertEqual(readable("A16207"), "FFFFFF")

    def test_section_summary_counts_are_array_formulas_for_excel(self):
        # Without array formulas Excel reads one cell of IFERROR's range and counts 0.
        ins = openpyxl.load_workbook(build(CONFIG, self.root))["Applicant info & summary"]
        rows = [
            c.row
            for c in ins["A"][SUMMARY_HEADER + 1 :]
            if c.value in map(section_link, ins.parent.sheetnames)
        ]
        self.assertGreater(len(rows), 1)
        for r in rows:
            for c in "CD":
                cell = ins[f"{c}{r}"]
                self.assertIsInstance(cell.value, ArrayFormula, cell.coordinate)
                self.assertEqual(cell.value.ref, cell.coordinate)
                self.assertIn("IFERROR", cell.value.text)

    def test_section_summary_checks_turn_red_unless_ok(self):
        ins = openpyxl.load_workbook(build(CONFIG, self.root))["Applicant info & summary"]
        rows = [
            c.row
            for c in ins["A"][SUMMARY_HEADER + 1 :]
            if c.value in map(section_link, ins.parent.sheetnames)
        ]
        cf = {str(k.sqref): v for k, v in ins.conditional_formatting._cf_rules.items()}
        rules = cf[f"E{rows[0]}:H{rows[-1]}"]
        summary, column = rules[0].dxf, self.check_rules(ins.parent["Degrees"])[-1].dxf
        self.assertEqual(summary.fill.bgColor.rgb, column.fill.bgColor.rgb)
        self.assertEqual(summary.font.color.rgb, column.font.color.rgb)
        self.assertIn(INSTRUCTIONS["summary"]["checks"]["ok"], rules[0].formula[0])

    def test_section_summary_rows_fit_the_longest_combined_check(self):
        ins = openpyxl.load_workbook(build(CONFIG, self.root))["Applicant info & summary"]
        checks = INSTRUCTIONS["summary"]["checks"]
        longest = "\n".join([checks["none_conflicts"], checks["warnings"], checks["formula_error"]])
        width = sum(ins.column_dimensions[c].width for c in "EFGH")
        rows = [
            c.row
            for c in ins["A"][SUMMARY_HEADER + 1 :]
            if c.value in map(section_link, ins.parent.sheetnames)
        ]
        self.assertGreater(len(rows), 1)
        for r in rows:
            self.assertGreaterEqual(ins.row_dimensions[r].height, wrapped_height(longest, width), r)

    def test_cluster_lists_can_grow_past_the_original_layout(self):
        config = deepcopy(self.config)
        config["degree_classes"].append(
            {
                "name": "Design",
                "codes": [
                    {
                        "code": "EXAMPLE",
                        "en": "Design",
                        "it": "Design",
                        "description": "Design methods and visual communication.",
                    }
                ],
            }
        )
        workbook = openpyxl.load_workbook(build(self.write_config(config), self.root))
        self.assertEqual(workbook["Legend - Degree types"]["A14"].value, "Design")
        self.assertEqual(workbook["Legend - Degree types"]["A15"].value, "Other")
        dv = next(d for d in workbook["Degrees"].data_validations.dataValidation if "K10" in d)
        sheet, area = next(workbook.defined_names[dv.formula1].destinations)
        self.assertEqual([r[0].value for r in workbook[sheet][area]][-2:], ["Design", "Other"])

    def test_custom_programme_clusters_topics_colors_and_protection(self):
        cfg = deepcopy(self.config)
        cfg["programme"].update(
            slug="data-science",
            name="Data Science",
            topics=["machine learning"],
            deadline="2027-05-20",
            academic_year="2027/28",
        )
        cfg["degree_classes"] = [cfg["degree_classes"][3]]
        cfg["exam_sectors"] = [cfg["exam_sectors"][1]]
        cfg["colors"]["palette"].update(input="#E0F0D0", error_fill="#FFCCCC", border="#112233")
        cfg["colors"]["tabs"]["Degrees"] = "#AA5500"
        target = build(self.write_config(cfg), self.root)
        self.assertEqual(target.name, "data-science-ay27-28-applicant-template.xlsx")
        workbook = openpyxl.load_workbook(target)
        self.assertEqual(workbook["Instructions"]["A2"].value, "Data Science")
        guidance = " ".join(str(c.value) for row in workbook["Instructions"] for c in row)
        self.assertIn("exam results relevant to machine learning.", guidance)
        self.assertNotIn("{topics}", guidance)
        self.assertEqual(workbook["Degrees"].sheet_properties.tabColor.rgb[-6:], "AA5500")
        self.assertEqual(workbook["Degrees"]["B10"].fill.fgColor.rgb[-6:], "E0F0D0")
        self.assertEqual(workbook["Degrees"]["B10"].border.left.color.rgb[-6:], "112233")
        self.assertEqual(
            workbook["Applicant info & summary"][REFERENCE_CELL].value.date().isoformat(),
            "2027-05-20",
        )
        self.assertTrue(
            any("machine learning" in str(c.value) for c in workbook["Work experience"][8])
        )
        for name, column, expected in [
            ("Degrees", "K", "Statistics"),
            ("Exams", "M", "Computer Science or Engineering"),
        ]:
            s = workbook[name]
            dv = next(d for d in s.data_validations.dataValidation if f"{column}10" in d)
            source, area = next(workbook.defined_names[dv.formula1].destinations)
            self.assertEqual([r[0].value for r in workbook[source][area]], [expected, "Other"])
            self.assertTrue(s["A10"].protection.locked)
            self.assertFalse(s["B10"].protection.locked)
        self.assertEqual(workbook["Legend - Degree types"]["A7"].value, "Statistics")
        self.assertEqual(workbook["Legend - Degree types"]["A8"].value, "Other")
        for name in ("Legend - Degree types", "Legend - Exam types"):
            self.assertFalse(workbook[name].tables)
            self.assertIsNone(workbook[name].auto_filter.ref)
        self.assertTrue(all(s.protection.sheet for s in workbook))
        self.assertTrue(all(not s.protection.formatColumns for s in workbook))
        self.assertEqual(workbook["Lists"].sheet_state, "hidden")
        self.assertIn("$C11=$C10", workbook["Exams"]["K11"].value)
        self.assertFalse(workbook["Exams"]["K11"].protection.locked)
        self.assertTrue(workbook["Exams"]["F11"].protection.locked)
        self.assertEqual(workbook["Applicant info & summary"]["B10"].number_format, "yyyy-mm-dd")
        rules = next(iter(workbook["Degrees"].conditional_formatting._cf_rules.values()))
        self.assertEqual(rules[-1].dxf.fill.bgColor.rgb[-6:], "9C1C23")  # broken formulas
        self.assertEqual(
            self.check_rules(workbook["Degrees"])[-1].dxf.fill.bgColor.rgb[-6:], "FFCCCC"
        )

    def test_language_modes_and_self_assessment_columns(self):
        for mode in ("disabled", "all", "english"):
            for assessment in (False, True):
                with self.subTest(mode=mode, assessment=assessment):
                    cfg = deepcopy(self.config)
                    cfg["programme"].update(
                        language_skills=mode, language_self_assessment=assessment
                    )
                    wb = openpyxl.load_workbook(build(self.write_config(cfg), self.root))
                    name = "English proficiency" if mode == "english" else "Language skills"
                    self.assertEqual(name in wb.sheetnames, mode != "disabled")
                    summary = [cell.value for cell in wb["Applicant info & summary"]["A"]]
                    self.assertEqual(section_link(name) in summary, mode != "disabled")
                    if mode != "disabled":
                        ws = wb[name]
                        fields = {
                            str(c.value).removesuffix(" *"): c.coordinate for c in ws[9] if c.value
                        }
                        self.assertEqual("Speaking self-assessment" in fields, assessment)
                        self.assertIn("Score", fields)
                        self.assertIn("Score scale", fields)
                        self.assertTrue(ws.protection.sheet)
                        self.assertTrue(wb.security.lockStructure)
                        rule = next(v for v in ws.data_validations.dataValidation if "B10" in v)
                        source, area = next(wb.defined_names[rule.formula1].destinations)
                        languages = [r[0].value for r in wb[source][area]]
                        if mode == "all":
                            preferred = ["Italian", "English", "Chinese", "French", "Spanish"]
                            self.assertEqual(languages[:5], preferred)
                            self.assertEqual(languages[5:-1], sorted(set(languages[5:-1])))
                            self.assertFalse(set(preferred) & set(languages[5:]))
                            self.assertEqual(languages[-1], "Other")
                        if mode == "english":
                            self.assertEqual(languages, ["English"])
                            self.assertIn(
                                "'English proficiency'!",
                                " ".join(
                                    str(c.value)
                                    for row in wb["Applicant info & summary"]
                                    for c in row
                                ),
                            )
                    for legend in ("Legend - Degree types", "Legend - Exam types"):
                        self.assertIsNone(wb[legend].sheet_properties.tabColor)
        isi = load_config(ROOT / "programmes/computer-science-engineering-ies.yml")
        self.assertEqual(isi["programme"]["language_skills"], "all")
        self.assertEqual(self.config["programme"]["language_skills"], "disabled")
        cfg["programme"].pop("language_skills")
        self.assertNotIn("Language skills", Builder(cfg).build().sheetnames)

    def test_extra_instructions_precede_the_final_steps(self):
        self.assertIn("B2", self.config["programme"]["extra_instructions"][0]["text"])
        extra = [{"title": "Sample step", "text": "Report it in Exams."}]
        self.config["programme"]["extra_instructions"] = extra
        sheet = Builder(self.config).build()["Instructions"]
        titles = [str(c.value) for c in sheet["A"][9:] if c.value]
        self.assertEqual(
            [t.split(". ", 1)[1].split(" (")[0] for t in titles[-3:]],
            ["Sample step", "Check before submitting", "Save and submit"],
        )
        row = 9 + len(titles) - 2
        self.assertEqual(sheet[f"B{row}"].value, "Report it in Exams.")
        self.assertEqual(sheet[f"F{row}"].value, "Exams")
        isi = load_config(ROOT / "programmes/computer-science-engineering-ies.yml")
        self.assertNotIn(
            "B2 or higher", str([c.value for c in Builder(isi).build()["Instructions"]["A"]])
        )
        for bad in ("text", [{"title": "No text"}], [{"title": "=1", "text": "x"}]):
            cfg = deepcopy(self.config)
            cfg["programme"]["extra_instructions"] = bad
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                load_config(self.write_config(cfg))

    def test_instruction_rows_allow_explicit_breaks_and_long_headings(self):
        self.assertEqual(wrapped_height("one\n\ntwo", 170), 48)
        self.assertGreater(wrapped_height("word " * 50, 48), wrapped_height("word " * 50, 170))
        self.assertGreater(wrapped_height("M" * 20, 15), wrapped_height("i" * 20, 15))
        ws = Builder(self.config).build()["Instructions"]
        legend = next(
            cell for row in ws for cell in row if str(cell.value).startswith("Yellow cells")
        )
        self.assertTrue(legend.alignment.wrap_text)
        self.assertGreater(ws.row_dimensions[legend.row].height, 20)
        self.assertLess(ws.row_dimensions[legend.row].height, 65)
        self.assertIsNone(ws["A5"].value)
        self.assertEqual(ws["A6"].value, "Colour legend")
        self.assertIn("A6:I6", ws.merged_cells)
        self.assertEqual(legend.coordinate, "A7")
        self.assertEqual(ws["A9"].value, "Instructions")
        for row in ws:
            if str(row[0].value).startswith("8. Help us understand"):
                self.assertEqual(len(row[1].value.splitlines()), 5)
                self.assertNotIn("\n ", row[1].value)
                self.assertLess(ws.row_dimensions[row[0].row].height, 160)

    def test_review_guidance_personal_layout_and_grade_scales(self):
        wb = Builder(self.config).build()
        instructions = wb["Instructions"]
        info = wb["Applicant info & summary"]
        self.assertEqual(wb.active, instructions)
        legends = [wb[n] for n in wb.sheetnames if n.startswith("Legend")]
        for sheet in (instructions, info, *legends):
            width = sum(c.width for c in sheet.column_dimensions.values())
            # Fill a 1,366 px wide screen, less row labels and scroll bar, at 100% zoom.
            self.assertEqual(sheet.sheet_view.zoomScale, 100)
            self.assertLessEqual(width * 7, 1300)
            self.assertGreater(width * 7, 1250)
        self.assertEqual(wb.sheetnames[1], info.title)
        self.assertEqual(info.sheet_properties.tabColor.rgb[-6:], "FFFFFF")
        self.assertEqual(info["A5"].value, "Applicant details")
        self.assertEqual(info["A8"].value, "First name(s) *")
        self.assertFalse(info["B10"].protection.locked)
        self.assertEqual(info["B10"].number_format, "yyyy-mm-dd")
        self.assertEqual(info["A19"].value, "Section")
        self.assertEqual(info["A20"].value, "Applicant details")
        self.assertIn("Complete all required personal fields.", info[PERSONAL_CHECK_CELL].value)
        self.assertEqual(info["A21"].value, section_link("Degrees"))
        self.assertIn("Instructions", [c.value for c in instructions["A"]])
        self.assertIn("home country", wb["Experiences abroad"]["C2"].value)
        self.assertIn("not strictly mandatory", wb["Exams"]["C2"].value)
        for name in ("Degrees", "Exams", "Work experience", "Other activities"):
            self.assertTrue(wb[name]["C5"].alignment.wrap_text)
            self.assertGreater(wb[name].row_dimensions[5].height, 15)
        self.assertNotIn("30.4375", " ".join(str(c.value) for c in instructions["C"]))
        legend = {
            c.value: c.fill.fgColor.rgb[-6:]
            for row in instructions
            for c in row
            if str(c.value).startswith(
                ("Yellow cells", "Blue cells", "Pink cells", "Grey cells", "Red cells")
            )
        }
        self.assertEqual(len(set(legend.values())), 5)
        text = " ".join(str(c.value) for row in instructions for c in row if c.data_type != "f")
        for expected in (
            "ID-field",
            "W001",
            "AB001",
            "weighted exam average in /30",
            "final degree mark in /110",
            "double-check",
            "exam results",
        ):
            self.assertIn(expected, text)
        for removed in ("expanded copy", "A blank table is not", "Attach evidence"):
            self.assertNotIn(removed, text)
        self.assertEqual(wb["Legend - Degree types"]["A6"].value, "Degree type")
        self.assertEqual(wb["Legend - Exam types"]["A6"].value, "Exam type")
        self.assertIn(
            QUALIFICATIONS,
            [[c.value for c in column if c.value] for column in wb["Lists"].iter_cols()],
        )
        self.assertIn(
            "Doctorate / PhD / third-cycle qualification\n(dottorato di ricerca)", QUALIFICATIONS
        )
        degree_fields = [c.value for c in wb["Degrees"][9]]
        self.assertIn("Overall grade scale maximum *", degree_fields)
        self.assertLess(
            degree_fields.index("Exam grading system *"),
            degree_fields.index("Exam scale minimum *"),
        )
        exam_fields = {c.value for c in wb["Exams"][9]}
        for field in ("Scale minimum *", "Pass threshold *", "Scale maximum *", "Honours *"):
            self.assertIn(field, exam_fields)
        self.assertNotIn("Result *", exam_fields)
        self.assertNotIn("Result date *", exam_fields)
        self.assertIn("Exam date", exam_fields)

    def test_removed_fields_and_personal_details(self):
        wb = Builder(self.config).build()
        self.assertNotIn("Personal & contacts", wb.sheetnames)
        self.assertIn("Experiences abroad", wb.sheetnames)
        self.assertNotIn("ActivityIDs", wb.defined_names)
        removed = {
            "Evidence filename",
            "Page / section",
            "Institution country",
            "Programme student ID",
            "Main admission degree?",
            "Credit system",
            "Programme ECTS",
            "ECTS acquired",
            "Final mark / GPA",
            "Weighted exam average",
            "Remaining exams",
            "Grading type",
            "Scale direction",
            "Mark",
            "Exam cluster",
            "Degree cluster",
            "Paid?",
            "Schedule",
            "Related activity ID",
        }
        for ws in wb:
            if ws.tables and ws.title != "Instructions":
                self.assertFalse(
                    removed.intersection(str(c.value).removesuffix(" *") for c in ws[9])
                )
        self.assertEqual(
            [
                wb["Applicant info & summary"][f"A{r}"].value
                for r in range(PERSONAL_START, PERSONAL_START + 5)
            ],
            ["First name(s) *", "Surname(s) *", "Birth date *", "Birth place *", "Citizenship *"],
        )

    def test_legends_list_current_and_former_codes_beside_their_type(self):
        for path in (ROOT / "programmes").glob("*.yml"):
            config = load_config(path)
            wb = Builder(config).build()
            for title, field in (
                ("Legend - Degree types", "degree_classes"),
                ("Legend - Exam types", "exam_sectors"),
            ):
                rows = list(wb[title].iter_rows(min_row=6, values_only=True))
                codes = [(g["name"], c) for g in config[field] for c in g["codes"]]
                merged = {str(m) for m in wb[title].merged_cells.ranges}
                shown = None
                for (name, code), row in zip(codes, rows[1:], strict=False):
                    shown = row[0] or shown  # exam types are merged over their codes
                    with self.subTest(programme=path.stem, code=code["code"]):
                        self.assertEqual(shown, name)
                        text = "\n".join(str(v) for v in row if v)
                        former = code.get("former", [])
                        for word in [*code["code"].split(", "), code["description"]]:
                            self.assertIn(word, text)
                        for entry in (code, *former):
                            self.assertIn(entry["en"], text)
                            self.assertIn(entry["it"], text)
                        for entry in former:
                            self.assertIn(entry["code"], text)
                self.assertEqual(rows[len(codes) + 1][0], "Other")
                self.assertEqual("SSD" in rows[0], field == "exam_sectors")
                size = len(config[field][0]["codes"])
                self.assertEqual(f"A7:A{6 + size}" in merged, field == "exam_sectors")

    def test_reject_ambiguous_or_unsafe_configuration(self):
        variants = []
        bad = deepcopy(self.config)
        former = bad["exam_sectors"][0]["codes"][0]["former"]
        bad["exam_sectors"][1]["codes"][0]["former"] = former
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["programme"]["language_skills"] = "invalid"
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["programme"]["language_self_assessment"] = "true"
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["degree_classes"][1]["codes"] = bad["degree_classes"][0]["codes"]
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["exam_sectors"][0]["name"] = "Other"
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["colors"]["palette"]["input"] = "red"
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["programme"]["slug"] = "../outside"
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["programme"]["name"] = "=SUM(1,2)"
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["colours"] = {}
        variants.append(bad)
        bad = deepcopy(self.config)
        bad["programme"]["academic_year"] = "2027/29"
        variants.append(bad)
        for config in variants:
            with self.subTest(config=config), self.assertRaises(ValueError):
                load_config(self.write_config(config))

    @unittest.skipUnless(SOFFICE, "LibreOffice not installed")
    def test_ods_retains_protection_validation_and_recalculates_defaults(self):
        xlsx = build(CONFIG, self.root)
        workbook = openpyxl.load_workbook(xlsx)
        s = workbook["Exams"]
        s["B10"], s["C10"], s["K10"], s["B11"] = "Algorithms", "D001", 30, "Networks"
        s["G10"] = "Numeric (higher is better)"
        workbook.save(xlsx)
        ods = convert_ods(xlsx, SOFFICE)
        verify_ods(ods)
        ns = {
            "t": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
            "o": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
        }
        with zipfile.ZipFile(ods) as archive:
            root = ET.fromstring(archive.read("content.xml"))
        exams = next(
            t for t in root.findall(".//t:table", ns) if t.get(f"{{{ns['t']}}}name") == "Exams"
        )
        row_index = 0
        value = None
        for row in exams.findall("t:table-row", ns):
            repeats = int(row.get(f"{{{ns['t']}}}number-rows-repeated", "1"))
            if row_index < 11 <= row_index + repeats:
                col_index = 0
                for cell in row:
                    count = int(cell.get(f"{{{ns['t']}}}number-columns-repeated", "1"))
                    if col_index < 11 <= col_index + count:
                        value = cell.get(f"{{{ns['o']}}}value")
                        break
                    col_index += count
                break
            row_index += repeats
        self.assertEqual(float(value), 30)


if __name__ == "__main__":
    unittest.main()
