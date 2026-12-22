"""Validate populated XLSX files against their blank templates and private YAML."""

import argparse
import math
import re
import shutil
import subprocess
import tempfile
from datetime import date, datetime
from pathlib import Path

import openpyxl
import yaml

from tools.build_layout import APPLICANT_INFO, NONE_ANSWERS, PERSONAL_CHECK_CELL, REFERENCE_CELL
from tools.generate import require
from tools.populate import (
    applicant_tag,
    list_values,
    load_applicant,
    table_fields,
    workbook_paths,
    workbook_updates,
)


def normalized(value):
    value = getattr(value, "text", value)  # ArrayFormula
    return value.date() if isinstance(value, datetime) else value


def recalculate(path, directory, executable=None, *, data_only=True):
    executable = executable or shutil.which("libreoffice") or shutil.which("soffice")
    mac = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if executable is None and mac.exists():
        executable = str(mac)
    require(executable is not None, "LibreOffice is required to validate recalculated results")
    directory = Path(directory).resolve()
    directory.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [
            str(executable),
            f"-env:UserInstallation={(directory / 'profile').as_uri()}",
            "--headless",
            "--convert-to",
            "xlsx",
            "--outdir",
            str(directory),
            str(Path(path).resolve()),
        ],
        check=True,
        capture_output=True,
        timeout=180,
    )
    result = directory / Path(path).with_suffix(".xlsx").name
    require(result.exists(), "LibreOffice did not produce a recalculated workbook")
    return openpyxl.load_workbook(result, data_only=data_only)


def formula_errors(workbook):
    return [
        f"{sheet.title}!{cell.coordinate}: formula error {cell.value}"
        for sheet in workbook
        for row in sheet
        for cell in row
        if cell.data_type == "e"
    ]


def excel_form(value):
    """Drop the optional sheet-name quotes that a plain Excel save removes."""
    value = getattr(value, "text", value)  # ArrayFormula
    return re.sub(r"'([A-Za-z_][\w.]*)'!", r"\1!", value) if isinstance(value, str) else value


def validation_rules(sheet, address):
    # Excel omits attributes left at their defaults.
    return {
        (
            rule.type,
            rule.operator or "between",
            rule.formula1,
            rule.formula2,
            rule.allowBlank,
            rule.showErrorMessage,
            rule.errorStyle or "stop",
        )
        for rule in sheet.data_validations.dataValidation
        if address in rule
    }


def preflight(template, submission, executable=None):
    """Compare a submitted workbook with the released blank of the same format."""
    template, submission = Path(template), Path(submission)
    require(
        template.suffix.lower() == submission.suffix.lower()
        and template.suffix.lower() in (".xlsx", ".ods"),
        "Use a matching blank template and submission, both XLSX or both ODS",
    )
    errors = []
    with tempfile.TemporaryDirectory() as directory:
        root = Path(directory)
        if template.suffix.lower() == ".ods":
            blank = recalculate(template, root / "blank", executable, data_only=False)
            actual = recalculate(submission, root / "structure", executable, data_only=False)
        else:
            blank = openpyxl.load_workbook(template)
            actual = openpyxl.load_workbook(submission)
        try:
            if actual.sheetnames != blank.sheetnames:
                errors.append("Worksheets differ from the source template")
            if actual.security.lockStructure != blank.security.lockStructure:
                errors.append("Workbook structure protection changed")
            for sheet in blank:
                if sheet.title not in actual:
                    continue
                submitted = actual[sheet.title]
                if (sheet.sheet_state, sheet.protection.sheet) != (
                    submitted.sheet_state,
                    submitted.protection.sheet,
                ):
                    errors.append(f"{sheet.title}: worksheet visibility or protection changed")
                for row in sheet:
                    for cell in row:
                        address = cell.coordinate
                        current = submitted[address]
                        prefix = f"{sheet.title}!{address}: "
                        if current.protection.locked != cell.protection.locked:
                            errors.append(prefix + "lock flag changed")
                        if cell.has_style and current.number_format.lower().replace(
                            "\\", ""
                        ) != cell.number_format.lower().replace("\\", ""):
                            errors.append(prefix + "format changed")
                        if validation_rules(sheet, address) != validation_rules(submitted, address):
                            errors.append(prefix + "validation changed")
                        if (
                            cell.protection.locked
                            and cell.data_type == "f"
                            and excel_form(current.value) != excel_form(cell.value)
                        ):
                            errors.append(prefix + "protected formula changed")
                        elif current.data_type == "f" and excel_form(current.value) != excel_form(
                            cell.value
                        ):
                            errors.append(prefix + "unexpected formula")
                        if sheet.title == "Lists" and current.value != cell.value:
                            errors.append(prefix + "dropdown source changed")
        finally:
            actual.close()
            blank.close()
        cached = recalculate(submission, root / "calculated", executable)
        try:
            errors.extend(formula_errors(cached))
        finally:
            cached.close()
    return {"workbook": str(submission), "errors": errors}


def validation_error(workbook, validation, value):
    if value in (None, ""):
        return None
    if validation.type == "list":
        return None if value in list_values(workbook, validation) else "Invalid dropdown value"
    if validation.type == "textLength":
        return None if len(str(value)) <= int(validation.formula1) else "Text exceeds field limit"
    if validation.type == "date":
        return (
            None
            if isinstance(value, date)
            and date(1900, 1, 1) <= normalized(value) <= date(2100, 12, 31)
            else "Invalid date"
        )
    if validation.type == "custom":
        # The only custom rule the layout writes: number or None or N/A.
        if value in NONE_ANSWERS:
            return None
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            return "Invalid number"
        return None if math.isfinite(value) and abs(value) <= 1000000 else "Invalid number"
    if validation.type in ("decimal", "whole"):
        if (
            isinstance(value, bool)
            or not isinstance(value, (int, float))
            or not math.isfinite(value)
        ):
            return "Invalid number"
        if validation.type == "whole" and int(value) != value:
            return "Expected a whole number"
        return (
            None
            if float(validation.formula1) <= value <= float(validation.formula2)
            else "Number outside allowed range"
        )
    return f"Unsupported validation type: {validation.type}"


def validate(template, populated, data, executable=None):
    original = openpyxl.load_workbook(template)
    workbook = openpyxl.load_workbook(populated)
    errors, warnings, sections = [], [], {}
    updates, notices = workbook_updates(original, data)
    report = {
        "workbook": str(Path(populated).resolve()),
        "status": "failed",
        "recalculated": False,
        "errors": errors,
        "warnings": warnings,
        "notices": notices,
        "sections": sections,
    }
    if workbook.sheetnames != original.sheetnames:
        errors.append("Worksheets differ from the source template")
        return report
    if workbook.security != original.security:
        errors.append("Workbook protection changed")
    if {n: v.attr_text for n, v in workbook.defined_names.items()} != {
        n: v.attr_text for n, v in original.defined_names.items()
    }:
        errors.append("Named dropdown/formula ranges changed")
    for sheet in original:
        actual = workbook[sheet.title]
        if (
            actual.protection != sheet.protection
            or actual.sheet_state != sheet.sheet_state
            or str(actual.merged_cells) != str(sheet.merged_cells)
            or actual.data_validations != sheet.data_validations
            or actual.conditional_formatting._cf_rules != sheet.conditional_formatting._cf_rules
            or actual.freeze_panes != sheet.freeze_panes
            or {t.name: t.ref for t in actual.tables.values()}
            != {t.name: t.ref for t in sheet.tables.values()}
        ):
            errors.append(
                f"{sheet.title}: protection, tables, merges, visibility or validations changed"
            )
        if (actual.max_row, actual.max_column) != (sheet.max_row, sheet.max_column):
            errors.append(f"{sheet.title}: worksheet dimensions changed")
        for row in sheet:
            for cell in row:
                current = actual[cell.coordinate]
                key = sheet.title, cell.coordinate
                expected = updates.get(key, cell.value)
                if normalized(current.value) != normalized(expected):
                    errors.append(
                        f"{sheet.title}!{cell.coordinate}: value/formula differs from expected input"
                    )
                if current._style != cell._style:
                    errors.append(
                        f"{sheet.title}!{cell.coordinate}: input style/protection changed"
                    )
                if key in updates and current.data_type == "f":
                    errors.append(
                        f"{sheet.title}!{cell.coordinate}: applicant input became a formula"
                    )
    with tempfile.TemporaryDirectory() as directory:
        cached = recalculate(populated, directory, executable)
        report["recalculated"] = True
        errors.extend(formula_errors(cached))
        info = cached[APPLICANT_INFO] if APPLICANT_INFO in cached else cached["Instructions"]
        reference = normalized(info[REFERENCE_CELL].value)
        for sheet in workbook:
            for validation in sheet.data_validations.dataValidation:
                for region in validation.sqref.ranges:
                    for row in sheet.iter_rows(
                        min_row=region.min_row,
                        max_row=region.max_row,
                        min_col=region.min_col,
                        max_col=region.max_col,
                    ):
                        for cell in row:
                            issue = validation_error(
                                cached, validation, cached[sheet.title][cell.coordinate].value
                            )
                            if issue:
                                errors.append(f"{sheet.title}!{cell.coordinate}: {issue}")
            if not sheet.tables:
                continue
            fields, start, end = table_fields(sheet)
            c = cached[sheet.title]
            entered = [
                r for r in range(start, end + 1) if c.cell(r, fields["ID"]).value not in (None, "")
            ]
            sections[sheet.title] = {"rows": len(entered), "rows_with_warnings": 0}
            if not entered:
                notices.append(f"{sheet.title}: no records supplied; status remains Incomplete")
            prefix = {
                "Degrees": "D",
                "Exams": "EX",
                "Work experience": "W",
                "Language skills": "L",
                "English proficiency": "L",
                "Experiences abroad": "AB",
                "Training": "T",
                "Other activities": "O",
            }[sheet.title]
            for r in entered:
                if c.cell(r, fields["ID"]).value != f"{prefix}{r - start + 1:03}":
                    errors.append(f"{sheet.title} row {r}: calculated ID is incorrect")
            for r in range(start, end + 1):
                check = c.cell(r, fields["Check"])
                if check.value and check.data_type != "e":
                    warnings.append({"sheet": sheet.title, "row": r, "message": check.value})
                    sections[sheet.title]["rows_with_warnings"] += 1
                if "Duration (months)" in fields:
                    begin = normalized(c.cell(r, fields["Start date"]).value)
                    finish = normalized(c.cell(r, fields["End date"]).value)
                    ongoing = c.cell(r, fields["Ongoing?"]).value
                    expected_duration = None
                    if (
                        isinstance(begin, date)
                        and isinstance(reference, date)
                        and ongoing in ("Yes", "No")
                    ):
                        until = reference if ongoing == "Yes" else finish
                        if isinstance(until, date) and min(until, reference) >= begin:
                            expected_duration = round(
                                ((min(until, reference) - begin).days + 1) / 30.4375, 1
                            )
                    actual_duration = c.cell(r, fields["Duration (months)"]).value
                    if expected_duration is None:
                        if actual_duration not in (None, ""):
                            errors.append(
                                f"{sheet.title} row {r}: duration calculated from missing inputs"
                            )
                    elif (
                        not isinstance(actual_duration, (int, float))
                        or abs(actual_duration - expected_duration) > 0.051
                    ):
                        errors.append(f"{sheet.title} row {r}: incorrect calendar duration")
        check_cell = PERSONAL_CHECK_CELL if info.title == APPLICANT_INFO else "O8"
        personal_warning = info[check_cell].value
        if personal_warning:
            warnings.append({"sheet": info.title, "cell": check_cell, "message": personal_warning})
        degree_fields, start, end = table_fields(workbook["Degrees"])
        degree_hours = {
            cached["Degrees"].cell(r, degree_fields["ID"]).value: cached["Degrees"]
            .cell(r, degree_fields["Hours per credit"])
            .value
            for r in range(start, end + 1)
        }
        exam_fields, start, end = table_fields(workbook["Exams"])
        for r in range(start, end + 1):
            if cached["Exams"].cell(r, exam_fields["Exam title"]).value in (None, ""):
                continue
            degree_id = cached["Exams"].cell(r, exam_fields["Degree ID"]).value
            if degree_id not in degree_hours or degree_id in (None, ""):
                errors.append(f"Exams row {r}: unknown Degree ID")
            expected_hours = degree_hours.get(degree_id)
            actual_hours = cached["Exams"].cell(r, exam_fields["Hours per credit"]).value
            if (
                actual_hours not in (None, "") or expected_hours not in (None, "")
            ) and actual_hours != expected_hours:
                errors.append(f"Exams row {r}: hours-per-credit lookup is incorrect")
        cached.close()
    original.close()
    workbook.close()
    report["status"] = "failed" if errors else "needs_review" if warnings else "passed"
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "paths",
        nargs="+",
        type=Path,
        help="Applicant YAML files, optionally with one applicant's workbooks; "
        "or the blank template and the submission with --submission",
    )
    parser.add_argument("--templates-dir", type=Path, default=Path("dist"))
    parser.add_argument("--populated-dir", type=Path, default=Path("dist/populated"))
    parser.add_argument("--report", type=Path, default=Path("dist/populated/validation.yml"))
    parser.add_argument("--libreoffice")
    parser.add_argument(
        "--submission",
        action="store_true",
        help="Check a submitted workbook against the blank template",
    )
    args = parser.parse_args()
    if args.submission:
        if len(args.paths) != 2:
            parser.error("--submission requires the blank template and one submitted workbook")
        report = preflight(*args.paths, args.libreoffice)
        print(yaml.safe_dump(report, sort_keys=False), end="")
        raise SystemExit(bool(report["errors"]))
    fixtures = [p for p in args.paths if p.suffix.lower() in (".yml", ".yaml")]
    workbooks = [p for p in args.paths if p not in fixtures]
    if workbooks and len(fixtures) != 1:
        parser.error("Give exactly one applicant YAML with explicit workbooks")
    reports = []
    for fixture in fixtures:
        data, tag = load_applicant(fixture), applicant_tag(fixture)
        paths = workbooks or [
            p for p in workbook_paths(args.populated_dir) if p.name.startswith(f"example-{tag}-")
        ]
        require(bool(paths), f"No populated XLSX workbooks found for {fixture}")
        for path in paths:
            name = path.name.removeprefix("example-").removeprefix(f"{tag}-")
            report = validate(args.templates_dir / name, path, data, args.libreoffice)
            reports.append(report)
            print(
                f"{path.name}: {report['status']}, {len(report['errors'])} errors, {len(report['warnings'])} warnings"
            )
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(
        yaml.safe_dump({"workbooks": reports}, sort_keys=False, allow_unicode=True),
        encoding="utf-8",
    )
    print(args.report)
    raise SystemExit(1 if any(r["errors"] for r in reports) else 0)


if __name__ == "__main__":
    main()
