"""Populate generated templates from private YAML, writing separate test copies."""

import argparse
import math
import tempfile
from datetime import date
from pathlib import Path

import openpyxl
import yaml
from openpyxl.comments import Comment
from openpyxl.utils import range_boundaries

from tools.build_layout import (
    APPLICANT_INFO,
    PERSONAL,
    PERSONAL_START,
    REFERENCE_CELL,
    WORKBOOK,
    wrapped_height,
)
from tools.generate import require


def load_applicant(path):
    data = yaml.safe_load(Path(path).read_text(encoding="utf-8"))
    require(isinstance(data, dict), "Applicant YAML must be a mapping")
    require(
        not data.keys() - {"personal", "reference_date", "sections", "provenance"},
        "Unknown applicant YAML keys",
    )
    require(isinstance(data.get("personal", {}), dict), "personal must be a mapping")
    require(isinstance(data.get("sections", {}), dict), "sections must be a mapping")
    return data


def workbook_paths(directory):
    return sorted(
        p for p in Path(directory).glob("*-applicant-template.xlsx") if not p.name.startswith("~$")
    )


def table_fields(sheet):
    require(len(sheet.tables) == 1, f"{sheet.title}: expected one input table")
    table = next(iter(sheet.tables.values()))
    left, header, right, end = range_boundaries(table.ref)
    fields = {
        str(sheet.cell(header, c).value).removesuffix(" *"): c for c in range(left, right + 1)
    }
    return fields, header + 1, end


def _bounds(area):
    min_col, min_row, max_col, max_row = range_boundaries(area.replace("$", ""))
    return min_row, max_row, min_col, max_col


def list_values(workbook, validation):
    name = validation.formula1
    require(name in workbook.defined_names, f"Unknown dropdown source: {name}")
    return [
        cell.value
        for sheet, area in workbook.defined_names[name].destinations
        # A one-option list ('Lists'!$K$1) is a single cell, so iterate its bounds, not ws[area].
        for row in workbook[sheet].iter_rows(*_bounds(area))
        for cell in row
        if cell.value not in (None, "")
    ]


def input_value(cell, value):
    require(
        value is None or isinstance(value, (str, int, float, date)),
        f"{cell.coordinate}: unsupported YAML value",
    )
    require(not isinstance(value, bool), f"{cell.coordinate}: quote Yes/No as text in YAML")
    require(
        not isinstance(value, (int, float)) or math.isfinite(value),
        f"{cell.coordinate}: number must be finite",
    )
    if value is not None and cell.number_format == "yyyy-mm-dd":
        if isinstance(value, str):
            value = date.fromisoformat(value)
        require(isinstance(value, date), f"{cell.coordinate}: expected an ISO date")
    return value


def workbook_updates(workbook, data):
    """Only editable input cells may change; a missing field never inherits a claim."""
    updates, notices = {}, []
    info = workbook[APPLICANT_INFO] if APPLICANT_INFO in workbook else workbook["Instructions"]
    personal = data.get("personal", {})
    labels = [str(x[0]).removesuffix(" *") for x in PERSONAL]
    require(not personal.keys() - set(labels), "Unknown personal fields")
    for r, label in enumerate(labels, PERSONAL_START):
        if label in personal:
            updates[info.title, f"B{r}"] = input_value(info[f"B{r}"], personal[label])
    if "reference_date" in data:
        updates[info.title, REFERENCE_CELL] = input_value(
            info[REFERENCE_CELL], data["reference_date"]
        )
    for name, records in data.get("sections", {}).items():
        require(
            isinstance(records, list) and all(isinstance(r, dict) for r in records),
            f"{name}: expected a list of records",
        )
        languages = ("English proficiency", "Language skills")
        if name in languages:
            sheets = [n for n in languages if n in workbook.sheetnames]
            if not sheets:
                notices.append(f"{name}: omitted by this programme")
                continue
            name = sheets[0]
        if name == "English proficiency":
            omitted = sum(r.get("Language") != "English" for r in records)
            if omitted:
                notices.append(f"English proficiency: omitted {omitted} non-English record(s)")
            records = [r for r in records if r.get("Language") == "English"]
        require(
            name in workbook.sheetnames and bool(workbook[name].tables),
            f"Unknown input section: {name}",
        )
        sheet = workbook[name]
        fields, start, end = table_fields(sheet)
        require(len(records) <= end - start + 1, f"{name}: too many records")
        if records:
            updates[name, "B5"] = WORKBOOK["status"]["options"][1]
        for r, record in enumerate(records, start):
            values = {k: v for k, v in record.items() if not k.startswith("_")}
            if name in ("Language skills", "English proficiency"):
                for skill in ("Speaking", "Reading", "Writing", "Listening"):
                    field = f"{skill} self-assessment"
                    if field in values and field not in fields:
                        values.pop(field)
                        notices.append(f"{name} row {r}: {field} omitted by this programme")
            require(not values.keys() - fields.keys(), f"{name} row {r}: unknown fields")
            for field, c in fields.items():
                cell = sheet.cell(r, c)
                if cell.protection.locked:
                    require(field not in values, f"{name}.{field}: calculated field is read-only")
                    continue
                updates[name, cell.coordinate] = input_value(cell, values.get(field))
            for field in ("Degree type", "Exam type"):
                if field not in values or values[field] is None:
                    continue
                cell = sheet.cell(r, fields[field])
                validation = next(
                    v for v in sheet.data_validations.dataValidation if cell.coordinate in v
                )
                options = list_values(workbook, validation)
                if values[field] not in options:
                    require("Other" in options, f"{name}.{field}: no Other option")
                    updates[name, cell.coordinate] = "Other"
                    detail = sheet.cell(r, fields["Other details"])
                    note = f"{values[field]} is not a listed type for this programme."
                    updates[name, detail.coordinate] = " ".join(
                        filter(None, [values.get("Other details"), note])
                    )
                    notices.append(f"{name} row {r}: {field} mapped to Other")
    for name, ref in updates:
        require(not workbook[name][ref].protection.locked, f"{name}!{ref}: read-only input")
    return updates, notices


def add_notes(workbook, data):
    """Show each record's `_note` as a comment on its title cell; expects unfiltered rows."""
    for name, records in data.get("sections", {}).items():
        if name not in workbook.sheetnames:
            continue  # workbook_updates already reported the omitted section
        fields, start, _ = table_fields(workbook[name])
        for r, record in enumerate(records, start):
            if "_note" in record:
                text = record["_note"]
                note = Comment(text, "Tutorial", width=360, height=wrapped_height(text, 48) * 4 / 3)
                workbook[name].cell(r, list(fields.values())[1]).comment = note


def populate(template, data, output_dir, tag=None):
    template, output_dir = Path(template), Path(output_dir)
    target = output_dir / f"example-{f'{tag}-' if tag else ''}{template.name}"
    require(
        output_dir.resolve() != template.parent.resolve(),
        "Use a separate output directory for filled copies",
    )
    workbook = openpyxl.load_workbook(template, rich_text=True)  # keep links styled
    for sheet in workbook:
        if sheet.tables:
            fields, start, end = table_fields(sheet)
            title_column = list(fields.values())[1]
            require(
                all(sheet.cell(r, title_column).value in (None, "") for r in range(start, end + 1)),
                f"{sheet.title}: source template already contains applicant rows",
            )
    info = workbook[APPLICANT_INFO] if APPLICANT_INFO in workbook else workbook["Instructions"]
    require(
        all(
            info[f"B{r}"].value in (None, "")
            for r in range(PERSONAL_START, PERSONAL_START + len(PERSONAL))
        ),
        "Source template already contains personal details",
    )
    updates, notices = workbook_updates(workbook, data)
    for (name, ref), value in updates.items():
        cell = workbook[name][ref]
        cell.value = value
        if isinstance(value, str):
            cell.data_type = "s"  # Applicant text must never become an Excel formula.
            if cell.alignment.wrap_text:
                width = workbook[name].column_dimensions[cell.column_letter].width
                dimension = workbook[name].row_dimensions[cell.row]
                size = int(cell.font.sz or 11)
                dimension.height = max(dimension.height or 15, wrapped_height(value, width, size))

    add_notes(workbook, data)
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    output_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output_dir) as staging:
        path = Path(staging) / target.name
        workbook.save(path)
        path.replace(target)
    workbook.close()
    return target, notices


def applicant_tag(path):
    return Path(path).stem.removesuffix("-applicant")


def applicant_templates(data, directory):
    """A fixture naming its programme fills only that programme's template."""
    programme = data.get("provenance", {}).get("programme")
    return [
        t for t in workbook_paths(directory) if not programme or t.name.startswith(f"{programme}-")
    ]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("data", type=Path, nargs="+", help="Private applicant YAML files")
    parser.add_argument("--templates-dir", type=Path, default=Path("dist"))
    parser.add_argument("--output-dir", type=Path, default=Path("dist/populated"))
    args = parser.parse_args()
    for path in args.data:
        data = load_applicant(path)
        templates = applicant_templates(data, args.templates_dir)
        require(bool(templates), "No XLSX templates found; run uv run poe generate first")
        for template in templates:
            target, notices = populate(template, data, args.output_dir, applicant_tag(path))
            print(target)
            for notice in notices:
                print(f"  {notice}")


if __name__ == "__main__":
    main()
