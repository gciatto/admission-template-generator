"""Customize the approved blank layout and optionally convert it to OpenDocument."""

import argparse
import re
import shutil
import subprocess
import tempfile
import zipfile
from copy import copy
from datetime import date
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
import yaml
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import PatternFill

from tools.build_layout import (
    APPLICANT_INFO,
    EXCEL_MARGIN,
    LEGENDS,
    LINK,
    NAMES,
    REFERENCE_CELL,
    STRINGS,
    SUMMARY_HEADER,
    Builder,
    readable,
    section_link,
    wrapped_height,
)

INSTRUCTIONS = NAMES[0]
LANGUAGE, ENGLISH = STRINGS["language_skills"]["name"], STRINGS["language_skills"]["english_name"]
TOPICS = STRINGS["workbook"]["default_topics"]

ROOT = Path(__file__).resolve().parents[1]
PALETTE = {
    "input": "FFF2A6",
    "guidance": "DBEAFE",
    "example": "FCE7F3",
    "formula": "E8EDF2",
    "header": "23374D",
    "text": "172033",
    "header_text": "FFFFFF",
    "muted_text": "334155",
    "secondary_text": "475569",
    "error_fill": "FCE3E3",
    "error_text": "9C1C23",
    "border": "AAB6C4",
}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def keys(value, allowed, where):
    require(isinstance(value, dict), f"{where} must be a mapping")
    require(not value.keys() - allowed, f"Unknown keys in {where}: {value.keys() - allowed}")


def string(value, where, limit=1000):
    require(
        isinstance(value, str) and 0 < len(value.strip()) <= limit,
        f"{where} must be a non-empty string of at most {limit} characters",
    )
    require(
        not value.startswith(("=", "+", "-", "@")), f"Formula-like text is forbidden in {where}"
    )
    return value


def load_config(path):
    config = yaml.safe_load(Path(path).read_text(encoding="utf-8"))
    keys(config, {"programme", "degree_classes", "exam_sectors", "colors"}, "config")
    programme = config.get("programme")
    keys(
        programme,
        {
            "slug",
            "name",
            "institution",
            "academic_year",
            "url",
            "deadline",
            "topics",
            "language_skills",
            "language_self_assessment",
            "extra_instructions",
        },
        "programme",
    )
    for field in ("slug", "name"):
        string(programme.get(field), f"programme.{field}")
    require(re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", programme["slug"]), "Invalid programme.slug")
    for field in ("institution", "academic_year", "url"):
        if field in programme:
            string(programme[field], f"programme.{field}")
    if "academic_year" in programme:
        year = re.fullmatch(r"20(\d\d)/(\d\d)", programme["academic_year"])
        require(
            year is not None and int(year[2]) == (int(year[1]) + 1) % 100,
            "programme.academic_year must look like 2027/28",
        )
    require(
        programme.get("language_skills", "disabled") in ("all", "english", "disabled"),
        "programme.language_skills must be all, english or disabled",
    )
    require(
        isinstance(programme.get("language_self_assessment", True), bool),
        "programme.language_self_assessment must be a boolean",
    )
    topics = programme.get("topics")
    require(isinstance(topics, list) and bool(topics), "programme.topics must be a non-empty list")
    for topic in topics:
        string(topic, "programme.topics entry", 120)
    extra = programme.get("extra_instructions", [])
    require(isinstance(extra, list), "programme.extra_instructions must be a list")
    for step in extra:
        keys(step, {"title", "text"}, "programme.extra_instructions")
        string(step.get("title"), "programme.extra_instructions.title", 250)
        string(step.get("text"), "programme.extra_instructions.text", 4000)
    if "deadline" in programme:
        programme["deadline"] = date.fromisoformat(str(programme["deadline"]))
    for field in ("degree_classes", "exam_sectors"):
        groups = config.get(field)
        require(isinstance(groups, list) and bool(groups), f"{field} must be a non-empty list")
        names, current, owners = set(), set(), {}
        for group in groups:
            keys(group, {"name", "codes"}, field)
            name = string(group.get("name"), f"{field}.name", 120)
            require(
                name.casefold() not in {"other", "unknown", "not applicable"},
                f"Reserved cluster: {name}",
            )
            require(name.casefold() not in names, f"Duplicate cluster: {name}")
            names.add(name.casefold())
            require(
                isinstance(group.get("codes"), list) and bool(group["codes"]),
                f"{name}: codes must not be empty",
            )
            for code in group["codes"]:
                keys(code, {"code", "en", "it", "former", "description"}, f"{name}.codes")
                string(code.get("description"), f"{name}.codes.description")
                former = code.get("former", [])
                require(isinstance(former, list), f"{name}.codes.former must be a list")
                for entry in former:
                    keys(entry, {"code", "en", "it"}, f"{name}.codes.former")
                for entry in (code, *former):
                    for part in ("code", "en", "it"):
                        string(entry.get(part), f"{name}.codes.{part}", 250)
                    for keyword in entry["code"].casefold().split(", "):
                        # A former code may have been split, but only within one cluster.
                        require(
                            owners.setdefault(keyword, name) == name and keyword not in current,
                            f"Code listed twice or in multiple clusters: {keyword}",
                        )
                        if entry is code:
                            current.add(keyword)
    colors = config.get("colors", {})
    keys(colors, {"palette", "tabs"}, "colors")
    keys(colors.get("palette", {}), set(PALETTE), "colors.palette")
    keys(
        colors.get("tabs", {}),
        (set(NAMES) | {ENGLISH}) - LEGENDS,
        "colors.tabs",
    )
    for section in colors.values():
        for name, color in section.items():
            require(
                isinstance(color, str) and re.fullmatch(r"#[0-9a-fA-F]{6}", color),
                f"Invalid color {name}: use '#RRGGBB'",
            )
    return config


def recolor(workbook, colors):
    replacements = {
        old: colors.get("palette", {}).get(role, "#" + old)[1:].upper()
        for role, old in PALETTE.items()
    }

    def change(color):
        if color is not None and color.type == "rgb" and color.rgb[-6:] in replacements:
            color.rgb = "FF" + replacements[color.rgb[-6:]]

    for sheet in workbook:
        if sheet.title in colors.get("tabs", {}):
            sheet.sheet_properties.tabColor = colors["tabs"][sheet.title][1:]
        for row in sheet:
            for cell in row:
                fill, font, border = copy(cell.fill), copy(cell.font), copy(cell.border)
                change(fill.fgColor)
                change(fill.bgColor)
                change(font.color)
                for side in ("left", "right", "top", "bottom", "start", "end", "diagonal"):
                    edge = getattr(border, side)
                    if edge:
                        change(edge.color)
                cell.fill, cell.font, cell.border = fill, font, border
        for cf in sheet.conditional_formatting:
            for rule in sheet.conditional_formatting[cf]:
                if rule.dxf:
                    rule.dxf = copy(rule.dxf)
                    if rule.dxf.fill:
                        rule.dxf.fill = copy(rule.dxf.fill)
                        change(rule.dxf.fill.fgColor)
                        change(rule.dxf.fill.bgColor)
                    if rule.dxf.font:
                        rule.dxf.font = copy(rule.dxf.font)
                        change(rule.dxf.font.color)
    # Section-summary names follow their sheet's (possibly customised) tab colour.
    names = {section_link(name): name for name in workbook.sheetnames}
    for row in workbook[APPLICANT_INFO].iter_rows(min_row=SUMMARY_HEADER + 2, min_col=1, max_col=1):
        cell = row[0]
        if cell.value in names:
            tab = workbook[names[cell.value]].sheet_properties.tabColor.rgb[-6:]
            cell.fill = PatternFill("solid", fgColor="FF" + tab)
            font = copy(cell.font)
            font.color = "FF" + readable(tab)
            cell.font = font


def emphasise(cell):
    """Style only the sheet name as a link when a longer text mentions it."""
    before, name, after = cell.value.partition(cell.hyperlink.tooltip)
    if not name or not before + after:
        return cell.value
    font = {"rFont": cell.font.name, "sz": cell.font.sz, "b": cell.font.b, "i": cell.font.i}
    plain = InlineFont(**font, color=cell.font.color)
    link = InlineFont(**font, color="FF" + LINK, u="single")
    parts = ((plain, before), (link, name), (plain, after))
    return CellRichText(*(TextBlock(f, text) for f, text in parts if text))


def build(config_path, output_dir):
    config = load_config(config_path)
    workbook = Builder(config).build()
    programme = config["programme"]
    workbook.properties.title = programme["name"] + STRINGS["workbook"]["title_suffix"]
    instructions = workbook[INSTRUCTIONS]
    instructions["A2"] = programme["name"]
    instructions["A2"].data_type = "s"
    details = [
        programme.get(k) for k in ("institution", "academic_year", "url") if programme.get(k)
    ]
    instructions["A3"] = ". ".join(details + [STRINGS["instructions"]["programme_note"]])
    instructions["A3"].data_type = "s"
    if "deadline" in programme:
        workbook[APPLICANT_INFO][REFERENCE_CELL] = programme["deadline"]
        workbook[APPLICANT_INFO][REFERENCE_CELL].number_format = "yyyy-mm-dd"
    topics = ", ".join(programme["topics"])
    first_year = int(programme.get("academic_year", str(date.today().year))[:4])

    def fill(text):
        text = text.replace(TOPICS, topics)
        return re.sub(r"\{year-(\d+)\}", lambda m: str(first_year - int(m[1])), text)

    for sheet in workbook:
        for row in sheet:
            for cell in row:
                if cell.data_type != "f" and isinstance(cell.value, str):
                    cell.value = fill(cell.value)
        for dv in sheet.data_validations.dataValidation:
            if dv.prompt:
                dv.prompt = fill(dv.prompt)[:255]
        if sheet.title in {
            STRINGS[k]["name"]
            for k in ("work_experience", "training", "other_activities", "experiences_abroad")
        }:
            for cell in sheet[8]:
                if isinstance(cell.value, str):
                    width = sheet.column_dimensions[cell.column_letter].width
                    sheet.row_dimensions[8].height = max(
                        sheet.row_dimensions[8].height or 0,
                        wrapped_height(cell.value, width * EXCEL_MARGIN, 10),
                    )
    recolor(workbook, config.get("colors", {}))
    for sheet in workbook:
        for row in sheet:
            for cell in row:
                if cell.hyperlink:
                    cell.value = emphasise(cell)
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    year = programme.get("academic_year")
    suffix = f"-ay{year[2:].replace('/', '-')}" if year else ""
    target = output_dir / f"{programme['slug']}{suffix}-applicant-template.xlsx"
    # Save atomically so a failed generation never replaces a previous complete workbook.
    with tempfile.TemporaryDirectory(dir=output_dir) as staging:
        temp = Path(staging) / target.name
        workbook.save(temp)
        temp.replace(target)
    return target


def narrow_ods_links(path):
    """LibreOffice links the whole text of a cell: link only the sheet name in it."""

    def narrow(match):
        opening, name, text = match.groups()
        before, found, after = text.partition(name)
        return f"{before}{opening}{name}</text:a>{after}" if found else match[0]

    with zipfile.ZipFile(path) as archive:
        entries = [(info, archive.read(info)) for info in archive.infolist()]
    with zipfile.ZipFile(path, "w") as archive:
        for info, data in entries:
            if info.filename == "content.xml":
                content = re.sub(
                    r'(<text:a xlink:href="#&apos;([^"]+?)&apos;\.[^>]*>)([^<]*)</text:a>',
                    narrow,
                    data.decode(),
                )
                # HYPERLINK targets use Calc's own address syntax.
                data = re.sub(r"(HYPERLINK\(&quot;#&apos;[^!]+)!", r"\1.", content).encode()
            archive.writestr(info, data)


def convert_ods(xlsx, executable=None):
    executable = executable or shutil.which("libreoffice") or shutil.which("soffice")
    if executable is None and Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").exists():
        executable = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    require(
        executable is not None,
        "LibreOffice is required for --ods; install it or use --libreoffice PATH",
    )
    xlsx = Path(xlsx).resolve()
    # An isolated profile avoids interfering with the user's open LibreOffice session.
    with (
        tempfile.TemporaryDirectory() as profile,
        tempfile.TemporaryDirectory(dir=xlsx.parent) as staging,
    ):
        subprocess.run(
            [
                str(executable),
                f"-env:UserInstallation={Path(profile).as_uri()}",
                "--headless",
                "--convert-to",
                "ods:calc8",
                "--outdir",
                staging,
                str(xlsx),
            ],
            check=True,
            capture_output=True,
            text=True,
            timeout=180,
        )
        result = Path(staging) / xlsx.with_suffix(".ods").name
        require(result.exists(), "LibreOffice returned without producing an ODS file")
        source = openpyxl.load_workbook(xlsx, read_only=True)
        expected_sheets = source.sheetnames
        source.close()
        narrow_ods_links(result)
        verify_ods(result, expected_sheets)
        target = xlsx.with_suffix(".ods")
        result.replace(target)
        return target


def verify_ods(path, expected_sheets=None):
    ns = {"table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0"}
    with zipfile.ZipFile(path) as archive:
        require(
            archive.read("mimetype").decode() == "application/vnd.oasis.opendocument.spreadsheet",
            "Invalid ODS mimetype",
        )
        root = ET.fromstring(archive.read("content.xml"))
    tables = root.findall(".//table:table", ns)
    actual_sheets = [t.get(f"{{{ns['table']}}}name") for t in tables]
    if expected_sheets is None:
        language = ENGLISH if ENGLISH in actual_sheets else LANGUAGE
        expected_sheets = [
            language if n == LANGUAGE else n
            for n in NAMES
            if n != LANGUAGE or language in actual_sheets
        ]
    require(actual_sheets == expected_sheets, "ODS lost worksheets")
    protected = f"{{{ns['table']}}}protected"
    require(all(t.get(protected) == "true" for t in tables), "ODS lost sheet protection")
    require(bool(root.findall(".//table:content-validation", ns)), "ODS lost input validation")
    require(
        any(c.get(f"{{{ns['table']}}}formula") for c in root.findall(".//table:table-cell", ns)),
        "ODS lost formulas",
    )
    for cell in root.findall(".//table:table-cell", ns):
        require(
            "error" not in [v for k, v in cell.attrib.items() if k.endswith("}value-type")],
            "ODS contains a formula error",
        )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("configs", nargs="+", type=Path, help="One or more programme YAML files")
    parser.add_argument("--output-dir", type=Path, default=Path("dist"))
    parser.add_argument("--ods", action="store_true", help="Also produce ODS using LibreOffice")
    parser.add_argument("--libreoffice", help="Path to the LibreOffice executable")
    args = parser.parse_args()
    configs = [load_config(path) for path in args.configs]
    slugs = [c["programme"]["slug"] for c in configs]
    require(len(slugs) == len(set(slugs)), "Programme slugs must be unique within a build")
    for config in args.configs:
        xlsx = build(config, args.output_dir)
        print(xlsx)
        if args.ods:
            print(convert_ods(xlsx, args.libreoffice))


if __name__ == "__main__":
    main()
