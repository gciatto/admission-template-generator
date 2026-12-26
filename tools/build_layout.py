"""Build the blank applicant workbook for one programme.

Python port of the original JavaScript layout builder and its XML post-processor.
It creates a new workbook and never reads application data. tools/generate.py
calls it, then applies the programme's texts, deadline and colours.
"""

from __future__ import annotations

import json
import re
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any, Literal

import openpyxl
import yaml
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
from openpyxl.worksheet.views import Pane, Selection

FILE_COUNTRIES = Path(__file__).with_name("countries.json")
# Every text the workbooks show lives in strings.yml, one section per sheet.
STRINGS: dict[str, Any] = yaml.safe_load(
    Path(__file__).with_name("strings.yml").read_text(encoding="utf-8")
)
WORKBOOK = STRINGS["workbook"]
INSTRUCTIONS = STRINGS["instructions"]
SECTIONS = [
    "instructions",
    "applicant_info",
    "degrees",
    "exams",
    "work_experience",
    "language_skills",
    "experiences_abroad",
    "training",
    "other_activities",
    "legend_degree_types",
    "legend_exam_types",
    "lists",
]
NAMES = [STRINGS[k]["name"] for k in SECTIONS]
LEGENDS = {STRINGS[k]["name"] for k in ("legend_degree_types", "legend_exam_types")}
TABS = "334155 FFFFFF 7C3AED 9333EA 0F766E C2410C BE185D 4D7C0F A16207 64748B 475569 94A3B8"
INPUT, GUIDE, EXAMPLE, FORMULA, HEADER = "FFF2A6", "DBEAFE", "FCE7F3", "E8EDF2", "23374D"
TEXT, BORDER, ERROR_FILL, ERROR_TEXT = "172033", "AAB6C4", "FCE3E3", "9C1C23"
LINK = "0563C1"
# Excel fits slightly less text per line than wrapped_height estimates.
EXCEL_MARGIN = 0.95
MUTED = "334155"
SIDES = ("left", "right", "top", "bottom")
OTHER = WORKBOOK["other"]
GRADING_SYSTEMS = STRINGS["degrees"]["columns"]["exam_grading_system"]["options"]
PASS_FAIL = GRADING_SYSTEMS[2]
LETTER = GRADING_SYSTEMS[3]
NO_SCALE = (PASS_FAIL, GRADING_SYSTEMS[4])  # systems without a scale
GRADUATED, GRADUATING = STRINGS["degrees"]["columns"]["status"]["options"]
YES, NO = STRINGS["work_experience"]["columns"]["ongoing"]["options"]
NONE_ANSWERS = WORKBOOK["none_answers"]
NOT_APPLICABLE = STRINGS["language_skills"]["columns"]["certificate_type"]["options"][-1]
DATE_RULE = {
    "type": "date",
    "operator": "between",
    "f1": "DATE(1900,1,1)",
    "f2": "DATE(2100,12,31)",
}
PERSONAL_START = 8
REFERENCE_CELL = "B14"
APPLICANT_INFO = STRINGS["applicant_info"]["name"]
SUMMARY_HEADER = 19
STEPS_HEADER = 9
DEGREE_ROWS = 9
LAST_DEGREE = 10 + DEGREE_ROWS - 1  # sheet row
# Sheets read at 100% zoom fill a 1366 px wide screen: about 1,300 px, 7 per width unit.
FULL_WIDTH = 185
PERSONAL_CHECK_CELL = f"E{SUMMARY_HEADER + 1}"
REFERENCE = f"'{APPLICANT_INFO}'!${REFERENCE_CELL[0]}${REFERENCE_CELL[1:]}"
OVERALL_GRADE = STRINGS["degrees"]["columns"]["overall_grade"]["header"]
QUALIFICATIONS = STRINGS["degrees"]["columns"]["qualification_level"]["options"]
AWARD = STRINGS["other_activities"]["columns"]["activity_type"]["options"][3]
# Personal fields as [label, example, hint]; tools/populate.py matches them by label.
PERSONAL = [
    [f["label"], f["example"], f["hint"]]
    for f in INSTRUCTIONS["applicant_details"]["fields"].values()
]
FREEZE_ROWS_ONLY = {NAMES[0], *LEGENDS}
# Later rows copy these inputs from the previous row (editable yellow defaults); by column key.
REPEATED_FIELDS = {
    "degrees": [
        "hours_per_credit",
        "exam_scale_minimum",
        "exam_pass_threshold",
        "exam_scale_maximum",
        "exam_grading_system",
    ],
    "exams": ["degree_id", "grading_system", "scale_minimum", "pass_threshold", "scale_maximum"],
    "work_experience": ["country"],
    "experiences_abroad": ["host_country"],
    "training": ["country"],
    "other_activities": ["country"],
}
# Exam grading inputs default to the linked degree's settings when the Degree ID changes.
DEGREE_DEFAULTS = {
    "grading_system": "exam_grading_system",
    "scale_minimum": "exam_scale_minimum",
    "pass_threshold": "exam_pass_threshold",
    "scale_maximum": "exam_scale_maximum",
}


# Conditionally required inputs and the check messages that ask for them; by column key.
# Always-required inputs are found through the "Missing {header}" message instead.
CONDITIONAL_MESSAGES = {
    "graduation_date": [STRINGS["degrees"]["checks"]["graduation_date"]],
    "expected_graduation": [STRINGS["degrees"]["checks"]["expected_graduation"]],
    "end_date": [STRINGS["work_experience"]["checks"]["end_date"]],
    "certificate_type": [STRINGS["language_skills"]["checks"]["certificate"]],
    "issuer": [STRINGS["language_skills"]["checks"]["certificate"]],
    "certificate_date": [STRINGS["language_skills"]["checks"]["certificate"]],
    "other_details": [
        WORKBOOK["check"]["specify_other"],
        STRINGS["degrees"]["checks"]["overall_measure"],
    ],
}


def is_none(ref: str) -> str:
    """Formula: the cell holds None or N/A."""
    return is_one_of(ref, NONE_ANSWERS)


def is_one_of(ref: str, values: Sequence[str]) -> str:
    """Formula: the cell holds one of the values."""
    return "OR(" + ",".join(f'{ref}="{v}"' for v in values) + ")"


def scale_kind_check(system: str, scale: Sequence[str], blank: str) -> str:
    """Formula: Other takes any scale, letter grades one in text, systems without a scale None or N/A.

    blank: TRUE to accept empty cells, FALSE to report them.
    """
    msg = STRINGS["exams"]["checks"]

    def unless(valid: Callable[[str], str], message: str) -> str:
        ok = ",".join(f'IF({c}="",{blank},{valid(c)})' for c in scale)
        return f'IF(AND({ok}),"","{message}")'

    return (
        f"""IF({system}="{OTHER}",{unless(lambda c: "TRUE", msg["scale_any"])},"""
        f"""IF({system}="{LETTER}",{unless(lambda c: f"ISTEXT({c})", msg["scale_text"])},"""
        f'IF({is_one_of(system, NO_SCALE)},{unless(is_none, msg["scale_none"])},"")))'
    )


def sheet_ref(name: str) -> str:
    """A sheet name as formulas need it: quoted unless it is a single word."""
    return name if re.fullmatch(r"\w+", name) else f"'{name}'"


def section_link(name: str) -> str:
    """Formula linking to a sheet: unlike a cell link, LibreOffice keeps its text colour."""
    return f'=HYPERLINK("#\'{name}\'!A1","{name}")'


def argb(rgb: str) -> str:
    return "FF" + rgb


def readable(rgb: str) -> str:
    """White or dark text, whichever contrasts more with the rgb background (WCAG)."""

    def luminance(hex_: str) -> float:
        channels = [int(hex_[i : i + 2], 16) / 255 for i in (0, 2, 4)]
        lin = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in channels]
        return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]

    bg = luminance(rgb[-6:])
    return "FFFFFF" if 1.05 / (bg + 0.05) >= (bg + 0.05) / (luminance(TEXT) + 0.05) else TEXT


def bounds(ref: str) -> tuple[int, int, int, int]:
    c1, r1, c2, r2 = range_boundaries(ref)
    assert c1 and r1 and c2 and r2, ref
    return c1, r1, c2, r2


def col(n: int) -> str:
    """Zero-based column index to letters."""
    return get_column_letter(n + 1)


def cells(ref: str) -> list[tuple[int, int]]:
    c1, r1, c2, r2 = bounds(ref)
    return [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def wrapped_height(text: str, width: float, size: int = 11) -> int:
    # shortcut: approximate Arial glyph widths in digit units; rerender if font or column widths change.
    available = max(1, (width - 1.5) * 11 / size)
    lines = 0
    for paragraph in text.split("\n"):
        line = 0.0
        lines += 1
        for word in paragraph.split():
            weight = sum(
                0.5
                if c in "ilI.,:;!|'’"
                else 1.45
                if c in "MWmw@%"
                else 1.8
                if ord(c) >= 0x2E80
                else 1.12
                if c.isupper()
                else 0.95
                for c in word
            )
            if line and line + 0.55 + weight > available:
                lines += 1
                line = 0
            line += (0.55 if line else 0) + weight
            while line > available:
                lines += 1
                line -= available
    return min(409, lines * (size + 3) + 6)


class Sheet:
    """Accumulates cell styles the way the original authoring API merged them.

    Every touched cell starts from Arial 11; each format call merges only the
    properties it names. Styles are materialised once, in Builder.materialise().
    """

    def __init__(self, name: str, tab: str) -> None:
        self.name, self.tab = name, tab
        self.values: dict[tuple[int, int], Any] = {}
        self.styles: dict[tuple[int, int], dict[str, Any]] = {}
        self.merges: list[str] = []
        self.widths: dict[str, float] = {}
        self.heights: dict[int, float] = {}
        self.tables: list[tuple[str, str, str]] = []
        self.validations: list[tuple[str, dict[str, Any], str]] = []
        self.conditional: list[tuple[str, str, bool]] = []
        self.broken: list[tuple[str, str]] = []
        self.links: list[tuple[str, str, str]] = []
        self.unlocked: list[str] = []
        self.freeze = 0

    def style(self, rc: tuple[int, int]) -> dict[str, Any]:
        return self.styles.setdefault(
            rc,
            {
                "font": {"name": "Arial", "size": 11, "bold": False, "italic": False},
                "fill": None,
                "numfmt": "General",
                "wrap": False,
                "h": None,
                "v": None,
                "border": {},
            },
        )

    def fmt(
        self,
        ref: str,
        *,
        fill: str | None = None,
        font: dict[str, Any] | None = None,
        wrap: bool | None = None,
        h: str | None = None,
        v: str | None = None,
        numfmt: str | None = None,
        height: float | None = None,
    ) -> None:
        for rc in cells(ref):
            s = self.style(rc)
            if fill:
                s["fill"] = fill
            if font:
                s["font"].update(font)
            if wrap is not None:
                s["wrap"] = wrap
            if h:
                s["h"] = h
            if v:
                s["v"] = v
            if numfmt:
                s["numfmt"] = numfmt
        if height:
            _, r1, _, r2 = bounds(ref)
            for r in range(r1, r2 + 1):
                self.heights[r] = height

    def borders(self, ref: str, outside: bool = False) -> None:
        c1, r1, c2, r2 = bounds(ref)
        anchors = {}
        for m in self.merges:
            mc1, mr1, mc2, mr2 = bounds(m)
            anchors[(mr1, mc1)] = (mc1, mr1, mc2, mr2)
        covered = {rc for m in self.merges for rc in cells(m)[1:]}
        for r, c in cells(ref):
            if (r, c) in covered:
                continue
            # A merged block takes the borders of its whole extent.
            bc1, br1, bc2, br2 = anchors.get((r, c), (c, r, c, r))
            sides = {
                "left": not outside or bc1 == c1,
                "right": not outside or bc2 == c2,
                "top": not outside or br1 == r1,
                "bottom": not outside or br2 == r2,
            }
            self.style((r, c))["border"].update({k: BORDER for k, on in sides.items() if on})

    def put(self, ref: str, rows: list[list[Any]]) -> None:
        c1, r1, _, _ = bounds(ref)
        for i, row in enumerate(rows):
            for j, value in enumerate(row):
                rc = (r1 + i, c1 + j)
                self.style(rc)
                if value is None or value == "":
                    self.values.pop(rc, None)
                else:
                    self.values[rc] = value

    def merge(self, ref: str) -> None:
        self.merges.append(ref)

    def validate(
        self, ref: str, rule: dict[str, Any], prompt: str = WORKBOOK["prompts"]["default"]
    ) -> None:
        self.validations.append((ref, rule, prompt or WORKBOOK["prompts"]["empty"]))


def heading(s: Sheet, title: str, note: str, end: str = "H") -> None:
    s.fmt(f"A1:{end}4", font={"name": "Arial", "size": 11, "color": TEXT})
    s.heights[1] = 6  # a thin margin above the title
    s.merge(f"A2:{end}2")
    s.put("A2", [[title]])
    s.fmt("A2", font={"name": "Arial", "size": 16, "bold": True, "color": TEXT})
    s.merge(f"A3:{end}4")
    s.put("A3", [[note]])
    s.fmt(f"A3:{end}4", wrap=True, v="center", fill=GUIDE, height=16)


def title_note(s: Sheet, note: str) -> None:
    """Guidance beside the title: the title keeps A2:B2, the note takes C2:H2."""
    s.merges[s.merges.index("A2:H2")] = "A2:B2"
    s.merge("C2:H2")
    s.put("C2", [[note]])
    s.fmt("C2:H2", fill=GUIDE, font={"size": 10}, wrap=True, v="center", height=32)
    s.fmt("A2", v="center")


# Column definitions: plain dicts. A spec is a strings.yml column plus its "key".
Column = dict[str, Any]
RowFn = Callable[[int, dict[str, str], int, int], str]


def column(spec: dict[str, Any], kind: str, req: bool, **extra: Any) -> Column:
    hint = spec.get("hint", "").replace("{topics}", WORKBOOK["default_topics"])
    return {
        "key": spec["key"],
        "h": spec["header"],
        "e": spec.get("example", ""),
        "hint": hint,
        "req": req,
        "type": kind,
        **extra,
    }


def text(spec: dict[str, Any], req: bool = False) -> Column:
    return column(spec, "text", req)


def num(spec: dict[str, Any], req: bool = False) -> Column:
    return column(spec, "decimal", req)


def date(spec: dict[str, Any], req: bool = False) -> Column:
    return column(spec, "date", req)


def choice(spec: dict[str, Any], req: bool = False, values: list[str] | None = None) -> Column:
    values = spec.get("options", []) if values is None else values
    x = column(spec, "list", req, values=values)
    # Programmes name their own clusters, so a shared example may not be one of the choices.
    example = spec.get("example")
    x["e"] = values[0] if values and example not in values else example
    return x


def calc(spec: dict[str, Any], fn: RowFn, hint: str | None = None) -> Column:
    x = column(spec, "formula", False, fn=fn)
    x["e"], x["hint"] = WORKBOOK["calculated"], hint or x["hint"] or WORKBOOK["automatic"]
    return x


def specs(section: str) -> Callable[[str], dict[str, Any]]:
    """Column spec lookup for one strings.yml section: spec("degree_title")."""
    columns = STRINGS[section]["columns"]
    return lambda key: {**columns[key], "key": key}


def id_column(spec: Callable[[str], dict[str, Any]], prefix: str) -> Column:
    def row_id(r: int, inputs: dict[str, str], start: int, _: int) -> str:
        present = ",".join(f'{letter}{r}<>""' for letter in inputs.values())
        return f'=IF(OR({present}),"{prefix}"&TEXT(ROW()-{start - 1},"000"),"")'

    return calc(spec("id"), row_id, WORKBOOK["id_hint"])


class Builder:
    def __init__(self, config: dict[str, Any]) -> None:
        """config: a programme validated by tools.generate.load_config."""
        self.config = config
        mode = config["programme"].get("language_skills", "disabled")
        self.names = {k: STRINGS[k]["name"] for k in SECTIONS}
        if mode == "english":
            self.names["language_skills"] = STRINGS["language_skills"]["english_name"]
        self.language_sheet = self.names["language_skills"]
        self.sheets = {
            self.names[k]: Sheet(self.names[k], t)
            for k, t in zip(SECTIONS, TABS.split())
            if k != "language_skills" or mode != "disabled"
        }
        # Programme-specific steps go before the last two (check, submit), which no sheet links to.
        steps, extra = INSTRUCTIONS["steps"], config["programme"].get("extra_instructions", [])
        self.steps: list[dict[str, Any]] = [*steps[:-2], *extra, *steps[-2:]]
        self.lists: dict[tuple[str, ...], tuple[str, str]] = {}
        self.tables: list[dict[str, Any]] = []
        self.countries = json.loads(FILE_COUNTRIES.read_text(encoding="utf-8")) + [OTHER]

    def clusters(self, field: str) -> list[str]:
        """Dropdown values for a classification: its clusters, then Other."""
        return [g["name"] for g in self.config[field]] + [OTHER]

    def add_list(self, values: list[str]) -> str:
        key = tuple(values)
        if key not in self.lists:
            c = col(len(self.lists))
            self.sheets[self.names["lists"]].put(f"{c}1", [[v] for v in values])
            self.lists[key] = (
                f"Options{len(self.lists) + 1}",
                f"'{self.names['lists']}'!${c}$1:${c}${len(values)}",
            )
        return self.lists[key][0]

    def list_ref(self, x: Column) -> str:
        return x.get("ref") or self.add_list(x["values"])

    def country(self, spec: dict[str, Any]) -> Column:
        return choice(spec, True, self.countries)

    def table(self, section: str, name: str, cols: list[Column], start: int, count: int) -> dict:
        sheet = self.names[section]
        s = self.sheets[sheet]
        end, last, header = start + count - 1, col(len(cols) - 1), start - 1
        s.fmt(f"A{header}:{last}{end}", font={"name": "Arial", "size": 11, "color": TEXT})
        s.fmt(f"A{start}:{last}{end}", fill=INPUT, v="center", wrap=True)
        s.put(
            f"A{header}",
            [
                [
                    x["h"]
                    + (
                        WORKBOOK["required_mark"]
                        if x.get("mark")
                        or x.get("req")
                        and (section != "language_skills" or x["key"] in ("language", "native"))
                        else ""
                    )
                    for x in cols
                ]
            ],
        )
        s.fmt(
            f"A{header}:{last}{header}",
            fill=HEADER,
            font={"name": "Arial", "size": 11, "bold": True, "color": "FFFFFF"},
            wrap=True,
            h="center",
            v="center",
            height=28,
        )
        s.tables.append((name, f"A{header}:{last}{end}", "TableStyleLight1"))
        sample, hints = start - 3, start - 2
        s.fmt(f"A{sample}:{last}{sample}", numfmt="@")
        s.put(f"A{sample}", [[x["e"] for x in cols]])
        s.fmt(
            f"A{sample}:{last}{sample}",
            fill=EXAMPLE,
            font={"name": "Arial", "size": 10, "italic": True, "color": MUTED},
            wrap=True,
            v="center",
            height=22,
        )
        s.put(f"A{hints}", [[x.get("hint") or "" for x in cols]])
        s.fmt(
            f"A{hints}:{last}{hints}",
            fill=GUIDE,
            font={"name": "Arial", "size": 10, "color": MUTED},
            wrap=True,
            v="top",
            height=22,
        )
        m = {x["key"]: col(i) for i, x in enumerate(cols)}
        inputs = {x["key"]: m[x["key"]] for x in cols if x["type"] != "formula"}
        for i, x in enumerate(cols):
            c, key = col(i), x["key"]
            rng = f"{c}{start}:{c}{end}"
            # Widths calibrated against the populated GC and pilot examples.
            s.widths[c] = {
                "id": 10,
                "degree_id": 15,
                "degree_title": 31,
                "exam_title": 28,
                "qualification_level": 30,
                "institution": 26,
                "host_organisation": 30,
                "degree_type": 34,
                "exam_type": 32,
                "status": 15,
                "ongoing": 12,
                "country": 17,
                "host_country": 17,
                "city": 15,
                "host_city": 15,
                "relevance": 51,
                "other_details": 46,
                "check": 60,
                "overall_grade": 27,
                "grade": 17,
                "grading_system": 22,
                "exam_grading_system": 23,
                "honours": 14,
                "hours_per_credit": 17,
                "total_credits": 19,
                "credits_acquired": 20,
            }.get(key, {"date": 15, "decimal": 13, "scale": 14}.get(x["type"], 20))
            # Input rows keep no fixed height, so that they grow with the text typed in them.
            # Headers are bold, hence the two extra letters of room.
            # Widen narrow columns, so that the frozen guidance leaves room for the input rows.
            for shown, size, lines in (
                (x["h"] + " MM", 11, 2),
                (x["e"], 10, 2),
                (x["hint"], 10, 7),
            ):
                while (
                    wrapped_height(str(shown or ""), s.widths[c] * EXCEL_MARGIN, size)
                    > lines * (size + 3) + 6
                ):
                    s.widths[c] += 1
            # Centre short values: numbers and dates would touch the text of the next column.
            if x["type"] in ("date", "decimal", "scale") or key in ("grade", "hours_per_credit"):
                s.fmt(rng, h="center")
            if x["type"] == "formula":
                s.fmt(rng, fill=FORMULA, h=None if key == "check" else "center")
                if key == "check":
                    s.fmt(rng, v="top")
                for r in range(start, end + 1):
                    s.put(f"{c}{r}", [[x["fn"](r, inputs if key == "id" else m, start, end)]])
                continue
            s.unlocked.append(rng)
            if x["type"] == "list":
                s.validate(rng, {"type": "list", "f1": self.list_ref(x)}, x["hint"])
            elif x["type"] == "date":
                s.fmt(rng, numfmt="yyyy-mm-dd")
                prompt = f"{x['hint']} {WORKBOOK['prompts']['date_suffix']}".strip()
                s.validate(rng, DATE_RULE, prompt)
            elif x["type"] == "decimal":
                s.fmt(rng, numfmt="0.##")
                low = re.search(r"minimum|threshold|maximum|overall_grade|score", key)
                rule = {
                    "type": "decimal",
                    "operator": "between",
                    "f1": -1000000 if low else 0,
                    "f2": 1000000,
                }
                if x.get("none"):
                    top = f"{c}{start}"
                    rule = {
                        "type": "custom",
                        "f1": f"OR(AND(ISNUMBER({top}),{top}>=-1000000,{top}<=1000000),"
                        f"{is_none(top)})",
                    }
                s.validate(rng, rule, x["hint"])
            else:
                s.fmt(
                    rng,
                    numfmt="General"
                    if key in ("grade", "hours_per_credit") or x["type"] == "scale"
                    else "@",
                )
                if key in ("other_details", "relevance"):
                    s.fmt(rng, v="top")
            if "default" in x:
                for r in range(start, end + 1):
                    s.put(f"{c}{r}", [[f'=IF($B{r}="","",{x["default"](r, m)})']])
            if key in REPEATED_FIELDS.get(section, []):
                inherit = DEGREE_DEFAULTS.get(key) if section == "exams" else None
                for r in range(start if inherit else start + 1, end + 1):
                    prev = f"{c}{r - 1}"
                    if not inherit:
                        blank = f'$B{r}="",{prev}=""'
                        if x["type"] == "scale":
                            mode = m["exam_grading_system"]
                            # A scale suits another grading system only if both are numeric.
                            now, before = f"{mode}{r}", f"{mode}{r - 1}"
                            blank += (
                                f",AND({now}<>{before},OR({is_none(prev)},AND(ISNUMBER({prev}),"
                                f"NOT({is_one_of(now, GRADING_SYSTEMS[:2])}))))"
                            )
                        copied = f'IF(OR({blank}),"",{prev})'
                        if x["type"] == "scale":
                            no_scale = is_one_of(f"{mode}{r}", NO_SCALE)
                            copied = f'IF(AND($B{r}<>"",{no_scale}),"{NONE_ANSWERS[1]}",{copied})'
                        s.put(f"{c}{r}", [["=" + copied]])
                        continue
                    # Same degree as the row above: copy it; otherwise load the degree's value.
                    deg = next(t for t in self.tables if t["sheet"] == self.names["degrees"])
                    d, degrees = deg["map"][inherit], sheet_ref(self.names["degrees"])
                    src = f"INDEX({degrees}!${d}${deg['start']}:${d}${deg['end']},MATCH($C{r},DegreeIDs,0))"
                    unusable = f'{src}="",{is_none(src)}'
                    if x["type"] == "scale":
                        # The degree's numbers do not suit an exam graded with a non-numeric system.
                        mode = f"${m['grading_system']}{r}"
                        degree_mode = src.replace(
                            f"${d}$", f"${deg['map']['exam_grading_system']}$"
                        )
                        unusable += (
                            f",AND(ISNUMBER({src}),{mode}<>{degree_mode},"
                            f"NOT({is_one_of(mode, GRADING_SYSTEMS[:2])}))"
                        )
                    linked = f'IFERROR(IF(OR({unusable}),"",{src}),"")'
                    if r > start:
                        same_mode = (
                            f",${m['grading_system']}{r}=${m['grading_system']}{r - 1}"
                            if x["type"] == "scale"
                            else ""
                        )
                        linked = f'IF(AND($C{r}=$C{r - 1},{prev}<>""{same_mode}),{prev},{linked})'
                    linked = f'IF(OR($B{r}="",$C{r}=""),"",{linked})'
                    if x["type"] == "scale":
                        # Whatever the degree, even before one is chosen.
                        no_scale = is_one_of(mode, NO_SCALE)
                        linked = f'IF(AND($B{r}<>"",{no_scale}),"{NONE_ANSWERS[1]}",{linked})'
                    s.put(f"{c}{r}", [["=" + linked]])
        s.borders(f"A{header}:{last}{end}")
        if "check" in m:
            check_col = m["check"]
            broken = f'ISNUMBER(SEARCH("{WORKBOOK["check"]["broken"]}",${check_col}{start}))'
            for x in cols:
                c = m[x["key"]]
                rng, top = f"{c}{start}:{c}{end}", f"{c}{start}"
                if x["type"] == "formula":
                    s.broken.append(
                        (rng, f"OR(ISERROR({top}),NOT(_xlfn.ISFORMULA({top})),{broken})")
                    )
                    continue
                s.broken.append((rng, f"ISERROR({top})"))
                messages = list(CONDITIONAL_MESSAGES.get(x["key"], []))
                if x.get("req"):
                    messages.append(WORKBOOK["check"]["missing"].format(header=x["h"]))
                if messages:
                    asked = ",".join(
                        f'ISNUMBER(SEARCH("{t.strip()}",${check_col}{start}))' for t in messages
                    )
                    s.conditional.append((rng, f'AND({top}="",OR({asked}))', False))
            c = check_col
            s.conditional.append((f"{c}{start}:{c}{end}", f'{c}{start}<>""', True))
        meta = {"sheet": sheet, "name": name, "start": start, "end": end, "cols": cols, "map": m}
        self.tables.append(meta)
        for i, x in enumerate(cols):
            c = col(i)
            for row, size in ((sample, 10), (hints, 10), (header, 11)):
                value = s.values.get((row, i + 1), "")
                if value:
                    s.heights[row] = max(
                        s.heights[row], wrapped_height(str(value), s.widths[c] * EXCEL_MARGIN, size)
                    )
        status_width = sum(s.widths[col(i)] for i in range(2, 8))
        s.heights[5] = wrapped_height(WORKBOOK["status"]["guide"], status_width)
        s.freeze = 9
        return meta

    def checked_table(
        self,
        section: str,
        name: str,
        cols: list[Column],
        start: int,
        count: int,
        extra: Sequence[Callable[[int, dict[str, str], Callable[[str], str]], str]] = (),
    ) -> dict:
        original = list(cols)
        msg = WORKBOOK["check"]

        def check(r: int, m: dict[str, str], *_: int) -> str:
            def v(key: str) -> str:
                return f"{m[key]}{r}"

            terms = []
            for x in original:
                if not x.get("req"):
                    continue
                missing = f'{v(x["key"])}=""'
                if section == "language_skills" and x["key"] not in ("language", "native"):
                    missing = f'AND({missing},{v("native")}<>"{YES}")'
                if section == "degrees" and x["key"] in ("total_credits", "credits_acquired"):
                    exempt = (
                        f'AND({v("total_credits")}="",{v("credits_acquired")}="",'
                        f'{v("other_details")}<>"")'
                    )
                    missing = f"AND({missing},NOT({exempt}))"
                if section == "exams" and x["key"] == "honours":
                    missing = f'AND({missing},{v("grading_system")}<>"{PASS_FAIL}")'
                if section == "other_activities" and x["key"] == "start_date":
                    missing = f'AND({missing},OR({v("activity_type")}<>"{AWARD}",{v("other_details")}=""))'
                terms.append(f'IF({missing},"{msg["missing"].format(header=x["h"])}","")')
            for x in original:
                key, h = x["key"], x["h"]
                if x["type"] == "date":
                    terms.append(
                        f'IF(AND({v(key)}<>"",NOT(ISNUMBER({v(key)}))),'
                        f'"{msg["invalid_date"].format(header=h)}","")'
                    )
                if x["type"] == "decimal":
                    allowed = f",NOT({is_none(v(key))})" if x.get("none") else ""
                    terms.append(
                        f'IF(AND({v(key)}<>"",NOT(ISNUMBER({v(key)})){allowed}),'
                        f'"{msg["invalid_number"].format(header=h)}","")'
                    )
                if x["type"] == "list":
                    ref = self.list_ref(x)
                    invalid = f"COUNTIF({ref},{v(key)})=0"
                    if any("\n" in option for option in x["values"]):
                        # LibreOffice range comparisons miss multiline labels; scalar equality works.
                        invalid = (
                            "AND("
                            + ",".join(
                                f"{v(key)}<>INDEX({ref},{i})"
                                for i in range(1, len(x["values"]) + 1)
                            )
                            + ")"
                        )
                    terms.append(
                        f'IF(AND({v(key)}<>"",{invalid}),'
                        f'"{msg["invalid_choice"].format(header=h)}","")'
                    )
            if "other_details" in m:
                terms.append(
                    f'IF(AND(COUNTIF(A{r}:{col(len(original) - 1)}{r},"{OTHER}")>0,'
                    f'{v("other_details")}=""),"{msg["specify_other"]}","")'
                )
            terms += [f(r, m, v) for f in extra]
            # The ID formula names every input of its row and never moves. If its text names other
            # cells, a cut or drag redirected this row's formulas, even where no error shows.
            intact = ",".join(
                f'ISNUMBER(SEARCH("{v(x["key"])}<>",_xlfn.FORMULATEXT(${v("id")})))'
                for x in original
                if x["type"] != "formula"
            )
            return (
                f'=IF(NOT(AND({intact})),"{msg["broken"]}",'
                f'IF({v("id")}="","",{"&".join(terms) if terms else chr(34) * 2}))'
            )

        cols.append(calc({**msg, "key": "check"}, check))
        return self.table(section, name, cols, start, count)

    def declare(self, s: Sheet) -> None:
        status = WORKBOOK["status"]
        s.put("A5", [[status["label"]]])
        s.fmt("A5:B5", v="center")
        s.put("B5", [[status["options"][0]]])
        s.fmt("B5", fill=INPUT)
        s.unlocked.append("B5")
        s.validate("B5", {"type": "list", "f1": self.add_list(status["options"])})
        s.conditional.append(("B5", f'OR(B5="",B5="{status["options"][0]}")', False))
        s.merge("C5:H5")
        s.put("C5", [[status["guide"]]])
        s.fmt("C5:H5", fill=GUIDE, wrap=True, v="center")

    def legends(self) -> None:
        for section, field in [
            ("legend_degree_types", "degree_classes"),
            ("legend_exam_types", "exam_sectors"),
        ]:
            legend = STRINGS[section]
            s = self.sheets[self.names[section]]
            groups = self.config[field]
            # Without former codes (degree classes), their column is left out.
            has_former = any(c.get("former") for g in groups for c in g["codes"])
            keys = [k for k in legend["headers"] if k != "former" or has_former]
            last = col(len(keys) - 1)
            heading(s, legend["title"], legend["note"], last)

            def names(code: dict[str, Any], language: str, formerly: str) -> str:
                """The current name, then any former names that differ from it."""
                current = code[language]
                old = [f[language] for f in code.get("former", []) if f[language] != current]
                return current + (f"\n({formerly} {'; '.join(old)})" if old else "")

            # One row per code: whichever keyword applicants find, its type is beside it.
            rows = [
                {
                    "type": g["name"],
                    "codes": c["code"].replace(", ", "\n"),
                    "former": "\n".join(f["code"] for f in c.get("former", [])),
                    "english": names(c, "en", legend["formerly"]),
                    "italian": names(c, "it", legend["formerly"]),
                    "guide": c["description"],
                }
                for g in groups
                for c in g["codes"]
            ]
            rows.append({"type": OTHER, "guide": legend["other_guide"]})
            table = [[row.get(k, "") for k in keys] for row in rows]
            n = len(table)
            s.put("A6", [[legend["headers"][k] for k in keys]])
            s.put("A7", table)
            if has_former:  # exam types: one merged cell per type
                r = 7
                for g in groups:
                    end = r + len(g["codes"]) - 1
                    if end > r:
                        s.put(f"A{r + 1}", [[None]] * (end - r))
                        s.merge(f"A{r}:A{end}")
                    r = end + 1
            s.fmt(f"A6:{last}{6 + n}", font={"name": "Arial", "size": 11}, wrap=True, v="center")
            s.fmt(f"A6:{last}6", fill=HEADER, font={"bold": True, "color": "FFFFFF"}, height=34)
            s.fmt(f"A7:A{6 + n}", font={"bold": True})
            widths = {
                "type": 25,
                "codes": 15,
                "former": 13,
                "english": 34,
                "italian": 34,
            }
            widths["guide"] = FULL_WIDTH - sum(widths[k] for k in keys if k != "guide")
            s.widths.update({col(i): widths[k] for i, k in enumerate(keys)})
            for r, row in enumerate(table, 7):
                # Slightly narrower than the column, as a margin against clipped lines.
                height = max(wrapped_height(v, s.widths[col(j)] * 0.93) for j, v in enumerate(row))
                s.fmt(f"A{r}:{last}{r}", height=max(27, height))
            s.fmt(f"{last}7:{last}{6 + n}", fill=GUIDE)
            s.borders(f"A6:{last}{6 + n}")
            s.merge(f"A{9 + n}:{last}{10 + n}")
            s.put(f"A{9 + n}", [[legend["source"]]])
            s.fmt(f"A{9 + n}:{last}{10 + n}", wrap=True)
            s.freeze = 6

    def personal(self) -> None:
        details = INSTRUCTIONS["applicant_details"]
        head = details["headers"]
        p = self.sheets[APPLICANT_INFO]
        p.widths.update(A=26, B=32, C=15, D=17, E=32, F=21, G=21, H=21)
        heading(p, STRINGS["applicant_info"]["title"], STRINGS["applicant_info"]["note"])
        p.merge("A5:H5")
        p.put("A5", [[details["title"]]])
        p.fmt("A5:H5", font={"bold": True, "size": 14}, height=25)
        p.put(
            "A7", [[head["field"], head["answer"], head["guidance"], None, None, head["example"]]]
        )
        p.put("A8", [[x[0], None, x[2], None, None, x[1]] for x in PERSONAL])
        for r in range(7, 13):
            p.merge(f"C{r}:E{r}")
            p.merge(f"F{r}:H{r}")
        p.fmt(
            "A7:H12",
            font={"name": "Arial", "size": 11, "color": TEXT},
            wrap=True,
            v="center",
        )
        guidance_width = sum(p.widths[c] for c in "CDE")
        for r in range(7, 13):
            p.heights[r] = (
                max(31, wrapped_height(PERSONAL[r - PERSONAL_START][2], guidance_width))
                if r >= PERSONAL_START
                else 24
            )
        p.fmt("A7:H7", fill=HEADER, font={"bold": True, "color": "FFFFFF"})
        p.fmt("B8:B12", fill=INPUT, numfmt="@")
        p.unlocked.append("B8:B12")
        p.fmt("C8:E12", fill=GUIDE)
        p.fmt("F8:H12", fill=EXAMPLE)
        p.borders("A7:H12")
        for r, (key, field) in enumerate(details["fields"].items(), PERSONAL_START):
            if key == "birth_date":
                p.fmt(f"B{r}", numfmt="yyyy-mm-dd", h="center")
                p.validate(f"B{r}", DATE_RULE, field["hint"])
            elif key == "citizenship":
                p.validate(
                    f"B{r}", {"type": "list", "f1": self.add_list(self.countries)}, field["hint"]
                )
        reference = details["reference_date"]
        p.put("A14", [[reference["label"]]])
        p.merge("C14:H15")
        p.put("C14", [[reference["hint"]]])
        p.fmt("A14:B14", v="center", height=20)
        p.fmt("B14", h="center")
        p.fmt("C14:H15", fill=GUIDE, wrap=True, v="center")
        p.fmt("B14", fill=INPUT, numfmt="yyyy-mm-dd")
        p.unlocked.append("B14")
        p.validate("B14", DATE_RULE, reference["hint"])

    def degrees_and_exams(self) -> None:
        sh, names = self.sheets, self.names
        degrees, exams = STRINGS["degrees"], STRINGS["exams"]
        dc = degrees["checks"]
        unavailable, creditless = degrees["hours_answers"]
        heading(sh[names["degrees"]], degrees["title"], degrees["note"])
        self.declare(sh[names["degrees"]])
        spec = specs("degrees")
        degree_types = self.clusters("degree_classes")
        deg = [
            id_column(spec, "D"),
            text(spec("degree_title"), True),
            choice(spec("qualification_level"), True),
            text(spec("institution"), True),
            date(spec("enrolment_date"), True),
            choice(spec("status"), True),
            date(spec("graduation_date")),
            date(spec("expected_graduation")),
            num(spec("formal_duration"), True),
            calc(
                spec("actual_duration"),
                lambda r, *_: (
                    f'=IF(OR(E{r}="",F{r}<>"{GRADUATED}",G{r}="",G{r}<E{r}),"",ROUND((G{r}-E{r})/30.4375,1))'
                ),
            ),
            choice(spec("degree_type"), True, degree_types),
            text(spec("hours_per_credit"), True),
            num(spec("total_credits"), True),
            num(spec("credits_acquired"), True),
            *(
                {**num(spec(k), True), "none": True}
                for k in (
                    "overall_grade",
                    "overall_scale_minimum",
                    "overall_pass_threshold",
                    "overall_scale_maximum",
                )
            ),
            choice(spec("exam_grading_system"), True, [*GRADING_SYSTEMS, NONE_ANSWERS[0]]),
            column(spec("exam_scale_minimum"), "scale", True),
            column(spec("exam_pass_threshold"), "scale", True),
            column(spec("exam_scale_maximum"), "scale", True),
            text(spec("other_details")),
        ]
        exam_scale = ("exam_scale_minimum", "exam_pass_threshold", "exam_scale_maximum")
        degree_meta = self.checked_table(
            "degrees",
            "Degrees",
            deg,
            10,
            DEGREE_ROWS,
            [
                lambda r, m, v: (
                    f'IF(AND({v("status")}="{GRADUATED}",{v("graduation_date")}=""),"{dc["graduation_date"]}","")'
                ),
                lambda r, m, v: (
                    f'IF(AND({v("status")}="{GRADUATING}",{v("expected_graduation")}=""),"{dc["expected_graduation"]}","")'
                ),
                lambda r, m, v: (
                    f'IF(AND({v("graduation_date")}<>"",{v("graduation_date")}<{v("enrolment_date")}),"{dc["graduation_before_enrolment"]}","")'
                ),
                lambda r, m, v: (
                    f'IF(AND({v("hours_per_credit")}<>"",{v("hours_per_credit")}<>"{unavailable}",'
                    f'{v("hours_per_credit")}<>"{creditless}",'
                    f"OR(NOT(ISNUMBER({v('hours_per_credit')})),{v('hours_per_credit')}<0)),"
                    f'"{dc["hours_per_credit"]}","")'
                ),
                lambda r, m, v: self.overall_grade_check(v),
                # Blank bounds are already reported as missing.
                lambda r, m, v: scale_kind_check(
                    v("exam_grading_system"), [v(k) for k in exam_scale], "TRUE"
                ),
            ],
        )
        for field in exam_scale:
            c, check_col = degree_meta["map"][field], degree_meta["map"]["check"]
            asked = ",".join(
                f'ISNUMBER(SEARCH("{exams["checks"][k].strip()}",${check_col}10))'
                for k in ("scale_text", "scale_none")
            )
            sh[names["degrees"]].conditional.append(
                (f"{c}10:{c}{LAST_DEGREE}", f"OR({asked})", False)
            )
        spec = specs("exams")
        degree_ids = choice(spec("degree_id"), True)
        degree_ids["ref"] = "DegreeIDs"
        degree_sheet = sheet_ref(names["degrees"])
        exam = [
            id_column(spec, "EX"),
            text(spec("exam_title"), True),
            degree_ids,
            date(spec("exam_date")),
            num(spec("credits"), True),
            calc(
                spec("hours_per_credit"),
                lambda r, *_: (
                    f'=IF(OR(B{r}="",C{r}=""),"",IFERROR(IF(INDEX({degree_sheet}!$L$10:$L${LAST_DEGREE},MATCH(C{r},DegreeIDs,0))="","",INDEX({degree_sheet}!$L$10:$L${LAST_DEGREE},MATCH(C{r},DegreeIDs,0))),""))'
                ),
            ),
            choice(spec("grading_system"), True),
            text(spec("grade"), True),
            # Always required, but what they must hold depends on the grading system.
            column(spec("scale_minimum"), "scale", False, mark=True),
            column(spec("pass_threshold"), "scale", False, mark=True),
            column(spec("scale_maximum"), "scale", False, mark=True),
            {
                **choice(spec("honours"), True),
                "default": lambda r, m: (
                    f'IF({m["grading_system"]}{r}="{PASS_FAIL}","{NONE_ANSWERS[1]}","{NO}")'
                ),
            },
            choice(spec("exam_type"), True, self.clusters("exam_sectors")),
            text(spec("other_details")),
        ]
        heading(sh[names["exams"]], exams["title"], exams["note"])
        title_note(sh[names["exams"]], exams["italian_degrees"])
        self.declare(sh[names["exams"]])
        exam_meta = self.checked_table(
            "exams",
            "Exams",
            exam,
            10,
            200,
            [
                lambda r, m, v: (
                    f'IF(COUNTIF(DegreeIDs,{v("degree_id")})<>1,"{exams["checks"]["unknown_degree"]}",'
                    f'IF(COUNTIFS(DegreeIDs,{v("degree_id")},{degree_sheet}!$B$10:$B${LAST_DEGREE},"")>0,'
                    f'"{exams["checks"]["untitled_degree"]}",""))'
                ),
                lambda r, m, v: self.grading_check(v),
            ],
        )

        for field in ("grade", "scale_minimum", "pass_threshold", "scale_maximum"):
            c = exam_meta["map"][field]
            check_col = exam_meta["map"]["check"]
            message = exams["highlight"]["grade" if field == "grade" else "scale"]
            sh[names["exams"]].conditional.append(
                (f"{c}10:{c}209", f'ISNUMBER(SEARCH("{message}",${check_col}10))', False)
            )

    @staticmethod
    def grading_check(v: Callable[[str], str]) -> str:
        msg, grades = STRINGS["exams"]["checks"], STRINGS["exams"]["grades"]
        higher, lower, pass_fail, letter, attendance, _ = GRADING_SYSTEMS
        system, grade = v("grading_system"), v("grade")
        low, threshold, high = (v(k) for k in ("scale_minimum", "pass_threshold", "scale_maximum"))
        numeric = f'OR({system}="{higher}",{system}="{lower}")'
        bounds = f"AND(ISNUMBER({low}),ISNUMBER({high}))"
        complete = f"AND({bounds},ISNUMBER({threshold}))"
        # Where lower is better, a scale may be written from worst to best, e.g. 7 to 1.
        least, most = f"MIN({low},{high})", f"MAX({low},{high})"
        reversed_ = f'AND({low}>{high},{system}="{higher}")'
        terms = [
            f'IF({numeric},IF({complete},IF(OR({low}={high},{reversed_},{threshold}<{least},{threshold}>{most}),"{msg["invalid_scale"]}",""),"{msg["incomplete_scale"]}"),"")',
            f'IF(AND({numeric},{grade}<>""),IF(ISNUMBER({grade}),IF({bounds},IF(OR({grade}<{least},{grade}>{most}),"{msg["grade_outside"]}",""),""),"{msg["grade_numeric"]}"),"")',
            f'IF(AND({system}="{pass_fail}",{grade}<>"",{grade}<>"{grades["pass"]}",{grade}<>"{grades["fail"]}"),"{msg["grade_pass"]}","")',
            f'IF(AND({system}="{attendance}",{grade}<>"",{grade}<>"{grades["attended"]}"),"{msg["grade_attended"]}","")',
            f'IF(AND({system}="{letter}",{grade}<>"",OR(NOT(ISTEXT({grade})),IFERROR(ISNUMBER(VALUE({grade})),FALSE))),"{msg["grade_letter"]}","")',
            scale_kind_check(system, (low, threshold, high), "FALSE"),
        ]
        return "&".join(terms)

    @staticmethod
    def overall_grade_check(v: Callable[[str], str]) -> str:
        msg = STRINGS["degrees"]["checks"]
        grade = v("overall_grade")
        low, threshold, high = (
            v(k)
            for k in ("overall_scale_minimum", "overall_pass_threshold", "overall_scale_maximum")
        )
        complete = f'AND(ISNUMBER({low}),ISNUMBER({high}),{low}<>"",{high}<>"")'
        # As for exams, a scale where lower is better may be written from worst to best.
        least, most = f"MIN({low},{high})", f"MAX({low},{high})"
        reversed_ = f'AND({low}>{high},{v("exam_grading_system")}<>"{GRADING_SYSTEMS[1]}")'
        return (
            f'IF(OR({grade}="",{is_none(grade)}),"",'
            f'IF({v("other_details")}="","{msg["overall_measure"]}","")&'
            f'IF({complete},IF(OR({low}={high},{reversed_}),"{msg["overall_scale_invalid"]}",'
            f'IF(OR({grade}<{least},{grade}>{most}),"{msg["overall_outside"]}","")),"{msg["overall_scale_incomplete"]}")&'
            f'IF(AND({complete},{threshold}<>"",ISNUMBER({threshold})),IF(OR({threshold}<{least},{threshold}>{most}),"{msg["overall_threshold_invalid"]}",""),""))'
        )

    @staticmethod
    def score_scale_check(v: Callable[[str], str]) -> str:
        scale = v("score_scale")

        def number(part: str) -> str:
            # Text bounds may use a dot or a comma, whatever the application's locale is.
            return f'_xlfn.NUMBERVALUE(SUBSTITUTE({part},",","."),"."," ")'

        split = f'FIND("-",{scale})'
        low = number(f"LEFT({scale},{split}-1)")
        high = number(f"MID({scale},{split}+1,LEN({scale}))")
        valid = f'IFERROR(AND(LEN({scale})-LEN(SUBSTITUTE({scale},"-",""))=1,LEN(TRIM(LEFT({scale},{split}-1)))>0,LEN(TRIM(MID({scale},{split}+1,LEN({scale}))))>0,{low}<{high}),FALSE)'
        message = STRINGS["language_skills"]["checks"]["score_scale"]
        return f'IF(OR({scale}<>"",{v("score")}<>""),IF({valid},"","{message}"),"")'

    def activities(self) -> None:
        sh, names = self.sheets, self.names

        def period_checks(section: str) -> list[Callable[[int, dict[str, str], Any], str]]:
            msg = STRINGS[section]["checks"]
            checks: list[Callable[[int, dict[str, str], Any], str]] = [
                lambda r, m, v: (
                    f'IF(AND({v("ongoing")}="{NO}",{v("end_date")}=""),"{msg["end_date"]}","")'
                ),
                lambda r, m, v: (
                    f'IF(AND({v("ongoing")}="{YES}",{v("end_date")}<>""),"{msg["ongoing_end_date"]}","")'
                ),
                lambda r, m, v: (
                    f'IF(AND({v("end_date")}<>"",{v("end_date")}<{v("start_date")}),"{msg["end_before_start"]}","")'
                ),
                lambda r, m, v: (
                    f'IF({REFERENCE}="","{msg["reference_date"]}",IF({v("start_date")}>{REFERENCE},"{msg["after_reference"]}",""))'
                ),
            ]
            if section == "other_activities":
                checks[0] = lambda r, m, v: (
                    f'IF(AND({v("activity_type")}<>"{AWARD}",'
                    f'{v("ongoing")}="{NO}",{v("end_date")}=""),"{msg["end_date"]}","")'
                )
            return checks

        def duration(r: int, m: dict[str, str], *_: int) -> str:
            s, e, o = f"{m['start_date']}{r}", f"{m['end_date']}{r}", f"{m['ongoing']}{r}"
            until = f'MIN(IF({o}="{YES}",{REFERENCE},{e}),{REFERENCE})'
            return (
                f'=IF(OR({s}="",{REFERENCE}="",{o}="",AND({o}="{NO}",{e}="")),"",'
                f'IF({until}<{s},"",ROUND(({until}-{s}+1)/30.4375,1)))'
            )

        def period(spec: Callable[[str], dict[str, Any]]) -> list[Column]:
            return [
                date(spec("start_date"), True),
                date(spec("end_date")),
                choice(spec("ongoing"), True),
                calc(spec("duration"), duration),
            ]

        def sheet(section: str) -> Sheet:
            s = sh[names[section]]
            heading(s, STRINGS[section]["title"], STRINGS[section]["note"])
            return s

        spec = specs("work_experience")
        work = [
            id_column(spec, "W"),
            text(spec("position"), True),
            text(spec("employer"), True),
            self.country(spec("country")),
            text(spec("city"), True),
            *period(spec),
            choice(spec("activity_type"), True),
            num(spec("hours_per_week"), True),
            text(spec("relevance"), True),
            text(spec("other_details")),
        ]
        self.declare(sheet("work_experience"))
        self.checked_table(
            "work_experience", "Work", work, 10, 30, period_checks("work_experience")
        )

        if self.language_sheet in sh:
            lang = STRINGS["language_skills"]
            spec = specs("language_skills")
            english = self.language_sheet == lang["english_name"]
            self_assessment = self.config["programme"].get("language_self_assessment", True)
            language = choice(spec("language"), True)
            if english:
                language["values"] = ["English"]
                language["hint"] = lang["columns"]["language"]["english_hint"]
            skills = lang["columns"]["self_assessment"]
            languages = [
                id_column(spec, "L"),
                language,
                choice(spec("native"), True),
                choice(spec("certified_cefr"), True),
                *[
                    choice(
                        {
                            **skills,
                            "key": f"{skill.lower()}_self_assessment",
                            "header": skills["header"].format(skill=skill),
                        },
                        True,
                    )
                    for skill in skills["skills"]
                    if self_assessment
                ],
                choice(spec("evidence_route"), True),
                choice(spec("certificate_type")),
                text(spec("issuer")),
                date(spec("certificate_date")),
                num(spec("score")),
                text(spec("score_scale")),
                text(spec("other_details")),
            ]
            notes = lang["notes"]
            heading(
                sh[self.language_sheet],
                self.language_sheet,
                notes["english" if english else "all"]
                + (notes["self_assessment"] if self_assessment else "")
                + notes["evidence"],
            )
            self.declare(sh[self.language_sheet])
            certificate = lang["columns"]["evidence_route"]["options"][0]
            self.checked_table(
                "language_skills",
                "Languages",
                languages,
                10,
                20,
                [
                    lambda r, m, v: self.score_scale_check(v),
                    lambda r, m, v: (
                        f'IF(AND({v("evidence_route")}="{certificate}",OR({v("certificate_type")}="",{v("certificate_type")}="{NOT_APPLICABLE}",{v("issuer")}="",{v("certificate_date")}="")),"{lang["checks"]["certificate"]}","")'
                    ),
                ],
            )

        abroad_strings = STRINGS["experiences_abroad"]
        spec = specs("experiences_abroad")
        abroad = [
            id_column(spec, "AB"),
            choice(spec("experience_type"), True),
            text(spec("host_organisation"), True),
            self.country(spec("host_country")),
            text(spec("host_city"), True),
            choice(spec("participation"), True),
            *period(spec),
            text(spec("relevance"), True),
            text(spec("other_details")),
        ]
        ab = sheet("experiences_abroad")
        title_note(ab, abroad_strings["home_country"])
        self.declare(ab)
        remote = abroad_strings["columns"]["participation"]["remote"]
        self.checked_table(
            "experiences_abroad",
            "Abroad",
            abroad,
            10,
            30,
            [
                *period_checks("experiences_abroad"),
                lambda r, m, v: (
                    f'IF({v("participation")}="{remote}","{abroad_strings["checks"]["remote"]}","")'
                ),
            ],
        )

        spec = specs("training")
        training = [
            id_column(spec, "T"),
            text(spec("activity_title"), True),
            choice(spec("activity_type"), True),
            text(spec("institution"), True),
            self.country(spec("country")),
            *period(spec),
            num(spec("total_hours"), True),
            choice(spec("completion"), True),
            choice(spec("part_of_degree"), True),
            text(spec("relevance"), True),
            text(spec("other_details")),
        ]
        self.declare(sheet("training"))
        self.checked_table("training", "Training", training, 10, 30, period_checks("training"))

        spec = specs("other_activities")
        others = [
            id_column(spec, "O"),
            text(spec("activity_title"), True),
            choice(spec("activity_type"), True),
            text(spec("organisation"), True),
            self.country(spec("country")),
            *period(spec),
            num(spec("total_hours")),
            text(spec("relevance"), True),
            text(spec("other_details")),
        ]
        self.declare(sheet("other_activities"))
        self.checked_table(
            "other_activities", "OtherActivities", others, 10, 30, period_checks("other_activities")
        )

    def lists_sheet(self) -> None:
        # Hidden, read-only option lists backing the dropdowns.
        s = self.sheets[self.names["lists"]]
        for i, values in enumerate(self.lists):
            s.put(f"{col(i)}1", [[v] for v in values])
            s.widths[col(i)] = 34

    def summary(self) -> None:
        info = self.sheets[APPLICANT_INFO]
        summary = INSTRUCTIONS["summary"]
        head, applicant, checks = summary["headers"], summary["applicant_row"], summary["checks"]
        not_started, provided, none = WORKBOOK["status"]["options"]
        header = SUMMARY_HEADER
        first = header + 1
        info.merge(f"A{header - 2}:H{header - 2}")
        info.put(f"A{header - 2}", [[summary["title"]]])
        info.fmt(f"A{header - 2}:H{header - 2}", font={"bold": True, "size": 14}, height=25)
        info.put(
            f"A{header}",
            [[head["section"], head["status"], head["rows"], head["warnings"], head["check"]]],
        )
        info.fmt(
            f"A{header}:H{header}",
            fill=HEADER,
            font={"color": "FFFFFF", "bold": True},
            wrap=True,
            v="center",
            height=30,
        )
        last_personal = PERSONAL_START + len(PERSONAL) - 1
        missing = "+".join(f'IF(B{r}="",1,0)' for r in range(PERSONAL_START, last_personal + 1))
        info.put(
            f"A{first}",
            [
                [
                    applicant["section"],
                    applicant["status"],
                    f"=COUNTA(B{PERSONAL_START}:B{last_personal})",
                    f'=IF({PERSONAL_CHECK_CELL}="",0,1)',
                    f'=IF({missing}>0,"{applicant["missing"]}","")',
                ]
            ],
        )
        info.conditional.append((f"E{first}:H{first}", f'E{first}<>""', False))
        categories = list(dict.fromkeys(t["sheet"] for t in self.tables))
        for i, n in enumerate(categories):
            r = first + 1 + i
            ts = [t for t in self.tables if t["sheet"] == n]
            rows = "+".join(
                f"SUMPRODUCT(--IFERROR('{n}'!A{t['start']}:A{t['end']}<>\"\",FALSE))" for t in ts
            )
            warnings = "+".join(
                f"SUMPRODUCT(--IFERROR('{n}'!{t['map']['check']}{t['start']}:"
                f'{t["map"]["check"]}{t["end"]}<>"",FALSE))'
                for t in ts
            )
            failures = "+".join(
                f"SUMPRODUCT(--ISERROR('{n}'!A{t['start']}:{t['map']['check']}{t['end']}))"
                for t in ts
            )
            status_actions = (
                (f'B{r}="{not_started}"', checks["not_started"]),
                (f'AND(B{r}="{none}",C{r}>0)', checks["none_conflicts"]),
                (f'AND(B{r}="{provided}",C{r}=0)', checks["provided_empty"]),
            )
            failed = f"({failures})>0"
            action = f"OR(D{r}>0,{failed})"
            warning = (
                f'IF(D{r}>0,"{checks["warnings"]}"&IF({failed},CHAR(10),""),"")'
                f'&IF({failed},"{checks["formula_error"]}","")'
            )
            check = (
                "="
                + "".join(
                    f'IF({condition},"{message}"&IF({action},CHAR(10)&({warning}),""),'
                    for condition, message in status_actions
                )
                + f'IF({action},{warning},"{checks["ok"]}")'
                + ")" * len(status_actions)
            )
            # Excel evaluates IFERROR over a range inside SUMPRODUCT only in array formulas.
            counts = [ArrayFormula(f"{c}{r}", "=" + f) for c, f in (("C", rows), ("D", warnings))]
            info.put(f"A{r}", [[section_link(n), f"='{n}'!B5", *counts, check]])
        last = first + len(categories)
        ok = f'AND($E{first + 1}<>"",$E{first + 1}<>"{checks["ok"]}")'
        info.conditional.append((f"E{first + 1}:H{last}", ok, False))
        for r in range(header, last + 1):
            info.merge(f"E{r}:H{r}")
        info.fmt(
            f"A{first}:H{last}",
            font={"name": "Arial", "size": 11},
            wrap=True,
            v="center",
            height=32,
        )
        info.fmt(f"C{first}:D{last}", h="center")
        # Allow a status message plus both warning messages, including explicit line breaks.
        combined_height = max(
            wrapped_height(
                "\n".join((checks[key], checks["warnings"], checks["formula_error"])),
                sum(info.widths[c] for c in "EFGH"),
            )
            for key in ("not_started", "none_conflicts", "provided_empty")
        )
        for i, n in enumerate(categories, first + 1):
            tab = self.sheets[n].tab
            info.fmt(
                f"A{i}",
                fill=tab,
                font={"bold": True, "color": readable(tab), "underline": "single"},
                height=combined_height,
            )
        info.borders(f"A{header}:H{last}")

    def instructions(self) -> None:
        ins = self.sheets[self.names["instructions"]]
        heading(ins, INSTRUCTIONS["title"], INSTRUCTIONS["note"], end="I")
        # A: step titles; B-E: step texts, always merged; F-I: links to sheets. B-E differ in width
        # so that the colour legend can split the whole table into five similar parts.
        ins.widths.update(A=23, B=14, C=37, D=37, E=22, F=13, G=13, H=13, I=13)
        for row, title in (
            (6, INSTRUCTIONS["colours_title"]),
            (STEPS_HEADER, INSTRUCTIONS["steps_title"]),
        ):
            ref = f"A{row}:{'I' if row == 6 else 'E'}{row}"
            ins.merge(ref)
            ins.put(f"A{row}", [[title]])
            ins.fmt(
                ref,
                fill=HEADER,
                font={"bold": True, "size": 14, "color": "FFFFFF"},
                height=25,
            )
        top = 7
        for (c, end), (key, fill, color) in zip(
            (("A", "B"), ("C", "C"), ("D", "D"), ("E", "F"), ("G", "I")),
            (
                ("input", INPUT, TEXT),
                ("guidance", GUIDE, MUTED),
                ("example", EXAMPLE, MUTED),
                ("formula", FORMULA, TEXT),
                ("review", ERROR_FILL, ERROR_TEXT),
            ),
        ):
            label = INSTRUCTIONS["colours"][key]
            ref = f"{c}{top}:{end}{top}"
            if c != end:
                ins.merge(ref)
            width = sum(ins.widths[x] for x in "ABCDEFGHI" if c <= x <= end)
            ins.put(f"{c}{top}", [[label]])
            ins.fmt(
                ref,
                fill=fill,
                font={"name": "Arial", "size": 10, "color": color},
                h="center",
                v="center",
                wrap=True,
                height=max(ins.heights.get(top, 0), wrapped_height(label, width, 10)),
            )
        ins.borders(f"A{top}:I{top}")
        top = STEPS_HEADER
        title_width = ins.widths["A"] - 2
        text_width = sum(ins.widths[c] for c in "BCDE")
        steps = self.steps
        for i, step in enumerate(steps, 1):
            title = f"{i}. {step['title']}"
            text = step["text"].replace("{topics}", ", ".join(self.config["programme"]["topics"]))
            r = top + i
            ins.merge(f"B{r}:E{r}")
            ins.put(f"A{r}", [[title, text]])
            ins.fmt(
                f"A{r}:E{r}",
                font={"name": "Arial", "size": 10, "color": TEXT},
                wrap=True,
                v="center",
                height=max(
                    wrapped_height(title, title_width, 10), wrapped_height(text, text_width, 10)
                ),
            )
            ins.fmt(f"A{r}", font={"bold": True})
        ins.borders(f"A{top + 1}:E{top + len(steps)}")

    def instruction_links(self) -> None:
        """On each sheet, one link per instruction step that lists it."""
        for section, name in self.names.items():
            if name not in self.sheets:
                continue
            steps = [
                (STEPS_HEADER + i, step["title"])
                for i, step in enumerate(self.steps, 1)
                if section in step.get("sheets", [])
            ]
            if not steps:
                continue
            s, row = self.sheets[name], 5 if name in LEGENDS else 6
            font = {"name": "Arial", "size": 10, "color": TEXT}
            s.put(f"B{row}", [[WORKBOOK["instruction_links"]["label"]]])
            s.fmt(f"B{row}", font=font, h="right")
            for i, (step_row, title) in enumerate(steps, 2):
                ref = f"{col(i)}{row}"
                s.put(ref, [[f"B{step_row}"]])
                s.fmt(ref, font={**font, "color": LINK, "underline": "single"}, h="center")
                s.links.append((ref, f"'{self.names['instructions']}'!B{step_row}", title))

    def mentioned(self, text: str, own: str) -> list[str]:
        """The other sheets a text names, in order of appearance."""
        aliases = {n: n for n in self.sheets if n not in (own, self.names["lists"])}
        if self.language_sheet in self.sheets:
            aliases[WORKBOOK["instruction_links"]["language_sheet"]] = self.language_sheet
        found = re.findall(rf"\b(?:{'|'.join(map(re.escape, aliases))})\b", text)
        return list(dict.fromkeys(aliases[n] for n in found))

    def sheet_links(self) -> None:
        """Link the sheets that texts mention. A cell holds one link, so further ones sit beside."""
        link = {"color": LINK, "underline": "single"}
        ins = self.sheets[self.names["instructions"]]
        ins.links.append(("A3", f"'{APPLICANT_INFO}'!A1", APPLICANT_INFO))
        for r in range(STEPS_HEADER + 1, STEPS_HEADER + 1 + len(self.steps)):
            for i, name in enumerate(self.mentioned(ins.values[r, 2], ins.name), 5):
                ref = f"{col(i)}{r}"
                ins.put(ref, [[name]])
                ins.fmt(ref, font={"size": 10, **link}, wrap=True, v="center")
                ins.links.append((ref, f"'{name}'!A1", name))
        header = f"F{STEPS_HEADER}:I{STEPS_HEADER}"
        ins.merge(header)
        ins.put(f"F{STEPS_HEADER}", [[WORKBOOK["instruction_links"]["sheets"]]])
        ins.fmt(header, fill=HEADER, font={"bold": True, "color": "FFFFFF"}, h="center", v="center")

        for name in dict.fromkeys(t["sheet"] for t in self.tables):
            s = self.sheets[name]
            for (r, c), text in sorted(s.values.items()):
                if r not in (3, 8) or not isinstance(text, str):
                    continue
                # Row 6 already links to the instructions, so other sheets take precedence.
                targets = sorted(self.mentioned(text, name), key=lambda n: n == ins.name)
                if not targets:
                    continue
                cell = "A1"
                if targets[0] == ins.name:
                    for i, step in enumerate(self.steps, 1):
                        if step["title"] in text:
                            cell = f"B{STEPS_HEADER + i}"
                s.links.append((f"{col(c - 1)}{r}", f"'{targets[0]}'!{cell}", targets[0]))
                if r == 3:
                    free = 1 + max(k for row, k in s.values if row == 6)
                    for i, n in enumerate((t for t in targets[1:] if t != ins.name), free):
                        ref = f"{col(i - 1)}6"
                        s.put(ref, [[n]])
                        s.fmt(ref, font={"name": "Arial", "size": 10, **link}, h="center")
                        s.links.append((ref, f"'{n}'!A1", n))

    def build(self) -> openpyxl.Workbook:
        self.legends()
        self.degrees_and_exams()
        self.activities()
        self.lists_sheet()
        self.instructions()
        self.personal()
        self.summary()
        self.instruction_links()
        self.sheet_links()
        names = [
            *self.lists.values(),
            ("DegreeIDs", f"'{self.names['degrees']}'!$A$10:$A${LAST_DEGREE}"),
        ]
        return self.materialise(names)

    def materialise(self, names: list[tuple[str, str]]) -> openpyxl.Workbook:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)  # type: ignore[arg-type]
        wb._fonts = IndexedList([Font(name="Carlito", sz=11)])  # type: ignore[attr-defined]
        for name, ref in names:
            wb.defined_names[name] = DefinedName(name, attr_text=ref)
        wb.security = WorkbookProtection(lockStructure=True)
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        side = Side(style="thin", color=argb(BORDER))
        for s in self.sheets.values():
            ws = wb.create_sheet(s.name)
            if s.name not in LEGENDS:
                ws.sheet_properties.tabColor = argb(s.tab)
            unlocked = {rc for ref in s.unlocked for rc in cells(ref)}
            for (r, c), st in s.styles.items():
                cell = ws.cell(r, c, s.values.get((r, c)))
                f = st["font"]
                cell.font = Font(
                    name=f["name"],
                    sz=f["size"],
                    b=f["bold"] or None,
                    i=f["italic"] or None,
                    u=f.get("underline"),
                    color=argb(f["color"]) if f.get("color") else None,
                )
                if st["fill"]:
                    cell.fill = PatternFill("solid", fgColor=argb(st["fill"]))
                cell.number_format = st["numfmt"]
                if st["wrap"] or st["h"] or st["v"]:
                    cell.alignment = Alignment(
                        wrap_text=st["wrap"] or None, horizontal=st["h"], vertical=st["v"]
                    )
                if st["border"]:
                    cell.border = Border(
                        **{k: side if k in st["border"] else Side() for k in SIDES}  # type: ignore[arg-type]
                    )
                cell.protection = Protection(locked=(r, c) not in unlocked, hidden=False)
            for ref in s.merges:
                ws.merge_cells(ref)
            for ref, target, tip in s.links:
                ws[ref].hyperlink = Hyperlink(ref=ref, location=target, tooltip=tip[:255])
            for letter, w in s.widths.items():
                ws.column_dimensions[letter].width = w
            for r, h in s.heights.items():
                ws.row_dimensions[r].height = h
            for name, ref, style in s.tables:
                c1, r1, c2, _ = bounds(ref)
                header = [ws.cell(r1, c).value for c in range(c1, c2 + 1)]
                ws.add_table(
                    Table(
                        displayName=name,
                        ref=ref,
                        tableColumns=[TableColumn(id=i, name=n) for i, n in enumerate(header, 1)],
                        tableStyleInfo=TableStyleInfo(
                            name=style, showRowStripes=False, showColumnStripes=False
                        ),
                    )
                )
            for ref, rule, prompt in s.validations:
                ws.add_data_validation(
                    DataValidation(
                        type=rule["type"],
                        operator=rule.get("operator"),
                        formula1=str(rule["f1"]),
                        formula2=str(rule["f2"]) if "f2" in rule else None,
                        sqref=ref,
                        allow_blank=True,
                        showInputMessage=True,
                        showErrorMessage=True,
                        errorStyle="stop",
                        errorTitle=WORKBOOK["errors"]["title"],
                        error=WORKBOOK["errors"]["message"],
                        promptTitle=WORKBOOK["prompts"]["title"],
                        prompt=prompt[:255],
                    )
                )
            # Broken formulas come first, so that no other highlight hides them.
            for ref, formula in s.broken:
                ws.conditional_formatting.add(
                    ref,
                    FormulaRule(
                        formula=[formula],
                        fill=PatternFill("solid", bgColor=argb(ERROR_TEXT)),
                        font=Font(color="FFFFFFFF", b=True),
                    ),
                )
            for ref, formula, bold in s.conditional:
                ws.conditional_formatting.add(
                    ref,
                    FormulaRule(
                        formula=[formula],
                        fill=PatternFill("solid", bgColor=argb(ERROR_FILL)),
                        font=Font(color=argb(ERROR_TEXT), b=bold or None),
                    ),
                )
            view = ws.sheet_view
            view.showGridLines = False
            # Tables need the width; the other sheets are read at full size.
            zoom = 85 if s.tables else 100
            view.zoomScale = view.zoomScaleNormal = zoom
            if s.freeze:
                x = 0 if s.name in FREEZE_ROWS_ONLY else 2
                top = f"{'C' if x else 'A'}{s.freeze + 1}"
                active: Literal["bottomRight", "bottomLeft"] = "bottomRight" if x else "bottomLeft"
                view.pane = Pane(
                    xSplit=x or None,
                    ySplit=s.freeze,
                    topLeftCell=top,
                    activePane=active,
                    state="frozen",
                )
                view.selection = [Selection(pane=active, activeCell=top, sqref=top)]
            else:
                view.selection = [Selection(activeCell="A1", sqref="A1")]
            ws.protection = SheetProtection(
                sheet=True,
                objects=True,
                scenarios=True,
                formatCells=True,
                formatColumns=False,
                formatRows=False,
                insertColumns=True,
                insertRows=True,
                deleteColumns=True,
                deleteRows=True,
                sort=True,
                autoFilter=False,
                selectLockedCells=False,
                selectUnlockedCells=False,
            )
            if s.name == self.names["lists"]:
                ws.sheet_state = "hidden"
        return wb
