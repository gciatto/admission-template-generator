"""Build the blank applicant workbook for one programme.

Python port of the original JavaScript layout builder and its XML post-processor.
It creates a new workbook and never reads application data. tools/generate.py
calls it, then applies the programme's texts, deadline and colours.
"""

from __future__ import annotations

import json
import math
import re
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any, Literal

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo
from openpyxl.worksheet.views import Pane, Selection

FILE_COUNTRIES = Path(__file__).with_name("countries.json")

NAMES = [
    "Instructions",
    "Degrees",
    "Exams",
    "Work experience",
    "Language skills",
    "Experiences abroad",
    "Training",
    "Other activities",
    "Legend - Degree types",
    "Legend - Exam types",
    "Lists",
]
TABS = "334155 7C3AED 9333EA 0F766E C2410C BE185D 4D7C0F A16207 64748B 475569 94A3B8"
INPUT, GUIDE, EXAMPLE, FORMULA, HEADER = "FFF2A6", "DBEAFE", "FCE7F3", "E8EDF2", "23374D"
TEXT, BORDER, ERROR_FILL, ERROR_TEXT = "172033", "AAB6C4", "FCE3E3", "9C1C23"
SIDES = ("left", "right", "top", "bottom")
OTHER_GUIDE = "No listed cluster fits. Explain the subject in Other details."
_REVIEW = "Applicant classifications are subject to committee review."
SOURCE_NOTES = {
    "Legend - Degree types": "Clusters group official Italian degree classes for "
    "self-classification. " + _REVIEW,
    "Legend - Exam types": "Clusters group official Italian subject codes (SSD) for "
    "self-classification. " + _REVIEW,
}
GRADING_SYSTEMS = [
    "Numeric (higher is better)",
    "Numeric (lower is better)",
    "Pass/fail",
    "Letter grade",
    "Attendance only",
    "Other",
]
DEFAULT_PROMPT = "Use the specified format or choose a listed value."
EMPTY_PROMPT = "Choose a listed value or use the specified format."
DATE_RULE = {
    "type": "date",
    "operator": "between",
    "f1": "DATE(1900,1,1)",
    "f2": "DATE(2100,12,31)",
}
YES = ["Yes", "No"]
MONTH_ONLY = "Day unknown: use the 1st of the month and say so in Other details."
LEVEL = ["A1", "A2", "B1", "B2", "C1", "C2", "Not assessed", "Other"]
PERSONAL_START = 8
REFERENCE_CELL = "B14"
PERSONAL_CHECK_CELL = "O8"
REFERENCE = f"'Instructions'!${REFERENCE_CELL[0]}${REFERENCE_CELL[1:]}"
OVERALL_GRADE = "Overall average / final grade"
QUALIFICATIONS = [
    "Bachelor’s degree / first-cycle qualification\n(laurea)",
    "Master’s degree / second-cycle qualification\n(laurea magistrale)",
    "Single-cycle qualification\n(laurea magistrale a ciclo unico)",
]
FREEZE_ROWS_ONLY = {"Instructions", "Legend - Degree types", "Legend - Exam types"}
# Later rows copy these inputs from the previous row (editable yellow defaults).
REPEATED_FIELDS = {
    "Degrees": [
        "Hours per credit",
        "Exam scale minimum",
        "Exam pass threshold",
        "Exam scale maximum",
        "Exam grading system",
    ],
    "Exams": ["Degree ID", "Grading system", "Scale minimum", "Pass threshold", "Scale maximum"],
    "Work experience": ["Country"],
    "Experiences abroad": ["Host country"],
    "Training": ["Country"],
    "Other activities": ["Country"],
}
# Exam grading inputs default to the linked degree's settings when the Degree ID changes.
DEGREE_DEFAULTS = {
    "Grading system": "Exam grading system",
    "Scale minimum": "Exam scale minimum",
    "Pass threshold": "Exam pass threshold",
    "Scale maximum": "Exam scale maximum",
}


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


class Sheet:
    """Accumulates cell styles the way the original authoring API merged them.

    Every touched cell starts from Carlito 11; each format call merges only the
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
        self.unlocked: list[str] = []
        self.freeze = 0

    def style(self, rc: tuple[int, int]) -> dict[str, Any]:
        return self.styles.setdefault(
            rc,
            {
                "font": {"name": "Carlito", "size": 11, "bold": False, "italic": False},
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

    def validate(self, ref: str, rule: dict[str, Any], prompt: str = DEFAULT_PROMPT) -> None:
        self.validations.append((ref, rule, prompt or EMPTY_PROMPT))


def heading(s: Sheet, title: str, note: str, end: str = "H") -> None:
    s.fmt(f"A1:{end}4", font={"name": "Arial", "size": 11, "color": TEXT})
    s.merge(f"A2:{end}2")
    s.put("A2", [[title]])
    s.fmt("A2", font={"name": "Arial", "size": 16, "bold": True, "color": TEXT})
    s.merge(f"A3:{end}4")
    s.put("A3", [[note]])
    s.fmt(f"A3:{end}4", wrap=True, fill=GUIDE, height=16)


# Column definitions: plain dicts mirroring the original builder.
Column = dict[str, Any]
RowFn = Callable[[int, dict[str, str], int, int], str]


def text(h: str, e: Any = "", hint: str = "", req: bool = False) -> Column:
    return {"h": h, "e": e, "hint": hint, "req": req, "type": "text"}


def num(h: str, e: Any = 0, hint: str = "", req: bool = False) -> Column:
    return {"h": h, "e": e, "hint": hint, "req": req, "type": "decimal"}


def date(h: str, e: str = "2025-06-30", hint: str = "", req: bool = False) -> Column:
    return {"h": h, "e": e, "hint": hint, "req": req, "type": "date"}


def choice(h: str, values: list[str], e: Any = None, hint: str = "", req: bool = False) -> Column:
    first = values[0] if values else None
    return {
        "h": h,
        "values": values,
        "e": first if e is None else e,
        "hint": hint,
        "req": req,
        "type": "list",
    }


def calc(h: str, fn: RowFn, hint: str = "Automatic; do not edit") -> Column:
    return {"h": h, "fn": fn, "hint": hint, "type": "formula", "e": "Calculated"}


class Builder:
    def __init__(self, config: dict[str, Any]) -> None:
        """config: a programme validated by tools.generate.load_config."""
        self.sheets = {n: Sheet(n, t) for n, t in zip(NAMES, TABS.split())}
        self.lists: dict[tuple[str, ...], tuple[str, str]] = {}
        self.tables: list[dict[str, Any]] = []
        self.countries = json.loads(FILE_COUNTRIES.read_text(encoding="utf-8")) + ["Other"]
        self.config = config
        mode = config["programme"].get("language_skills", "disabled")
        self.language_sheet = "English proficiency" if mode == "english" else "Language skills"
        if mode == "disabled":
            del self.sheets["Language skills"]
        elif mode == "english":
            self.sheets = {
                self.language_sheet if n == "Language skills" else n: sheet
                for n, sheet in self.sheets.items()
            }
            self.sheets[self.language_sheet].name = self.language_sheet

    def clusters(self, field: str) -> tuple[list[str], str]:
        """Dropdown values and example for a classification: its clusters, then Other."""
        names = [g["name"] for g in self.config[field]] + ["Other"]
        return names, names[0]

    def add_list(self, values: list[str]) -> str:
        key = tuple(values)
        if key not in self.lists:
            c = col(len(self.lists))
            self.sheets["Lists"].put(f"{c}1", [[v] for v in values])
            self.lists[key] = (
                f"Options{len(self.lists) + 1}",
                f"'Lists'!${c}$1:${c}${len(values)}",
            )
        return self.lists[key][0]

    def list_ref(self, x: Column) -> str:
        return x.get("ref") or self.add_list(x["values"])

    def country(self, h: str) -> Column:
        return choice(
            h,
            self.countries,
            "IT — Italy",
            "Online or remote: the country where you were based. Not listed: Other.",
            True,
        )

    def table(self, sheet: str, name: str, cols: list[Column], start: int, count: int) -> dict:
        s = self.sheets[sheet]
        end, last, header = start + count - 1, col(len(cols) - 1), start - 1
        s.fmt(
            f"A{header}:{last}{end}", font={"name": "Arial", "size": 11, "color": TEXT}, height=27
        )
        s.fmt(f"A{start}:{last}{end}", fill=INPUT, v="center", wrap=True)
        s.put(f"A{header}", [[x["h"] + (" *" if x.get("req") else "") for x in cols]])
        s.fmt(
            f"A{header}:{last}{header}",
            fill=HEADER,
            font={"name": "Arial", "size": 11, "bold": True, "color": "FFFFFF"},
            wrap=True,
            h="center",
            v="center",
            height=58,
        )
        s.tables.append((name, f"A{header}:{last}{end}", "TableStyleLight1"))
        sample, hints = start - 3, start - 2
        s.fmt(f"A{sample}:{last}{sample}", numfmt="@")
        s.put(f"A{sample}", [[x["e"] for x in cols]])
        s.fmt(
            f"A{sample}:{last}{sample}",
            fill=EXAMPLE,
            font={"name": "Arial", "size": 10, "italic": True, "color": "334155"},
            wrap=True,
            height=52 if sheet == "Degrees" else 28,
        )
        s.put(f"A{hints}", [[x.get("hint") or "" for x in cols]])
        s.fmt(
            f"A{hints}:{last}{hints}",
            fill=GUIDE,
            font={"name": "Arial", "size": 10, "color": "334155"},
            wrap=True,
            height=44,
        )
        m = {x["h"]: col(i) for i, x in enumerate(cols)}
        for i, x in enumerate(cols):
            c, h = col(i), x["h"]
            rng = f"{c}{start}:{c}{end}"
            s.widths[c] = (
                40
                if "relevant" in h or "description" in h.lower()
                else 32
                if h in ("Degree type", "Exam type")
                else 10
                if h == "ID"
                else 38
                if h == "Check"
                else 14
                if x["type"] == "date"
                else 17
                if x["type"] == "decimal"
                else 22
            )
            if x["type"] == "formula":
                s.fmt(rng, fill=FORMULA)
                for r in range(start, end + 1):
                    s.put(f"{c}{r}", [[x["fn"](r, m, start, end)]])
                continue
            s.unlocked.append(rng)
            if x["type"] == "list":
                s.validate(rng, {"type": "list", "f1": self.list_ref(x)}, x["hint"])
            elif x["type"] == "date":
                s.fmt(rng, numfmt="yyyy-mm-dd")
                s.validate(rng, DATE_RULE, f"{x['hint']} Shown as yyyy-mm-dd.".strip())
            elif x["type"] == "decimal":
                s.fmt(rng, numfmt="0.##")
                low = re.search(
                    r"mark|minimum|threshold|maximum|average|score|GPA", h, re.IGNORECASE
                )
                s.validate(
                    rng,
                    {
                        "type": "decimal",
                        "operator": "between",
                        "f1": -1000000 if low else 0,
                        "f2": 1000000,
                    },
                    x["hint"],
                )
            else:
                s.fmt(rng, numfmt="General" if h == "Grade" else "@")
                limit = 300 if "relevant" in h else 250
                s.validate(
                    rng,
                    {"type": "textLength", "operator": "lessThanOrEqual", "f1": limit},
                    x["hint"],
                )
            if h in REPEATED_FIELDS.get(sheet, []):
                inherit = DEGREE_DEFAULTS.get(h) if sheet == "Exams" else None
                for r in range(start if inherit else start + 1, end + 1):
                    prev = f"{c}{r - 1}"
                    if not inherit:
                        s.put(f"{c}{r}", [[f'=IF(OR($B{r}="",{prev}=""),"",{prev})']])
                        continue
                    # Same degree as the row above: copy it; otherwise load the degree's value.
                    deg = next(t for t in self.tables if t["sheet"] == "Degrees")
                    d = deg["map"][inherit]
                    src = f"INDEX(Degrees!${d}${deg['start']}:${d}${deg['end']},MATCH($C{r},DegreeIDs,0))"
                    linked = f'IFERROR(IF({src}="","",{src}),"")'
                    if r > start:
                        linked = f'IF(AND($C{r}=$C{r - 1},{prev}<>""),{prev},{linked})'
                    s.put(f"{c}{r}", [[f'=IF(OR($B{r}="",$C{r}=""),"",{linked})']])
        s.borders(f"A{header}:{last}{end}")
        if "Check" in m:
            c = m["Check"]
            s.conditional.append((f"{c}{start}:{c}{end}", f'{c}{start}<>""', True))
        meta = {"sheet": sheet, "name": name, "start": start, "end": end, "cols": cols, "map": m}
        self.tables.append(meta)
        for i, x in enumerate(cols):
            c = col(i)
            if x["h"] in (OVERALL_GRADE, "Qualification level"):
                s.widths[c] = 38
            elif x["h"].startswith("Total credits") or x["h"] == "Grading system":
                s.widths[c] = 30
            # Word wrapping wastes space: assume fewer characters per line than the width.
            hint_lines = math.ceil(len(x.get("hint", "")) / max(1, s.widths[c] * 0.85))
            s.heights[start - 2] = max(s.heights[start - 2], hint_lines * 12 + 6)
        s.freeze = 9
        return meta

    def checked_table(
        self,
        sheet: str,
        name: str,
        cols: list[Column],
        start: int,
        count: int,
        extra: Sequence[Callable[[int, dict[str, str], Callable[[str], str]], str]] = (),
    ) -> dict:
        original = list(cols)

        def check(r: int, m: dict[str, str], *_: int) -> str:
            def v(h: str) -> str:
                return f"{m[h]}{r}"

            terms = [
                f'IF({v(x["h"])}="","Missing {x["h"]}; ","")' for x in original if x.get("req")
            ]
            for x in original:
                h = x["h"]
                if x["type"] == "date":
                    terms.append(
                        f'IF(AND({v(h)}<>"",NOT(ISNUMBER({v(h)}))),"Invalid date: {h}; ","")'
                    )
                if x["type"] == "decimal":
                    terms.append(
                        f'IF(AND({v(h)}<>"",NOT(ISNUMBER({v(h)}))),"Invalid number: {h}; ","")'
                    )
                if x["type"] == "list":
                    ref = self.list_ref(x)
                    invalid = f"COUNTIF({ref},{v(h)})=0"
                    if any("\n" in option for option in x["values"]):
                        # LibreOffice range comparisons miss multiline labels; scalar equality works.
                        invalid = (
                            "AND("
                            + ",".join(
                                f"{v(h)}<>INDEX({ref},{i})" for i in range(1, len(x["values"]) + 1)
                            )
                            + ")"
                        )
                    terms.append(f'IF(AND({v(h)}<>"",{invalid}),"Invalid choice: {h}; ","")')
            if "Other details" in m:
                terms.append(
                    f'IF(AND(COUNTIF(A{r}:{col(len(original) - 1)}{r},"Other")>0,'
                    f'{v("Other details")}=""),"Specify Other; ","")'
                )
            if "Start date" in m:
                end = start + count - 1

                def span(h: str) -> str:
                    return f"${m[h]}${start}:${m[h]}${end}"

                until = f'MIN(IF({v("Ongoing?")}="Yes",{REFERENCE},{v("End date")}),{REFERENCE})'
                terms.append(
                    f'IF(AND(ISNUMBER({v("Start date")}),{REFERENCE}<>"",'
                    f'COUNTIFS({span("Start date")},"<="&{until},{span("End date")},'
                    f'">="&{v("Start date")})+COUNTIFS({span("Start date")},"<="&{until},'
                    f'{span("End date")},"",{span("Ongoing?")},"Yes")>1),'
                    f'"Overlapping dates: committee review; ","")'
                )
            terms += [f(r, m, v) for f in extra]
            return f'=IF(B{r}="","",{"&".join(terms) if terms else chr(34) * 2})'

        cols.append(calc("Check", check))
        return self.table(sheet, name, cols, start, count)

    def declare(self, s: Sheet) -> None:
        s.put("A5", [["Status *"]])
        s.put("B5", [["Not started"]])
        s.fmt("B5", fill=INPUT)
        s.unlocked.append("B5")
        s.validate("B5", {"type": "list", "f1": self.add_list(["Not started", "Provided", "None"])})
        s.merge("C5:H5")
        s.put("C5", [["Provided = you entered rows below. None = nothing to declare here."]])
        s.fmt("C5:H5", fill=GUIDE)

    def legends(self) -> None:
        for sheet, groups in [
            ("Legend - Degree types", self.config["degree_classes"]),
            ("Legend - Exam types", self.config["exam_sectors"]),
        ]:
            s = self.sheets[sheet]
            heading(
                s,
                sheet.replace("Legend - ", "[Legend] ") + " — read only",
                "Find the code from your transcript in column B and select that row's type. "
                "Code not listed or no code: choose the closest description. Several codes: the "
                "one with most credits. Use Other only if nothing fits.",
                "E",
            )
            grouped = [
                [
                    g["name"],
                    ", ".join(c["code"] for c in g["codes"]),
                    "; ".join(c["en"] for c in g["codes"]),
                    "; ".join(c["it"] for c in g["codes"]),
                    g["description"],
                ]
                for g in groups
            ]
            grouped.append(["Other", "", "", "", OTHER_GUIDE])
            n = len(grouped)
            s.put(
                "A6",
                [
                    [
                        "Degree type" if sheet == "Legend - Degree types" else "Exam type",
                        "Included Italian codes",
                        "English names",
                        "Italian names",
                        "Plain-language guide",
                    ]
                ],
            )
            s.put("A7", grouped)
            s.fmt(f"A6:E{6 + n}", font={"name": "Arial", "size": 11}, wrap=True, v="center")
            s.fmt("A6:E6", fill=HEADER, font={"bold": True, "color": "FFFFFF"}, height=30)
            s.widths.update(A=31, B=25, C=43, D=43, E=62)
            for i, row in enumerate(grouped):
                # Enough wrapped lines for the longest cell, given each column's width.
                lines = max(
                    math.ceil(len(v) / max(1, s.widths[col(j)] * 1.05)) for j, v in enumerate(row)
                )
                s.fmt(f"A{7 + i}:E{7 + i}", height=max(28, lines * 13 + 6))
            s.fmt(f"E7:E{6 + n}", fill=GUIDE)
            s.borders(f"A6:E{6 + n}")
            s.merge(f"A{9 + n}:E{10 + n}")
            s.put(
                f"A{9 + n}",
                [[SOURCE_NOTES[sheet]]],
            )
            s.fmt(f"A{9 + n}:E{10 + n}", wrap=True)
            s.freeze = 6

    def personal(self) -> None:
        p = self.sheets["Instructions"]
        p.merge("A5:H5")
        p.put("A5", [["Applicant details"]])
        p.fmt("A5:H5", font={"bold": True, "size": 14}, height=25)
        p.put(
            "A7",
            [
                [
                    "Field",
                    "Your answer",
                    "Expected format / guidance",
                    None,
                    None,
                    "Example (do not copy)",
                ]
            ],
        )
        p.put("A8", [[x[0], None, x[2], None, None, x[1]] for x in PERSONAL])
        for r in range(7, 13):
            p.merge(f"C{r}:E{r}")
            p.merge(f"F{r}:H{r}")
        p.fmt(
            "A7:H12",
            font={"name": "Arial", "size": 11, "color": TEXT},
            height=48,
            wrap=True,
            v="center",
        )
        p.fmt("A7:H7", fill=HEADER, font={"bold": True, "color": "FFFFFF"})
        p.fmt("B8:B12", fill=INPUT, numfmt="@")
        p.unlocked.append("B8:B12")
        p.fmt("C8:E12", fill=GUIDE)
        p.fmt("F8:H12", fill=EXAMPLE)
        p.borders("A7:H12")
        for i, (label, _, hint) in enumerate(PERSONAL):
            r = i + PERSONAL_START
            rule: dict[str, Any] = {"type": "textLength", "operator": "lessThanOrEqual", "f1": 250}
            if label == "Birth date *":
                p.fmt(f"B{r}", numfmt="yyyy-mm-dd")
                rule = DATE_RULE
            elif label == "Citizenship *":
                rule = {"type": "list", "f1": self.add_list(self.countries)}
            p.validate(f"B{r}", rule, hint)
        p.put("A14", [["Reference date *"]])
        p.merge("C14:H15")
        p.put("C14", [["Use the application deadline. All ongoing durations stop on this date."]])
        p.fmt("C14:H15", fill=GUIDE, wrap=True)
        p.fmt("B14", fill=INPUT, numfmt="yyyy-mm-dd")
        p.unlocked.append("B14")
        p.validate("B14", DATE_RULE)

    def degrees_and_exams(self) -> None:
        sh = self.sheets
        heading(
            sh["Degrees"],
            "Degrees",
            "One row per degree, including one still in progress. Classify honestly using Legend - "
            "Degree types; the committee will verify types. Overall-grade scales and exam grading "
            "defaults are separate. See Instructions. * = required.",
        )
        self.declare(sh["Degrees"])
        honours = ["Yes", "No", "Not applicable"]
        deg = [
            id_column("D"),
            text(
                "Degree title",
                "BSc Computer Science",
                "Official title as on your certificate; add an English translation if useful.",
                True,
            ),
            choice(
                "Qualification level",
                QUALIFICATIONS,
                hint="Select the cycle, not the subject. See Instructions for examples. "
                "A different qualification (e.g. doctorate): leave blank and explain in Other details.",
            ),
            text("Institution", "Example University", "Official awarding institution.", True),
            date(
                "Enrolment date",
                "2021-09-01",
                "First enrolment in this programme. " + MONTH_ONLY,
                True,
            ),
            choice(
                "Status",
                ["Graduated", "Graduating"],
                "Graduated",
                "Graduated = degree awarded. Graduating = still studying.",
                True,
            ),
            date("Graduation date", "2024-07-15", "Award date. Graduated only."),
            date("Expected graduation", "2027-07-15", "Your best estimate. Graduating only."),
            num(
                "Formal duration (months)",
                36,
                "Official full-time length, not your own time. Italy: laurea 36, magistrale 24, "
                "single-cycle usually 60 or 72. UK taught master’s often 12; US bachelor’s often 48.",
                True,
            ),
            calc(
                "Actual duration (months)",
                lambda r, *_: (
                    f'=IF(OR(E{r}="",F{r}<>"Graduated",G{r}="",G{r}<E{r}),"",ROUND((G{r}-E{r})/30.4375,1))'
                ),
                "Completed only; elapsed days / 30.4375.",
            ),
            choice(
                "Degree type",
                *self.clusters("degree_classes"),
                "See Legend - Degree types: cluster of the class on your certificate (e.g. L-31). "
                "No class stated: closest description.",
                True,
            ),
            num(
                "Hours per credit",
                25,
                "Total study workload per credit. Not stated? Italy (CFU) and ECTS: 25.",
            ),
            num(
                "Total credits in the programme",
                180,
                "Credits needed to graduate, in this degree's own system. Italy: laurea 180, "
                "magistrale 120. No credits (e.g. PhD): leave blank, explain in Other details.",
                True,
            ),
            num(
                "Total credits acquired by the candidate",
                180,
                "Passed or recognised credits so far, including the final exam / thesis if done.",
                True,
            ),
            num(
                OVERALL_GRADE,
                27.5,
                "Italy: weighted exam average in /30, excluding the final thesis mark. Elsewhere: "
                "official overall (C)GPA / average; final degree grade only if no average is available. "
                "Identify the measure and source in Other details; do not convert it.",
            ),
            num(
                "Overall grade scale minimum",
                0,
                "Lowest possible value on the reported overall grade’s scale; not necessarily the exam scale.",
            ),
            num(
                "Overall grade pass threshold",
                18,
                "Minimum passing overall grade (or maximum passing value if lower is better). Unknown: leave blank and explain in Other details.",
            ),
            num(
                "Overall grade scale maximum",
                30,
                "Highest possible value on the reported overall grade’s scale, excluding honours. See Instructions for examples.",
            ),
            num("Exam scale minimum", 0, "Lowest possible exam grade. Italy: 0."),
            num("Exam pass threshold", 18, "Lowest passing grade. Italy: 18."),
            num("Exam scale maximum", 30, "Highest grade, without honours. Italy: 30."),
            choice(
                "Exam grading system",
                GRADING_SYSTEMS,
                GRADING_SYSTEMS[0],
                "How most exams of this degree are graded. Italy: Numeric (higher is better).",
            ),
            text(
                "Other details",
                "Weighted exam average, /30, higher is better; official transcript.",
                "Identify the overall grade measure, source and scale direction. Explain missing values or Other types.",
            ),
        ]
        self.checked_table(
            "Degrees",
            "Degrees",
            deg,
            10,
            8,
            [
                lambda r, m, v: (
                    f'IF(AND({v("Status")}="Graduated",{v("Graduation date")}=""),"Add graduation date; ","")'
                ),
                lambda r, m, v: (
                    f'IF(AND({v("Status")}="Graduating",{v("Expected graduation")}=""),"Add expected graduation; ","")'
                ),
                lambda r, m, v: (
                    f'IF(AND({v("Graduation date")}<>"",{v("Graduation date")}<{v("Enrolment date")}),"Graduation before enrolment; ","")'
                ),
                lambda r, m, v: (
                    f'IF({v("Total credits acquired by the candidate")}>{v("Total credits in the programme")},"Acquired credits exceed total; ","")'
                ),
                lambda r, m, v: (
                    f'IF(AND({v("Hours per credit")}="",{v("Other details")}=""),"Add hours per credit or explain in Other details; ","")'
                ),
                lambda r, m, v: self.overall_grade_check(v),
            ],
        )
        degree_ids = choice(
            "Degree ID",
            [],
            "D001",
            "Select the ID-field code from Degrees (D001 = first degree). Loads its exam grading defaults, not its overall-grade scale.",
            True,
        )
        degree_ids["ref"] = "DegreeIDs"
        exam = [
            id_column("EX"),
            text(
                "Exam title",
                "Algorithms",
                "As on the transcript. Integrated course with one grade: one row.",
                True,
            ),
            degree_ids,
            date(
                "Exam date",
                "2024-06-20",
                "Date the successful exam result was recorded on the transcript. Passed exams only.",
                True,
            ),
            num("Credits", 6, "Course credits in the degree's system (Italy: CFU).", True),
            calc(
                "Hours per credit",
                lambda r, *_: (
                    f'=IF(OR(B{r}="",C{r}=""),"",IFERROR(IF(INDEX(Degrees!$L$10:$L$17,MATCH(C{r},DegreeIDs,0))="","",INDEX(Degrees!$L$10:$L$17,MATCH(C{r},DegreeIDs,0))),""))'
                ),
                "From the linked degree.",
            ),
            choice(
                "Grading system",
                GRADING_SYSTEMS,
                GRADING_SYSTEMS[0],
                "Copied from the linked degree; change it if this exam differs. Numeric needs "
                "minimum, pass and maximum; otherwise leave them blank.",
                True,
            ),
            text(
                "Grade",
                28,
                "Passed exams only. Numeric: the recorded grade (30 e lode: 30, Honours Yes). "
                "Pass/fail: Pass. Attendance only: Attended. Letter/other: as recorded.",
                True,
            ),
            num("Scale minimum", 0, "Lowest possible grade. Italy: 0."),
            num("Pass threshold", 18, "Lowest passing grade. Italy: 18."),
            num("Scale maximum", 30, "Highest grade, without honours. Italy: 30."),
            choice("Honours", honours, "No", "Yes for lode / cum laude / distinction."),
            choice(
                "Exam type",
                *self.clusters("exam_sectors"),
                "See Legend - Exam types: cluster of the SSD on your transcript. Several SSDs: "
                "the one with most credits. None stated: closest description.",
                True,
            ),
            other_details(),
        ]
        heading(
            sh["Exams"],
            "Exams",
            "Passed exams only: ideally all passed exams for every degree; include those relevant "
            "to eligibility and merit. Classify honestly using Legend - Exam types; the committee "
            "will verify classifications. Degree ID-fields load editable exam grading defaults.",
        )
        self.declare(sh["Exams"])
        exam_meta = self.checked_table(
            "Exams",
            "Exams",
            exam,
            10,
            200,
            [
                lambda r, m, v: (
                    f'IF(COUNTIF(Degrees!$A$10:$A$17,{v("Degree ID")})<>1,"Unknown degree ID; ","")'
                ),
                lambda r, m, v: self.grading_check(v),
            ],
        )

        for field in ("Grade", "Scale minimum", "Pass threshold", "Scale maximum"):
            c = exam_meta["map"][field]
            check_col = exam_meta["map"]["Check"]
            message = "Grade" if field == "Grade" else "scale"
            sh["Exams"].conditional.append(
                (f"{c}10:{c}209", f'ISNUMBER(SEARCH("{message}",${check_col}10))', False)
            )

    @staticmethod
    def grading_check(v: Callable[[str], str]) -> str:
        system, grade = v("Grading system"), v("Grade")
        low, threshold, high = (v(h) for h in ("Scale minimum", "Pass threshold", "Scale maximum"))
        numeric = f'OR({system}="{GRADING_SYSTEMS[0]}",{system}="{GRADING_SYSTEMS[1]}")'
        complete = f'AND(ISNUMBER({low}),ISNUMBER({threshold}),ISNUMBER({high}),{low}<>"",{threshold}<>"",{high}<>"")'
        terms = [
            f'IF({numeric},IF({complete},IF(OR({low}>={high},{threshold}<{low},{threshold}>{high}),"Invalid numeric scale; ",""),"Complete numeric scale; "),IF(OR({low}<>"",{threshold}<>"",{high}<>""),"Clear non-numeric scale; ",""))',
            f'IF(AND({numeric},{grade}<>""),IF(ISNUMBER({grade}),IF({complete},IF(OR({grade}<{low},{grade}>{high}),"Grade outside range; ",""),""),"Grade must be numeric; "),"")',
            f'IF(AND({system}="Pass/fail",{grade}<>"",{grade}<>"Pass"),"Passed exams only: grade must be Pass; ","")',
            f'IF(AND({system}="Attendance only",{grade}<>"",{grade}<>"Attended"),"Passed exams only: grade must be Attended; ","")',
            f'IF(AND({system}="Letter grade",{grade}<>"",OR(NOT(ISTEXT({grade})),IFERROR(ISNUMBER(VALUE({grade})),FALSE))),"Grade must be a letter grade; ","")',
            f'IF(AND({numeric},ISNUMBER({grade}),{grade}<>"",{complete}),IF(OR(AND({system}="{GRADING_SYSTEMS[0]}",{grade}<{threshold}),AND({system}="{GRADING_SYSTEMS[1]}",{grade}>{threshold})),"Passed exams only: grade does not meet pass threshold; ",""),"")',
        ]
        return "&".join(terms)

    @staticmethod
    def overall_grade_check(v: Callable[[str], str]) -> str:
        grade = v(OVERALL_GRADE)
        low, threshold, high = (
            v(h)
            for h in (
                "Overall grade scale minimum",
                "Overall grade pass threshold",
                "Overall grade scale maximum",
            )
        )
        complete = f'AND(ISNUMBER({low}),ISNUMBER({high}),{low}<>"",{high}<>"")'
        return (
            f'IF({grade}="","",'
            f'IF({v("Other details")}="","Identify overall grade measure and source in Other details; ","")&'
            f'IF({complete},IF({low}>={high},"Invalid overall grade scale; ",'
            f'IF(OR({grade}<{low},{grade}>{high}),"Overall grade outside range; ","")),"Complete overall grade scale; ")&'
            f'IF(AND({complete},{threshold}<>"",ISNUMBER({threshold})),IF(OR({threshold}<{low},{threshold}>{high}),"Invalid overall grade pass threshold; ",""),""))'
        )

    @staticmethod
    def score_scale_check(v: Callable[[str], str]) -> str:
        scale = v("Score scale")
        split = f'FIND(";",{scale})'
        low = f"VALUE(LEFT({scale},{split}-1))"
        high = f"VALUE(MID({scale},{split}+1,LEN({scale})))"
        valid = f'IFERROR(AND(LEN({scale})-LEN(SUBSTITUTE({scale},";",""))=1,LEN(TRIM(LEFT({scale},{split}-1)))>0,LEN(TRIM(MID({scale},{split}+1,LEN({scale}))))>0,{low}<{high}),FALSE)'
        return f'IF(OR({scale}<>"",{v("Score")}<>""),IF({valid},"","Score scale: enter two increasing numeric bounds separated by ;. "),"")'

    def activities(self) -> None:
        sh = self.sheets
        checks = [
            lambda r, m, v: f'IF(AND({v("Ongoing?")}="No",{v("End date")}=""),"Add end date; ","")',
            lambda r, m, v: (
                f'IF(AND({v("Ongoing?")}="Yes",{v("End date")}<>""),"Ongoing: clear end date; ","")'
            ),
            lambda r, m, v: (
                f'IF(AND({v("End date")}<>"",{v("End date")}<{v("Start date")}),"End before start; ","")'
            ),
            lambda r, m, v: (
                f'IF({REFERENCE}="","Set reference date in Instructions; ",IF({v("Start date")}>{REFERENCE},"Starts after reference date; ",""))'
            ),
        ]

        def duration(r: int, m: dict[str, str], *_: int) -> str:
            s, e, o = f"{m['Start date']}{r}", f"{m['End date']}{r}", f"{m['Ongoing?']}{r}"
            until = f'MIN(IF({o}="Yes",{REFERENCE},{e}),{REFERENCE})'
            return (
                f'=IF(OR({s}="",{REFERENCE}="",{o}="",AND({o}="No",{e}="")),"",'
                f'IF({until}<{s},"",ROUND(({until}-{s}+1)/30.4375,1)))'
            )

        def period() -> list[Column]:
            return [
                date("Start date", "2024-01-01", MONTH_ONLY, True),
                date(
                    "End date",
                    "2024-06-30",
                    "Blank if ongoing. Day unknown: use the last day of the month.",
                ),
                choice("Ongoing?", YES, "No", "Yes: leave End date blank.", True),
                calc(
                    "Duration (months)",
                    duration,
                    "Calendar duration through reference date; inclusive days / 30.4375. "
                    "Not an eligibility score.",
                ),
            ]

        def relevance() -> Column:
            return text(
                "Role / why relevant",
                "Built a reporting tool used to plan production.",
                "Max 300 characters: what you did and why it matters for computing, business or "
                "digital transformation.",
                True,
            )

        work = [
            id_column("W"),
            text("Position", "Junior data analyst", "Short role title.", True),
            text("Employer", "Example Ltd", "Organisation name.", True),
            self.country("Country"),
            text("City", "Bologna", "Work location. Remote: the city where you lived.", True),
            *period(),
            choice(
                "Activity type",
                ["Employment", "Internship", "Volunteering", "Self-employed", "Other"],
                "Employment",
                "Select the relationship.",
                True,
            ),
            num(
                "Hours per week",
                40,
                "Contract hours. Full-time, hours not stated: 40. Varying: average.",
                True,
            ),
            relevance(),
            other_details(),
        ]
        heading(
            sh["Work experience"],
            "Work experience",
            "One row per role. Include internships and volunteering; clearly identify their "
            "type. Pink rows are examples. * = required.",
        )
        self.declare(sh["Work experience"])
        self.checked_table("Work experience", "Work", work, 10, 30, checks)

        languages = [
            id_column("L"),
            choice(
                "Language",
                [
                    "English",
                    "Italian",
                    "French",
                    "German",
                    "Spanish",
                    "Portuguese",
                    "Arabic",
                    "Chinese",
                    "Russian",
                    "Turkish",
                    "Persian",
                    "Other",
                ],
                "English",
                "Other: specify language in Other details.",
                True,
            ),
            choice("Native?", YES, "No", "Native is not a CEFR certificate level.", True),
            choice(
                "Certified CEFR",
                [*LEVEL, "Not stated"],
                "B2",
                "No certificate: Not assessed. Certificate without a CEFR level: Not stated.",
                True,
            ),
            *[
                choice(
                    f"{h} self-assessment",
                    LEVEL,
                    "B2",
                    "Your own CEFR level, e.g. from your Europass CV. Native language: Not assessed.",
                    True,
                )
                for h in ("Speaking", "Reading", "Writing", "Listening")
                if self.config["programme"].get("language_self_assessment", True)
            ],
            choice(
                "Evidence route",
                [
                    "Language certificate",
                    "English-taught qualification",
                    "Transcript language exam",
                    "Native declaration",
                    "Self-assessment only",
                    "Other",
                ],
                "Language certificate",
                "Select the evidence you actually submit.",
                True,
            ),
            choice(
                "Certificate type",
                [
                    "IELTS",
                    "TOEFL",
                    "Cambridge",
                    "University language centre",
                    "Other",
                    "Not applicable",
                ],
                "Cambridge",
            ),
            text("Issuer", "Cambridge English", "Official certificate / evidence provider."),
            date("Certificate date", "2025-06-01", "Award / test date, if applicable."),
            num("Score", 175, "Optional original score."),
            text(
                "Score scale",
                "80;230",
                "Two numeric bounds separated by ;, e.g. 80;230. No conversion.",
            ),
            other_details(),
        ]
        if self.language_sheet in sh:
            if self.language_sheet == "English proficiency":
                languages[1]["values"] = ["English"]
                languages[1]["hint"] = (
                    "English only. One row per English certificate / evidence record."
                )
            heading(
                sh[self.language_sheet],
                self.language_sheet,
                (
                    "English only; one row per certificate / evidence record. "
                    if self.language_sheet == "English proficiency"
                    else "One row per language / certificate. "
                )
                + (
                    "Self-assessment does not prove a certified level. "
                    if self.config["programme"].get("language_self_assessment", True)
                    else ""
                )
                + "Evidence is required for a claimed certificate.",
            )
            self.declare(sh[self.language_sheet])
            self.checked_table(
                self.language_sheet,
                "Languages",
                languages,
                10,
                20,
                [
                    lambda r, m, v: self.score_scale_check(v),
                    lambda r, m, v: (
                        f'IF(AND({v("Evidence route")}="Language certificate",OR({v("Issuer")}="",{v("Certificate date")}="")),"Add certificate issuer and date; ","")'
                    ),
                ],
            )

        abroad = [
            id_column("AB"),
            choice(
                "Experience type",
                ["Study exchange", "Internship", "Work", "Research", "Volunteering", "Other"],
                "Study exchange",
                "Physical stay outside your home country.",
                True,
            ),
            text("Host organisation", "Example University", "Employer / university / host.", True),
            self.country("Host country"),
            text("Host city", "Berlin", "Physical location.", True),
            choice(
                "Participation",
                ["In person", "Hybrid", "Remote", "Other"],
                "In person",
                "Remote activity is flagged for committee review.",
                True,
            ),
            *period(),
            relevance(),
            other_details(),
        ]
        heading(
            sh["Experiences abroad"],
            "Experiences abroad",
            "Physical stays outside your home country. Also listed on another sheet (e.g. an "
            "internship in Training)? Add it here too and cite its ID, e.g. T002, in Other details.",
        )
        # Explain "abroad" beside the title: the title keeps A2:B2, the note takes C2:H2.
        ab = sh["Experiences abroad"]
        ab.merges[ab.merges.index("A2:H2")] = "A2:B2"
        ab.merge("C2:H2")
        ab.put(
            "C2",
            [
                [
                    (
                        "Abroad = outside your home country, i.e. the country where you have "
                        "spent most of your life (if tied, the one with the longest residence). "
                        "Durations are calendar months (days / 30.4375), not awarded points. "
                        "Overlapping periods and self-classifications require committee review."
                    )
                ]
            ],
        )
        ab.fmt("C2:H2", fill=GUIDE, font={"size": 10}, wrap=True, v="center", height=32)
        ab.fmt("A2", v="center")
        self.declare(sh["Experiences abroad"])
        self.checked_table(
            "Experiences abroad",
            "Abroad",
            abroad,
            10,
            30,
            [
                *checks,
                lambda r, m, v: (
                    f'IF({v("Participation")}="Remote","Remote: not a physical stay abroad; ","")'
                ),
            ],
        )

        training = [
            id_column("T"),
            text("Activity title", "Data analytics summer school", "Short title.", True),
            choice(
                "Activity type",
                [
                    "Internal internship",
                    "External internship",
                    "School project",
                    "Summer school",
                    "Postgraduate course",
                    "Professional course",
                    "Workshop",
                    "Language course",
                    "Other",
                ],
                "Summer school",
                "Select closest category.",
                True,
            ),
            text("Institution", "Example Institute", "Provider / host.", True),
            self.country("Country"),
            *period(),
            num(
                "Total hours",
                48,
                "As on the certificate. Not stated: credits × 25, or full days × 8; say so in "
                "Other details.",
                True,
            ),
            choice(
                "Completion",
                ["Completed", "Ongoing", "Not completed", "Other"],
                "Completed",
                "Status at reference date.",
                True,
            ),
            choice(
                "Part of main degree?",
                YES,
                "No",
                "Yes if already part of the academic curriculum.",
                True,
            ),
            relevance(),
            other_details(),
        ]
        heading(
            sh["Training"],
            "Training and additional education",
            "Include training beyond your main academic programme. Identify curricular "
            "activities. Do not claim internships already recorded under Work twice.",
        )
        self.declare(sh["Training"])
        self.checked_table("Training", "Training", training, 10, 30, checks)

        others = [
            id_column("O"),
            text("Activity title", "Open-source inventory project", "Short name.", True),
            choice(
                "Activity type",
                [
                    "Independent project",
                    "Open-source contribution",
                    "Startup / entrepreneurship",
                    "Competition / award",
                    "Volunteering",
                    "Research activity",
                    "Other",
                ],
                "Independent project",
                "Only activities that do not fit another sheet.",
                True,
            ),
            text("Organisation / context", "Independent", "Organisation or Independent.", True),
            self.country("Country"),
            *period(),
            num(
                "Total hours",
                120,
                "Estimate: hours per week × weeks. Explain the basis in Other details.",
            ),
            relevance(),
            other_details(),
        ]
        heading(
            sh["Other activities"],
            "Other relevant activities",
            "Use for activities that do not fit the other sheets. Explain your contribution and "
            "its relevance. Do not repeat an existing activity.",
        )
        self.declare(sh["Other activities"])
        self.checked_table("Other activities", "OtherActivities", others, 10, 30, checks)

    def lists_sheet(self) -> None:
        # Hidden, read-only option lists backing the dropdowns.
        s = self.sheets["Lists"]
        for i, values in enumerate(self.lists):
            s.put(f"{col(i)}1", [[v] for v in values])
            s.widths[col(i)] = 34

    def instructions(self) -> None:
        ins = self.sheets["Instructions"]
        heading(
            ins,
            "Applicant evidence workbook",
            "Complete this workbook and submit it together with the documents you reference. "
            "No macros are required.",
            end="R",
        )
        ins.widths.update(A=26, B=32, **{c: 15 for c in "CDEFGH"}, I=3, J=3)
        ins.widths.update(K=24, L=16, M=11, N=12, **{c: 12 for c in "OPQR"})
        body = {"name": "Arial", "size": 11}
        # Section summary, right of the applicant details; its first row checks those details.
        ins.merge("K5:R5")
        ins.put("K5", [["Section summary"]])
        ins.fmt("K5:R5", font={"bold": True, "size": 14}, height=25)
        ins.put("K7", [["Section", "Declared status", "Rows entered", "Rows with warnings"]])
        ins.merge("O7:R7")
        ins.put("O7", [["Section check"]])
        ins.fmt("K7:R7", fill=HEADER, font={"color": "FFFFFF", "bold": True}, wrap=True)
        last_personal = PERSONAL_START + len(PERSONAL) - 1
        missing = "+".join(f'IF(B{r}="",1,0)' for r in range(PERSONAL_START, last_personal + 1))
        ins.put(
            "K8",
            [
                [
                    "Applicant details",
                    "Required",
                    f"=COUNTA(B{PERSONAL_START}:B{last_personal})",
                    f'=IF({PERSONAL_CHECK_CELL}="",0,1)',
                    f'=IF({missing}>0,"Complete all required personal fields.","")',
                ]
            ],
        )
        ins.conditional.append(("O8:R8", 'O8<>""', False))
        categories = list(dict.fromkeys(t["sheet"] for t in self.tables))
        for i, n in enumerate(categories):
            r = 9 + i
            ts = [t for t in self.tables if t["sheet"] == n]
            rows = "+".join(f"COUNTA('{n}'!B{t['start']}:B{t['end']})" for t in ts)
            warnings = "+".join(
                f"COUNTIF('{n}'!{t['map']['Check']}{t['start']}:"
                f'{t["map"]["Check"]}{t["end"]},"?*")'
                for t in ts
            )
            check = (
                f'=IF(L{r}="Not started","Choose Provided or None",'
                f'IF(AND(L{r}="None",M{r}>0),"None conflicts with entered rows",'
                f'IF(AND(L{r}="Provided",M{r}=0),"Add rows or choose None",'
                f'IF(N{r}>0,"Review red Check cells","Review evidence before submission"))))'
            )
            ins.put(f"K{r}", [[n, f"='{n}'!B5", "=" + rows, "=" + warnings, check]])
        last = 8 + len(categories)
        for r in range(8, last + 1):
            ins.merge(f"O{r}:R{r}")
        ins.fmt(f"K8:R{last}", font=body, wrap=True, v="center", height=30)
        for i, n in enumerate(categories):
            # Section names wear their sheet's tab colour.
            tab = self.sheets[n].tab
            ins.fmt(f"K{9 + i}", fill=tab, font={"bold": True, "color": readable(tab)})
        ins.borders(f"K7:N{last}")
        ins.borders(f"O7:R{last}", outside=True)
        # Instructions: one compact row per step, below both tables.
        top = max(last, 15) + 2
        ins.merge(f"A{top}:R{top}")
        ins.put(f"A{top}", [["Instructions"]])
        ins.fmt(
            f"A{top}:R{top}",
            fill=HEADER,
            font={"bold": True, "size": 14, "color": "FFFFFF"},
            height=25,
        )
        legend = [
            ("A", "A", "Yellow = input", INPUT),
            ("B", "B", "Blue = guidance", GUIDE),
            ("C", "D", "Pink = example", EXAMPLE),
            ("E", "F", "Grey = formula", FORMULA),
            ("G", "H", "Red = review", ERROR_FILL),
        ]
        for first, end, label, fill in legend:
            ref = f"{first}{top + 1}:{end}{top + 1}"
            if first != end:
                ins.merge(ref)
            ins.put(f"{first}{top + 1}", [[label]])
            ins.fmt(
                ref,
                fill=fill,
                font={"name": "Arial", "size": 10, "bold": True},
                h="center",
                v="center",
                height=20,
            )
        ins.borders(f"A{top + 1}:H{top + 1}")
        for i, (title, text) in enumerate(STEPS, 1):
            r = top + 1 + i
            ins.merge(f"A{r}:B{r}")
            ins.merge(f"C{r}:R{r}")
            ins.put(f"A{r}", [[f"{i}. {title}"]])
            ins.put(f"C{r}", [[text]])
            # ponytail: ~200 characters per line across C:R; tune if wrapping clips text.
            ins.fmt(
                f"A{r}:R{r}",
                font={"name": "Arial", "size": 10, "color": TEXT},
                wrap=True,
                v="top",
                height=math.ceil(len(text) / 200) * 13 + 5,
            )
            ins.fmt(f"A{r}", font={"bold": True})
        ins.borders(f"A{top + 2}:R{top + 1 + len(STEPS)}")

    def build(self) -> openpyxl.Workbook:
        self.legends()
        self.degrees_and_exams()
        self.activities()
        self.lists_sheet()
        self.instructions()
        self.personal()
        names = [*self.lists.values(), ("DegreeIDs", "'Degrees'!$A$10:$A$17")]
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
            if not s.name.startswith("Legend - "):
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
                        errorTitle="Check your entry",
                        error="Use the listed values or the expected data type.",
                        promptTitle="How to fill this cell",
                        prompt=prompt[:255],
                    )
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
            view.zoomScale = view.zoomScaleNormal = 85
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
                formatColumns=True,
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
            if s.name == "Lists":
                ws.sheet_state = "hidden"
        return wb


def id_column(prefix: str) -> Column:
    return calc(
        "ID",
        lambda r, m, start, end: f'=IF(B{r}="","","{prefix}"&TEXT(ROW()-{start - 1},"000"))',
        "Automatic ID-field; do not edit.",
    )


def other_details() -> Column:
    return text(
        "Other details",
        "",
        "Other: explain. Same activity elsewhere: cite its ID-field (e.g. Also AB001).",
    )


_ABBREV = (
    "Write in full; expand national abbreviations, e.g. MD → Mohammed, even if used on your ID."
)
_DATE = "Real date; displayed yyyy-mm-dd."
PERSONAL = [
    ["First name(s) *", "Alex", _ABBREV],
    ["Surname(s) *", "Example", _ABBREV],
    ["Birth date *", "2001-04-15", _DATE],
    ["Birth place *", "Bologna, Italy", "City and country."],
    ["Citizenship *", "IT — Italy", "Select your main citizenship."],
]
STEPS = [
    (
        "Start with your details",
        "Complete the personal fields above and enter the application deadline as Reference date.",
    ),
    (
        "Edit yellow cells only",
        (
            "Everything else is locked. * = required. Click a cell to see how to fill it. "
            "Increase a row height to read longer entries."
        ),
    ),
    (
        "Choose the section status",
        (
            "On each category sheet choose Provided or None. Provided = records entered; "
            "None = nothing to declare in that category."
        ),
    ),
    (
        "Use the empty rows",
        (
            "Examples are locked above each table. Start in row 10 on every input table. "
            "Leave unused rows completely empty."
        ),
    ),
    (
        "Use dropdowns and real dates",
        (
            "Dates show as yyyy-mm-dd; if typing that stays text, type a date in your local format. "
            "Only month known: 1st of the month for starts, last day for ends; say so in Other details."
        ),
    ),
    (
        "Report relevant degrees and passed exams",
        (
            "Include all degrees and passed exams relevant to eligibility and merit; ideally report "
            "all passed exams for every degree. Do not report failed attempts. Exam date is the date "
            "the successful result was recorded. Include qualifications and exams matching the "
            "non-Other types in the legends: these groups matter for the call’s curricular requirements. "
            "Do not omit them just because other evidence is in the transcript."
        ),
    ),
    (
        "Classify honestly",
        (
            "Use Degree type and Exam type consistently with the respective legend sheets. Select "
            "the type containing the official code on your transcript; if no code is stated, select "
            "the closest subject description. Use Other only when none fits. Declare types honestly: "
            "the committee will double-check them against your documents. A listed type alone does "
            "not establish eligibility; the call’s combinations and credit requirements still apply."
        ),
    ),
    (
        "Qualification cycles and formal duration",
        (
            "Bachelor’s degree / first cycle: Italy laurea, usually 36 months; a US bachelor’s often "
            "48 months. Master’s degree / second cycle follows a first degree: Italy laurea magistrale, "
            "usually 24 months; a UK taught master’s often 12 months. Single-cycle qualification "
            "combines the cycles: Italy laurea magistrale a ciclo unico, often 60 or 72 months; an "
            "integrated UK MSci/MEng is often 48 months. Use your institution’s actual official "
            "duration, not these examples or your elapsed study time. Other qualifications: explain "
            "in Other details and leave Qualification level blank."
        ),
    ),
    (
        "Overall average and final degree grade",
        (
            "Weighted exam average = sum(grade × credits) / sum(credits) for numerically graded "
            "exams; exclude pass/fail activities and a separate final thesis mark. Italy: report the "
            "media ponderata in /30 (e.g. 27.5/30), not a final degree mark such as 105/110. Outside "
            "Italy, report the official overall institutional (C)GPA or cumulative average, e.g. "
            "3.6 on a 0–4 scale or an institution-reported 78/100. Do not convert grades. Use the "
            "final degree grade only if no overall average is available. If still studying, use the "
            "average so far. Identify the measure, source and scale direction in Other details."
        ),
    ),
    (
        "Separate overall and exam grading scales",
        (
            "Overall grade scale minimum / pass threshold / maximum describe the reported overall "
            "average or final grade, not individual exams. Record the institution’s actual values; "
            "an unknown passing threshold stays blank with an explanation. Example: an overall GPA "
            "may use 0–4 while individual exams use letters. Italy’s weighted average uses /30, "
            "whereas the final degree grade uses /110. Exam scale minimum / pass threshold / maximum "
            "and Exam grading system are separate defaults for exams (Italy: 0 / 18 / 30, numeric "
            "higher is better). Exam rows inherit these defaults; override them when an exam differs."
        ),
    ),
    (
        "Other and unknown values",
        (
            "No option fits: choose Other and explain in Other details. Value unknown and no hint "
            "gives an estimate: leave it blank and explain why in Other details."
        ),
    ),
    (
        "Link records using ID-fields",
        (
            "ID-columns fill automatically when you enter a row title, assigning a unique row code "
            "such as D001 or W001. These are row references, not identity documents. They let you "
            "cross-reference activities and help the committee process records. Enter Degrees first "
            "and select the matching Degree ID-field for each exam. For the same internship on Work "
            "experience (W001) and Experiences abroad (AB001), write ‘Also AB001’ in the work row’s "
            "Other details and ‘Also W001’ in the abroad row’s Other details to make the overlap clear."
        ),
    ),
    (
        "Check carried-forward settings",
        (
            "A new row copies some values from the row above; exams copy exam grading from their "
            "degree, not its overall-grade scale. These yellow defaults are editable: check each "
            "one and overwrite it if different."
        ),
    ),
    (
        "Check before submitting",
        (
            "Fix every red Check cell you can. A warning you cannot fix is acceptable if Other details "
            "explains it. No warnings does not mean complete or verified."
        ),
    ),
    (
        "Save and submit",
        (
            "Save as .xlsx with your name or application number. Keep the provided row order; "
            "filtering is allowed, sorting and row insertion are blocked."
        ),
    ),
]
