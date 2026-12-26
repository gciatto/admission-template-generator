# Admission template generator

**One programme file. Consistent applicant workbooks.**

Generate Excel and OpenDocument evidence forms for master's admissions, with
programme-specific classifications, dropdowns, editable defaults and automatic
checks. Admission decisions stay with the committee.

[Download released templates](https://github.com/gciatto/admission-template-generator/releases/latest).

## Add a programme

Copy an existing definition, then edit its metadata, topics and classification groups:

```sh
cp programmes/digital-transformation-management.yml programmes/my-master.yml
```

A minimal complete configuration:

```yaml
programme:
  slug: my-master
  name: My Master Programme
  academic_year: '2027/28'
  topics: [statistics, computing]
  language_skills: disabled

degree_classes:
  - name: Statistics
    codes:
      - code: L-41
        en: Statistics
        it: Statistica
        description: Probability, statistical inference and data analysis.

exam_sectors:
  - name: Computer science
    codes:
      - code: INFO-01/A
        en: Informatics
        it: Informatica
        former:
          - {code: INF/01, en: Computer science, it: Informatica}
        description: Programming, algorithms and computer systems.
```

- Give `slug` a unique lowercase, hyphenated name; it determines output filenames.
  `academic_year` adds a suffix such as `-ay27-28` and sets the years of the example dates.
- Define the degree-class and scientific-sector (SSD) groups for your admission
  call. Each group needs a unique name and a list of codes; each code needs its English
  and Italian names and a description. Separate equivalent codes with a comma, e.g.
  `13/ECON-06, ECON-06/A`. Optional `former` entries list the codes and names it replaced.
  A code belongs to only one group within each classification. **Other** is added
  automatically; dropdowns show group names, while legends have one row per code.
- `topics` supplies relevance guidance. `language_skills` accepts `disabled` (default),
  `all` (Language skills), or `english` (English proficiency, English records only).
  `language_self_assessment: true` (default) includes the four CEFR self-assessment
  columns; set it to `false` to omit them in either enabled mode. For example:

  ```yaml
  language_skills: english
  language_self_assessment: false
  ```

  Replace the former boolean `language_skills` values with `all` / `disabled`.
  The example populator maps English records to English proficiency, omits other
  languages and disabled self-assessments, and reports each omission.
- Optional `extra_instructions` adds programme-specific steps, each with a `title` and a
  `text`, to the Instructions sheet, before the final checks. Sheets they name get links.
- Optional `institution`, `url` and `deadline` customize the landing page and application
  date. Use an ISO date for the deadline, e.g. `'2027-05-20'`. Optional `colors`
  customize the palette and tabs; quote hex values such as `'#FFF2A6'`.
  See the [DTM definition](programmes/digital-transformation-management.yml) for examples.

Review classes and sectors against the current admission call. Adding a programme
requires no Python changes; table fields and capacities remain shared. CI discovers
all `programmes/*.yml` and `*.yaml` files. A `feat: add …` commit pushed to `main` triggers
an automated release after checks pass.

## Generate workbooks

Install [uv](https://docs.astral.sh/uv/getting-started/installation/) and LibreOffice
Calc, then run:

```sh
uv sync
uv run poe generate
```

This builds `.xlsx` and `.ods` files in `dist/`. For Excel only, use
`uv run poe generate-xlsx`; LibreOffice is then optional. On Ubuntu, install Calc
with `sudo apt-get install libreoffice-calc`. The standard macOS app location is
also detected. Run `uv run python -m tools.generate --help` for output-directory
and LibreOffice-path options.

Generation replaces matching outputs. Store completed applications elsewhere.

## What's in a workbook?

| Sheet | Contents |
| --- | --- |
| Instructions | Landing page with the colour legend above the completion guidance. |
| Applicant info & summary | Personal details and application date, followed by the section summary and its checks. |
| Degrees | Up to 9 qualifications: credits, duration, weighted average (GPA) or final grade with its own scale, and separate exam grading defaults. |
| Exams | Up to 200 recorded exam results, including unsuccessful attempts: linked degree, exam date, course credits, grade, grading system, honours and exam type. |
| Work experience | Up to 30 roles, including employment, internships and volunteering: dates, weekly hours and contribution. |
| Language skills / English proficiency | Configurable, up to 20 records: certification, optional score/scale, and configurable CEFR self-assessment columns. |
| Experiences abroad | Up to 30 physical stays abroad for study, work, research or other activities. |
| Training | Up to 30 courses, internships and other educational activities. |
| Other activities | Up to 30 projects, open-source contributions, awards and other relevant activities. |
| Legend - Degree types / Legend - Exam types | Read-only classification groups, codes and descriptions. |

A hidden, protected **Lists** sheet supports dropdowns. Yellow inputs are editable;
IDs, lookups, durations and checks are locked. Carried-forward defaults remain
editable, and exam grading defaults come from the linked degree. In Excel, you
can resize columns and rows while the sheet is protected. Protection
prevents accidental edits; it does not encrypt applicant data or verify claims.

Mandatory inputs turn red while a started row lacks them. Formulas broken by a cut or a
drag turn dark red, and both the row's Check and the section summary report them.

Programmes without a credit system may leave both credit totals blank with an
explanation. Credit hours must identify their basis (total workload or contact time)
in Other details. For awards with only a year known, put the year in Other details;
a single-date or year-only award does not require an end date or claim a duration.

Weighted average (GPA) or final grade identifies the programme-wide result. State its measure,
source and scale direction in Other details. Italian qualifications use the weighted
exam average in /30, excluding the separate thesis/final degree mark. Elsewhere use
the official institutional (C)GPA/average, or the final degree grade only when no
average is available. Its scale is independent of the exam grading defaults.

The instruction examples use common conventions, not conversion rules: see
[EducationUSA on GPA](https://educationusa.state.gov/educationusa.state.gov/experience-studying-usa/us-educational-system/frequently-asked-questions-faqs.html),
[US bachelor’s duration](https://www.educationusa.state.gov/your-5-steps-us-study/research-your-options/undergraduate),
[UK degree durations](https://www.manchester.ac.uk/study/international/english-education-system/types-degree/),
and [UK integrated master’s degrees](https://www.kcl.ac.uk/nmes/study-with-us/master-in-science-faqs).
Always use the awarding institution’s actual grading rules and formal duration.

![First columns of the blank Exams sheet: pink examples, blue guidance, yellow inputs and grey calculated IDs.](docs/images/exams-preview.png)

[Tutorial examples](https://github.com/gciatto/admission-template-generator/releases) are attached
to releases as `example-tutorial-*.xlsx`, one per programme. They describe an invented applicant
whose rows cover the unusual cases: hover over the title of a row to read the comment explaining it.
A few red checks are left on purpose, as gaps that can only be explained.

The other fixtures in `tests/fixtures` are filled and validated by CI as regression tests, and are
not released. GC's examples fill both programmes and use partially randomized personal details and
exam dates. Each anonymized pilot example fills the programme its tester applied to.

## Development

```sh
uv run poe static-checks
uv run poe test
```

CI uses the Python version in `.python-version` on Linux, Windows and macOS;
LibreOffice checks cover recalculation and ODS conversion. Programme content lives
in YAML; shared layout code lives in [tools/build_layout.py](tools/build_layout.py).
Every text the workbooks show (titles, headers, hints, examples, dropdown options and
check messages) lives in [tools/strings.yml](tools/strings.yml), one section per sheet;
edit wording there, keeping its keys, anchors and `{placeholders}`.
Manage dependencies with `uv add` / `uv add --dev`.

## Check a submitted workbook

Use the blank file from the same programme, release and format as the submission:

```sh
uv run python -m tools.validate --submission blank-template.xlsx submitted-form.xlsx
```

The check also accepts a matching pair of ODS files. It reports changed locks,
input formats, validation, protected formulas and calculation errors, and leaves
both files intact. Use the report to review workbook integrity during intake.
