# Admission template generator

Generate protected applicant evidence workbooks for different master's admission
procedures. Each programme YAML supplies its name, topics of interest, relevant
degree-class and exam-sector clusters, and optional colours. Builds produce one
`.xlsx` and, with LibreOffice, one `.ods` per programme.

## Build

Install [uv](https://docs.astral.sh/uv/getting-started/installation/) (it provides
Python 3.11+) and LibreOffice (Calc). On Ubuntu:

```sh
sudo apt-get install libreoffice-calc
uv sync
uv run poe generate        # = python -m tools.generate programmes/*.y*ml --ods
```

On macOS the generator also detects
`/Applications/LibreOffice.app/Contents/MacOS/soffice`. Otherwise use
`--libreoffice /path/to/soffice`. Use `uv run poe generate-xlsx` (or omit `--ods`)
to generate only Excel files.
Use `--output-dir PATH` to change the output directory (default: `dist/`).
Existing outputs of the same name are replaced atomically; do not use the output
directory to store completed applications.

```sh
uv run poe test            # pytest (also runs the unittest suites)
uv run poe static-checks   # compileall, ruff format --check, ruff check, mypy
uv run poe static-fixes    # ruff --fix + ruff format
uv run poe install-hooks   # optional local Git hooks (scripts/githooks.py)
```

Manage dependencies with `uv add` / `uv add --dev`; never edit `uv.lock` by hand.
Renovate (`renovate.json`) opens dependency update PRs once enabled on the repository.

GitHub Actions tests and builds **all** programme `.yml` / `.yaml` files on pushes,
pull requests and manual runs; each run keeps them as the `applicant-templates`
artifact. It also populates and validates the fixture-based examples with
LibreOffice, uploading them and their validation report as `applicant-examples`.
CI uses the Python version pinned in `.python-version` on Linux, Windows and macOS.
On `main`, a passing run also publishes a GitHub release with the blank `.xlsx`
and `.ods` templates and the populated `example-*.xlsx` workbooks attached, when
its commits call for one: commit messages follow
[Conventional Commits](https://www.conventionalcommits.org/), and
[python-semantic-release](https://python-semantic-release.readthedocs.io/) derives
the version (`feat` = minor, `fix` = patch, `!` = major; `chore`, `ci`, `docs`,
`test`, ... make no release). Only the tag records the version: CI does not commit
the bump back, so `pyproject.toml` keeps a placeholder version.

## Test population with applicant data

The user-authorized extracted test profile is `tests/fixtures/gc-applicant.yml`.
Its source paths are relative to the repository. Raw evidence in `gc/` and filled
workbooks in `dist/` remain ignored. The two scripts below use the existing Python
dependencies and require no online services:

```sh
uv run poe populate-examples
uv run poe validate-examples
```

Population reads the blank `dist/*-applicant-template.xlsx` files and writes
separate copies prefixed with `example-` under `dist/populated/`. Excel `~$` owner
files are ignored. Original templates stay blank. Rerunning population replaces
these generated test copies atomically. Use `--output-dir PATH` to change the
population destination, and pass explicit workbook paths after the YAML path to
select files. Validation accepts `--templates-dir PATH`, `--report PATH` and
`--libreoffice PATH`; its default report is `dist/populated/validation.yml`.
Validation removes the `example-` prefix to locate each original blank template
and defaults to validating only prefixed examples. The scripts currently populate
and validate XLSX, not ODS.

YAML field names match workbook headers without the required-field ` *` suffix:

```yaml
personal:
  First name(s): Example
  Surname(s): Applicant
  Birth date: 2000-01-02
  Birth place: null
  Citizenship: IT — Italy
reference_date: 2025-01-31
sections:
  Degrees:
    - Degree title: Example degree
      Qualification level: Bachelor / first cycle
      Institution: Example University
      Status: Graduated
      Graduation date: 2023-07-15
      Degree type: Computing & information engineering
      _source: Private transcript
  Exams:
    - Exam title: Example exam
      Degree ID: D001
      Result: Passed
      Result date: 2023-06-01
      Credits: 6
      Grading system: Numeric (higher is better)
      Grade: 28
      Exam type: Computer science
provenance:
  notes: Exact enrolment day and numeric scale bounds are not documented.
```

Use ISO dates, numeric YAML values for numbers and quoted `"Yes"` / `"No"` for
choices. Preserve unknown fields as `null`; do not turn a month/year into an
invented day. Record source locations, partial dates and extraction decisions in
`provenance` or per-record keys beginning with `_`, which are not inserted.
Do not supply calculated fields such as ID, Check, durations or exam hours per
credit. Degree IDs in exam inputs refer to the order of the supplied degree rows
(`D001`, `D002`, etc.).

Missing inputs in an entered row are cleared rather than inherited from another
record. Non-empty sections are marked Provided; absent/empty sections retain
Not started, since lack of source evidence is not a declaration of no experience.
Language records are skipped when the programme disables that sheet. A degree or
exam type absent from a programme's dropdown is mapped to Other with an explicit
note; all such mappings are printed and included in the validation report.

Validation compares inserted values with the YAML, checks untouched cells,
formulas, styles, protection, tables, hidden sheets and validation rules, then uses
an isolated LibreOffice profile to recalculate temporary copies. It checks input
validation, formula errors, generated IDs, degree lookups and activity durations.
It does not rewrite the filled files through LibreOffice, so the original Excel
features remain intact; spreadsheet applications recalculate them on opening.
Technical errors produce a nonzero exit status. Missing information and workbook
Check messages are reported separately as warnings (`needs_review`), with exit
status zero when there are no technical errors. This verifies insertion and
calculation, not the truth of claims or admission eligibility.

## Configure a programme

Copy `programmes/digital-transformation-management.yml` and edit it. Use a unique
lowercase, hyphenated `programme.slug`: it determines output filenames. An optional
`academic_year` such as `'2027/28'` adds `-ay27-28` to them.

```yaml
programme:
  slug: example-master
  name: Example Master Programme
  institution: Example University
  academic_year: '2027/28'       # optional
  url: https://example.org      # optional
  deadline: '2027-05-20'        # optional, prefills the editable reference date
  language_skills: false       # optional, default false
  topics: [data analysis, statistics]

degree_classes:
  - name: Statistics
    description: Probability, statistical inference, data analysis and modelling.
    codes:
      - code: L-41
        en: Statistics
        it: Statistica

exam_sectors:
  - name: Computer science
    description: Programming, algorithms, software and computing systems.
    codes:
      - code: INF/01
        en: Computer science
        it: Informatica

colors:
  palette:
    input: '#FFF2A6'
    guidance: '#DBEAFE'
    example: '#FCE7F3'
    header: '#23374D'
  tabs:
    Degrees: '#7C3AED'
    Exams: '#9333EA'
```

Supported programme properties: `slug`, `name`, `institution`, `academic_year`,
`url`, `deadline`, `topics`, `language_skills` (boolean, default `false`).
Language skills is disabled for DTM and enabled for Intelligent Embedded Systems. The full default YAML lists every available palette
role and configurable tab name. Legend tabs have no colour. Omitted colour roles keep the default colours.
Quote hex colours so YAML does not interpret them as comments. Choose readable
foreground/background combinations; colour contrast is not automatically assessed.

Each classification group has a unique `name`, a plain-language `description`,
and a list of `{code, en, it}` records. A code cannot belong to two clusters within
the same classification. **Other** is added automatically. Codes are displayed in
the legends; dropdowns contain only cluster names. Applicants with a stated code
select its corresponding cluster. Applicants without a code choose the closest
description. The committee reviews both cases.

The default classifications reproduce the original committee rubric, including
its SSD codes; this is not an exhaustive or automatically updated national
catalogue. Review the YAML for each admission procedure. Do not assume a code
or eligibility rule remains appropriate for another year or programme.

Programme topics replace the relevance guidance across activity sheets. Other
form fields and capacities remain shared: 8 degrees, 200 exam attempts, 20 language
records and 30 activities per category. This is configuration of content, not a
general form designer or automatic admission scoring system.

Personal details (first name, surname, birth date, birth place and citizenship) are
on Instructions, together with the reference date used for ongoing durations.
Submit supporting documents separately; no attachment filenames or page references
are collected. Experiences abroad must be outside the country where the applicant
spent most of their life; the committee reviews this without a collected home-country field.

Degrees collect hours per credit, total programme credits, acquired credits and a
credit-weighted Cumulative Grade Point Average (GPA) covering the whole programme.
Exclude the thesis discussion final mark: in Italy use the *base di laurea in
30esimi*. Exams inherit hours per credit from the selected degree.

Exam grading systems are numeric (higher or lower is better), pass/fail, letter
grade, attendance only and other. Numeric grades require increasing minimum/maximum
bounds and a pass threshold within those bounds. Warnings flag invalid grades,
scales and inconsistent pass/fail results. Non-numeric systems leave numeric bounds
blank. Use `Pass` / `Fail` or `Attended` / `Not attended` for those systems.
Language score scales use two increasing numeric bounds separated by `;`, e.g.
`80;230`.

The read-only legend tabs are named `Legend - Degree types` and
`Legend - Exam types`: Excel forbids `[` and `]` in tab names. Their headings
retain the requested `[Legend]` prefix.

## Layout and provenance

No workbook is tracked. `tools/build_layout.py` builds each programme's workbook
from code (sheets, columns, formulas, validations, styles, protection, and the
programme's clusters); `tools/generate.py` then fills in the programme's texts,
deadline and colours. Country names are in `tools/countries.json`. The builder is
a Python port of the original JavaScript builder, verified cell for cell against
the workbook that builder produced before that workbook was removed.
`tests/test_layout.py` recalculates sample inputs with LibreOffice to check IDs,
durations, cross-sheet lookups and carried-forward defaults. Generated outputs are
ignored.

Yellow defaults in later rows are editable formulas linked to the previous row.
Changing an earlier value updates later linked defaults until an applicant
overwrites them. Grading defaults reset when an exam's Degree ID changes. Unique
claims (names, dates, grades and experiences) are never copied.

LibreOffice uses an isolated temporary profile for conversion. The generator
checks that ODS retains sheets, protection, validation and formulas; the integration
test also checks recalculation of a carried-forward grading bound. XLSX table
objects may be represented differently in Calc. Sheet protection prevents accidental
edits, not disclosure, and applicants must still check carried-forward values.

Implementation references:
[openpyxl named ranges](https://openpyxl.readthedocs.io/en/latest/defined_names.html),
[validation](https://openpyxl.readthedocs.io/en/stable/validation.html),
[LibreOffice conversion](https://help.libreoffice.org/latest/en-US/text/shared/guide/convertfilters.html),
[GitHub artifact uploads](https://github.com/actions/upload-artifact).
