# Ranked workbook review actions

Edit the decision and implementation fields under each item, then ask the agent to apply your choices. Items are ordered by descending expected utility; this ranking is a recommendation, not authorization.

- **Decision:** choose `address`, `skip`, `defer`, or `discuss`.
- **Column changes approved:** explicitly name any columns you authorize removing, adding or repurposing; otherwise they remain unapproved.
- **Implementation instructions:** specify wording, retained data and desired behaviour.
- **Completion:** left unchecked until implemented and verified.

## Scope and evidence

- Reviewed sources: `/Users/gciatto/Downloads/carlotta.xlsx` and `/Users/gciatto/Downloads/laura.xlsx`.
- The Language skills sheet exists only in Carlotta’s workbook; its targets cannot be compared with Laura’s.
- Current contents below were read directly from both workbooks. A “Both” row means their cell contents match exactly. Coordinates refer to these reviewed files and may shift after layout changes.
- Target tables include comment anchors and related labels/guidance needed to make each action coherent. They are not a list of cells approved for editing.
- Applicant input values are deliberately omitted. The personal-details action lists field labels and describes the affected blank-input range instead.
- Cross-check: current `README.md`, `tools/build_layout.py`, and `programmes/computer-science-engineering-ies.yml`. The admission call and SOL workflow have not been independently verified.
- Information already present in a transcript may still be useful as structured evidence for committee merit review. Do not remove columns on administrative convenience alone.

## 1. Clarify average-grade guidance and distinguish its scale from exam scales

**Utility:** Very high.
**Reviewer suggestions:** Both; Degrees!O8, plus Laura Degrees!P8 and Carlotta Degrees!P9/Q9/R9.

**Recommended action:** Explain Italian weighted averages and institution-reported foreign averages. Identify the measure supplied (weighted exam average, institutional GPA, or final degree mark) and its scale. Treat a final degree mark as a distinct fallback, not an interchangeable GPA. Do not simply rename the existing exam-scale columns: they supply exam defaults, and GPA scales can differ.

**Constraints / approval:** Text rephrasing is recommended. Any new, repurposed or removed columns need my explicit approval. Carlotta repeats minimum-value wording for the maximum column; resolve that error.

**My decision:** address

**Column changes approved:** renaming, where necessary, otherwise no column changes are approved.

**My implementation instructions:**

> in the instructions sheet, clarify the sorts admissible measures (weighted exam average, institutional GPA, or final degree mark), and do examples both for Italian and common foreign conventions. In the degree sheets' help and example rows, clarify what is being requested. Consider renaming the columns to make Carlotta and Laura happy, while maximising clarity and coherence (inside and across sheets).

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Degrees!O9` | Cumulative Grade Point Average (GPA) |
| Both | `Degrees!O8` | Credit-weighted average of numeric exam grades over the whole programme, so far if graduating. Exclude pass/fail activities and the thesis final mark. Italy: base di laurea in 30esimi. |
| Both | `Degrees!P9` | Exam scale minimum |
| Both | `Degrees!P8` | Lowest possible exam grade. Italy: 0. |
| Both | `Degrees!Q9` | Exam pass threshold |
| Both | `Degrees!Q8` | Lowest passing grade. Italy: 18. |
| Both | `Degrees!R9` | Exam scale maximum |
| Both | `Degrees!R8` | Highest grade, without honours. Italy: 30. |
| Both | `Degrees!S9` | Exam grading system |
| Both | `Degrees!S8` | How most exams of this degree are graded. Italy: Numeric (higher is better). |

## 2. Explain IDs and cross-references with an example

**Utility:** Very high.
**Reviewer suggestions:** Both; Instructions!C22.

**Recommended action:** Explain that entering a degree title creates its ID; select that ID for the relevant exams. Give an example of cross-referencing the same internship on Work experience and Experiences abroad so the committee can recognise overlap.

**Constraints / approval:** Text only. Preserve IDs, links and lookup behaviour.

**My decision:** address

**Column changes approved:** none

**My implementation instructions:**

> change the instructions, and where necessary the guidance and example rows. Call them "ID-columns" or "ID-fields" to avoid confusion with identity documents. in the instructions, clarify that the ID columns is filled automatically and is assining a unique code to each row, which may be used by the applicant to cross-reference the same activity on multiple sheets and by the committee to process the data more conveniently. Give an example.

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Instructions!B22` | Link your records |
| Both | `Instructions!C22` | IDs appear when you enter a title. Pick a Degree ID for each exam. One activity on two sheets (e.g. an internship abroad): cite the other ID in Other details. |
| Both | `Exams!C9` | Degree ID * |
| Both | `Exams!C8` | ID from the Degrees sheet (D001 = first degree). Loads that degree's grading. |
| Both | `Exams!O9` | Other details |
| Both | `Exams!O8` | Required when any category is Other. |

## 3. Clarify that the Exams sheet supports eligibility and merit review

**Utility:** High.
**Reviewer suggestions:** Both; Exams!A2.

**Recommended action:** State which exams must be reported for curricular eligibility and which additional exams are useful for assessing merit. Do not restrict the sheet to qualifying subjects solely because the transcript contains other exams. Keep programme-specific requirements in programme guidance.

**Constraints / approval:** Agree the reporting scope before changing mandatory entries or limiting the records collected. Carlotta writes ING-01; the programme definition uses INF/01. Her 42-CFU / 18-CFU example is programme-specific, not a shared rule.

**My decision:** address

**Column changes approved:** none

**My implementation instructions:**

> We need to explain candidates that they should be reporting all exams that they think are relevant for eligibility and merit assessment. Better would be to include all exams they passed for every degree they have. It is important to classify degrees and exams correctly w.r.t. the available types in the legend sheets: this matters for eligibility assessment. It is paramount that the candidate includes degrees and exams that would be classified different than "Other": the clusters in the legends are the ones required by the call for candidate's eligibility. Also ask the students to be honest: exams and degrees' types declared by the candidate will be double-checked.
> Also: in the legend files rename "cluster to select" into "Exam type" and "Degree type" respectively, to keep the wording consistent with other sheets.

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Exams!A2` | Exams |
| Both | `Exams!A3` | One row per exam attempt, failed ones included. Enter Degrees first: each exam links to a Degree ID and copies that degree's grading, which you can change. |
| Both | `Exams!B9` | Exam title * |
| Both | `Exams!F9` | Credits * |
| Both | `Exams!N9` | Exam type * |
| Both | `Exams!N8` | See Legend - Exam types: cluster of the SSD on your transcript. Several SSDs: the one with most credits. None stated: closest description. |

## 4. Remove the claimed evaluation distinction between blank and None

**Utility:** High.
**Reviewer suggestions:** Both; Instructions!C12.

**Recommended action:** Remove “A blank table is not a declaration of no experience”. Retain Provided / None as a completion aid, without implying different assessment outcomes unless an explicit policy supports that distinction.

**Constraints / approval:** Text only; preserve section-status controls and checks unless separately approved.

**My decision:** address

**Column changes approved:** <!-- none unless explicitly listed -->

**My implementation instructions:**

> just do it

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Instructions!B12` | Choose the section status |
| Both | `Instructions!C12` | On each category sheet choose Provided or None. A blank table is not a declaration of no experience. |

## 5. Align evidence-upload guidance with the admission notice and SOL

**Utility:** High.
**Reviewer suggestions:** Carlotta Instructions!B20; Laura Instructions!C20.

**Recommended action:** Replace the generic separate-upload instruction with guidance to follow the admission notice and SOL upload requirements. Preserve the need to substantiate claims; avoid inventing an additional upload requirement for every row.

**Constraints / approval:** Text only. Verify the actual submission workflow before final wording is adopted.

**My decision:** address

**Column changes approved:** <!-- none unless explicitly listed -->

**My implementation instructions:**

> remove instruction line 20: it's obvious that evidences will be uploaded on SOL

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Instructions!B20` | Attach evidence |
| Both | `Instructions!C20` | Submit supporting documents separately for every claim. |

## 6. Stop requiring failed exam attempts by default

**Utility:** Medium–high.
**Reviewer suggestions:** Both; Exams!D8.

**Recommended action:** Prefer passed or recognised exams unless an approved assessment criterion requires attempt history. Requiring failed attempts creates effort and uneven reporting across institutions. Keep Result pending a separate decision.

**Constraints / approval:** Reporting-policy change requires my agreement. Removing Result or any other column requires my explicit approval. Update both the result guidance and the sheet introduction consistently.

**My decision:** address

**Column changes approved:** remove the Result column

**My implementation instructions:**

> remove the result column, explain that only passed exams should be reported in the exam sheet
> rename the Result date column to "Exam date" and clarify that it is the date exam succes being recorded

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Exams!A3` | One row per exam attempt, failed ones included. Enter Degrees first: each exam links to a Degree ID and copies that degree's grading, which you can change. |
| Both | `Exams!D9` | Result * |
| Both | `Exams!D8` | Every attempt with a result, failed ones too. Skip courses not yet taken. |
| Both | `Exams!E9` | Result date * |
| Both | `Exams!E8` | Date of this attempt on the transcript. |

## 7. Move applicant details to a dedicated sheet

**Utility:** Medium.
**Reviewer suggestions:** Carlotta Instructions!A47; Laura Instructions!C8.

**Recommended action:** Separate identification fields from instructions. Preserve personal-field validation, the completeness check, and the reference-date links used for durations. Decide whether the reference date stays with instructions or moves with personal details.

**Constraints / approval:** Layout change; remove no information. Preserve formulas, editable inputs, ISO dates and protection.

**My decision:** address partially

**Column changes approved:** <!-- none unless explicitly listed -->

**My implementation instructions:**

> keep applicant details in the Instructions sheet, but put it at the top of the sheet, before the instructions.

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Instructions!B8` | Start with your details |
| Both | `Instructions!C8` | Enter your personal details below and the application deadline as Reference date. |
| Both | `Instructions!A47` | Applicant details |
| Both | `Instructions!A49` | Field |
| Both | `Instructions!B49` | Your answer |
| Both | `Instructions!C49` | Expected format / guidance |
| Both | `Instructions!F49` | Example (do not copy) |
| Both | `Instructions!A50` | First name(s) * |
| Both | `Instructions!A51` | Surname(s) * |
| Both | `Instructions!A52` | Birth date * |
| Both | `Instructions!A53` | Birth place * |
| Both | `Instructions!A54` | Citizenship * |
| Both | `Instructions!A56` | Reference date * |
| Both | `Instructions!C56` | Use the application deadline. All ongoing durations stop on this date. |

**Affected layout:** `Instructions!A47:H60` contains the personal-details block and completeness check. `B50:B54` are the applicant inputs; `B56` is the reference-date input. Their values are not copied here. Inspect and preserve formulas and validation when implementing the move.

## 8. Simplify degree terminology without excluding single-cycle qualifications

**Utility:** Medium.
**Reviewer suggestions:** Both; Degrees!C8 and I8.

**Recommended action:** Use Bachelor’s degree and Master’s degree / second-cycle qualification. Reduce distracting Italian examples, but retain a way to describe valid single-cycle qualifications and their actual formal duration.

**Constraints / approval:** Text only if qualification coverage is preserved. Rarity alone does not justify excluding qualifications.

**My decision:** address

**Column changes approved:** <!-- none unless explicitly listed -->

**My implementation instructions:**

> The options should be:
> - Bachelor’s degree / first-cycle qualidication\n(laurea)
> - Master’s degree / second-cycle qualification\n(laurea magistrale)
> - Single-cycle qualification\n(laurea magistrale a ciclo unico)
> Instructions should explain these categories and their common durations, including international examples too.

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Degrees!C9` | Qualification level |
| Both | `Degrees!C8` | Italy: laurea = Bachelor; laurea magistrale (also single-cycle) = Master. |
| Both | `Degrees!I9` | Formal duration (months) * |
| Both | `Degrees!I8` | Official full-time length, not your own time. Italy: laurea 36, magistrale 24, single-cycle 60. |

## 9. Define a standard overflow procedure

**Utility:** Medium.
**Reviewer suggestions:** Both; Instructions!C30.

**Recommended action:** Use a common template and remove the promise of individual expanded copies only after defining how applicants exceeding capacity should submit remaining records.

**Constraints / approval:** A procedure decision is required. Do not remove the only overflow instruction without a replacement.

**My decision:** address by removing the option

**Column changes approved:** <!-- none unless explicitly listed -->

**My implementation instructions:**

> Assume there will be no overflow, hence remove the instruction about asking the admissions office for an expanded copy.

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Instructions!B30` | If you run out of rows |
| Both | `Instructions!C30` | Ask the admissions office for an expanded copy. Capacity: 8 degrees, 200 exams, 30 activities per sheet, 20 language records. |

## 10. Retain structured exam grades, honours and grading metadata pending a merit decision

**Utility:** Medium; potentially high for merit review.
**Reviewer suggestions:** Both question grades and scale minimum; Laura also questions honours. Degrees!P8/P9 and Exams!I9/J8/J9/M9.

**Recommended action:** Retain these fields for now. Transcript availability does not eliminate the value of structured grades and honours for comparison. Minimum possible grade and minimum passing grade are distinct. The current generator uses degree grading settings for exam defaults and uses exam scales for validation.

**Constraints / approval:** Any removal requires my explicit approval. A removal must also address linked defaults, checks, validation, fixtures and tests; do not delete headers in isolation.

**My decision:** follow your recommendation

**Column changes approved:** <!-- none unless explicitly listed -->

**My implementation instructions:**

> Retain the fields, but:
> - for degrees, we ask the CGPA –column named as per the renaming decision above – and the CGPA scale min, pass threshold and max, plus the default grading system columns
> - for exams, we ask the grading system, defaulting to the linked degree's one, with possibility to override
> - in the instructions we explain the difference among final degree mark, weighted exam average, institutional (C)GPA, and grading system, clarifying that they could be different, so we allocate columns for them

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| Both | `Degrees!P9` | Exam scale minimum |
| Both | `Degrees!P8` | Lowest possible exam grade. Italy: 0. |
| Both | `Degrees!Q9` | Exam pass threshold |
| Both | `Degrees!Q8` | Lowest passing grade. Italy: 18. |
| Both | `Degrees!R9` | Exam scale maximum |
| Both | `Degrees!R8` | Highest grade, without honours. Italy: 30. |
| Both | `Degrees!S9` | Exam grading system |
| Both | `Degrees!S8` | How most exams of this degree are graded. Italy: Numeric (higher is better). |
| Both | `Exams!H9` | Grading system * |
| Both | `Exams!H8` | Copied from the linked degree; change it if this exam differs. Numeric needs minimum, pass and maximum; otherwise leave them blank. |
| Both | `Exams!I9` | Grade * |
| Both | `Exams!I8` | Numeric: a number within the scale (30 e lode: 30, Honours Yes). Pass/fail: Pass or Fail. Attendance only: Attended or Not attended. Otherwise: as written. |
| Both | `Exams!J9` | Scale minimum |
| Both | `Exams!J8` | Lowest possible grade. Italy: 0. |
| Both | `Exams!K9` | Pass threshold |
| Both | `Exams!K8` | Lowest passing grade. Italy: 18. |
| Both | `Exams!L9` | Scale maximum |
| Both | `Exams!L8` | Highest grade, without honours. Italy: 30. |
| Both | `Exams!M9` | Honours |
| Both | `Exams!M8` | Yes for lode / cum laude / distinction. |

## 11. Reconsider mandatory language self-assessments before deleting them

**Utility:** Medium–low.
**Reviewer suggestions:** Carlotta; Language skills!E7 (an example cell), concerning individual skill levels.

**Recommended action:** Consider making speaking, reading, writing and listening self-assessments optional. They have weaker evidential value than certification but can describe differences across skills. Preserve the explicit distinction from certified proficiency.

**Constraints / approval:** Removing any column requires my explicit approval. Changing requiredness should be agreed. The comment anchor is the Speaking example, while its wording refers broadly to individual skills.

**My decision:** address

**Column changes approved:** <!-- none unless explicitly listed -->

**My implementation instructions:**

> - Make the self-assessment columns appear/disappear based on a flag in the YAML configuration of a degree.
> - Also allow for the possibility to turn the "Language skills" sheet into an "English proficiency" sheet, with only English language skills and self-assessments (if the aforementioned flag is set to true). So the sheet for languages should have 3 levels of configuration –and the language_skills key in the YAML should reflect that–: 1) all languages, 2) only English, 3) disabled. In options 1 and 2 the self-assessment columns could be present or not depending on the flag in the YAML configuration of a degree.

- [x] Implemented and verified

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| carlotta | `Language skills!D9` | Certified CEFR * |
| laura | `Language skills!D9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!D8` | No certificate: Not assessed. Certificate without a CEFR level: Not stated. |
| laura | `Language skills!D8` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!E7` | B2 |
| laura | `Language skills!E7` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!E9` | Speaking self-assessment * |
| laura | `Language skills!E9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!E8` | Your own CEFR level, e.g. from your Europass CV. Native language: Not assessed. |
| laura | `Language skills!E8` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!F9` | Reading self-assessment * |
| laura | `Language skills!F9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!F8` | Your own CEFR level, e.g. from your Europass CV. Native language: Not assessed. |
| laura | `Language skills!F8` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!G9` | Writing self-assessment * |
| laura | `Language skills!G9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!G8` | Your own CEFR level, e.g. from your Europass CV. Native language: Not assessed. |
| laura | `Language skills!G8` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!H9` | Listening self-assessment * |
| laura | `Language skills!H9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!H8` | Your own CEFR level, e.g. from your Europass CV. Native language: Not assessed. |
| laura | `Language skills!H8` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!A3` | One row per language / certificate. Self-assessment does not prove a certified level. Evidence is required for a claimed certificate. |
| laura | `Language skills!A3` | Sheet absent from Laura’s workbook. |

## 12. Retain optional language score and scale pending a merit-use decision

**Utility:** Low priority for removal.
**Reviewer suggestions:** Carlotta; Language skills!M9 and N9.

**Recommended action:** Retain the optional original score and its scale for now. They may distinguish achievement within one CEFR level and support certificate checks. Preserve certificate/test context; do not remove the scale alone while retaining scores that need interpretation.

**Constraints / approval:** Both fields are already optional. Any column removal requires my explicit approval.

**My decision:** defer

**Column changes approved:** <!-- none unless explicitly listed -->

**My implementation instructions:**

> go with your recommendation

- [x] Retention verified; removal remains deferred.

### Target cells and current content

| Workbook | Cell | Current content |
|---|---|---|
| carlotta | `Language skills!D9` | Certified CEFR * |
| laura | `Language skills!D9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!J9` | Certificate type |
| laura | `Language skills!J9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!M9` | Score |
| laura | `Language skills!M9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!M8` | Optional original score. |
| laura | `Language skills!M8` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!N9` | Score scale |
| laura | `Language skills!N9` | Sheet absent from Laura’s workbook. |
| carlotta | `Language skills!N8` | Two numeric bounds separated by ;, e.g. 80;230. No conversion. |
| laura | `Language skills!N8` | Sheet absent from Laura’s workbook. |

## Overall instructions

**Apply these items:** <!-- List item numbers after editing the decisions above. -->

**Additional constraints:**

> <!-- Add cross-cutting instructions here. -->

## Implementation record — 2026-12-11

Items 1–11 implemented according to the edited instructions; item 7 keeps personal
information on Instructions and moves it above the guidance. Item 12 retains the
optional score and scale; removal remains deferred.

The user separately approved adding three overall-grade scale fields while retaining
all exam grading defaults. Overall-grade measure/source/direction are recorded in
Other details, so institutional GPA and exam scales cannot silently be conflated.

Key new coordinates (the target tables above remain a snapshot of the reviewed files):

- Instructions: personal inputs `B8:B12`, birth date `B10`, reference date `B14`,
  personal completeness check `A17`, numbered guidance from row 22, summary from row 56.
- Degrees: overall result `O`, its scale minimum / passing threshold / maximum `P:R`,
  exam scale minimum / passing threshold / maximum `S:U`, exam grading system `V`,
  Other details `W`, Check `X`. Headers remain row 9; inputs start at row 10.
- Exams: Result removed; Exam date `D`, Credits `E`, linked Hours per credit `F`,
  Grading system `G`, Grade `H`, scale minimum / passing threshold / maximum `I:K`,
  Honours `L`, Exam type `M`, Other details `N`, Check `O`.
- Both legends: `A6` now says Degree type or Exam type respectively.
- Language column coordinates depend on the YAML self-assessment flag.

Programme configuration:

```yaml
programme:
  language_skills: disabled  # disabled | all | english
  language_self_assessment: true  # include the four CEFR self-assessment columns
```

DTM remains disabled. IES remains all languages with self-assessment enabled.
English-only mode names the sheet English proficiency and restricts its language
selector to English. Example population reports omissions when adapting language
records to a programme's coverage.

Validation: static checks; 39 tests including LibreOffice recalculation; generation
of both programmes' XLSX/ODS files; inspection of rendered affected views. Both
authorized populated examples validate with zero technical errors; 54 warnings each
remain for missing source dates, details or exam grading scales. The
admission call and SOL workflow were not re-audited. No push or release performed.
