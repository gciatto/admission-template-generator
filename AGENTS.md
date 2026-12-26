# Repository instructions

This repository builds blank applicant evidence workbooks for master's admissions.

- Read README.md before changing the generation pipeline.
- The generator is `tools/generate.py`; it builds each workbook in memory with
  `tools/build_layout.py`. Programme definitions belong in `programmes/*.yml` or
  `programmes/*.yaml`, not in Python. No workbook is tracked in the repository.
- Preserve the layout's input fields, table borders, ISO date formats, validations,
  formula IDs, hidden dropdown sheet, and sheet/workbook protection.
- Never put real applicant data, credentials, or filled workbooks in this repo,
  except the user-authorized test profile `tests/fixtures/gc-applicant.yml` and the
  user-authorized anonymized pilot fixtures `tests/fixtures/pilot-*-applicant.yml`.
  `tests/fixtures/tutorial-applicant.yml` is entirely invented: its rows cover unusual cases,
  `_note` becomes a cell comment, and `_warning: true` marks a check left red on purpose.
  Raw evidence, credentials and filled workbooks must not be committed.
  User-authorized `example-` workbooks from these fixtures may be generated,
  validated and uploaded as the GitHub Actions artifact `applicant-examples`.
  Only the `example-tutorial-` workbooks may be attached to GitHub releases.
- Yellow inherited defaults must stay editable. IDs, lookups, durations and checks
  must stay locked. Defaults must stay blank until the row title is entered,
  preserve numeric zero, and take exam grading settings from the linked degree
  when Degree ID changes.
- Degree and exam selectors contain cluster names and Other, never individual
  codes, Unknown or Not applicable. Legends remain visible, read-only, without
  Excel tables or filter buttons.
- Changes must work with public Python dependencies on GitHub-hosted Ubuntu.
- Keep fixes small. Add a focused unittest for nontrivial behaviour changes.
- Manage dependencies with uv (`uv add`, `uv add --dev`); never hand-edit `uv.lock`.
- Run `uv run poe static-checks`, `uv run poe test` and `uv run poe generate`
  before delivering changes.
  If LibreOffice is unavailable, report that ODS checks were skipped.
- Inspect affected workbook views when changing layout or colours. Do not treat
  sheet protection as encryption or Excel validation as proof that a claim is true.
- Do not push or create a GitHub repository unless the user asks.
