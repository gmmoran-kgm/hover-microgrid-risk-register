# hover-microgrid-risk-register

The Hover Energy integrated microgrid risk register, under version control.

## Ground rules

- The risk content under `content/` is the source of truth. The workbook is
  generated from it. Never hand-edit the workbook and expect the change to
  survive: it is lost at the next build. Edits go into `content/`.
- The workbook is nonetheless committed, at one canonical filename, because the
  derived values exist only after Excel has calculated it. The readable record
  of what changed lives in `fingerprint/risk_register.txt`.
- Never renumber risks. Risk IDs are positional in the build, so new risks are
  appended to a content part rather than inserted, and existing IDs do not move.
  Copies already issued to SharePoint cite those IDs.
- Scores are hand assigned. The build derives the governing consequence
  category, the highest consequence, the three risk scores, the three risk
  levels and the review frequency, and nothing else.
- The risk level comes from the published 5 by 5 matrix on the Scoring
  Methodology tab, by lookup, never from the numeric product. Changing the
  matrix changes every level in the register, so treat it as a methodology
  change and say so in the commit message.
- Inherent scores stand as assessed. Do not widen the consequence bands to
  reduce the apparent inherent risk. See assumption A-11 in the workbook.
- Every risk carries a residual score no higher than its inherent score, and a
  target score no higher than its residual. `tools/check_workbook.py` enforces
  this.
- State the basis for any figure quoted in a risk description. Where a figure
  comes from published literature rather than measurement of the HE4.5, say so
  in the entry, as the technical library review does.
- American English. No contractions and no em dashes anywhere in the content,
  the workbook or the documentation.

## Structure

- `content/risks_a.py` - VAWT: aerodynamics, over-speed, structural, mechanical
- `content/risks_b.py` - solar photovoltaic, battery storage, genset, switchgear
  and interconnection
- `content/risks_c.py` - MMS and controls, site and roof, permitting,
  installation, operations, project delivery
- `content/risks_d.py` - added at v1.2 from the Samson Bienstock risk review
- `content/reg_scores.py` - the regulatory and permitting consequence score for
  each risk, in register order. Must stay the same length and order as the
  concatenation of the risk parts. The build asserts this.

Each risk is one tuple of 26 fields, in the order documented at the top of
`content/risks_a.py`. The regulatory score is the 27th field and lives in
`reg_scores.py` because it was added at v1.1, after the parts were written.

## Things that are easy to get wrong

- Adding a risk means editing two files. A new tuple in a risk part and a new
  score in `reg_scores.py`, in the same position.
- The regulatory and permitting category can raise a risk's governing
  consequence. Where it does, the build raises the residual and target
  consequence by the same amount so the reduction originally judged for that
  risk is preserved rather than flattened. See assumption A-12.
- `build_register.py` writes formulas, not values. Every derived cell is empty
  until Excel opens and saves the file.
- The Risk Matrix tab counts over a fixed row range. Adding risks extends the
  register, and the build regenerates the ranges, but a workbook edited by hand
  in Excel will not have them extended.
- Column letters shift when a column is added. Any new column after M moves
  everything to its right, including the references in `tools/fingerprint.py`
  and `tools/check_workbook.py`, which both carry the column numbers.

## Committing the workbook

`build_register.py` writes the workbook with no cached formula results. Excel
recalculates on open, but `openpyxl`, the fingerprint and every downstream
reader take the cache, so a script-written file serves whatever the cache last
held.

So the flow is:

1. `python build_register.py`
2. **Open the workbook in Excel and save it.** This is the step that fills the
   cache.
3. Commit that file.

`tools/check_workbook.py` enforces it. Install it as a commit hook once per
clone:

    cp tools/pre-commit .git/hooks/pre-commit

`HOVER_SKIP_CHECK=1 git commit ...` overrides it for one commit.

Version tags point at the commit carrying the Excel-recalculated file.

## Repository conventions

These follow the standing conventions for every Hover repository: one canonical
filename, the version in the git tag, generated workbooks committed with a text
fingerprint, Excel-saved before commit, and dated snapshots exported from a tag
to SharePoint at release points. `gmmoran-kgm/hover-performance-workbook` is the
reference implementation.
