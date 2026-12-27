# hover-microgrid-risk-register

The Hover Energy integrated microgrid risk register, under version control.

## Ground rules

- **The workbook is the source of truth, as of 18 December 2026.** It is edited
  directly in Excel. `content/` and `build_register.py` are the historical
  record of how v1.0 to v1.3 were generated and are not updated when the
  workbook changes.
- **Never run `build_register.py` against an existing workbook.** It does not
  modify the workbook, it replaces it from `content/`, which would revert every
  manual edit made since v1.3 in one command. The script refuses unless passed
  `--force`. Do not pass `--force` without the user asking for a rebuild in
  those words and taking a backup first.
- There is no importer that reads the workbook back into `content/`. A rebuild
  means re-entering the intervening work by hand.
- The readable record of what changed lives in `fingerprint/risk_register.txt`.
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

## Structure

Historical, superseded 18 December 2026, kept as the record of how v1.0 to v1.3
were generated:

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

- Running `build_register.py`. See above. It is the one command that can lose
  real work here.
- Adding a risk by hand means inserting the row above the last row, so formulas
  and dropdowns are inherited, and filling the formula columns down rather than
  typing values into them. Columns N, O, P, Q, V, W, AB, AC and AK are formulas.
- Never renumber. Copies already issued to SharePoint cite the existing
  identifiers. New risks take the next number in sequence.
- The Risk Matrix tab counts over fixed row ranges. Rows added by hand are not
  automatically inside them. Extend the ranges or the dashboard undercounts.
- Column letters shift when a column is added. Any new column after M moves
  everything to its right, including the column numbers carried in
  `tools/fingerprint.py` and `tools/check_workbook.py`. Both must be updated in
  the same change, and `check_workbook.py` checks the column 40 header as a
  tripwire for exactly this.

## Committing the workbook

A workbook edited and saved in Excel carries its cached results already, so the
ordering problem that applies to a generated workbook does not arise in normal
use. It would arise again after a forced rebuild, and the check still guards it.

The flow is:

1. Edit in Excel, save, close.
2. `python tools/check_workbook.py`
3. Commit that file.

`tools/check_workbook.py` enforces it. Install it as a commit hook once per
clone:

    cp tools/pre-commit .git/hooks/pre-commit

`HOVER_SKIP_CHECK=1 git commit ...` overrides it for one commit.

Version tags point at the commit carrying the Excel-recalculated file.

## Push policy

Never push.  Garrett pushes.  Commit and stop.

Opening and saving in Excel is Garrett's step, so a push from this side would
publish a workbook whose cached values do not match its formulas.

## Repository conventions

These follow the standing conventions for every Hover repository: one canonical
filename, the version in the git tag, generated workbooks committed with a text
fingerprint, Excel-saved before commit, and dated snapshots exported from a tag
to SharePoint at release points. `gmmoran-kgm/hover-performance-workbook` is the
reference implementation.
