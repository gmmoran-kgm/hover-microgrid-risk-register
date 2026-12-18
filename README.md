# hover-microgrid-risk-register

Version control for the Hover Energy integrated microgrid risk register.

The register covers the proprietary HE4.5 vertical axis wind turbine, original
equipment manufacturer solar photovoltaic, battery energy storage, the rotating
genset, and the Microgrid Management System, together with the site and delivery
scope around them. 137 risks across 17 categories.

## What is here

| Path | What it is |
|---|---|
| `Hover_Microgrid_Risk_Register.xlsx` | The working copy. One canonical filename, no date or version in it. |
| `content/` | How v1.0 to v1.3 were generated. Historical. Superseded, see below. |
| `build_register.py` | The generator that built v1.0 to v1.3. Superseded, and guarded so it cannot overwrite. |
| `fingerprint/risk_register.txt` | Plain-text dump of the built workbook, regenerated on every commit. |
| `tools/fingerprint.py` | The script that writes the fingerprint. |
| `tools/check_workbook.py` | Refuses a workbook that is stale or not yet calculated. |
| `tools/pre-commit` | Runs the check, regenerates and stages the fingerprint. |

## Why the filename has no date or version in it

Outside this repo the convention is a date-prefixed name with a version suffix,
for example `20261218_v1_3_Hover_Microgrid_Risk_Register.xlsx`. That convention
exists to answer "which copy is which" when the only record is a folder listing.
Inside a repo, git answers that question, and keeping the dated names as well
would mean every version is stored twice and `git log` tells you nothing.

So the split is the same one used across the Hover repos:

- **Here**: one canonical file, history in git, tags for the versions that ship.
- **SharePoint**: date-prefixed snapshots, exported at release points, which stay
  the official company copies.

Export with the old naming when a version goes out:

    git tag -l
    git show v1.3:Hover_Microgrid_Risk_Register.xlsx > 20261218_v1_3_Hover_Microgrid_Risk_Register.xlsx

## The workbook is the source of truth

Until 18 December 2026 the risk content lived as plain text under `content/` and
the workbook was generated from it by `build_register.py`. That is no longer how
this register works. The workbook is now edited directly in Excel, and it is the
source of truth.

`content/` and `build_register.py` are kept as the record of how v1.0 to v1.3
were built. They do not carry anything added to the workbook by hand since v1.3,
and they are not updated when the workbook changes.

## How the workbook can be overwritten, and what stops it

`build_register.py` does not open the existing workbook and modify it. It
constructs a new one from `content/` and saves it over whatever is at
`Hover_Microgrid_Risk_Register.xlsx`. Running it would therefore discard every
manual edit made since v1.3, in one command, with no warning and no partial
loss. Everything would simply revert to v1.3.

Three things now stand in the way.

1. **The script refuses.** `build_register.py` exits without writing if the
   workbook already exists, and explains why. Overriding it takes an explicit
   `--force`, and the message tells you to take a backup from git first.

2. **The commit hook checks.** `tools/check_workbook.py` runs on every commit
   that touches the workbook and verifies it against itself. It will not catch a
   full revert to v1.3, because v1.3 is internally consistent, but it catches a
   bad hand edit.

3. **Git holds the history.** Every committed version of the workbook is
   recoverable. If a rebuild does happen, `git show HEAD:Hover_Microgrid_Risk_Register.xlsx`
   brings the last committed state back.

The protection that matters most is the first, and it is the reason the guard
exists rather than a note in a README that nobody reads at the moment they run a
one-word command.

If a from-scratch rebuild is ever genuinely wanted, it means re-entering by hand
into `content/` everything added to the workbook since v1.3. There is no
importer that reads the workbook back into `content/`.

## The fingerprint, and why it exists

`git diff` on an `.xlsx` says `Binary files differ` and nothing else. Excel also
rewrites the whole zip when the file is merely opened and closed, so the binary
changing does not mean the content changed.

The prose of each risk already diffs cleanly in `content/`. What the fingerprint
adds is everything that exists only after the build: the governing consequence
category, the highest consequence, the three scores, the three levels, the review
frequency, the level distribution and the scoring scales themselves.

Two lines per risk. The first carries identity and a short digest of the prose
fields, so a wording change shows without duplicating the prose. The second
carries every score and every derived value, so a scoring change touches one
line.

    git diff fingerprint/            # what actually changed
    git log -p -- fingerprint/       # the history of a single risk

If the fingerprint does not change, the commit carries no change to the register,
whatever the binary did.

## Requirements

Python 3.10 or later with `openpyxl`.

    pip install openpyxl

## Routine

1. Open `Hover_Microgrid_Risk_Register.xlsx` in Excel and make the change.
   Scores, prose, owners, status, new rows, all of it goes here.
2. Save and close.
3. Check:

       python tools/check_workbook.py

   It verifies the workbook against itself and must report no problems. See
   below for what it covers.
4. Commit. The hook re-runs the check and regenerates and stages the
   fingerprint.

       git add -A
       git commit -m "vN: what changed"
       git tag vN

5. Push, then export the dated snapshot from the tag to SharePoint if this
   version is being issued. Not every version goes to SharePoint.

       git push
       git push --tags
       git show vN:Hover_Microgrid_Risk_Register.xlsx > 20261218_v1_4_Hover_Microgrid_Risk_Register.xlsx

### Adding a risk by hand

Insert the new row above the last row so the formulas and the dropdowns are
inherited, then fill the hand-maintained columns. Give it the next identifier in
sequence; never renumber, because copies already issued cite the existing
numbers. Columns N, O, P, Q, V, W, AB, AC and AK are formulas and should be
filled down, not typed. Check that the Risk Matrix tab count ranges reach the new
last row.

### What the checker covers

Identifiers sequential, unique and well formed. Titles present and unique. Every
probability and consequence score a whole number 1 to 5. The highest consequence
and the governing consequence category correct. Each score equal to probability
times consequence. Each level matching the 5 by 5 matrix as published on the
Scoring Methodology tab of the same workbook. Residual no worse than inherent,
and target no worse than residual. Review frequency following the inherent level.
Category, subsystem, owner, strategy, status and proximity drawn from the
Taxonomy and Lists tab. No em dashes in the text columns.

The matrix and the permitted value lists are read from the workbook rather than
hardcoded, so a deliberate methodology change is honoured rather than flagged. A
matrix cell holding anything that is not a level name is an error.

Install the hook once per clone. `.git/hooks/` is not tracked by git.

    cp tools/pre-commit .git/hooks/pre-commit

To switch it off, delete `.git/hooks/pre-commit`. For one commit only, use
`HOVER_SKIP_CHECK=1 git commit ...`.

## Scoring

Each risk is scored three times: inherent, before the controls listed against it;
residual, with the controls that exist today; and target, once the planned
mitigation actions are complete.

Six consequence categories are scored independently and the highest governs:
personnel safety, asset and property, energy delivery and performance, schedule,
cost, and regulatory and permitting.

The risk level is read from the published 5 by 5 matrix by probability and
consequence, not calculated from the numeric score. The numeric score is carried
separately for sorting only. The matrix is deliberately not a pure product: a
consequence of 5 at a probability of 2 is not treated the same as a consequence
of 2 at a probability of 5.

Inherent scores stand as assessed. The consequence bands are deliberately not
widened to reduce the apparent inherent risk, so the inherent distribution is
weighted toward High. Management of the register runs on the residual and target
positions.

## Relationship to the controls scenario register

This register sits above the MMS Controls Scenario Register. Operational
detection and response scenarios live there and are not duplicated here. A risk
entry cites MG-SCN identifiers and open item numbers as evidence that a control
exists, not as a risk in its own right.

## Things that are not settled

Recorded as assumptions in the workbook and repeated here so they are visible in
the repository.

- **A-02.** The dollar and duration bands in the consequence scale have not been
  confirmed against Hover financial thresholds. Changing the band text on the
  Scoring Methodology tab does not change any score. The scores in register
  columns H to M are hand assigned and must be reviewed against revised bands.
- **A-05.** Hover owner entries are discipline and function names, not named
  individuals. They need mapping to the actual organization before the register
  is issued for action.
- **E-02.** No component-level failure mode and effects analysis has been
  performed. It can be added below this register if required.

## Tags predating the committed workbook

Tags `20261215_v1_1_risk_register`, `20261218_v1_2_risk_register` and
`20261218_v1_3_risk_register` predate the convention in this README. At those
commits the workbook was gitignored, so `git show <tag>:Hover_Microgrid_Risk_Register.xlsx`
will not produce a file. They are kept as a record of the source at each version.
The dated copies of v1.1, v1.2 and v1.3 are on SharePoint. Tags from `v1.3`
onward follow the convention and carry the workbook.

## Version history

- **v1.0**, 15 December 2026. First issue. 127 risks across 17 categories, seven
  tabs. Five consequence categories.
- **v1.1**, 15 December 2026. Regulatory and permitting added as a sixth
  consequence category, having previously been absorbed into schedule and cost.
  It became the governing consequence on 11 risks. Where it raised the governing
  consequence, residual and target consequence were raised by the same amount so
  the reduction originally judged for each risk was preserved. Inherent scoring
  was not otherwise changed.
- **v1.2**, 18 December 2026. Ten risks added from the Samson Bienstock risk
  review of December 2026, covering the building speed-up multiplier, the spoiler
  contribution, the bare rotor power coefficient against the measured 0.206, tip
  speed ratio tracking, protection failing to recognise a runaway, the integrity
  of the structural analysis itself, drivetrain and active line module function,
  and two gearbox selection and integration risks. His scoring, his category
  scheme and the energy model figures he quoted were not carried across: entries
  are scored by this register's own method, and where his figures conflicted with
  the current engineering position the current position was kept. Four of his
  rows were already covered by RSK-002, RSK-007, RSK-020 and RSK-001 and were not
  duplicated. 137 risks.
- **v1.3**, 18 December 2026. RSK-082 narrowed. The control system naming
  decision is made, so the entry now covers only the formal trademark and domain
  clearance that remains before either name is used externally. Inherent
  probability reduced from 4 to 3 and target probability from 2 to 1. The
  selected names are deliberately not written into the register until clearance
  is obtained, so that no entry has to be reworked if a name changes. 137 risks,
  no other entry changed. Repository restructured at this version to the standing
  Hover convention: canonical filename, workbook committed, fingerprint, tools
  and hook. The register content is identical to the v1.3 issued to SharePoint.

## Change of working method, 18 December 2026

The register was generated from text source for v1.0 to v1.3. From v1.3 onward
the workbook is edited directly in Excel and is the source of truth. This was a
deliberate decision, taken once the register was built and the remaining work
became editing rather than construction.

What changed with it: `build_register.py` gained a refuse-to-overwrite guard;
`tools/check_workbook.py` was rewritten to verify the workbook against itself
rather than against `content/`, since every legitimate hand edit now disagrees
with `content/` by definition; and the fingerprint became the primary readable
record of what changed, rather than a supplement to the content diff.
