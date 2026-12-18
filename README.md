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
| `content/` | The risk content as plain text. This is the source of truth. |
| `build_register.py` | Generates the workbook from `content/`. |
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

## Source of truth, and what is generated

The risk content lives as plain text under `content/`, and the workbook is built
from it. Hand edits to the workbook are lost at the next build. All content
changes go into `content/`.

The workbook is still committed, because the derived values exist only after
Excel has calculated it, and because the register is a deliverable that people
open rather than build.

```
content/risks_a.py      VAWT: aerodynamics, over-speed, structural, mechanical
content/risks_b.py      Solar photovoltaic, battery storage, genset, switchgear and interconnection
content/risks_c.py      MMS and controls, site and roof, permitting, installation, operations, delivery
content/risks_d.py      Added at v1.2 from the Samson Bienstock risk review
content/reg_scores.py   Regulatory and permitting consequence score per risk, in register order
```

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

1. Edit the risk content in `content/`. Adding a risk means a new tuple in a risk
   part **and** a new score in the same position in `content/reg_scores.py`. The
   build stops with an error if the two disagree.
2. Set `VERSION` and `RELEASE_DATE` near the top of `build_register.py`.
   `RAISED_DATE` is the date the register was first raised and does not change.
3. Build:

       python build_register.py

4. **Open the workbook in Excel and save it.** This fills the formula cache.
   Until it is done, every derived cell reads as empty to anything but Excel.
5. Check:

       python tools/check_workbook.py

   It verifies every derived value against the content and against the published
   5 by 5 matrix, and reports the level distribution. It must report no problems.
6. Commit. The hook refreshes the fingerprint and stages it.

       git add -A
       git commit -m "vN: what changed"
       git tag vN

7. Push, then export the dated snapshot from the tag to SharePoint if this
   version is being issued. Not every version goes to SharePoint.

       git push
       git push --tags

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
