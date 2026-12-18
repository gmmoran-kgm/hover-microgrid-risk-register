# Hover Microgrid Risk Register

Source and build tooling for the Hover Energy integrated microgrid risk register.

The register covers the proprietary HE4.5 vertical axis wind turbine, original
equipment manufacturer solar photovoltaic, battery energy storage, the rotating
genset, and the Microgrid Management System, together with the site and delivery
scope around them.

## How this repository works

The risk content is held as plain text in `content/`. The Excel workbook is
**generated** from that content by `build_register.py`. The workbook is not the
source of truth and is not committed.

This is the same pattern as the controls scenario register, where the database is
authoritative and the workbook is an export. The difference here is that the
source is plain text, so the whole register is reproducible from this repository
and every change to a risk shows as a readable line in a Git diff.

```
content/risks_a.py      VAWT: aerodynamics, over-speed, structural, mechanical
content/risks_b.py      Solar photovoltaic, battery storage, genset, switchgear and interconnection
content/risks_c.py      MMS and controls, site and roof, permitting, installation, operations, delivery
content/risks_d.py      Added at v1.2 from the Samson Bienstock risk review
content/reg_scores.py   Regulatory and permitting consequence score for each risk, in register order
build_register.py       Builds the workbook into out/
verify_register.py      Checks a built workbook against the content and the published matrix
out/                    Built workbooks. Contents are not committed.
```

## Requirements

Python 3.10 or later with `openpyxl` installed.

```
pip install openpyxl
```

## Building a new version

1. Edit the risk content in `content/`. Every risk is one entry with 26 fields,
   in the order documented at the top of `content/risks_a.py`.
2. If a risk is added or removed, add or remove the matching entry in
   `content/reg_scores.py`. The two must stay the same length and the same order.
   The build stops with an error if they do not match.
3. Open `build_register.py` and set `VERSION` and `RELEASE_DATE` near the top.
   `RAISED_DATE` is the date the register was first raised and does not change.
4. Build:

   ```
   python build_register.py
   ```

   The workbook is written to `out/` with a date-prefixed, versioned name, for
   example `20261215_v1_1_Hover_Microgrid_Risk_Register.xlsx`.
5. Open the workbook in Excel and save it. openpyxl writes formulas without
   cached values, so this step is what populates every derived cell. Until it is
   done the workbook reads as empty to anything other than Excel.
6. Verify:

   ```
   python verify_register.py
   ```

   This checks every derived value against the content and against the published
   5 by 5 matrix, and reports the level distribution. It must report no problems
   before the version is released.
7. Place the released workbook on SharePoint as a dated snapshot, in the same way
   as the controls scenario register.
8. Commit and tag:

   ```
   git add -A
   git commit -m "vX.Y: short description of what changed"
   git tag YYYYMMDD_vX_Y_risk_register
   git push
   git push --tags
   ```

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
consequence of 5 at a probability of 2 is not treated the same as a consequence of
2 at a probability of 5.

Inherent scores stand as assessed. The consequence bands are deliberately not
widened to reduce the apparent inherent risk, so the inherent distribution is
weighted toward High. Management of the register runs on the residual and target
positions. This is recorded as assumption A-11 in the workbook.

## Relationship to the controls scenario register

This register sits above the MMS Controls Scenario Register. Operational detection
and response scenarios live there and are not duplicated here. A risk entry cites
MG-SCN identifiers and open item numbers as evidence that a control exists, not as
a risk in its own right.

## Things that are not settled

These are recorded as assumptions in the workbook and are repeated here so they
are visible in the repository.

- **A-02.** The dollar and duration bands in the consequence scale have not been
  confirmed against Hover financial thresholds. Changing the band text on the
  Scoring Methodology tab does not change any score. The scores in register
  columns H to M are hand assigned and must be reviewed against revised bands.
- **A-05.** Hover owner entries are discipline and function names, not named
  individuals. They need mapping to the actual organization before the register is
  issued for action.
- **E-02.** No component-level failure mode and effects analysis has been
  performed. It can be added below this register if required.

## Do not edit the workbook and expect it to survive

Edits made directly in the generated workbook are lost at the next build. All
content changes go into `content/`. The only exception is deliberately overriding
a derived cell, which the workbook README tab explains, and which should be
reflected back into the source before the next version is built.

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
  review of December 2026, covering the building speed-up multiplier, the
  spoiler contribution, the bare rotor power coefficient against the measured
  0.206, tip speed ratio tracking, protection failing to recognise a runaway,
  the integrity of the structural analysis itself, drivetrain and active line
  module function, and two gearbox selection and integration risks. His
  scoring, his category scheme and the energy model figures he quoted were not
  carried across: entries are scored by this register's own method, and where
  his figures conflicted with the current engineering position the current
  position was kept. Four of his rows were already covered by RSK-002, RSK-007,
  RSK-020 and RSK-001 and were not duplicated. 137 risks.
- **v1.3**, 18 December 2026. RSK-082 narrowed. The control system naming
  decision is made, so the entry now covers only the formal trademark and
  domain clearance that remains before either name is used externally.
  Inherent probability reduced from 4 to 3 and target probability from 2 to 1.
  The selected names are deliberately not written into the register until
  clearance is obtained, so that no entry has to be reworked if a name
  changes. 137 risks, no other entry changed.
