#!/usr/bin/env python3
"""Check the risk register workbook against itself.

As of 18 December 2026 the workbook is the source of truth. It is edited
directly in Excel, and the text content under content/ is a historical record of
how versions v1.0 to v1.3 were generated. This script therefore verifies the
workbook internally rather than comparing it against content/.

It checks:

  * that the workbook carries cached formula results at all, which it does not
    until Excel has opened and saved it
  * identifiers sequential, unique and well formed, and titles present and unique
  * every probability and consequence score present and a whole number 1 to 5
  * the highest consequence and the governing consequence category correct
  * each risk score equal to its probability times its consequence
  * each risk level matching the 5 by 5 matrix as published on the Scoring
    Methodology tab of this same workbook
  * residual risk no worse than inherent, and target no worse than residual
  * review frequency following the inherent level
  * category, subsystem, owner, strategy, status and proximity drawn from the
    permitted values on the Taxonomy and Lists tab
  * no em dashes in the text columns

The matrix and the permitted value lists are read from the workbook, not
hardcoded, so a deliberate methodology change is honoured rather than flagged.
A matrix cell holding anything other than a level name is an error.

Usage:
    python tools/check_workbook.py                      the canonical workbook
    python tools/check_workbook.py path\\to\\file.xlsx     a named file

Exits 0 when the workbook is sound, 1 when it is not. tools/pre-commit runs it
automatically when the workbook is staged.
"""

import sys
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent.parent
CANONICAL = HERE / "Hover_Microgrid_Risk_Register.xlsx"

LEVELS = ("Extreme", "High", "Medium", "Low")
FREQ = {"Extreme": "Monthly", "High": "Quarterly",
        "Medium": "Semi-annual", "Low": "Annual"}

# Risk Register column numbers, 1 based.
C_ID, C_CAT, C_SUB, C_TITLE, C_DESC, C_TRIG = 1, 2, 3, 4, 5, 6
C_PINH = 7
C_CONS_FIRST, C_CONS_LAST = 8, 13
C_GOV, C_CINH, C_SINH, C_LINH = 14, 15, 16, 17
C_CTRL, C_EVID = 18, 19
C_PRES, C_CRES, C_SRES, C_LRES = 20, 21, 22, 23
C_STRAT, C_ACT = 24, 25
C_PTGT, C_CTGT, C_STGT, C_LTGT = 26, 27, 28, 29
C_OWN, C_EXT, C_STATUS, C_PROX, C_MILE = 30, 31, 32, 33, 34
C_FREQ = 37
C_STD, C_LINK, C_NOTE = 38, 39, 40
NCOL = 40

TEXT_COLS = (C_DESC, C_TRIG, C_CTRL, C_EVID, C_ACT, C_MILE, C_STD, C_LINK, C_NOTE)

# Taxonomy and Lists header text to the register column it governs.
TAXONOMY_TO_COLUMN = {
    "Risk Category": C_CAT,
    "Subsystem / Area": C_SUB,
    "Hover Owner": C_OWN,
    "Risk Response Strategy": C_STRAT,
    "Status": C_STATUS,
    "Proximity": C_PROX,
}


def val(ws, r, c):
    v = ws.cell(r, c).value
    return "" if v is None else v


def is_score(v):
    return isinstance(v, int) and 1 <= v <= 5


def read_matrix(wb, problems):
    """The 5 by 5 matrix as published on the Scoring Methodology tab."""
    if "Scoring Methodology" not in wb.sheetnames:
        problems.append("no Scoring Methodology tab, cannot read the risk matrix")
        return None
    sm = wb["Scoring Methodology"]
    matrix = []
    for p in range(5):
        row = []
        for c in range(5):
            cell = val(sm, 30 + p, 3 + c)
            if cell not in LEVELS:
                problems.append(
                    f"risk matrix cell at probability {p + 1}, consequence {c + 1} "
                    f"holds {cell!r}, which is not a level name"
                )
                return None
            row.append(cell)
        matrix.append(row)
    return matrix


def read_gov_labels(wb, problems):
    if "Scoring Methodology" not in wb.sheetnames:
        return None
    sm = wb["Scoring Methodology"]
    labels = [val(sm, 46 + i, 2) for i in range(6)]
    if not all(labels):
        problems.append("governing consequence labels at Scoring Methodology B46:B51 are incomplete")
        return None
    return labels


def read_taxonomy(wb):
    """Permitted values per register column, from the Taxonomy and Lists tab."""
    permitted = {}
    if "Taxonomy & Lists" not in wb.sheetnames:
        return permitted
    tx = wb["Taxonomy & Lists"]
    for c in range(1, tx.max_column + 1):
        header = str(val(tx, 4, c))
        for name, col in TAXONOMY_TO_COLUMN.items():
            if header.startswith(name):
                values = set()
                r = 5
                while val(tx, r, c):
                    values.add(val(tx, r, c))
                    r += 1
                if values:
                    permitted[col] = (name, values)
    return permitted


def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else CANONICAL
    if not path.exists():
        sys.exit(f"Not found: {path}")

    wb = load_workbook(path, data_only=True)
    if "Risk Register" not in wb.sheetnames:
        sys.exit("No Risk Register tab in this workbook.")
    rg = wb["Risk Register"]

    problems = []

    if val(rg, 2, NCOL) != "Notes":
        problems.append(
            f"column {NCOL} header is {val(rg, 2, NCOL)!r}, expected 'Notes'. "
            "The column layout has changed, so the column numbers in this script "
            "and in tools/fingerprint.py need updating."
        )

    last = 2
    r = 3
    while val(rg, r, C_ID):
        last = r
        r += 1
    count = last - 2
    if count == 0:
        sys.exit("No risk rows found.")

    if val(rg, 3, C_LINH) == "":
        sys.exit(
            "The workbook carries no cached formula results.\n"
            "Open it in Excel and save it, then run this again."
        )

    matrix = read_matrix(wb, problems)
    gov_labels = read_gov_labels(wb, problems)
    permitted = read_taxonomy(wb)

    inherent = Counter()
    residual = Counter()
    target = Counter()
    governing = Counter()
    titles = []

    for i in range(count):
        r = 3 + i
        rid = val(rg, r, C_ID)
        expected = f"RSK-{i + 1:03d}"
        if rid != expected:
            problems.append(f"row {r}: identifier is {rid!r}, expected {expected}")
            continue

        title = val(rg, r, C_TITLE)
        if not title:
            problems.append(f"{rid}: title is empty")
        titles.append(title)

        p = val(rg, r, C_PINH)
        cons = [val(rg, r, c) for c in range(C_CONS_FIRST, C_CONS_LAST + 1)]
        if not is_score(p):
            problems.append(f"{rid}: probability is {p!r}, expected a whole number 1 to 5")
            continue
        bad = [j for j, v in enumerate(cons) if not is_score(v)]
        if bad:
            names = ", ".join(str(C_CONS_FIRST + j) for j in bad)
            problems.append(f"{rid}: consequence score in column(s) {names} is not a whole number 1 to 5")
            continue

        cmax = val(rg, r, C_CINH)
        if cmax != max(cons):
            problems.append(f"{rid}: highest consequence is {cmax}, expected {max(cons)}")
        if gov_labels:
            want = gov_labels[cons.index(max(cons))]
            if val(rg, r, C_GOV) != want:
                problems.append(
                    f"{rid}: governing consequence category is {val(rg, r, C_GOV)!r}, expected {want!r}"
                )

        for label, pc, cc, sc, lc in (
            ("inherent", C_PINH, C_CINH, C_SINH, C_LINH),
            ("residual", C_PRES, C_CRES, C_SRES, C_LRES),
            ("target", C_PTGT, C_CTGT, C_STGT, C_LTGT),
        ):
            pv, cv = val(rg, r, pc), val(rg, r, cc)
            if not is_score(pv) or not is_score(cv):
                problems.append(f"{rid}: {label} probability or consequence is not a whole number 1 to 5")
                continue
            if val(rg, r, sc) != pv * cv:
                problems.append(
                    f"{rid}: {label} score is {val(rg, r, sc)}, expected {pv * cv}"
                )
            if matrix and val(rg, r, lc) != matrix[pv - 1][cv - 1]:
                problems.append(
                    f"{rid}: {label} level is {val(rg, r, lc)!r}, but the matrix gives "
                    f"{matrix[pv - 1][cv - 1]!r} at probability {pv}, consequence {cv}"
                )

        inh_s, res_s, tgt_s = val(rg, r, C_SINH), val(rg, r, C_SRES), val(rg, r, C_STGT)
        if isinstance(res_s, int) and isinstance(inh_s, int) and res_s > inh_s:
            problems.append(f"{rid}: residual risk {res_s} is higher than inherent risk {inh_s}")
        if isinstance(tgt_s, int) and isinstance(res_s, int) and tgt_s > res_s:
            problems.append(f"{rid}: target risk {tgt_s} is higher than residual risk {res_s}")

        lvl = val(rg, r, C_LINH)
        if lvl in FREQ and val(rg, r, C_FREQ) != FREQ[lvl]:
            problems.append(
                f"{rid}: review frequency is {val(rg, r, C_FREQ)!r}, expected "
                f"{FREQ[lvl]!r} for an inherent level of {lvl}"
            )

        for col, (name, values) in permitted.items():
            v = val(rg, r, col)
            if v and v not in values:
                problems.append(
                    f"{rid}: {name} is {v!r}, which is not on the Taxonomy and Lists tab"
                )

        for col in TEXT_COLS:
            v = val(rg, r, col)
            if isinstance(v, str) and "\u2014" in v:
                problems.append(f"{rid}: em dash in column {col}")

        inherent[lvl] += 1
        residual[val(rg, r, C_LRES)] += 1
        target[val(rg, r, C_LTGT)] += 1
        governing[val(rg, r, C_GOV)] += 1

    for title, n in Counter(titles).items():
        if n > 1:
            problems.append(f"duplicate risk title, {n} times: {title}")

    print(f"Workbook: {path.name}")
    print(f"Risks checked: {count}")
    print(f"Inherent: {dict(inherent)}")
    print(f"Residual: {dict(residual)}")
    print(f"Target:   {dict(target)}")
    print(f"Governing consequence: {dict(governing)}")
    print()

    if problems:
        print(f"PROBLEMS FOUND: {len(problems)}")
        for p in problems[:50]:
            print(f"  {p}")
        if len(problems) > 50:
            print(f"  and {len(problems) - 50} more")
        return 1

    print("No problems found.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
