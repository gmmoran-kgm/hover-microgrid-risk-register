#!/usr/bin/env python3
"""Refuse a risk register workbook that is stale or not yet calculated.

Checks every derived value in the workbook against the source content under
content/ and against the published 5 by 5 matrix. Run it after every build and
before every commit. Exits 0 when the workbook is sound, 1 when it is not.

Usage:
    python tools/check_workbook.py                      the canonical workbook
    python tools/check_workbook.py path\\to\\file.xlsx     a named file

The workbook must have been recalculated first, by opening and saving it in
Excel. openpyxl writes formulas without cached values, so an unrecalculated
workbook reads back as empty and this script reports that rather than passing
silently. tools/pre-commit runs this automatically when the workbook is staged.
"""

import sys
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE / "content"))

from risks_a import RISKS_A          # noqa: E402
from risks_b import RISKS_B          # noqa: E402
from risks_c import RISKS_C          # noqa: E402
from risks_d import RISKS_D          # noqa: E402
from reg_scores import REG_SCORES    # noqa: E402

SRC = RISKS_A + RISKS_B + RISKS_C + RISKS_D

MATRIX = [
    ["Low",    "Low",    "Low",    "Medium",  "Medium"],
    ["Low",    "Low",    "Medium", "Medium",  "High"],
    ["Low",    "Medium", "Medium", "High",    "High"],
    ["Medium", "Medium", "High",   "High",    "Extreme"],
    ["Medium", "High",   "High",   "Extreme", "Extreme"],
]
GOV = ["Personnel safety", "Asset and property", "Energy delivery",
       "Schedule", "Cost", "Regulatory and permitting"]
FREQ = {"Extreme": "Monthly", "High": "Quarterly",
        "Medium": "Semi-annual", "Low": "Annual"}

# Register column numbers, 1 based
C_ID, C_CAT, C_SUB, C_TITLE = 1, 2, 3, 4
C_PINH = 7
C_CONS_FIRST, C_CONS_LAST = 8, 13
C_GOV, C_CINH, C_SINH, C_LINH = 14, 15, 16, 17
C_PRES, C_CRES, C_SRES, C_LRES = 20, 21, 22, 23
C_PTGT, C_CTGT, C_STGT, C_LTGT = 26, 27, 28, 29
C_FREQ = 37
NCOL = 40


CANONICAL = HERE / "Hover_Microgrid_Risk_Register.xlsx"


def default_workbook():
    if not CANONICAL.exists():
        sys.exit(f"Not found: {CANONICAL.name}. Run build_register.py first.")
    return CANONICAL


def main():
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else default_workbook()
    if not path.exists():
        sys.exit(f"Not found: {path}")

    wb = load_workbook(path, data_only=True)
    if "Risk Register" not in wb.sheetnames:
        sys.exit("No Risk Register tab in this workbook.")
    rg = wb["Risk Register"]

    problems = []
    inherent = Counter()
    residual = Counter()
    target = Counter()
    governing = Counter()

    expected_rows = len(SRC)
    if len(REG_SCORES) != expected_rows:
        problems.append(f"reg_scores has {len(REG_SCORES)} entries, content has {expected_rows}")

    if rg.cell(2, NCOL).value != "Notes":
        problems.append(f"Column {NCOL} header is not Notes. Column layout has changed.")

    for i, risk in enumerate(SRC):
        r = 3 + i
        rid = f"RSK-{i + 1:03d}"

        if rg.cell(r, C_ID).value != rid:
            problems.append(f"row {r}: Risk ID is {rg.cell(r, C_ID).value}, expected {rid}")
            continue
        if rg.cell(r, C_TITLE).value != risk[2]:
            problems.append(f"{rid}: title does not match the source content")

        p = rg.cell(r, C_PINH).value
        cons = [rg.cell(r, c).value for c in range(C_CONS_FIRST, C_CONS_LAST + 1)]

        if None in cons or p is None:
            problems.append(f"{rid}: blank score cell. Has the workbook been recalculated?")
            continue
        if cons[:5] != list(risk[6:11]):
            problems.append(f"{rid}: consequence scores do not match the source content")
        if cons[5] != REG_SCORES[i]:
            problems.append(f"{rid}: regulatory score does not match reg_scores")

        cinh = rg.cell(r, C_CINH).value
        if cinh is None:
            problems.append(f"{rid}: derived cells are empty. Recalculate the workbook first.")
            continue
        if cinh != max(cons):
            problems.append(f"{rid}: highest consequence is {cinh}, expected {max(cons)}")
        if rg.cell(r, C_GOV).value != GOV[cons.index(max(cons))]:
            problems.append(f"{rid}: governing consequence category is wrong")
        if rg.cell(r, C_SINH).value != p * cinh:
            problems.append(f"{rid}: inherent score is not probability times consequence")
        if rg.cell(r, C_LINH).value != MATRIX[p - 1][cinh - 1]:
            problems.append(f"{rid}: inherent level does not match the published matrix")

        rp, rc = rg.cell(r, C_PRES).value, rg.cell(r, C_CRES).value
        tp, tc = rg.cell(r, C_PTGT).value, rg.cell(r, C_CTGT).value
        if rg.cell(r, C_SRES).value != rp * rc:
            problems.append(f"{rid}: residual score is not probability times consequence")
        if rg.cell(r, C_LRES).value != MATRIX[rp - 1][rc - 1]:
            problems.append(f"{rid}: residual level does not match the published matrix")
        if rg.cell(r, C_STGT).value != tp * tc:
            problems.append(f"{rid}: target score is not probability times consequence")
        if rg.cell(r, C_LTGT).value != MATRIX[tp - 1][tc - 1]:
            problems.append(f"{rid}: target level does not match the published matrix")

        if rp * rc > p * cinh:
            problems.append(f"{rid}: residual risk is higher than inherent risk")
        if tp * tc > rp * rc:
            problems.append(f"{rid}: target risk is higher than residual risk")

        if rg.cell(r, C_FREQ).value != FREQ[rg.cell(r, C_LINH).value]:
            problems.append(f"{rid}: review frequency does not follow the inherent level")

        for col in (5, 18, 25):
            text = rg.cell(r, col).value
            if text and "\u2014" in text:
                problems.append(f"{rid}: em dash in column {col}")

        inherent[rg.cell(r, C_LINH).value] += 1
        residual[rg.cell(r, C_LRES).value] += 1
        target[rg.cell(r, C_LTGT).value] += 1
        governing[rg.cell(r, C_GOV).value] += 1

    titles = [risk[2] for risk in SRC]
    for title, count in Counter(titles).items():
        if count > 1:
            problems.append(f"duplicate risk title: {title}")

    print(f"Workbook: {path.name}")
    print(f"Risks checked: {len(SRC)}")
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
