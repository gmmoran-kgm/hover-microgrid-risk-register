#!/usr/bin/env python3
"""Build the Hover Energy microgrid risk register workbook."""

import os
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE / "content"))
from risks_a import RISKS_A
from risks_b import RISKS_B
from risks_c import RISKS_C
from risks_d import RISKS_D
from reg_scores import REG_SCORES

RISKS = RISKS_A + RISKS_B + RISKS_C + RISKS_D
N = len(RISKS)
assert len(REG_SCORES) == N, (len(REG_SCORES), N)
assert all(isinstance(v, int) and 1 <= v <= 5 for v in REG_SCORES)

# ---------------------------------------------------------------------------
# Release settings. Change these two for each new version, then run this script.
VERSION = "v1.3"
RELEASE_DATE = "2026-12-18"      # issue date of this version: filename and Last Reviewed
RAISED_DATE = "2026-12-15"       # date the register was first raised; does not change
# ---------------------------------------------------------------------------

TODAY = RELEASE_DATE
FONT_NAME = "Carlito"
FONT_SIZE = 11

# One canonical filename, no date and no version in it. The version lives in the
# git tag. Dated snapshots are exported from a tag at release points, never
# built here. See README.md.
OUT = str(HERE / "Hover_Microgrid_Risk_Register.xlsx")

# ---------------------------------------------------------------------------
# SUPERSEDED AS OF 18 DECEMBER 2026.
#
# The workbook is now the source of truth and is edited directly in Excel. The
# content files under content/ are a historical record of how versions v1.0 to
# v1.3 were generated, and they do not carry anything added to the workbook by
# hand since. Running this script rebuilds the workbook from those files and
# destroys every manual edit made since v1.3.
#
# This guard exists because that command is one word long and the loss would be
# silent and total.
# ---------------------------------------------------------------------------
if os.path.exists(OUT) and "--force" not in sys.argv:
    sys.exit(
        "build_register.py: refusing to overwrite an existing workbook.\n"
        "\n"
        "The workbook is the source of truth as of 18 December 2026 and is edited\n"
        "directly in Excel. content/ is a historical snapshot of v1.3 and does not\n"
        "hold anything added by hand since. Rebuilding would discard all of it.\n"
        "\n"
        "If a from-scratch rebuild is genuinely wanted, move the existing workbook\n"
        "aside first so it can be recovered, then pass --force:\n"
        "\n"
        "    git show HEAD:Hover_Microgrid_Risk_Register.xlsx > backup.xlsx\n"
        "    python build_register.py --force\n"
    )

# ----------------------------------------------------------------------------
# Styles
# ----------------------------------------------------------------------------
BASE = Font(name=FONT_NAME, size=FONT_SIZE)
BOLD = Font(name=FONT_NAME, size=FONT_SIZE, bold=True)
HDR_FONT = Font(name=FONT_NAME, size=FONT_SIZE, bold=True, color="FFFFFF")
TITLE_FONT = Font(name=FONT_NAME, size=16, bold=True, color="1F3864")
SUB_FONT = Font(name=FONT_NAME, size=12, bold=True, color="1F3864")

THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

WRAP_TOP = Alignment(wrap_text=True, vertical="top", horizontal="left")
CENTER_TOP = Alignment(wrap_text=True, vertical="top", horizontal="center")
HDR_ALIGN = Alignment(wrap_text=True, vertical="center", horizontal="center")

GROUPS = [
    ("Risk identification",          "A", "F",  "1F3864"),
    ("Inherent risk assessment",     "G", "Q",  "7B2E2E"),
    ("Existing controls",            "R", "S",  "1F5C3A"),
    ("Residual risk",                "T", "W",  "8A5A00"),
    ("Risk response",                "X", "Y",  "3F3F76"),
    ("Target risk",                  "Z", "AC", "0F5C70"),
    ("Ownership and tracking",       "AD", "AK", "4A4A4A"),
    ("Traceability",                 "AL", "AN", "5B3A6B"),
]

HEADERS = [
    ("Risk ID", 11, CENTER_TOP),
    ("Risk Category", 22, WRAP_TOP),
    ("Subsystem / Area", 17, WRAP_TOP),
    ("Risk Title", 40, WRAP_TOP),
    ("Risk Description", 62, WRAP_TOP),
    ("Trigger / Leading Indicator", 38, WRAP_TOP),
    ("Inherent Probability (1-5)", 10, CENTER_TOP),
    ("Consequence: Personnel Safety", 11, CENTER_TOP),
    ("Consequence: Asset and Property", 11, CENTER_TOP),
    ("Consequence: Energy Delivery and Performance", 11, CENTER_TOP),
    ("Consequence: Schedule", 11, CENTER_TOP),
    ("Consequence: Cost", 11, CENTER_TOP),
    ("Consequence: Regulatory and Permitting", 11, CENTER_TOP),
    ("Governing Consequence Category", 18, CENTER_TOP),
    ("Inherent Consequence (highest)", 11, CENTER_TOP),
    ("Inherent Risk Score", 11, CENTER_TOP),
    ("Inherent Risk Level", 14, CENTER_TOP),
    ("Existing Controls", 62, WRAP_TOP),
    ("Control Evidence and Traceability", 42, WRAP_TOP),
    ("Residual Probability (1-5)", 10, CENTER_TOP),
    ("Residual Consequence (1-5)", 10, CENTER_TOP),
    ("Residual Risk Score", 11, CENTER_TOP),
    ("Residual Risk Level", 14, CENTER_TOP),
    ("Risk Response Strategy", 14, CENTER_TOP),
    ("Planned Mitigation Actions", 62, WRAP_TOP),
    ("Target Probability (1-5)", 10, CENTER_TOP),
    ("Target Consequence (1-5)", 10, CENTER_TOP),
    ("Target Risk Score", 11, CENTER_TOP),
    ("Target Risk Level", 14, CENTER_TOP),
    ("Hover Owner", 20, WRAP_TOP),
    ("External Party", 22, WRAP_TOP),
    ("Status", 13, CENTER_TOP),
    ("Proximity", 17, WRAP_TOP),
    ("Target Resolution Milestone", 32, WRAP_TOP),
    ("Date Raised", 12, CENTER_TOP),
    ("Last Reviewed", 12, CENTER_TOP),
    ("Review Frequency", 13, CENTER_TOP),
    ("Linked Standards", 34, WRAP_TOP),
    ("Linked Scenarios and Open Items", 30, WRAP_TOP),
    ("Notes", 46, WRAP_TOP),
]
NCOL = len(HEADERS)
assert NCOL == 40

# Column index helpers (1-based)
C_ID, C_CAT, C_SUB, C_TITLE, C_DESC, C_TRIG = 1, 2, 3, 4, 5, 6
C_PINH = 7
C_CSAF, C_CAST, C_CPER, C_CSCH, C_CCST, C_CREG = 8, 9, 10, 11, 12, 13
C_GOV, C_CINH, C_SINH, C_LINH = 14, 15, 16, 17
C_CTRL, C_EVID = 18, 19
C_PRES, C_CRES, C_SRES, C_LRES = 20, 21, 22, 23
C_STRAT, C_ACT = 24, 25
C_PTGT, C_CTGT, C_STGT, C_LTGT = 26, 27, 28, 29
C_OWN, C_EXT, C_STATUS, C_PROX, C_MILE = 30, 31, 32, 33, 34
C_RAISED, C_REVIEWED, C_FREQ = 35, 36, 37
C_STD, C_LINK, C_NOTE = 38, 39, 40
CONSEQ_COLS = (C_CSAF, C_CAST, C_CPER, C_CSCH, C_CCST, C_CREG)

# Status overrides: items already actively in progress
IN_PROGRESS_TITLES = {
    "Augmented rotor power coefficient is unverified on HE4.5 geometry",
    "Diverter augmentation factor has never been measured on this geometry",
    "CPP 2D CFD and 1:4 wind tunnel results disagree by a large factor",
    "Design tip speed ratio is not settled",
    "No over-speed protection independent of the generator",
    "Direct-drive versus geared drivetrain decision is not committed",
    "Gearbox setpoints are undefined pending OEM specification",
    "Supervisory controller platform decision is not made",
    "State-level and site-wide configuration lists diverge from the required-resource rule",
    "Residual wrong-template content in the 559 to 593 scenario block",
    "Excel export of the register is stale against the database",
    "Turbine controller naming and scope are not finalized",
    "Diverter roof shaft structural interface assumption is unconfirmed",
    "Signal update rates are largely undefined",
    "Standards crosswalk scope rows carry prose instead of explicit scenario lists",
    "Prototype schedule depends on an external consultant test campaign",
}

LEVEL_FILLS = {
    "Extreme": ("C00000", "FFFFFF", True),
    "High":    ("E06C00", "FFFFFF", True),
    "Medium":  ("FFC000", "000000", False),
    "Low":     ("A9D08E", "000000", False),
}

# 5x5 matrix, rows = probability 1..5, columns = consequence 1..5
MATRIX = [
    ["Low",    "Low",    "Low",    "Medium", "Medium"],
    ["Low",    "Low",    "Medium", "Medium", "High"],
    ["Low",    "Medium", "Medium", "High",   "High"],
    ["Medium", "Medium", "High",   "High",   "Extreme"],
    ["Medium", "High",   "High",   "Extreme", "Extreme"],
]

PROB_SCALE = [
    (1, "Rare", "Not expected over the design life. Below about 1 percent likelihood over 20 years."),
    (2, "Unlikely", "Could occur but is not expected. About 1 to 10 percent over the design life."),
    (3, "Possible", "Credible and has occurred on comparable systems. About 10 to 50 percent over the design life, or roughly once in 10 to 20 site-years."),
    (4, "Likely", "Expected to occur at least once. About 50 to 90 percent over the design life, or roughly once in 1 to 10 site-years."),
    (5, "Almost certain", "Expected to occur repeatedly. Above 90 percent over the design life, or more than once per site-year."),
]

CONSEQ_SCALE = [
    ("Personnel Safety", [
        "No injury potential.",
        "First aid case.",
        "Medical treatment or lost time injury.",
        "Serious injury or permanent disability.",
        "Fatality, or multiple serious injuries.",
    ]),
    ("Asset and Property", [
        "Under 5,000 dollars of damage.",
        "5,000 to 50,000 dollars.",
        "50,000 to 250,000 dollars.",
        "250,000 to 1,000,000 dollars.",
        "Above 1,000,000 dollars, loss of a site, or damage to the host building.",
    ]),
    ("Energy Delivery and Performance", [
        "Under 1 percent of annual energy, or a brief interruption.",
        "1 to 5 percent of annual energy.",
        "5 to 15 percent of annual energy, or a multi-day outage.",
        "15 to 30 percent of annual energy, or an extended outage.",
        "Above 30 percent of annual energy, a permanent derate, or breach of a performance commitment.",
    ]),
    ("Schedule", [
        "Under one week of delay.",
        "One to four weeks.",
        "One to three months.",
        "Three to six months.",
        "Above six months, or a program stop.",
    ]),
    ("Cost", [
        "Under 10,000 dollars.",
        "10,000 to 100,000 dollars.",
        "100,000 to 500,000 dollars.",
        "500,000 to 2,000,000 dollars.",
        "Above 2,000,000 dollars.",
    ]),
    ("Regulatory and Permitting", [
        "No regulatory or permitting consequence.",
        "Additional evidence or documentation required, or a minor permit condition.",
        "Permit delay, a permit condition that changes the design, or a reportable non-compliance.",
        "Permit refusal at a site, loss of certification or listing eligibility, or enforcement action.",
        "Loss of the ability to install or operate in a market, or withdrawal of an approval, listing or interconnection agreement.",
    ]),
]

GOV_LABELS = ["Personnel safety", "Asset and property", "Energy delivery", "Schedule", "Cost",
              "Regulatory and permitting"]

STANDARDS_BASIS = [
    ("Wind turbine design", "IEC 61400-2", "Design requirements for small wind turbines. The stated structural and safety design basis for the HE4.5. Governs load cases, protection functions, and the loss of load and emergency protection test requirements."),
    ("Wind turbine design", "IEC 61400-1", "Design requirements for wind turbines. Referenced for extreme wind load cases beyond the small turbine scope."),
    ("Wind turbine design", "IEC 61400-12-1", "Power performance measurement. The basis for any measured power curve or power coefficient claim."),
    ("Wind turbine design", "IEC 61400-11", "Acoustic noise measurement. Applied as far as it is applicable to a roof-mounted vertical axis machine."),
    ("Wind turbine design", "IEC 61400-24", "Lightning protection for wind turbines."),
    ("Wind turbine design", "ACP / AWEA small wind standard", "Small wind turbine performance and safety certification. Relevant to the certification route decision."),
    ("Microgrid controls", "IEEE 2030.7", "Specification of microgrid controllers. The functional basis for the MMS supervisory layer."),
    ("Microgrid controls", "IEEE 2030.8", "Testing of microgrid controllers. The basis for factory and site acceptance test design."),
    ("Interconnection", "IEEE 1547 and IEEE 1547.1", "Interconnection and interoperability of distributed energy resources, and the conformance test procedures. Governs anti-islanding, voltage and frequency ride-through, and grid support functions."),
    ("Interconnection", "UL 1741 SA and SB", "Inverter and converter certification for grid support functions. Demonstrates IEEE 1547 compliance by listing rather than by test."),
    ("Electrical code", "NEC Article 690", "Solar photovoltaic systems, including rapid shutdown and arc fault protection."),
    ("Electrical code", "NEC Article 705", "Interconnected electric power production sources, including non-export provisions."),
    ("Electrical code", "NEC Article 706", "Energy storage systems."),
    ("Electrical safety", "NFPA 70E", "Electrical safety in the workplace. Applies to maintenance on a live multi-source rooftop system."),
    ("Energy storage fire", "NFPA 855", "Installation of stationary energy storage systems. Governs rooftop battery siting, separation, explosion control and fire protection."),
    ("Energy storage fire", "UL 9540 and UL 9540A", "Energy storage system safety listing, and the thermal runaway fire propagation test method the fire code relies on."),
    ("Fire code", "IFC Chapter 12", "Energy systems. The adopted fire code basis for the array, the battery and the engine."),
    ("Engine systems", "NFPA 37, NFPA 110 and NFPA 30", "Stationary engines, emergency and standby power systems, and flammable liquid storage."),
    ("Structural", "ASCE 7", "Minimum design loads. Governs rooftop wind pressures and zones, snow and drift loading, and seismic requirements for nonstructural components."),
    ("Structural", "IBC", "Building code. Governs the structural alteration and the rooftop structure."),
    ("Structural", "AISC 341", "Seismic provisions for structural steel buildings. Tracked in the controls register standards crosswalk."),
    ("Machinery safety", "ISO 12100", "Risk assessment and risk reduction for machinery. The method basis for the machinery hazard assessment."),
    ("Functional safety", "IEC 61508 and IEC 61511", "Functional safety of electrical and programmable systems. The basis for integrity requirements on protective functions."),
    ("Occupational safety", "OSHA 1910 and OSHA 1926", "General industry and construction standards. Governs fall protection, lockout and tagout, and rigging operations."),
    ("Cybersecurity", "IEC 62443", "Industrial automation and control system security. The architecture basis for the MMS security design."),
    ("Alarm management", "ISA 18.2 and IEC 62682", "Alarm systems for the process industries. The basis for alarm rationalization across the scenario set."),
    ("Risk management", "ISO 31000", "Risk management guidelines. The method basis for this register."),
    ("Air quality", "EPA 40 CFR Part 60 Subpart JJJJ and Part 63 Subpart ZZZZ", "Stationary spark ignition and compression ignition engine emission standards. Governs genset classification and run-hour limits."),
    ("Aviation", "14 CFR Part 77", "Objects affecting navigable airspace. Governs the FAA notice screen."),
    ("Quality", "ISO 9001", "Quality management systems. The basis for manufacturing control and design change control."),
]

ASSUMPTIONS = [
    ("A-01", "Scoring basis", "Risks are scored against the full build, meaning wind plus solar photovoltaic plus battery energy storage plus genset plus battery management system integration, as directed. Configurations with fewer resources will carry a different, generally lower, exposure for several entries.", "Confirmed by Garrett Moran, 15 December 2026."),
    ("A-02", "Cost and schedule bands", "The dollar and duration bands in the consequence scale are a starting proposal and have not been confirmed against Hover financial thresholds. They should be set against the figure at which a loss becomes material to the company before the register is used for any external purpose. Changing the band text on the Scoring Methodology tab does not change any score: the scores in columns H to M are hand assigned and must be reviewed against the revised bands.", "Open. Under review by Garrett Moran as of 15 December 2026."),
    ("A-11", "Inherent scoring is not softened", "Inherent scores stand as assessed. The consequence bands are deliberately not widened to reduce the apparent inherent risk, so the inherent distribution is weighted toward High. Management of the register runs on the residual and target positions, which are spread across all four levels.", "Confirmed by Garrett Moran, 15 December 2026."),
    ("A-12", "Effect of adding the sixth consequence category", "Regulatory and permitting was added at v1.1. Where it raised the governing consequence for a risk, the residual and target consequence for that risk were raised by the same amount, capped at 5, so the consequence reduction originally judged for the risk was preserved rather than flattened. Probability scores were not changed.", "Register convention, applied at v1.1."),
    ("A-03", "Relationship to the controls scenario register", "This register sits above the MMS Controls Scenario Register. Operational detection and response scenarios remain in that register and are not duplicated here. A risk entry cites scenario identifiers as evidence that a control exists, not as a risk in its own right.", "Confirmed by Garrett Moran, 15 December 2026."),
    ("A-04", "Inherent scoring convention", "Inherent scores are assessed before the controls listed in the Existing Controls column, not before all possible controls and not with the equipment absent. Residual scores reflect the controls that exist today. Target scores reflect the position once the planned mitigation actions are complete.", "Register convention."),
    ("A-05", "Owner names", "Hover owner entries use discipline and function names rather than individual names. They should be mapped to the actual Hover organization and to named individuals before the register is issued for action.", "Open. Requires confirmation."),
    ("A-06", "Review frequency", "Review frequency is derived from the inherent risk level by formula: Extreme is monthly, High is quarterly, Medium is semi-annual and Low is annual. Override the rule by replacing the formula in the cell if a specific risk needs a different cadence.", "Register convention."),
    ("A-07", "Consequence categories", "Six consequence categories are scored: personnel safety, asset and property, energy delivery and performance, schedule, cost, and regulatory and permitting. Regulatory and permitting was added at v1.1, having previously been absorbed into schedule and cost, which understated the permitting, authority having jurisdiction, certification and interconnection entries. Reputational consequence is deliberately not scored separately and remains absorbed into cost.", "Closed. Confirmed by Garrett Moran, 15 December 2026."),
    ("A-08", "Probability horizon", "Probability is assessed over the design life of an installation for operational risks, and over the remaining development program for development, certification and commercial risks. The two are not directly comparable, which is why the governing consequence category is recorded for every entry.", "Register convention."),
    ("A-09", "Site basis", "Site and delivery risks are assessed against a generic urban commercial or industrial building with an existing roof, in a United States jurisdiction. They are not assessed against any specific named project.", "Register convention."),
    ("A-10", "Source of technical content", "Technical risk content draws on the HE4.5 technical library review of 14 December 2026, the over-speed braking authority analysis of 14 December 2026, the MMS Controls Scenario Register and its database, the VAWT system requirements document, the structural statement of work and the Basis of Design. Figures quoted from those sources carry their original basis, which in several cases is published literature rather than measurement of the HE4.5.", "Register convention."),
]

EXCLUSIONS = [
    ("E-01", "Operational control scenarios", "Detection, response and recovery logic for individual operating and fault scenarios. Held in the MMS Controls Scenario Register, 610 scenarios."),
    ("E-02", "Component-level failure mode analysis", "A design or process failure mode and effects analysis at component level. Not performed. Can be added below this register if required."),
    ("E-03", "Named project risks", "Risks specific to an individual customer project, site or contract."),
    ("E-04", "Corporate and financial risks", "Funding, investor relations, insurance program structure and general corporate risk, other than where they bear directly on the platform."),
    ("E-05", "Other Hover projects", "Risks belonging to other Hover or KGM Consultants engagements."),
]


def style_cell(cell, font=BASE, align=WRAP_TOP, fill=None, border=True):
    cell.font = font
    cell.alignment = align
    if fill:
        cell.fill = fill
    if border:
        cell.border = BOX


def sheet_header(ws, title, subtitle):
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = subtitle
    ws["A2"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True, color="595959")
    ws.row_dimensions[1].height = 24


# ============================================================================
wb = Workbook()

# ---------------------------------------------------------------- README ---
ws = wb.active
ws.title = "README & Navigation"
ws.sheet_properties.tabColor = "1F3864"
ws.column_dimensions["A"].width = 30
ws.column_dimensions["B"].width = 110

rows = [
    ("TITLE", "Hover Energy Microgrid Risk Register", ""),
    ("SUB", f"Version {VERSION}  |  Issued {TODAY}  |  Integrated platform risk register", ""),
    ("BLANK", "", ""),
    ("H", "Purpose", ""),
    ("T", "Scope", "Integrated rooftop microgrid platform: the proprietary HE4.5 vertical axis wind turbine, original equipment manufacturer solar photovoltaic, battery energy storage, rotating genset, and the Microgrid Management System, together with the site and delivery scope that surrounds them."),
    ("T", "Form", "One integrated register covering safety, technical, performance, schedule, supply, regulatory and commercial risk, categorized rather than split across separate documents."),
    ("T", "Method", "ISO 31000. Each risk is scored three times: inherent, before the controls listed against it; residual, with the controls that exist today; and target, once the planned mitigation actions are complete. Six consequence categories are scored independently and the highest governs."),
    ("T", "What this register is not", "It is not the MMS Controls Scenario Register. Operational detection and response scenarios live there and are not duplicated here. Scenario identifiers appear in this register only as evidence that a control exists."),
    ("BLANK", "", ""),
    ("H", "Tabs", ""),
    ("T", "Risk Register", f"The register itself. {N} risk entries, one per row, from row 3 down."),
    ("T", "Scoring Methodology", "The probability scale, the six consequence scales, the 5 by 5 risk matrix, and the response strategy definitions. The matrix and the category labels on this tab are referenced by formula from the register, so moving cells on this tab will break the register."),
    ("T", "Risk Matrix", "Counts by inherent, residual and target position, and summaries by category, subsystem, owner and status. Entirely formula driven."),
    ("T", "Taxonomy & Lists", "The permitted values behind the register dropdowns."),
    ("T", "Standards Basis", "Every standard and code the register refers to, with what it governs."),
    ("T", "Assumptions & Exclusions", "The assumptions this register rests on, and what is deliberately out of scope."),
    ("BLANK", "", ""),
    ("H", "Which cells to edit", ""),
    ("T", "Edit directly", "Columns A to M, R to U, X to AA, and AD to AJ. These are hand maintained. The score columns G to M, T, U, Z and AA accept whole numbers from 1 to 5 only and carry a dropdown."),
    ("T", "Do not edit, these are formulas", "Columns N, O, P, Q, V, W, AB, AC and AK. They derive the governing consequence category, the highest consequence, the risk scores, the risk levels and the review frequency. Overwriting one breaks the link to the published matrix."),
    ("T", "Adding a risk", "Insert a row above the last row so the formulas and the dropdowns are inherited, then fill the hand-maintained columns. Assign the next Risk ID in sequence. Check that the Risk Matrix tab count ranges still reach the last row."),
    ("T", "Overriding a derived value", "Replace the formula in that one cell with a literal and record the reason in the Notes column, so the override is visible rather than silent."),
    ("BLANK", "", ""),
    ("H", "Conventions", ""),
    ("T", "Risk ID", "RSK-001 upward in a single sequence. Category is a separate column rather than being coded into the identifier, which matches the MG-SCN convention in the controls register."),
    ("T", "Review frequency", "Derived from the inherent risk level: Extreme is monthly, High is quarterly, Medium is semi-annual, Low is annual."),
    ("T", "Dates", "ISO format, yyyy-mm-dd."),
    ("T", "Font", "Carlito 11 point, matching the Hover document convention."),
    ("BLANK", "", ""),
    ("H", "Known gaps in this version", ""),
    ("T", "Consequence categories", "Regulatory and permitting consequence, and reputational consequence, are not scored separately. See assumption A-07."),
    ("T", "Cost and schedule bands", "The dollar and duration bands in the consequence scale are a proposal and have not been confirmed against Hover thresholds. See assumption A-02."),
    ("T", "Owner names", "Owners are discipline and function names, not individuals. See assumption A-05."),
    ("T", "Component level", "No component-level failure mode and effects analysis has been performed. See exclusion E-02."),
]

r = 1
for kind, a, b in rows:
    if kind == "TITLE":
        ws.cell(row=r, column=1, value=a).font = TITLE_FONT
        ws.row_dimensions[r].height = 24
    elif kind == "SUB":
        ws.cell(row=r, column=1, value=a).font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True, color="595959")
    elif kind == "H":
        c = ws.cell(row=r, column=1, value=a)
        c.font = SUB_FONT
    elif kind == "T":
        ws.cell(row=r, column=1, value=a).font = BOLD
        ws.cell(row=r, column=1).alignment = WRAP_TOP
        c = ws.cell(row=r, column=2, value=b)
        c.font = BASE
        c.alignment = WRAP_TOP
        ws.row_dimensions[r].height = max(16, 15 * (len(b) // 105 + 1))
    r += 1

ws.sheet_view.showGridLines = False

# -------------------------------------------------------- RISK REGISTER ---
rg = wb.create_sheet("Risk Register")
rg.sheet_properties.tabColor = "C00000"

# row 1 group bands
for label, c1, c2, color in GROUPS:
    rg.merge_cells(f"{c1}1:{c2}1")
    cell = rg[f"{c1}1"]
    cell.value = label
    cell.font = HDR_FONT
    cell.fill = PatternFill("solid", fgColor=color)
    cell.alignment = HDR_ALIGN
    cell.border = BOX
rg.row_dimensions[1].height = 20

# row 2 headers
group_color_by_col = {}
for label, c1, c2, color in GROUPS:
    from openpyxl.utils import column_index_from_string
    for ci in range(column_index_from_string(c1), column_index_from_string(c2) + 1):
        group_color_by_col[ci] = color

for i, (name, width, align) in enumerate(HEADERS, start=1):
    cell = rg.cell(row=2, column=i, value=name)
    cell.font = HDR_FONT
    cell.fill = PatternFill("solid", fgColor=group_color_by_col[i])
    cell.alignment = HDR_ALIGN
    cell.border = BOX
    rg.column_dimensions[get_column_letter(i)].width = width
rg.row_dimensions[2].height = 46

# data
for idx, rk in enumerate(RISKS):
    row = 3 + idx
    (cat, sub, title, desc, trig,
     p, cs, ca, cp, csh, cc,
     ctrl, evid, rp, rc, strat, act, tp, tc,
     own, ext, prox, mile, std, link, note) = rk

    status = "In Progress" if title in IN_PROGRESS_TITLES else "Open"

    # Regulatory and permitting is the sixth consequence category, added at v1.1.
    # Where it raises the governing consequence, the residual and target consequence
    # are raised by the same amount, capped at 5, so the reduction originally judged
    # for each risk is preserved rather than silently flattened.
    creg = REG_SCORES[idx]
    old_max = max(cs, ca, cp, csh, cc)
    new_max = max(old_max, creg)
    delta = new_max - old_max
    if delta:
        rc = min(5, rc + delta)
        tc = min(5, tc + delta)

    vals = {
        C_ID: f"RSK-{idx + 1:03d}",
        C_CAT: cat,
        C_SUB: sub,
        C_TITLE: title,
        C_DESC: desc,
        C_TRIG: trig,
        C_PINH: p,
        C_CSAF: cs, C_CAST: ca, C_CPER: cp, C_CSCH: csh, C_CCST: cc, C_CREG: creg,
        C_GOV: f"=INDEX('Scoring Methodology'!$B$46:$B$51,MATCH({get_column_letter(C_CINH)}{row},"
               f"{get_column_letter(C_CSAF)}{row}:{get_column_letter(C_CREG)}{row},0))",
        C_CINH: f"=MAX({get_column_letter(C_CSAF)}{row}:{get_column_letter(C_CREG)}{row})",
        C_SINH: f"={get_column_letter(C_PINH)}{row}*{get_column_letter(C_CINH)}{row}",
        C_LINH: f"=INDEX('Scoring Methodology'!$C$30:$G$34,{get_column_letter(C_PINH)}{row},{get_column_letter(C_CINH)}{row})",
        C_CTRL: ctrl if ctrl else "None recorded.",
        C_EVID: evid if evid else "None recorded.",
        C_PRES: rp,
        C_CRES: rc,
        C_SRES: f"={get_column_letter(C_PRES)}{row}*{get_column_letter(C_CRES)}{row}",
        C_LRES: f"=INDEX('Scoring Methodology'!$C$30:$G$34,{get_column_letter(C_PRES)}{row},{get_column_letter(C_CRES)}{row})",
        C_STRAT: strat,
        C_ACT: act,
        C_PTGT: tp,
        C_CTGT: tc,
        C_STGT: f"={get_column_letter(C_PTGT)}{row}*{get_column_letter(C_CTGT)}{row}",
        C_LTGT: f"=INDEX('Scoring Methodology'!$C$30:$G$34,{get_column_letter(C_PTGT)}{row},{get_column_letter(C_CTGT)}{row})",
        C_OWN: own,
        C_EXT: ext if ext else "None",
        C_STATUS: status,
        C_PROX: prox,
        C_MILE: mile,
        C_RAISED: RAISED_DATE,
        C_REVIEWED: RELEASE_DATE,
        C_FREQ: (f'=IF({get_column_letter(C_LINH)}{row}="Extreme","Monthly",'
                 f'IF({get_column_letter(C_LINH)}{row}="High","Quarterly",'
                 f'IF({get_column_letter(C_LINH)}{row}="Medium","Semi-annual","Annual")))'),
        C_STD: std if std else "None specific",
        C_LINK: link if link else "None",
        C_NOTE: note if note else "",
    }

    for ci in range(1, NCOL + 1):
        cell = rg.cell(row=row, column=ci, value=vals[ci])
        align = HEADERS[ci - 1][2]
        cell.font = BASE
        cell.alignment = align
        cell.border = BOX
        if ci in (C_PINH,) + CONSEQ_COLS + (C_CINH, C_SINH,
                  C_PRES, C_CRES, C_SRES, C_PTGT, C_CTGT, C_STGT):
            cell.number_format = "0"
        if ci in (C_RAISED, C_REVIEWED):
            cell.number_format = "@"
        # shade the formula-derived columns so they are visibly not for editing
        if ci in (C_GOV, C_CINH, C_SINH, C_LINH, C_SRES, C_LRES, C_STGT, C_LTGT, C_FREQ):
            cell.fill = PatternFill("solid", fgColor="F2F2F2")

    # size the row to the tallest wrapped field in it
    wrapped = [(desc, 62), (title, 40), (trig, 38), (vals[C_CTRL], 62),
               (vals[C_EVID], 42), (act, 62), (vals[C_NOTE], 46), (mile, 32),
               (std if std else "", 34), (link if link else "", 30)]
    lines = max(1, max(-(-len(t) // w) for t, w in wrapped))
    rg.row_dimensions[row].height = min(13.6 * lines + 6, 200)

LAST = 2 + N

rg.freeze_panes = "E3"
rg.auto_filter.ref = f"A2:{get_column_letter(NCOL)}{LAST}"
rg.sheet_view.zoomScale = 85

# conditional formatting on the three level columns
for col in (C_LINH, C_LRES, C_LTGT):
    L = get_column_letter(col)
    rng = f"{L}3:{L}{LAST}"
    for level, (bg, fg, bold) in LEVEL_FILLS.items():
        rg.conditional_formatting.add(
            rng,
            CellIsRule(operator="equal", formula=[f'"{level}"'],
                       fill=PatternFill("solid", bgColor=bg),
                       font=Font(name=FONT_NAME, size=FONT_SIZE, color=fg, bold=bold)),
        )

# conditional formatting on probability and consequence cells: graded shade
for col in (C_PINH,) + CONSEQ_COLS + (C_CINH, C_PRES, C_CRES, C_PTGT, C_CTGT):
    L = get_column_letter(col)
    rng = f"{L}3:{L}{LAST}"
    for val, bg in ((5, "F4B6B6"), (4, "F8D2B6"), (3, "FBE8B6"), (2, "E2EFDA"), (1, "F2F2F2")):
        rg.conditional_formatting.add(
            rng,
            CellIsRule(operator="equal", formula=[str(val)],
                       fill=PatternFill("solid", bgColor=bg)),
        )

# data validations
dv_score = DataValidation(type="list", formula1='"1,2,3,4,5"', allow_blank=False,
                          showErrorMessage=True, errorTitle="Score out of range",
                          error="Enter a whole number from 1 to 5. See the Scoring Methodology tab.")
rg.add_data_validation(dv_score)
for col in (C_PINH,) + CONSEQ_COLS + (C_PRES, C_CRES, C_PTGT, C_CTGT):
    L = get_column_letter(col)
    dv_score.add(f"{L}3:{L}{LAST}")

dv_strat = DataValidation(type="list", formula1='"Mitigate,Avoid,Transfer,Accept"', allow_blank=False)
rg.add_data_validation(dv_strat)
dv_strat.add(f"{get_column_letter(C_STRAT)}3:{get_column_letter(C_STRAT)}{LAST}")

dv_status = DataValidation(type="list", formula1='"Open,In Progress,Monitoring,Closed"', allow_blank=False)
rg.add_data_validation(dv_status)
dv_status.add(f"{get_column_letter(C_STATUS)}3:{get_column_letter(C_STATUS)}{LAST}")

# header comments documenting the derived columns
rg.cell(row=2, column=C_GOV).comment = Comment(
    "Formula. Returns the consequence category that governs this risk, being the highest of the six "
    "scored categories. Labels are read from Scoring Methodology cells B46 to B51.", "Risk register")
rg.cell(row=2, column=C_CREG).comment = Comment(
    "Added at v1.1. Before this, regulatory and permitting consequence was absorbed into schedule and "
    "cost, which understated the permitting, AHJ, certification and interconnection entries. Where this "
    "category raised the governing consequence, the residual and target consequence were raised by the "
    "same amount so the reduction originally judged for the risk was preserved.", "Risk register")
rg.cell(row=2, column=C_LINH).comment = Comment(
    "Formula. Reads the published 5 by 5 matrix on Scoring Methodology cells C30 to G34, by probability "
    "row and consequence column. The level is taken from the matrix, not from the numeric score, so a high "
    "consequence at low probability is not understated.", "Risk register")
rg.cell(row=2, column=C_PINH).comment = Comment(
    "Inherent probability is assessed before the controls listed in the Existing Controls column, "
    "not with the equipment absent. See assumption A-04.", "Risk register")

# ---------------------------------------------------- SCORING METHODOLOGY ---
sm = wb.create_sheet("Scoring Methodology")
sm.sheet_properties.tabColor = "7B2E2E"
sm.sheet_view.showGridLines = False
for col, w in (("A", 12), ("B", 22), ("C", 34), ("D", 34), ("E", 34), ("F", 34), ("G", 34)):
    sm.column_dimensions[col].width = w

sm["A1"] = "Risk Scoring Methodology"
sm["A1"].font = TITLE_FONT
sm["A2"] = "5 by 5 matrix. Method basis ISO 31000. Referenced by formula from the Risk Register: do not move cells B46 to B51 or C30 to G34."
sm["A2"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True, color="595959")

sm["A4"] = "1. Probability scale"
sm["A4"].font = SUB_FONT
for j, h in enumerate(["Score", "Label", "Definition"], start=1):
    c = sm.cell(row=5, column=j, value=h)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="7B2E2E")
    c.alignment = HDR_ALIGN
    c.border = BOX
for i, (score, label, defn) in enumerate(PROB_SCALE):
    row = 6 + i
    sm.cell(row=row, column=1, value=score).number_format = "0"
    sm.cell(row=row, column=2, value=label)
    sm.cell(row=row, column=3, value=defn)
    sm.merge_cells(start_row=row, start_column=3, end_row=row, end_column=7)
    for j in range(1, 8):
        style_cell(sm.cell(row=row, column=j), align=CENTER_TOP if j == 1 else WRAP_TOP)
    sm.row_dimensions[row].height = 30

sm["A12"] = "2. Consequence scales"
sm["A12"].font = SUB_FONT
sm["A13"] = ("Six categories are scored independently for each risk. The governing consequence is the "
             "highest of the six. Dollar and duration bands are a starting proposal and are not yet "
             "confirmed against Hover thresholds: see assumption A-02.")
sm.merge_cells("A13:G13")
sm["A13"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True)
sm["A13"].alignment = WRAP_TOP
sm.row_dimensions[13].height = 30

hdr_row = 15
sm.cell(row=hdr_row, column=1, value="Category")
for k in range(1, 6):
    sm.cell(row=hdr_row, column=1 + k, value=f"{k}")
for j in range(1, 7):
    c = sm.cell(row=hdr_row, column=j)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="7B2E2E")
    c.alignment = HDR_ALIGN
    c.border = BOX
for i, (cat_name, levels) in enumerate(CONSEQ_SCALE):
    row = hdr_row + 1 + i
    sm.cell(row=row, column=1, value=cat_name).font = BOLD
    style_cell(sm.cell(row=row, column=1))
    for k, text in enumerate(levels):
        c = sm.cell(row=row, column=2 + k, value=text)
        style_cell(c)
    sm.row_dimensions[row].height = 58
sm.column_dimensions["A"].width = 22

sm["A22"] = "3. Risk matrix"
sm["A22"].font = SUB_FONT
sm["A23"] = ("The risk level is read from this matrix by probability and consequence, not calculated from "
             "the numeric score. The numeric score, probability multiplied by consequence, is carried "
             "separately in the register for sorting only. The matrix is deliberately not a pure product: "
             "a consequence of 5 at a probability of 2 is not treated the same as a consequence of 2 at a "
             "probability of 5.")
sm.merge_cells("A23:G24")
sm["A23"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True)
sm["A23"].alignment = WRAP_TOP

sm["A26"] = "Rows are probability 1 to 5. Columns are consequence 1 to 5."
sm["A26"].font = BOLD

sm.cell(row=28, column=2, value="Consequence").font = BOLD
sm.cell(row=28, column=2).alignment = HDR_ALIGN
sm.merge_cells("C28:G28")
sm.cell(row=28, column=3, value="Consequence 1 (lowest) to 5 (highest)").font = BOLD
sm.cell(row=28, column=3).alignment = HDR_ALIGN

sm.cell(row=29, column=1, value="Probability").font = BOLD
sm.cell(row=29, column=1).alignment = HDR_ALIGN
sm.cell(row=29, column=2, value="").font = BOLD
for k in range(1, 6):
    c = sm.cell(row=29, column=2 + k, value=k)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="7B2E2E")
    c.alignment = HDR_ALIGN
    c.border = BOX
    c.number_format = "0"

for pi in range(5):
    row = 30 + pi
    c = sm.cell(row=row, column=2, value=pi + 1)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="7B2E2E")
    c.alignment = HDR_ALIGN
    c.border = BOX
    c.number_format = "0"
    for ci in range(5):
        level = MATRIX[pi][ci]
        bg, fg, bold = LEVEL_FILLS[level]
        cell = sm.cell(row=row, column=3 + ci, value=level)
        cell.font = Font(name=FONT_NAME, size=FONT_SIZE, color=fg, bold=bold)
        cell.fill = PatternFill("solid", fgColor=bg)
        cell.alignment = HDR_ALIGN
        cell.border = BOX
    sm.row_dimensions[row].height = 20
sm.merge_cells("A30:A34")
sm["A30"].alignment = Alignment(horizontal="center", vertical="center", text_rotation=90)
sm["A30"] = "Probability 1 to 5"
sm["A30"].font = BOLD

sm["A36"] = "4. Risk response strategies"
sm["A36"].font = SUB_FONT
strategies = [
    ("Mitigate", "Reduce the probability, the consequence, or both, by action Hover takes."),
    ("Avoid", "Remove the risk by changing the design, the scope or the market so the exposure does not arise."),
    ("Transfer", "Move the financial consequence to another party by insurance, warranty or contract. The event is not prevented."),
    ("Accept", "Take no further action. Used only where the residual risk is tolerable and the cost of further action is not justified. Recorded deliberately, not by default."),
]
for j, h in enumerate(["Strategy", "Meaning"], start=1):
    c = sm.cell(row=37, column=j, value=h)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="7B2E2E")
    c.alignment = HDR_ALIGN
    c.border = BOX
for i, (s, m) in enumerate(strategies):
    row = 38 + i
    sm.cell(row=row, column=1, value=s).font = BOLD
    style_cell(sm.cell(row=row, column=1))
    sm.cell(row=row, column=2, value=m)
    sm.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
    for j in range(2, 8):
        style_cell(sm.cell(row=row, column=j))
    sm.row_dimensions[row].height = 30

sm["A44"] = "5. Governing consequence category labels"
sm["A44"].font = SUB_FONT
sm["A45"] = "Referenced by formula from register column N. Order must match register columns H to M."
sm["A45"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True)
sm.merge_cells("A45:G45")
for i, label in enumerate(GOV_LABELS):
    row = 46 + i
    sm.cell(row=row, column=1, value=f"Register column {get_column_letter(C_CSAF + i)}").font = BASE
    c = sm.cell(row=row, column=2, value=label)
    c.font = BOLD
    style_cell(sm.cell(row=row, column=1))
    style_cell(c)

# ------------------------------------------------------------ RISK MATRIX ---
dash = wb.create_sheet("Risk Matrix")
dash.sheet_properties.tabColor = "0F5C70"
dash.sheet_view.showGridLines = False
for col, w in (("A", 34), ("B", 14), ("C", 14), ("D", 14), ("E", 14), ("F", 14),
               ("G", 14), ("H", 14), ("I", 14), ("J", 14)):
    dash.column_dimensions[col].width = w

dash["A1"] = "Risk Matrix and Summary"
dash["A1"].font = TITLE_FONT
dash["A2"] = f"All figures are formulas over Risk Register rows 3 to {LAST}. Extend the ranges if rows are added below the last row."
dash["A2"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True, color="595959")

RR = "'Risk Register'"


def rr(col_idx):
    L = get_column_letter(col_idx)
    return f"{RR}!${L}$3:${L}${LAST}"


P_I, C_I, L_I = rr(C_PINH), rr(C_CINH), rr(C_LINH)
P_R, C_R, L_R = rr(C_PRES), rr(C_CRES), rr(C_LRES)
P_T, C_T, L_T = rr(C_PTGT), rr(C_CTGT), rr(C_LTGT)

row = 4
dash.cell(row=row, column=1, value="1. Risk level distribution").font = SUB_FONT
row += 1
for j, h in enumerate(["Risk level", "Inherent", "Residual", "Target"], start=1):
    c = dash.cell(row=row, column=j, value=h)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="0F5C70")
    c.alignment = HDR_ALIGN
    c.border = BOX
for i, level in enumerate(["Extreme", "High", "Medium", "Low"]):
    r2 = row + 1 + i
    bg, fg, bold = LEVEL_FILLS[level]
    c = dash.cell(row=r2, column=1, value=level)
    c.font = Font(name=FONT_NAME, size=FONT_SIZE, color=fg, bold=bold)
    c.fill = PatternFill("solid", fgColor=bg)
    c.alignment = WRAP_TOP
    c.border = BOX
    for k, rng in enumerate([L_I, L_R, L_T]):
        cc = dash.cell(row=r2, column=2 + k, value=f'=COUNTIF({rng},$A{r2})')
        style_cell(cc, align=CENTER_TOP)
        cc.number_format = "0"
tot = row + 5
dash.cell(row=tot, column=1, value="Total").font = BOLD
style_cell(dash.cell(row=tot, column=1))
for k, col in enumerate("BCD"):
    cc = dash.cell(row=tot, column=2 + k, value=f"=SUM({col}{row+1}:{col}{row+4})")
    cc.font = BOLD
    style_cell(cc, font=BOLD, align=CENTER_TOP)
    cc.number_format = "0"

# heat maps
def heat(start_row, label, prange, crange):
    dash.cell(row=start_row, column=1, value=label).font = SUB_FONT
    dash.cell(row=start_row + 1, column=1, value="Probability \\ Consequence").font = BOLD
    style_cell(dash.cell(row=start_row + 1, column=1), font=BOLD, align=HDR_ALIGN)
    for k in range(1, 6):
        c = dash.cell(row=start_row + 1, column=1 + k, value=k)
        c.font = HDR_FONT
        c.fill = PatternFill("solid", fgColor="0F5C70")
        c.alignment = HDR_ALIGN
        c.border = BOX
        c.number_format = "0"
    for pi in range(5):
        r2 = start_row + 2 + pi
        c = dash.cell(row=r2, column=1, value=pi + 1)
        c.font = HDR_FONT
        c.fill = PatternFill("solid", fgColor="0F5C70")
        c.alignment = HDR_ALIGN
        c.border = BOX
        c.number_format = "0"
        for ci in range(5):
            cc = dash.cell(row=r2, column=2 + ci,
                           value=f'=COUNTIFS({prange},$A{r2},{crange},{get_column_letter(2 + ci)}${start_row + 1})')
            level = MATRIX[pi][ci]
            bg, fg, bold = LEVEL_FILLS[level]
            cc.font = Font(name=FONT_NAME, size=FONT_SIZE, color=fg, bold=True)
            cc.fill = PatternFill("solid", fgColor=bg)
            cc.alignment = HDR_ALIGN
            cc.border = BOX
            cc.number_format = "0"
    return start_row + 7


nxt = heat(12, "2. Inherent risk heat map (count of risks)", P_I, C_I)
nxt = heat(nxt + 1, "3. Residual risk heat map (count of risks)", P_R, C_R)
nxt = heat(nxt + 1, "4. Target risk heat map (count of risks)", P_T, C_T)

# category summary
CATS = sorted({r[0] for r in RISKS})
SUBS = sorted({r[1] for r in RISKS})
OWNERS = sorted({r[19] for r in RISKS})

def summary_block(start_row, title, values, column_letter, extra_cols=True):
    dash.cell(row=start_row, column=1, value=title).font = SUB_FONT
    heads = ["Value", "Count", "Extreme", "High", "Medium", "Low"] if extra_cols else ["Value", "Count"]
    for j, h in enumerate(heads, start=1):
        c = dash.cell(row=start_row + 1, column=j, value=h)
        c.font = HDR_FONT
        c.fill = PatternFill("solid", fgColor="0F5C70")
        c.alignment = HDR_ALIGN
        c.border = BOX
    rng = f"{RR}!${column_letter}$3:${column_letter}${LAST}"
    for i, v in enumerate(values):
        r2 = start_row + 2 + i
        style_cell(dash.cell(row=r2, column=1, value=v))
        cc = dash.cell(row=r2, column=2, value=f'=COUNTIF({rng},$A{r2})')
        style_cell(cc, align=CENTER_TOP)
        cc.number_format = "0"
        if extra_cols:
            for k, level in enumerate(["Extreme", "High", "Medium", "Low"]):
                cc = dash.cell(row=r2, column=3 + k,
                               value=f'=COUNTIFS({rng},$A{r2},{L_I},"{level}")')
                style_cell(cc, align=CENTER_TOP)
                cc.number_format = "0"
    return start_row + 2 + len(values) + 1


nxt = summary_block(nxt + 1, "5. By risk category (inherent level)", CATS, get_column_letter(C_CAT))
nxt = summary_block(nxt + 1, "6. By subsystem or area (inherent level)", SUBS, get_column_letter(C_SUB))
nxt = summary_block(nxt + 1, "7. By Hover owner (inherent level)", OWNERS, get_column_letter(C_OWN))
nxt = summary_block(nxt + 1, "8. By status", ["Open", "In Progress", "Monitoring", "Closed"],
                    get_column_letter(C_STATUS), extra_cols=False)
nxt = summary_block(nxt + 1, "9. By response strategy", ["Mitigate", "Avoid", "Transfer", "Accept"],
                    get_column_letter(C_STRAT), extra_cols=False)
nxt = summary_block(nxt + 1, "10. By governing consequence category", GOV_LABELS,
                    get_column_letter(C_GOV), extra_cols=False)

# ------------------------------------------------------- TAXONOMY & LISTS ---
tx = wb.create_sheet("Taxonomy & Lists")
tx.sheet_properties.tabColor = "4A4A4A"
tx.sheet_view.showGridLines = False
tx["A1"] = "Taxonomy and Permitted Values"
tx["A1"].font = TITLE_FONT
tx["A2"] = "The permitted values behind the register columns. Extend a list here and the matching register dropdown if a new value is genuinely needed."
tx["A2"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True, color="595959")

lists = [
    (f"Risk Category (column {get_column_letter(C_CAT)})", CATS),
    (f"Subsystem / Area (column {get_column_letter(C_SUB)})", SUBS),
    (f"Hover Owner (column {get_column_letter(C_OWN)})", OWNERS),
    (f"Risk Response Strategy (column {get_column_letter(C_STRAT)})", ["Mitigate", "Avoid", "Transfer", "Accept"]),
    (f"Status (column {get_column_letter(C_STATUS)})", ["Open", "In Progress", "Monitoring", "Closed"]),
    (f"Proximity (column {get_column_letter(C_PROX)})", sorted({r[21] for r in RISKS})),
    (f"Review Frequency (column {get_column_letter(C_FREQ)}, derived)",
     ["Monthly", "Quarterly", "Semi-annual", "Annual"]),
]
col = 1
for title, values in lists:
    c = tx.cell(row=4, column=col, value=title)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="4A4A4A")
    c.alignment = HDR_ALIGN
    c.border = BOX
    tx.column_dimensions[get_column_letter(col)].width = 30
    for i, v in enumerate(values):
        style_cell(tx.cell(row=5 + i, column=col, value=v))
    col += 1
tx.row_dimensions[4].height = 32

# --------------------------------------------------------- STANDARDS BASIS ---
st = wb.create_sheet("Standards Basis")
st.sheet_properties.tabColor = "5B3A6B"
st.sheet_view.showGridLines = False
for col, w in (("A", 8), ("B", 24), ("C", 44), ("D", 90)):
    st.column_dimensions[col].width = w
st["A1"] = "Standards and Code Basis"
st["A1"].font = TITLE_FONT
st["A2"] = ("Every standard and code this register refers to. This list is the applicable standards "
            "position as understood today. It is not a completed applicability determination: see risk "
            "RSK entry on standards coverage gap analysis.")
st.merge_cells("A2:D2")
st["A2"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True, color="595959")
st["A2"].alignment = WRAP_TOP
st.row_dimensions[2].height = 30
for j, h in enumerate(["No.", "Domain", "Standard or code", "What it governs for this platform"], start=1):
    c = st.cell(row=4, column=j, value=h)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="5B3A6B")
    c.alignment = HDR_ALIGN
    c.border = BOX
for i, (dom, std_name, governs) in enumerate(STANDARDS_BASIS):
    row = 5 + i
    style_cell(st.cell(row=row, column=1, value=f"STD-{i+1:02d}"), align=CENTER_TOP)
    style_cell(st.cell(row=row, column=2, value=dom))
    style_cell(st.cell(row=row, column=3, value=std_name), font=BOLD)
    style_cell(st.cell(row=row, column=4, value=governs))
    st.row_dimensions[row].height = max(30, 15 * (len(governs) // 95 + 1))
st.freeze_panes = "A5"

# --------------------------------------------------- ASSUMPTIONS & EXCLUSIONS ---
ax = wb.create_sheet("Assumptions & Exclusions")
ax.sheet_properties.tabColor = "1F5C3A"
ax.sheet_view.showGridLines = False
for col, w in (("A", 10), ("B", 30), ("C", 95), ("D", 42)):
    ax.column_dimensions[col].width = w
ax["A1"] = "Assumptions and Exclusions"
ax["A1"].font = TITLE_FONT
ax["A2"] = "Read these before using any score in this register. Several are open and change the scoring if resolved differently."
ax["A2"].font = Font(name=FONT_NAME, size=FONT_SIZE, italic=True, color="595959")

ax["A4"] = "Assumptions"
ax["A4"].font = SUB_FONT
for j, h in enumerate(["ID", "Subject", "Assumption", "Status"], start=1):
    c = ax.cell(row=5, column=j, value=h)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="1F5C3A")
    c.alignment = HDR_ALIGN
    c.border = BOX
for i, (aid, subj, text, status) in enumerate(ASSUMPTIONS):
    row = 6 + i
    style_cell(ax.cell(row=row, column=1, value=aid), align=CENTER_TOP)
    style_cell(ax.cell(row=row, column=2, value=subj), font=BOLD)
    style_cell(ax.cell(row=row, column=3, value=text))
    style_cell(ax.cell(row=row, column=4, value=status))
    ax.row_dimensions[row].height = max(30, 15 * (len(text) // 100 + 1))

excl_start = 6 + len(ASSUMPTIONS) + 1
ax.cell(row=excl_start, column=1, value="Exclusions").font = SUB_FONT
for j, h in enumerate(["ID", "Subject", "What is excluded and where it lives instead", ""], start=1):
    c = ax.cell(row=excl_start + 1, column=j, value=h)
    c.font = HDR_FONT
    c.fill = PatternFill("solid", fgColor="1F5C3A")
    c.alignment = HDR_ALIGN
    c.border = BOX
for i, (eid, subj, text) in enumerate(EXCLUSIONS):
    row = excl_start + 2 + i
    style_cell(ax.cell(row=row, column=1, value=eid), align=CENTER_TOP)
    style_cell(ax.cell(row=row, column=2, value=subj), font=BOLD)
    style_cell(ax.cell(row=row, column=3, value=text))
    style_cell(ax.cell(row=row, column=4, value=""))
    ax.row_dimensions[row].height = max(30, 15 * (len(text) // 100 + 1))

wb.active = 0

os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print(f"written: {OUT}")
print(f"risks: {N}  last register row: {LAST}")
print(f"categories: {len(CATS)}  subsystems: {len(SUBS)}  owners: {len(OWNERS)}")
