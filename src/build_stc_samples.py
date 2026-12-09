# -*- coding: utf-8 -*-
"""Illustrative sample deliverables for the STC Bahrain AI Governance Framework proposal.

Builds real Excel and Word files (fictitious data) with openpyxl / python-docx, renders them with LibreOffice,
crops, blurs slightly and saves PNGs used on the "Sample Deliverables (Illustrative)" slides.

Usage: build_stc_samples.py OUT_DIR   (writes OUT_DIR/*.xlsx, *.docx and OUT_DIR/png/*.png)"""
import os, sys, subprocess, glob, shutil
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.utils import get_column_letter as CL
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from PIL import Image, ImageFilter, ImageChops

OUT = sys.argv[1]; PNG = os.path.join(OUT, "png"); os.makedirs(PNG, exist_ok=True)
PROFILE = "file:///home/user/work/lo_profile"

GT = "4F2D7F"; PLUM = "2E1A47"; LAV = "E6DDF3"; MIST = "F6F2FB"; TEAL = "00A7B5"; WHITE = "FFFFFF"; INK = "221B30"; GREY = "6B6578"
T_LOW, T_MED, T_HIGH, T_CRIT = "C6E0B4", "FFE699", "F4B183", "E06666"
TIER = {"Low": T_LOW, "Medium": T_MED, "High": T_HIGH, "Critical": T_CRIT}
FONT = "Arial"
thin = Side(style="thin", color="D9D4E3"); BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def fill(c): return PatternFill("solid", start_color=c, end_color=c)


def put(ws, ref, v, bold=False, color=INK, bg=None, size=10, h="left", v_="center", wrap=True, border=True, italic=False):
    c = ws[ref]; c.value = v
    c.font = Font(name=FONT, size=size, bold=bold, color=color, italic=italic)
    c.alignment = Alignment(horizontal=h, vertical=v_, wrap_text=wrap)
    if bg: c.fill = fill(bg)
    if border: c.border = BORDER
    return c


def merge(ws, rng, v, **kw):
    first = rng.split(":")[0]
    ws.merge_cells(rng)
    c = put(ws, first, v, **kw)
    for row in ws[rng]:
        for cell in row:
            if kw.get("bg"): cell.fill = fill(kw["bg"])
            if kw.get("border", True): cell.border = BORDER
    return c


def banner(ws, last_col, title, sub):
    merge(ws, f"A1:{last_col}1", "STC Bahrain  |  AI Governance Framework", bold=True, color=WHITE, bg=PLUM, size=9, border=False)
    merge(ws, f"A2:{last_col}2", title, bold=True, color=WHITE, bg=GT, size=15, border=False)
    merge(ws, f"A3:{last_col}3", sub, color=GREY, bg=MIST, size=9, italic=True, border=False)
    ws.row_dimensions[1].height = 18; ws.row_dimensions[2].height = 32; ws.row_dimensions[3].height = 20


def setup(ws, area, landscape=False):
    ws.sheet_view.showGridLines = False
    ws.print_area = area
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = 9
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
    ws.page_margins.left = ws.page_margins.right = 0.3; ws.page_margins.top = ws.page_margins.bottom = 0.3
    ws.print_options.horizontalCentered = False


def header_row(ws, row, labels, start=1, h=30):
    for i, t in enumerate(labels):
        put(ws, f"{CL(start + i)}{row}", t, bold=True, color=WHITE, bg=GT, h="center", size=9)
    ws.row_dimensions[row].height = h


def widths(ws, ws_w):
    for i, w in enumerate(ws_w, 1): ws.column_dimensions[CL(i)].width = w


# ---------------------------------------------------------------- 1. maturity scorecard
def maturity():
    wb = Workbook(); ws = wb.active; ws.title = "Maturity scorecard"
    widths(ws, [20, 36, 9, 9, 8, 14]); banner(ws, "F", "Current-state assessment  -  AI governance maturity scorecard", "Illustrative. Scale: 1 Initial, 2 Developing, 3 Defined, 4 Optimised. Fictitious scores for layout only.")
    tiles = [("A4:B5", "Overall maturity", "2.1 / 4"), ("C4:D5", "Target", "3.4"), ("E4:F5", "Priority gaps", "6")]
    for rng, lab, val in tiles:
        merge(ws, rng, f"{lab}\n{val}", bold=True, color=PLUM, bg=LAV, size=11, h="center")
    ws.row_dimensions[4].height = 22; ws.row_dimensions[5].height = 22
    header_row(ws, 7, ["Domain", "Control area", "Current", "Target", "Gap", "Rating"])
    data = [("AI governance", "Policy and principles", 2, 4), ("", "Committee, roles and decision rights", 2, 4), ("", "Independent assurance", 1, 3),
            ("AI risk & security", "AI risk assessment and tiering", 1, 4), ("", "Third-party and vendor AI", 2, 3), ("", "Model security and monitoring", 2, 3),
            ("Training & awareness", "AI literacy and acceptable use", 3, 4), ("", "Role-based skills", 2, 3),
            ("Strategy & value", "Ownership of the AI portfolio", 2, 3), ("", "Benefit tracking", 2, 3),
            ("Data & technology", "Data governance and classification", 3, 4), ("", "Model and platform management", 2, 3),
            ("AI privacy & data quality", "PDPL alignment for AI", 2, 4), ("", "Data quality and provenance", 1, 3)]
    r = 8
    for dom, area, cur, tgt in data:
        gap = tgt - cur
        put(ws, f"A{r}", dom, bold=True, color=PLUM, size=9)
        put(ws, f"B{r}", area, size=9)
        put(ws, f"C{r}", cur, h="center", bg={1: T_CRIT, 2: T_HIGH, 3: T_MED, 4: T_LOW}[cur], bold=True)
        put(ws, f"D{r}", tgt, h="center", bold=True)
        put(ws, f"E{r}", gap, h="center", bg=(T_CRIT if gap >= 3 else T_HIGH if gap == 2 else T_MED if gap == 1 else T_LOW), bold=True)
        put(ws, f"F{r}", {3: "Critical gap", 2: "Significant", 1: "Moderate", 0: "On target"}[gap], h="center", size=9)
        ws.row_dimensions[r].height = 18; r += 1
    # domain summary for chart
    r += 1; sr = r
    header_row(ws, sr, ["Domain average", "", "Current", "Target"], h=20)
    ws.merge_cells(f"A{sr}:B{sr}")
    summ = [("AI governance", 1.7, 3.7), ("AI risk & security", 1.7, 3.3), ("Training & awareness", 2.5, 3.5), ("Strategy & value", 2.0, 3.0), ("Data & technology", 2.5, 3.5), ("AI privacy & data quality", 1.5, 3.5)]
    for i, (d, c, t) in enumerate(summ):
        rr = sr + 1 + i
        ws.merge_cells(f"A{rr}:B{rr}"); put(ws, f"A{rr}", d, size=9); ws[f"B{rr}"].border = BORDER
        put(ws, f"C{rr}", c, h="center", size=9); put(ws, f"D{rr}", t, h="center", size=9)
    ch = BarChart(); ch.type = "bar"; ch.grouping = "clustered"; ch.title = "Maturity by domain: current vs target"
    ch.add_data(Reference(ws, min_col=3, max_col=4, min_row=sr, max_row=sr + 6), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=sr + 1, max_row=sr + 6))
    ch.series[0].graphicalProperties.solidFill = "E8705F"; ch.series[1].graphicalProperties.solidFill = GT
    ch.y_axis.scaling.min = 0; ch.y_axis.scaling.max = 4; ch.y_axis.majorGridlines = None
    ch.x_axis.delete = False; ch.y_axis.delete = False; ch.height = 7.2; ch.width = 15.8; ch.legend.position = "b"
    ws.add_chart(ch, f"A{sr + 8}")
    setup(ws, f"A1:F{sr + 24}")
    wb.save(os.path.join(OUT, "D1_AI_Governance_Maturity_Scorecard_SAMPLE.xlsx"))


# ---------------------------------------------------------------- 2. alignment map
def alignment():
    wb = Workbook(); ws = wb.active; ws.title = "Alignment map"
    widths(ws, [8, 34, 19, 15, 12, 13, 15, 4.5, 4.5, 4.5, 4.5])
    banner(ws, "K", "Control requirements and standards alignment map", "Illustrative extract. Each requirement is traced to the standards it satisfies and the risk tiers it applies to.")
    header_row(ws, 5, ["Ref", "Control requirement", "Framework component", "ISO/IEC 42001", "NIST AI RMF", "EU AI Act", "Bahrain PDPL", "L", "M", "H", "C"], h=36)
    rows = [("GOV-01", "A named executive owner is accountable for each AI system", "Governance & accountability", "5.3; A.3.2", "GOVERN 2.1", "Art. 26", "Accountability", "1110"),
            ("GOV-02", "AI use cases are registered in the central AI register", "Governance & accountability", "A.4.2", "MAP 1.1", "Art. 49", "Art. 3", "1111"),
            ("POL-01", "Acceptable-use rules apply to all AI tools used by staff", "Policy & standards", "A.2.2", "GOVERN 1.1", "Art. 4", "Awareness", "1111"),
            ("RSK-01", "Each use case is risk-tiered before approval", "Risk & impact assessment", "6.1.2; A.5.2", "MAP 5.1", "Art. 9", "Art. 3", "1111"),
            ("RSK-02", "Impact assessment completed for medium and above", "Risk & impact assessment", "A.5.4", "MAP 5.2", "Art. 27", "Impact assessment", "0111"),
            ("LCY-01", "Testing and validation evidence before go-live", "Lifecycle controls", "A.6.2.4", "MEASURE 2.3", "Art. 15", "Security", "0111"),
            ("LCY-02", "Human oversight defined for high-impact decisions", "Lifecycle controls", "A.9.3", "MANAGE 2.3", "Art. 14", "Art. 3", "0011"),
            ("TPR-01", "AI due diligence and contract terms for vendors", "Third-party AI", "A.10.2", "GOVERN 6.1", "Art. 25", "Processor terms", "0111"),
            ("DAT-01", "Data minimisation and purpose limitation for AI training", "Data & privacy", "A.7.2", "MAP 2.1", "Art. 10", "Art. 3; transfers", "1111"),
            ("DAT-02", "Data quality and provenance checks documented", "Data & privacy", "A.7.4", "MEASURE 2.9", "Art. 10", "Data quality", "0111"),
            ("MON-01", "Key risk indicators monitored and reported to the committee", "Monitoring & incidents", "9.1", "MANAGE 4.1", "Art. 72", "Breach handling", "0111"),
            ("MON-02", "AI incidents logged, escalated and reviewed", "Monitoring & incidents", "10.2", "MANAGE 4.3", "Art. 73", "Breach handling", "1111"),
            ("TRN-01", "Role-based AI training with completion tracking", "Training & culture", "7.2", "GOVERN 2.2", "Art. 4", "Awareness", "1111")]
    for i, (ref, req, comp, iso, nist, eu, pd, tiers) in enumerate(rows):
        r = 6 + i; bg = WHITE if i % 2 == 0 else MIST
        put(ws, f"A{r}", ref, bold=True, color=GT, bg=bg, size=9); put(ws, f"B{r}", req, bg=bg, size=9); put(ws, f"C{r}", comp, bg=bg, size=9)
        for col, v in zip("DEFG", [iso, nist, eu, pd]): put(ws, f"{col}{r}", v, bg=bg, size=9, h="center")
        for j, t in enumerate(tiers):
            put(ws, f"{CL(8 + j)}{r}", "●" if t == "1" else "", bg=[T_LOW, T_MED, T_HIGH, T_CRIT][j] if t == "1" else bg, h="center", size=9)
        ws.row_dimensions[r].height = 30
    r = 6 + len(rows) + 1
    merge(ws, f"A{r}:K{r}", "L / M / H / C = control required for Low, Medium, High and Critical tier AI use cases.", color=GREY, size=8, italic=True, border=False)
    setup(ws, f"A1:K{r}")
    wb.save(os.path.join(OUT, "D7_Standards_Alignment_Map_SAMPLE.xlsx"))


# ---------------------------------------------------------------- 3a. tiering matrix
def tiering():
    wb = Workbook(); ws = wb.active; ws.title = "Risk tiering"
    widths(ws, [14, 11, 11, 11, 11, 11, 3, 3])
    banner(ws, "F", "AI risk tiering matrix and tier requirements", "Illustrative scoring: likelihood x impact. Thresholds and criteria are agreed with STC Bahrain.")
    merge(ws, "A5:F5", "Risk heat map  -  score = likelihood x impact", bold=True, color=PLUM, bg=LAV, size=10, border=False)
    put(ws, "A6", "", border=False); header_row(ws, 6, ["Likelihood", "1 Minor", "2 Moderate", "3 Significant", "4 Major", "5 Severe"], h=24)
    lik = [(5, "5 Almost certain"), (4, "4 Likely"), (3, "3 Possible"), (2, "2 Unlikely"), (1, "1 Rare")]
    for i, (lv, lab) in enumerate(lik):
        r = 7 + i; ws.row_dimensions[r].height = 34
        put(ws, f"A{r}", lab, bold=True, color=PLUM, bg=MIST, size=9)
        for im in range(1, 6):
            sc = lv * im; t = "Low" if sc <= 4 else "Medium" if sc <= 9 else "High" if sc <= 16 else "Critical"
            put(ws, f"{CL(1 + im)}{r}", f"{sc}\n{t}", bold=True, bg=TIER[t], h="center", size=9)
    ws.row_dimensions[12].height = 10
    merge(ws, "A13:F13", "Tier requirements", bold=True, color=PLUM, bg=LAV, size=10, border=False)
    header_row(ws, 14, ["Tier", "Score", "Typical AI use", "", "Approval", "Review"], h=22); ws.merge_cells("C14:D14")
    tiers = [("Low", "1-4", "Drafting aids, internal productivity", "Business owner", "Annual"), ("Medium", "5-9", "Customer assistants, internal analytics", "AI office", "Semi-annual"),
             ("High", "10-16", "Decisions affecting customers or staff", "AI Governance Committee", "Quarterly"), ("Critical", "17-25", "Autonomous action on customers, network or money", "Committee and ExCo", "Continuous")]
    for i, (t, sc, use, appr, rev) in enumerate(tiers):
        r = 15 + i; ws.row_dimensions[r].height = 32
        put(ws, f"A{r}", t, bold=True, bg=TIER[t], h="center"); put(ws, f"B{r}", sc, h="center", size=9)
        ws.merge_cells(f"C{r}:D{r}"); put(ws, f"C{r}", use, size=9); ws[f"D{r}"].border = BORDER
        put(ws, f"E{r}", appr, size=9); put(ws, f"F{r}", rev, size=9, h="center")
    ws.row_dimensions[19].height = 10
    merge(ws, "A20:F20", "Screening questions (each scored 1-5)", bold=True, color=PLUM, bg=LAV, size=10, border=False)
    qs = ["Does the AI make or influence decisions about customers or staff?", "Does it process personal or sensitive data?", "Can an error cause financial, safety or service harm?", "Is the AI developed by a third party with limited transparency?", "How autonomous is the system (human review of outputs)?"]
    for i, q in enumerate(qs):
        r = 21 + i; ws.merge_cells(f"A{r}:E{r}"); put(ws, f"A{r}", f"{i + 1}.  {q}", size=9, bg=WHITE if i % 2 == 0 else MIST)
        for c in "BCDE": ws[f"{c}{r}"].border = BORDER
        put(ws, f"F{r}", "1  2  3  4  5", h="center", size=9, color=GREY, bg=WHITE if i % 2 == 0 else MIST); ws.row_dimensions[r].height = 24
    setup(ws, "A1:F25")
    wb.save(os.path.join(OUT, "D6_AI_Risk_Tiering_Matrix_SAMPLE.xlsx"))


# ---------------------------------------------------------------- 3b. register
def register():
    wb = Workbook(); ws = wb.active; ws.title = "AI register"
    widths(ws, [8, 27, 15, 9, 9, 10, 7, 12, 13, 12])
    banner(ws, "J", "AI use-case register", "Illustrative extract. Fictitious use cases and owners.")
    for i, (lab, val, col) in enumerate([("Registered", "38", LAV), ("High / critical", "5", T_HIGH), ("Pending approval", "4", T_MED), ("Overdue reviews", "2", T_CRIT)]):
        a = CL(1 + i * 2 + (1 if i > 0 else 0)); b = CL(2 + i * 2 + (1 if i > 0 else 0))
    merge(ws, "A4:B5", "Registered\n38", bold=True, color=PLUM, bg=LAV, size=11, h="center")
    merge(ws, "C4:D5", "High / critical\n5", bold=True, color=PLUM, bg=T_HIGH, size=11, h="center")
    merge(ws, "E4:G5", "Pending approval\n4", bold=True, color=PLUM, bg=T_MED, size=11, h="center")
    merge(ws, "H4:J5", "Overdue reviews\n2", bold=True, color=PLUM, bg=T_CRIT, size=11, h="center")
    ws.row_dimensions[4].height = 20; ws.row_dimensions[5].height = 20
    header_row(ws, 7, ["ID", "Use case", "Business owner", "Source", "Personal data", "Risk tier", "Score", "Impact assessment", "Status", "Next review"], h=34)
    rows = [("UC-001", "Customer service assistant", "Customer Care", "Vendor", "Yes", "Medium", 11, "Completed", "Approved", "Mar 2027"),
            ("UC-002", "Churn prediction model", "Marketing", "In-house", "Yes", "Medium", 9, "Completed", "Approved", "Feb 2027"),
            ("UC-003", "Network anomaly alerts", "Network", "Vendor", "No", "Low", 4, "Not required", "Approved", "Sep 2027"),
            ("UC-004", "Credit scoring support", "Finance", "In-house", "Yes", "High", 16, "In progress", "In review", "Jan 2027"),
            ("UC-005", "Staff document search", "IT", "Vendor", "Yes", "Low", 4, "Screened", "Approved", "Sep 2027"),
            ("UC-006", "Fraud detection engine", "Revenue Assurance", "Vendor", "Yes", "High", 15, "Completed", "Approved", "Jan 2027"),
            ("UC-007", "Voice agent for billing calls", "Customer Care", "Vendor", "Yes", "High", 20, "In progress", "Pending", "-"),
            ("UC-008", "Marketing copy generation", "Marketing", "Vendor", "No", "Low", 3, "Not required", "Approved", "Sep 2027"),
            ("UC-009", "Network self-optimisation", "Network", "In-house", "No", "Critical", 18, "In progress", "Pending", "-"),
            ("UC-010", "HR CV screening", "HR", "Vendor", "Yes", "High", 14, "Not started", "On hold", "-"),
            ("UC-011", "Meeting summaries", "Corporate", "Vendor", "Yes", "Low", 4, "Screened", "Approved", "Sep 2027"),
            ("UC-012", "Sales forecasting", "Sales", "In-house", "No", "Medium", 8, "Completed", "Approved", "Apr 2027")]
    for i, row in enumerate(rows):
        r = 8 + i; bg = WHITE if i % 2 == 0 else MIST; ws.row_dimensions[r].height = 22
        for j, v in enumerate(row):
            c = CL(1 + j)
            put(ws, f"{c}{r}", v, size=9, bg=bg, h="center" if j in (0, 3, 4, 5, 6, 9) else "left", bold=(j == 0), color=GT if j == 0 else INK)
        t = row[5]; ws[f"F{r}"].fill = fill(TIER[t]); ws[f"F{r}"].font = Font(name=FONT, size=9, bold=True)
        st = row[8]; ws[f"I{r}"].fill = fill({"Approved": T_LOW, "In review": T_MED, "Pending": T_MED, "On hold": T_HIGH}[st])
    setup(ws, f"A1:J{8 + len(rows)}", landscape=False)
    wb.save(os.path.join(OUT, "D2_AI_Use_Case_Register_SAMPLE.xlsx"))


# ---------------------------------------------------------------- 4a. RACI
def raci():
    wb = Workbook(); ws = wb.active; ws.title = "RACI"
    widths(ws, [34] + [10.5] * 8)
    banner(ws, "I", "Roles and responsibilities (RACI) for AI activities", "Illustrative. R = responsible, A = accountable, C = consulted, I = informed.")
    roles = ["Board / ExCo", "AI Governance Committee", "AI office / CoE", "Business owner", "IT / Data", "Risk & Compliance", "Privacy / Legal", "Internal Audit"]
    header_row(ws, 5, ["Activity"] + roles, h=44)
    acts = [("Approve AI governance policy", "ARCCCCCI"), ("Define AI risk appetite", "AR-C-CC-"), ("Register an AI use case", "-IARCII-"), ("Assess AI risk and assign tier", "-IC R CAC-".replace(" ", "")),
            ("Complete privacy impact assessment", "-ICRCCA-"), ("Approve high-risk AI use", "IARCCCC-"), ("Third-party AI due diligence", "--CRCARC".replace("R", "R", 1)), ("Monitor performance and KRIs", "-IC RA CI-".replace(" ", "")),
            ("Report and manage AI incidents", "IARRCCC-"), ("Independent assurance review", "II C----A".replace(" ", "")), ("Deliver AI training", "-IR-C-CI".replace("-", "-"))]
    colr = {"A": "E8705F", "R": TEAL, "C": "F2B13C", "I": "7B5BA6"}
    for i, (a, code) in enumerate(acts):
        r = 6 + i; bg = WHITE if i % 2 == 0 else MIST; ws.row_dimensions[r].height = 26
        put(ws, f"A{r}", a, size=9.5, bg=bg)
        for j in range(8):
            ch = code[j] if j < len(code) else "-"
            if ch in colr: put(ws, f"{CL(2 + j)}{r}", ch, bold=True, color=WHITE, bg=colr[ch], h="center", size=11)
            else: put(ws, f"{CL(2 + j)}{r}", "", bg=bg)
    r = 6 + len(acts) + 1
    for j, (k, lab) in enumerate([("A", "Accountable"), ("R", "Responsible"), ("C", "Consulted"), ("I", "Informed")]):
        put(ws, f"{CL(2 + j * 2)}{r}", k, bold=True, color=WHITE, bg=colr[k], h="center"); put(ws, f"{CL(3 + j * 2)}{r}", lab, size=9, border=False)
    setup(ws, f"A1:I{r}")
    wb.save(os.path.join(OUT, "D10_AI_Governance_RACI_SAMPLE.xlsx"))


# ---------------------------------------------------------------- 4b. dashboard
def dashboard():
    wb = Workbook(); ws = wb.active; ws.title = "Dashboard"
    widths(ws, [11] * 10)
    banner(ws, "J", "AI governance dashboard  -  Q1 (illustrative)", "Committee and ExCo report. Fictitious data for layout only.")
    tiles = [("A5:B7", "38", "AI use cases registered", LAV), ("C5:D7", "5", "High / critical", T_HIGH), ("E5:F7", "92%", "Reviews on time", T_LOW), ("G5:H7", "2", "Open incidents", T_MED), ("I5:J7", "78%", "Staff trained", T_MED)]
    for rng, v, lab, bg in tiles:
        merge(ws, rng, f"{v}\n{lab}", bold=True, color=PLUM, bg=bg, size=11, h="center")
    for r in (5, 6, 7): ws.row_dimensions[r].height = 18
    # data for charts (right of print area is fine; we place it in rows below the print area)
    d0 = 40
    for i, (t, n) in enumerate([("Low", 16), ("Medium", 17), ("High", 4), ("Critical", 1)]):
        ws[f"A{d0 + i}"] = t; ws[f"B{d0 + i}"] = n
    ws[f"D{d0}"] = "Month"; ws[f"E{d0}"] = "Registered use cases"
    for i, (m, n) in enumerate([("Oct", 12), ("Nov", 19), ("Dec", 25), ("Jan", 31), ("Feb", 35), ("Mar", 38)]):
        ws[f"D{d0 + 1 + i}"] = m; ws[f"E{d0 + 1 + i}"] = n
    b = BarChart(); b.type = "col"; b.title = "Use cases by risk tier"
    b.add_data(Reference(ws, min_col=2, min_row=d0, max_row=d0 + 3), titles_from_data=False); b.set_categories(Reference(ws, min_col=1, min_row=d0, max_row=d0 + 3))
    b.series[0].graphicalProperties.solidFill = GT; b.legend = None; b.y_axis.majorGridlines = None
    b.x_axis.delete = False; b.y_axis.delete = False; b.height = 6.6; b.width = 8.6
    b.dataLabels = DataLabelList(); b.dataLabels.showVal = True; b.dataLabels.showSerName = False; b.dataLabels.showCatName = False; b.dataLabels.showLegendKey = False
    ws.add_chart(b, "A9")
    ln = LineChart(); ln.title = "Registered AI use cases"
    ln.add_data(Reference(ws, min_col=5, min_row=d0, max_row=d0 + 6), titles_from_data=True); ln.set_categories(Reference(ws, min_col=4, min_row=d0 + 1, max_row=d0 + 6))
    ln.series[0].graphicalProperties.line.solidFill = TEAL; ln.series[0].graphicalProperties.line.width = 32000; ln.legend = None
    ln.x_axis.delete = False; ln.y_axis.delete = False; ln.y_axis.majorGridlines = None; ln.height = 6.6; ln.width = 8.6
    ws.add_chart(ln, "F9")
    kr = 23
    merge(ws, f"A{kr}:J{kr}", "Key risk indicators", bold=True, color=PLUM, bg=LAV, size=10, border=False)
    header_row(ws, kr + 1, ["Indicator", "", "", "", "Value", "Threshold", "Status", "Trend", "Owner", ""], h=22)
    ws.merge_cells(f"A{kr + 1}:D{kr + 1}"); ws.merge_cells(f"I{kr + 1}:J{kr + 1}")
    k = [("AI use cases without a named owner", "0", "0", "Within appetite", "→", "AI office"), ("High-risk AI without impact assessment", "1", "0", "Above threshold", "↑", "Risk"),
         ("Vendor AI not yet assessed", "3", "≤ 2", "Watch", "→", "Procurement"), ("Staff AI training completion", "78%", "≥ 90%", "Watch", "↑", "HR"),
         ("AI incidents open > 30 days", "0", "0", "Within appetite", "→", "Security"), ("Overdue use-case reviews", "2", "≤ 1", "Above threshold", "↑", "AI office")]
    rag = {"Within appetite": T_LOW, "Watch": T_MED, "Above threshold": T_CRIT}
    for i, (nm, v, th, st, tr, ow) in enumerate(k):
        r = kr + 2 + i; ws.row_dimensions[r].height = 21
        ws.merge_cells(f"A{r}:D{r}"); put(ws, f"A{r}", nm, size=9)
        for c in "BCD": ws[f"{c}{r}"].border = BORDER
        put(ws, f"E{r}", v, h="center", bold=True, size=9); put(ws, f"F{r}", th, h="center", size=9); put(ws, f"G{r}", st, h="center", bg=rag[st], size=8, bold=True)
        put(ws, f"H{r}", tr, h="center", size=10); ws.merge_cells(f"I{r}:J{r}"); put(ws, f"I{r}", ow, size=9, h="center"); ws[f"J{r}"].border = BORDER
    setup(ws, f"A1:J{kr + 8}")
    wb.save(os.path.join(OUT, "D11_AI_Governance_Dashboard_SAMPLE.xlsx"))


# ====================================================================== Word
def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), color); tcPr.append(shd)


def cell_borders(cell, color="D9D4E3", sz=4):
    tcPr = cell._tc.get_or_add_tcPr(); b = OxmlElement("w:tcBorders")
    for e in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{e}"); el.set(qn("w:val"), "single"); el.set(qn("w:sz"), str(sz)); el.set(qn("w:color"), color); b.append(el)
    tcPr.append(b)


def para(doc_or_cell, text="", size=10, bold=False, color=INK, align=None, space_after=4, space_before=0, italic=False):
    p = doc_or_cell.add_paragraph() if hasattr(doc_or_cell, "add_paragraph") else doc_or_cell
    r = p.add_run(text); r.font.name = FONT; r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT); r.font.size = Pt(size); r.bold = bold; r.italic = italic; r.font.color.rgb = RGBColor.from_string(color)
    p.paragraph_format.space_after = Pt(space_after); p.paragraph_format.space_before = Pt(space_before)
    if align: p.alignment = align
    return p


def cell_text(cell, text, size=9, bold=False, color=INK, align=None, bg=None, valign=WD_CELL_VERTICAL_ALIGNMENT.CENTER):
    cell.text = ""; p = cell.paragraphs[0]; para(p, text, size=size, bold=bold, color=color, align=align, space_after=0)
    cell.vertical_alignment = valign
    if bg: shade(cell, bg)


def new_doc():
    d = Document(); sec = d.sections[0]; sec.page_width = Cm(21); sec.page_height = Cm(27.3)
    sec.left_margin = sec.right_margin = Cm(1.8); sec.top_margin = Cm(1.5); sec.bottom_margin = Cm(1.4)
    st = d.styles["Normal"]; st.font.name = FONT; st.font.size = Pt(10)
    return d


def doc_banner(d, title, kind):
    t = d.add_table(rows=2, cols=2); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c in t.rows[0].cells: shade(c, PLUM)
    cell_text(t.cell(0, 0), "STC Bahrain", size=9, bold=True, color=WHITE, bg=PLUM); cell_text(t.cell(0, 1), kind, size=8, color=LAV, align=WD_ALIGN_PARAGRAPH.RIGHT, bg=PLUM)
    a = t.cell(1, 0).merge(t.cell(1, 1)); a.text = ""; shade(a, GT)
    para(a.paragraphs[0], title, size=20, bold=True, color=WHITE, space_before=8, space_after=8)
    d.add_paragraph().paragraph_format.space_after = Pt(2)


def h(d, text): return para(d, text, size=12, bold=True, color=GT, space_before=8, space_after=3)


def policy_doc():
    d = new_doc(); doc_banner(d, "AI Governance Policy", "Draft for approval  |  Version 0.3")
    t = d.add_table(rows=2, cols=4); t.style = "Table Grid"
    for i, (k, v) in enumerate([("Owner", "AI Governance Committee"), ("Approver", "Board / ExCo"), ("Effective", "[Date of approval]"), ("Review", "Annual")]):
        cell_text(t.cell(0, i), k, size=8, bold=True, color=WHITE, bg=GT, align=WD_ALIGN_PARAGRAPH.CENTER); cell_text(t.cell(1, i), v, size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER, bg=MIST)
    h(d, "1.  Purpose")
    para(d, "This policy sets out how STC Bahrain governs the design, acquisition, deployment and use of artificial intelligence (AI) so that AI creates value for customers and the business while risks to people, data and operations are identified and managed.", size=9.5)
    h(d, "2.  Scope")
    para(d, "The policy applies to all AI systems developed, procured or embedded in tools used by STC Bahrain, and to all employees, contractors and third parties who build, approve or use them.", size=9.5)
    h(d, "3.  Policy statements")
    for n, s in enumerate(["Every AI system has a named business owner who is accountable for its use and outcomes.", "All AI use cases are registered and assigned a risk tier before approval.", "Approval authority and assessment depth increase with the risk tier.",
                           "Personal data used in AI is processed in line with the Bahrain PDPL and STC Bahrain privacy requirements.", "Material decisions affecting customers or staff retain meaningful human oversight.", "Third-party AI is assessed before contracting and monitored throughout the relationship.",
                           "AI performance, incidents and key risk indicators are monitored and reported to the AI Governance Committee."], 1):
        p = para(d, f"3.{n}   {s}", size=9.5, space_after=3); p.paragraph_format.left_indent = Cm(0.6); p.paragraph_format.first_line_indent = Cm(-0.6)
    h(d, "4.  Roles and responsibilities")
    t = d.add_table(rows=1, cols=2); t.style = "Table Grid"
    cell_text(t.cell(0, 0), "Role", size=9, bold=True, color=WHITE, bg=GT); cell_text(t.cell(0, 1), "Responsibility", size=9, bold=True, color=WHITE, bg=GT)
    for i, (a, b) in enumerate([("Board / ExCo", "Set risk appetite and approve this policy; receive quarterly reporting."), ("AI Governance Committee", "Approve high-risk AI use; oversee the framework and its performance."), ("AI office", "Maintain the register, tiering method and templates; support owners."),
                                ("Business owners", "Own AI systems, complete assessments, monitor performance and report issues."), ("Risk, Compliance and Privacy", "Challenge assessments; set standards; monitor compliance."), ("Internal Audit", "Provide independent assurance over the framework.")]):
        r = t.add_row(); cell_text(r.cells[0], a, size=9, bold=True, bg=MIST if i % 2 == 0 else None); cell_text(r.cells[1], b, size=9, bg=MIST if i % 2 == 0 else None)
    for r in t.rows: r.cells[0].width = Cm(4.6); r.cells[1].width = Cm(12.8)
    h(d, "5.  Exceptions and review")
    para(d, "Exceptions require written approval from the AI Governance Committee and are recorded in the register. This policy is reviewed annually or after a material change in regulation or risk.", size=9.5)
    d.save(os.path.join(OUT, "D5_AI_Governance_Policy_SAMPLE.docx"))


def framework_doc():
    d = new_doc(); doc_banner(d, "AI Governance Framework", "Framework document  |  Draft")
    para(d, "The framework on a page", size=12, bold=True, color=GT, space_after=4)
    # principles
    t = d.add_table(rows=1, cols=7); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell_text(t.cell(0, 0), "PRINCIPLES", size=8, bold=True, color=WHITE, bg=PLUM, align=WD_ALIGN_PARAGRAPH.CENTER)
    for i, (p_, c) in enumerate(zip(["Accountable", "Fair", "Transparent", "Safe & reliable", "Private & secure", "Human-centred"], [TEAL, "7B5BA6", GT, "E8705F", TEAL, "7B5BA6"]), 1):
        cell_text(t.cell(0, i), p_, size=8, bold=True, color=WHITE, bg=c, align=WD_ALIGN_PARAGRAPH.CENTER)
    for c in t.rows[0].cells: cell_borders(c, "FFFFFF", 12)
    para(d, "", size=3, space_after=2)
    comps = [("Governance & accountability", "Committee, owners, decision rights", TEAL), ("Policy & standards", "Policy suite, acceptable use", "7B5BA6"), ("Risk & impact assessment", "Tiering, impact and privacy assessment", GT), ("Lifecycle controls", "Design, build, test, deploy, retire", "E8705F"),
             ("Third-party AI", "Vendor due diligence and contract terms", "7B5BA6"), ("Data & privacy", "Minimisation, quality, PDPL", TEAL), ("Monitoring & incidents", "KRIs, drift, issues, escalation", "E8705F"), ("Training & culture", "Literacy and role-based skills", GT)]
    t = d.add_table(rows=2, cols=4); t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (a, b, c) in enumerate(comps):
        cell = t.cell(i // 4, i % 4); cell.text = ""; shade(cell, MIST); cell_borders(cell, "FFFFFF", 18)
        p = cell.paragraphs[0]; para(p, a, size=9.5, bold=True, color=c if c != "7B5BA6" else "5B3F86", space_after=2, space_before=6)
        para(cell, b, size=8.5, color=GREY, space_after=8)
    para(d, "", size=3, space_after=2)
    t = d.add_table(rows=1, cols=1); cell_text(t.cell(0, 0), "ENABLERS     AI register  |  Tooling and templates  |  Reporting and KRIs  |  Independent assurance", size=8.5, bold=True, color=GT, bg=LAV, align=WD_ALIGN_PARAGRAPH.CENTER)
    h(d, "Contents")
    for i, s in enumerate(["Introduction and objectives", "Framework structure and principles", "Governance structure and operating model", "Risk tiering and approval pathways", "Control requirements by tier", "Use-case lifecycle: intake to retirement", "Monitoring, reporting and escalation", "Standards and regulatory alignment", "Roles, RACI and decision rights", "Appendices: templates and registers"], 1):
        p = para(d, f"{i}.   {s}", size=9.5, space_after=2); p.paragraph_format.left_indent = Cm(0.3)
    h(d, "1.  Introduction and objectives")
    para(d, "This framework describes how STC Bahrain governs AI across its lifecycle. It translates the AI Governance Policy into the structures, assessments, controls and reporting that teams follow, and is aligned with ISO/IEC 42001, the NIST AI Risk Management Framework, the Bahrain PDPL and other applicable requirements.", size=9.5)
    d.save(os.path.join(OUT, "D4_AI_Governance_Framework_SAMPLE.docx"))



def report_doc():
    d = new_doc(); doc_banner(d, "Current-State AI Governance Assessment Report", "Draft for sponsor review  |  Version 0.2")
    h(d, "1.  Executive summary")
    para(d, "STC Bahrain has started to use AI in customer care, network operations and analytics, but governance is not yet consistent. Overall maturity is Developing (2.1 out of 4) against a target of 3.4. Ownership, risk assessment and privacy controls for AI show the largest gaps.", size=9.5)
    t = d.add_table(rows=2, cols=4); t.style = "Table Grid"
    for i, (k, v, c) in enumerate([("Overall maturity", "2.1 / 4", LAV), ("Target maturity", "3.4 / 4", LAV), ("AI use cases identified", "38", LAV), ("Priority gaps", "6", T_HIGH)]):
        cell_text(t.cell(0, i), k, size=8, bold=True, color=WHITE, bg=GT, align=WD_ALIGN_PARAGRAPH.CENTER); cell_text(t.cell(1, i), v, size=14, bold=True, color=PLUM, bg=c, align=WD_ALIGN_PARAGRAPH.CENTER)
    h(d, "2.  Maturity by domain")
    t = d.add_table(rows=1, cols=5); t.style = "Table Grid"
    for i, lab in enumerate(["Domain", "Current", "Target", "Gap", "Key observation"]): cell_text(t.cell(0, i), lab, size=9, bold=True, color=WHITE, bg=GT)
    rows = [("AI governance", 1.7, 3.7, "No single owner; no AI committee"), ("AI risk & security", 1.7, 3.3, "No AI risk tiering; vendor AI not assessed"), ("Training & awareness", 2.5, 3.5, "General awareness only"), ("Strategy & value", 2.0, 3.0, "Use cases run team by team"),
            ("Data & technology", 2.5, 3.5, "Data classification not applied to AI"), ("AI privacy & data quality", 1.5, 3.5, "PDPL impact assessment not tailored to AI")]
    for i, (dm, c, tg, ob) in enumerate(rows):
        r = t.add_row(); gap = tg - c
        cell_text(r.cells[0], dm, size=9, bold=True); cell_text(r.cells[1], f"{c:.1f}", size=9, bg=T_CRIT if c < 2 else T_HIGH if c < 2.5 else T_MED, align=WD_ALIGN_PARAGRAPH.CENTER)
        cell_text(r.cells[2], f"{tg:.1f}", size=9, align=WD_ALIGN_PARAGRAPH.CENTER); cell_text(r.cells[3], f"{gap:.1f}", size=9, bg=T_CRIT if gap >= 2 else T_HIGH if gap >= 1.5 else T_MED, align=WD_ALIGN_PARAGRAPH.CENTER); cell_text(r.cells[4], ob, size=9)
    t.autofit = False
    for i_, w in enumerate([4.0, 1.7, 1.7, 1.5, 8.5]): t.columns[i_].width = Cm(w)
    for r in t.rows:
        for c, w in zip(r.cells, [4.0, 1.7, 1.7, 1.5, 8.5]): c.width = Cm(w)
    h(d, "3.  Key findings")
    for n, s_ in enumerate(["Accountability for AI decisions sits with individual teams; there is no enterprise owner or forum.", "There is no central inventory of AI, including AI embedded in vendor tools.", "Privacy impact assessment is not applied to AI use cases that process personal data.",
                            "Contracts with AI vendors are silent on use of STC Bahrain data for training.", "Monitoring of AI performance and incidents is informal."], 1):
        p = para(d, f"{n}.   {s_}", size=9.5, space_after=3); p.paragraph_format.left_indent = Cm(0.6); p.paragraph_format.first_line_indent = Cm(-0.6)
    h(d, "4.  Priority recommendations")
    para(d, "Establish an AI governance committee and named owners; create the AI register; introduce risk tiering with proportionate approvals; extend privacy impact assessment to AI; add AI terms to vendor contracts.", size=9.5)
    d.save(os.path.join(OUT, "D1_Current_State_Assessment_Report_SAMPLE.docx"))


def procedure_doc():
    d = new_doc(); doc_banner(d, "AI Use-Case Intake, Approval and Monitoring Procedure", "Draft for approval  |  Version 0.3")
    t = d.add_table(rows=2, cols=4); t.style = "Table Grid"
    for i, (k, v) in enumerate([("Owner", "AI office"), ("Approver", "AI Governance Committee"), ("Applies to", "All AI use cases"), ("Review", "Annual")]):
        cell_text(t.cell(0, i), k, size=8, bold=True, color=WHITE, bg=GT, align=WD_ALIGN_PARAGRAPH.CENTER); cell_text(t.cell(1, i), v, size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER, bg=MIST)
    h(d, "1.  Purpose")
    para(d, "This procedure sets out the steps for registering, assessing, approving and monitoring AI use cases so that each receives governance proportionate to its risk.", size=9.5)
    h(d, "2.  Procedure steps")
    t = d.add_table(rows=1, cols=4); t.style = "Table Grid"
    for i, lab in enumerate(["Step", "Activity", "Owner", "Output / tool"]): cell_text(t.cell(0, i), lab, size=9, bold=True, color=WHITE, bg=GT)
    steps = [("1  Register", "Complete the intake form and register the use case", "Business owner", "AI register entry"), ("2  Screen and tier", "Answer the screening questions; the score sets the risk tier", "AI office", "Risk tier"),
             ("3  Assess", "Complete the assessments required for the tier: risk, privacy impact, security, vendor", "Business owner with Risk, Privacy", "Assessment pack"), ("4  Review", "Challenge assessments and agree required controls", "Risk and Compliance", "Review note"),
             ("5  Approve", "Approve by tier: owner, AI office, committee, committee and ExCo", "Approver by tier", "Approval record"), ("6  Deploy", "Verify controls and sign-off before go-live", "IT / Data", "Go-live checklist"),
             ("7  Monitor", "Track KRIs, incidents and changes; review at the set frequency", "Business owner", "KRI report")]
    for i, row in enumerate(steps):
        r = t.add_row()
        for j, v in enumerate(row): cell_text(r.cells[j], v, size=9, bold=(j == 0), bg=MIST if i % 2 == 0 else None)
    t.autofit = False
    for i_, w in enumerate([2.9, 7.3, 3.8, 3.4]): t.columns[i_].width = Cm(w)
    for r in t.rows:
        for c, w in zip(r.cells, [2.9, 7.3, 3.8, 3.4]): c.width = Cm(w)
    h(d, "3.  Approval and review by risk tier")
    t = d.add_table(rows=1, cols=4); t.style = "Table Grid"
    for i, lab in enumerate(["Tier", "Approval", "Target turnaround", "Review frequency"]): cell_text(t.cell(0, i), lab, size=9, bold=True, color=WHITE, bg=GT)
    for tier, ap, ta, rv in [("Low", "Business owner", "2 days", "Annual"), ("Medium", "AI office", "5 days", "Semi-annual"), ("High", "AI Governance Committee", "10 days", "Quarterly"), ("Critical", "Committee and ExCo", "15 days", "Continuous")]:
        r = t.add_row(); cell_text(r.cells[0], tier, size=9, bold=True, bg=TIER[tier]); cell_text(r.cells[1], ap, size=9); cell_text(r.cells[2], ta, size=9); cell_text(r.cells[3], rv, size=9)
    h(d, "4.  Records")
    para(d, "All decisions, assessments and conditions of approval are recorded in the AI register and retained under the records policy.", size=9.5)
    d.save(os.path.join(OUT, "D5_1_Intake_Approval_Monitoring_Procedure_SAMPLE.docx"))


# ====================================================================== render + image processing
def render(path):
    d = os.path.join(OUT, "_pdf"); os.makedirs(d, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation={PROFILE}", "--headless", "--convert-to", "pdf", "--outdir", d, path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=240)
    pdf = os.path.join(d, os.path.splitext(os.path.basename(path))[0] + ".pdf")
    stem = os.path.join(d, os.path.splitext(os.path.basename(path))[0])
    subprocess.run(["pdftoppm", "-r", "170", "-png", "-f", "1", "-l", "1", pdf, stem], check=True)
    return sorted(glob.glob(stem + "-*.png"))[0]


def finish(png, name, blur=1.5, width=1100, pad=14, max_aspect=None):
    im = Image.open(png).convert("RGB")
    bg = Image.new("RGB", im.size, (255, 255, 255)); bbox = ImageChops.difference(im, bg).getbbox()
    im = im.crop((max(bbox[0] - pad, 0), max(bbox[1] - pad, 0), min(bbox[2] + pad, im.width), min(bbox[3] + pad, im.height)))
    if max_aspect and im.height / im.width > max_aspect: im = im.crop((0, 0, im.width, int(im.width * max_aspect)))
    im = im.resize((width, int(im.height * width / im.width)), Image.LANCZOS)
    im.save(os.path.join(PNG, name + "_sharp.png"))
    im.filter(ImageFilter.GaussianBlur(blur)).save(os.path.join(PNG, name + ".png"))


if __name__ == "__main__":
    import sys as _s
    only = set(_s.argv[2:])
    maturity(); alignment(); tiering(); register(); raci(); dashboard(); policy_doc(); framework_doc(); report_doc(); procedure_doc()
    jobs = [("D1_Current_State_Assessment_Report_SAMPLE.docx", "s5_report", 1.30), ("D5_1_Intake_Approval_Monitoring_Procedure_SAMPLE.docx", "s5_procedure", 1.30), ("D5_AI_Governance_Policy_SAMPLE.docx", "s1_policy", 1.30), ("D4_AI_Governance_Framework_SAMPLE.docx", "s1_framework", 1.30),
            ("D1_AI_Governance_Maturity_Scorecard_SAMPLE.xlsx", "s2_maturity", 1.6), ("D7_Standards_Alignment_Map_SAMPLE.xlsx", "s2_alignment", 1.30),
            ("D6_AI_Risk_Tiering_Matrix_SAMPLE.xlsx", "s3_tiering", 1.6), ("D2_AI_Use_Case_Register_SAMPLE.xlsx", "s3_register", 1.30),
            ("D10_AI_Governance_RACI_SAMPLE.xlsx", "s4_raci", 1.30), ("D11_AI_Governance_Dashboard_SAMPLE.xlsx", "s4_dashboard", 1.30)]
    for f, name, mx in jobs:
        if only and name not in only: continue
        finish(render(os.path.join(OUT, f)), name, max_aspect=mx)
        print("ok", name)
