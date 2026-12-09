# -*- coding: utf-8 -*-
"""Proposal: AI Governance Framework development for STC Bahrain (assess current state, develop the framework, define structures and oversight).

Usage: build_stc_aigov_proposal.py PROPOSAL_DECK.pptx OUT.pptx
Footer, logo and thank-you slide come from the readiness proposal deck. All figures in the illustrative slides are fictitious."""
import sys, os, math
from lxml import etree
from pptx.util import Emu, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import deck_common as dc
from deck_common import txt, box, duplicate, set_text, table, RGBColor

SRC, OUT = sys.argv[1], sys.argv[2]
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
dc.init_user(SRC)
S_THANKS = list(dc.prs.slides)[-1]
SW, SH = dc.prs.slide_width, dc.prs.slide_height
add = dc.NEW.append
L, R = 560000, SW - 560000; CW = R - L

NIGHT = RGBColor(0x1A, 0x0F, 0x2E); PLUM = RGBColor(0x2E, 0x1A, 0x47); GT = RGBColor(0x4F, 0x2D, 0x7F); VIO = RGBColor(0x7B, 0x5B, 0xA6)
TEAL = RGBColor(0x00, 0xA7, 0xB5); CORAL = RGBColor(0xE8, 0x70, 0x5F); GOLD = RGBColor(0xF2, 0xB1, 0x3C); GREEN = RGBColor(0x5B, 0xA8, 0x5B)
MIST = RGBColor(0xF6, 0xF2, 0xFB); LAV = RGBColor(0xE6, 0xDD, 0xF3); WHITE = RGBColor(255, 255, 255); INK = RGBColor(0x22, 0x1B, 0x30); GREY = RGBColor(0x6B, 0x65, 0x78)
RR = MSO_SHAPE.ROUNDED_RECTANGLE; RECT = MSO_SHAPE.RECTANGLE; OVAL = MSO_SHAPE.OVAL
ACC = [TEAL, VIO, GT, CORAL, GOLD]


def alpha(shape, pct):
    clr = shape.fill._xPr.find(qn("a:solidFill"))[0]
    for a in clr.findall(qn("a:alpha")): clr.remove(a)
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(pct * 1000)))


def shp(s, kind, x, y, w, h, fill, op=None, line=None, r=None):
    sh = box(s, x, y, w, h, fill=fill, shape=kind, line=line)
    if op is not None: alpha(sh, op)
    if r is not None and kind == RR: sh.adjustments[0] = r
    return sh


def pill(s, x, y, w, h, text, fill, color=WHITE, size=10):
    return box(s, x, y, w, h, fill=fill, shape=RR, radius=0.5, text=text, size=size, bold=True, color=color)


def icon(s, name, x, y, d, fill=None):
    if fill is not None: box(s, x, y, d, d, fill=fill, shape=OVAL)
    pad = int(d * 0.2) if fill is not None else 0
    return s.shapes.add_picture(os.path.join(ASSETS, name + ".png"), Emu(x + pad), Emu(y + pad), width=Emu(d - 2 * pad), height=Emu(d - 2 * pad))


def blank(bg=MIST):
    s = dc.prs.slides.add_slide(dc.S_CONTENT.slide_layout)
    for sh in list(s.shapes): sh._element.getparent().remove(sh._element)
    if bg is not None: shp(s, RECT, 0, 0, SW, SH, bg)
    return s


def footer(s, dark=False):
    if dark:
        lg = [sh for sh in dc.S_CONTENT.shapes if sh.name == "Picture 6"][0]
        shp(s, RR, lg.left - 90000, lg.top - 50000, lg.width + 180000, lg.height + 100000, WHITE, r=0.3)
    dc.clone_shapes(dc.S_CONTENT, s, names={"Copyright", "Straight Connector 4", "Slide Number Placeholder 1", "Picture 6"})
    cps = [sh for sh in s.shapes if sh.name == "Copyright"]
    if cps: set_text(cps[-1], "© 2026 Grant Thornton Bahrain. All rights reserved")
    if dark:
        for sh in s.shapes:
            if sh.has_text_frame and sh.name in ("Copyright", "Slide Number Placeholder 1"):
                for p_ in sh.text_frame.paragraphs:
                    for r_ in p_.runs: r_.font.color.rgb = WHITE


def header(s, eyebrow, title, sub=None, dark=False):
    txt(s, L, 380000, 9000000, 300000, [[(eyebrow.upper(), True)]], size=11.5, color=TEAL)
    txt(s, L, 660000, CW, 640000, [[(title, True)]], size=27, color=WHITE if dark else PLUM)
    if sub: txt(s, L, 1230000, CW, 400000, sub, size=12.5, color=LAV if dark else GREY)


def card(s, x, y, w, h, head, body, accent, ic=None, size=11.5, head_size=14, bullet=False, spacing=3, head_h=480000):
    shp(s, RR, x, y, w, h, WHITE, line=LAV, r=0.04)
    shp(s, RECT, x, y, w, 70000, accent)
    ty = y + 160000
    if ic:
        icon(s, ic, x + 130000, ty, 440000, fill=accent); tx = x + 690000; tw = w - 770000
    else:
        tx = x + 130000; tw = w - 260000
    txt(s, tx, ty - 30000, tw, head_h - 40000, [[(head, True)]], size=head_size, color=PLUM, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x + 130000, ty + head_h, w - 260000, h - (ty - y) - head_h - 50000, body, size=size, bullet=bullet, spacing=spacing, color=INK)


def band(s, y, text, fill=PLUM, h=520000, size=12):
    shp(s, RR, L, y, CW, h, fill, r=0.2)
    txt(s, L + 220000, y, CW - 440000, h, text if isinstance(text, list) else [[(text, False)]], size=size, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)


def chevrons(s, y, items, h=620000, size=12, cols=None):
    n = len(items); gap = -50000; w = (CW - gap * (n - 1)) // n
    for i, t in enumerate(items):
        box(s, L + i * (w + gap), y, w, h, fill=(cols or ACC)[i % 5], text=t, size=size, bold=True, color=WHITE, shape=MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
    return w


def badge(s):
    pill(s, R - 1700000, 300000, 1700000, 290000, "ILLUSTRATIVE", GOLD, color=NIGHT, size=10)


def stamp(s, x, y, w=2600000, size=26, rot=-18):
    t = txt(s, x, y, w, 520000, [[("ILLUSTRATIVE", True)]], size=size, color=GOLD, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    t.rotation = rot
    return t


def steps_list(s, x, y, w, steps, step_h=640000, col=VIO):
    for i, (h, d) in enumerate(steps):
        yy = y + i * step_h
        shp(s, OVAL, x, yy + 40000, 420000, 420000, col)
        txt(s, x, yy + 40000, 420000, 420000, [[(str(i + 1), True)]], size=13, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        txt(s, x + 520000, yy, w - 520000, 260000, [[(h, True)]], size=12.5, color=PLUM)
        txt(s, x + 520000, yy + 255000, w - 520000, step_h - 250000, d, size=10.5, color=GREY)


def deliverable_chips(s, x, y, ids, w=3000000):
    shp(s, RR, x, y, w, 520000, LAV, r=0.2)
    txt(s, x + 130000, y, w - 200000, 520000, [[("Deliverables  ", True), (ids, False)]], size=11, color=GT, anchor=MSO_ANCHOR.MIDDLE)


def docpage(s, x, y, w, h, title, kind, sections, band_col=GT):
    """Document mock-up page: header band, title and readable sections (heading + short lines)."""
    shp(s, RECT, x + 40000, y + 40000, w, h, RGBColor(0xD8, 0xD2, 0xE4))
    shp(s, RECT, x, y, w, h, WHITE, line=LAV)
    shp(s, RECT, x, y, w, 330000, band_col)
    txt(s, x + 90000, y + 20000, w - 180000, 290000, [[("STC Bahrain", True)]], size=9, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x + 90000, y + 20000, w - 180000, 290000, kind, size=8, color=LAV, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x + 90000, y + 380000, w - 180000, 380000, [[(title, True)]], size=13, color=GT)
    yy = y + 800000
    for head, lines in sections:
        if head:
            txt(s, x + 90000, yy, w - 180000, 220000, [[(head, True)]], size=8.5, color=PLUM); yy += 215000
        for ln in lines:
            if isinstance(ln, int):   # grey placeholder bar of given width %
                shp(s, RR, x + 110000, yy + 50000, int((w - 220000) * ln / 100), 55000, RGBColor(0xD9, 0xD4, 0xE3), r=0.5); yy += 125000
            else:
                txt(s, x + 90000, yy, w - 180000, 220000, ln, size=7.5, color=INK); yy += 190000
        yy += 60000
    return yy


def snapshot(s, x, y, w, items, head="Deliverable snapshot"):
    shp(s, RECT, x, y, w, 360000, PLUM)
    txt(s, x, y, w, 360000, [[(head, True)]], size=12, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    n = len(items); hh = (3900000 - 360000 - (n - 1) * 90000) // n
    for i, (ic, h, d) in enumerate(items):
        yy = y + 360000 + 90000 + i * (hh + 90000)
        shp(s, RR, x, yy, w, hh, WHITE, line=LAV, r=0.08)
        icon(s, ic, x + 120000, yy + (hh - 450000) // 2, 450000, fill=ACC[i % 4])
        txt(s, x + 700000, yy + 30000, w - 780000, hh - 60000, [[(h, True)], [(d, False)]], size=10, color=INK, anchor=MSO_ANCHOR.MIDDLE, spacing=1)


# ====================================================================== 1 cover
s = blank(NIGHT)
shp(s, OVAL, 6600000, -1800000, 7600000, 7600000, VIO, 16); shp(s, OVAL, -1700000, 4500000, 4400000, 4400000, TEAL, 12)
# framework "house": roof, pillars, base
cx0 = 7000000; bw = 4200000
shp(s, MSO_SHAPE.ISOSCELES_TRIANGLE, cx0, 1050000, bw, 1100000, GOLD, 92)
txt(s, cx0, 1500000, bw, 600000, [[("AI GOVERNANCE", True)]], size=14, color=NIGHT, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
pil = [("Accountability", TEAL), ("Risk & impact", VIO), ("Data & privacy", GT), ("Lifecycle", CORAL), ("Assurance", TEAL)]
pw = (bw - 4 * 90000) // 5
for i, (nm, col) in enumerate(pil):
    x = cx0 + i * (pw + 90000)
    shp(s, RR, x, 2300000, pw, 2500000, col, 85, r=0.1)
    t = txt(s, x - 800000 + pw // 2, 3400000, 1700000, 300000, [[(nm, True)]], size=10.5, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE); t.rotation = -90
shp(s, RR, cx0 - 150000, 4900000, bw + 300000, 520000, WHITE, 92, r=0.25)
txt(s, cx0 - 150000, 4900000, bw + 300000, 520000, [[("ISO/IEC 42001  ·  NIST AI RMF  ·  PDPL", True)]], size=11, color=PLUM, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
shp(s, RECT, 700000, 1250000, 80000, 2700000, TEAL)
txt(s, 950000, 1200000, 5600000, 320000, [[("PROPOSAL", True)]], size=13, color=TEAL)
txt(s, 950000, 1570000, 5900000, 1900000, [[("AI Governance", True)], [("Framework", True)]], size=48, color=WHITE, spacing=0)
txt(s, 950000, 3150000, 5400000, 500000, "Development for STC Bahrain", size=20, color=GOLD)
txt(s, 950000, 3850000, 5000000, 600000, "Technical proposal  ·  December 2026", size=14, color=LAV)
txt(s, 950000, 5350000, 5600000, 600000, [[("Grant Thornton Bahrain", True)], [("AI Governance, Risk & Compliance", False)]], size=12, color=LAV, spacing=1)
footer(s, True); add(s)

# ====================================================================== 2 contents
s = blank(WHITE)
shp(s, RECT, 0, 0, 3900000, SH, NIGHT); shp(s, OVAL, -900000, 4400000, 3200000, 3200000, VIO, 30)
txt(s, 500000, 1400000, 3000000, 1600000, [[("Contents", True)]], size=36, color=WHITE)
txt(s, 500000, 2200000, 3000000, 900000, "How we propose to help STC Bahrain build a trusted, workable AI governance framework.", size=12.5, color=LAV)
items = [("Our understanding", "Context and what STC Bahrain needs"), ("Scope of work", "Three workstreams"), ("Our approach", "Phases, standards and ways of working"),
         ("Methodology and illustrative deliverables", "How each deliverable is built and what it looks like"), ("Engagement plan", "Stakeholders, timeline, assumptions"), ("Our team and why Grant Thornton", "People, toolkit and next steps")]
for i, (h, d) in enumerate(items):
    y = 700000 + i * 960000
    shp(s, OVAL, 4500000, y, 600000, 600000, ACC[i % 5]); txt(s, 4500000, y, 600000, 600000, [[(f"{i + 1}", True)]], size=18, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, 5300000, y - 20000, 6000000, 340000, [[(h, True)]], size=17, color=PLUM)
    txt(s, 5300000, y + 330000, 6000000, 300000, d, size=11.5, color=GREY)
footer(s); add(s)

# ====================================================================== 3 understanding
s = blank(MIST)
header(s, "Our understanding", "Why a governed approach to AI matters for STC Bahrain")
cw3 = (CW - 2 * 170000) // 3
ctx = [("AI is entering the telecom value chain", ["Customer-care assistants and next-best-offer engines", "Network operations, fault prediction and optimisation", "Fraud, revenue assurance and credit risk", "AI features embedded in vendor platforms and tools"], "ic_ai", TEAL),
       ("Expectations are rising", ["Bahrain PDPL applies whenever AI processes personal data", "iGA General Policy for the Use of AI (2025) and sector regulator expectations", "International standards - ISO/IEC 42001, NIST AI RMF - and the EU AI Act for cross-border activity"], "ic_doccheck", VIO),
       ("Governance should enable adoption", ["Clear ownership for every AI system", "Risk-based approvals: light for low risk, rigorous for high risk", "Consistent controls across business units, vendors and Group"], "ic_org", GT)]
for i, (h, pts, ic, col) in enumerate(ctx):
    card(s, L + i * (cw3 + 170000), 1500000, cw3, 2500000, h, pts, col, ic=ic, size=12, bullet=True, spacing=5)
shp(s, RR, L, 4200000, CW, 1850000, PLUM, r=0.05)
txt(s, L + 250000, 4280000, CW - 500000, 340000, [[("WHAT STC BAHRAIN NEEDS", True)]], size=11, color=TEAL)
need = [("Aligned", "to international standards, leading practice and regulatory expectations"), ("Proportionate", "risk-tiered so governance scales with the risk of each AI use"),
        ("Operable", "defined roles, forums and workflows that teams can follow from day one"), ("Evidenced", "assurance, reporting and records that withstand scrutiny")]
nw = (CW - 500000 - 3 * 150000) // 4
for i, (h, d) in enumerate(need):
    x = L + 250000 + i * (nw + 150000)
    shp(s, RECT, x, 4720000, nw, 40000, ACC[i])
    txt(s, x, 4800000, nw, 340000, [[(h, True)]], size=15, color=WHITE)
    txt(s, x, 5150000, nw, 850000, d, size=11, color=LAV)
footer(s); add(s)

# ====================================================================== 4 scope
s = blank(NIGHT)
shp(s, OVAL, 7800000, -2200000, 6000000, 6000000, VIO, 20); shp(s, OVAL, -1500000, 4600000, 4000000, 4000000, TEAL, 12)
header(s, "Scope of work", "Three objectives, one outcome", dark=True)
sc = [("01", "Assess", "Identify and assess existing AI-related controls, governance practices and oversight mechanisms.", "Where STC Bahrain stands today", TEAL),
      ("02", "Develop", "Develop an AI governance framework aligned with relevant international standards, leading practices and regulatory expectations.", "The framework STC Bahrain will operate", VIO),
      ("03", "Define", "Define governance structures, roles, responsibilities and oversight requirements for AI initiatives and solutions.", "Who decides, who owns, who checks", CORAL)]
sw3 = (CW - 2 * 200000) // 3
for i, (n, h, d, o, col) in enumerate(sc):
    x = L + i * (sw3 + 200000); y = 1700000
    shp(s, RR, x, y, sw3, 3300000, WHITE, 10, r=0.05); shp(s, RECT, x, y, sw3, 80000, col)
    txt(s, x + 200000, y + 150000, 1300000, 700000, [[(n, True)]], size=40, color=col)
    txt(s, x + 200000, y + 900000, sw3 - 400000, 420000, [[(h, True)]], size=22, color=WHITE)
    txt(s, x + 200000, y + 1400000, sw3 - 400000, 1300000, d, size=13, color=LAV)
    pill(s, x + 200000, y + 2750000, sw3 - 400000, 340000, o, col, size=10.5)
    if i < 2: shp(s, MSO_SHAPE.RIGHT_ARROW, x + sw3 + 30000, y + 1500000, 140000, 300000, GOLD)
shp(s, RR, L, 5250000, CW, 640000, GOLD, r=0.2)
txt(s, L + 250000, 5250000, CW - 500000, 640000, [[("Outcome: ", True), ("an approved AI governance framework, with clear structures and oversight, that STC Bahrain can run from day one.", False)]], size=13.5, color=NIGHT, anchor=MSO_ANCHOR.MIDDLE)
footer(s, True); add(s)

# ====================================================================== 5 approach overview
s = blank(MIST)
header(s, "Our approach", "Four phases from baseline to an operating framework", "Indicative duration 12 weeks from mobilisation; phases overlap so that findings shape the design as it develops.")
w = chevrons(s, 1750000, ["1  Mobilise", "2  Assess", "3  Design", "4  Validate & hand over"], h=600000, size=13)
phs = [("Weeks 1-2", ["Kick-off and sponsor alignment", "Document and AI-inventory request", "Stakeholder map and interview plan"], "Workplan, stakeholder map"),
       ("Weeks 2-5", ["Review of policies, controls and oversight", "Interviews and AI use-case discovery", "Maturity assessment and gap analysis"], "Current-state report, gaps"),
       ("Weeks 5-10", ["Framework, principles and policy suite", "Risk tiering and control requirements", "Structures, roles, RACI and forums"], "Framework and structures"),
       ("Weeks 10-12", ["Workshops with owners and committee", "Approval pack and roadmap", "Knowledge transfer to the team"], "Approved framework, roadmap")]
for i, (wk, pts, out) in enumerate(phs):
    x = L + i * (w - 50000) + 25000; ww = w - 100000
    shp(s, RR, x, 2450000, ww, 2150000, WHITE, line=LAV, r=0.04)
    txt(s, x + 100000, 2500000, ww - 200000, 260000, [[(wk, True)]], size=10.5, color=ACC[i % 5])
    txt(s, x + 100000, 2780000, ww - 200000, 1250000, pts, size=10.5, bullet=True, spacing=3, color=INK)
    shp(s, RR, x + 80000, 4060000, ww - 160000, 440000, LAV, r=0.3); txt(s, x + 80000, 4060000, ww - 160000, 440000, [[(out, True)]], size=10, color=GT, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
txt(s, L, 4750000, CW, 300000, [[("WHAT WE DRAW ON", True)]], size=10.5, color=TEAL)
std = [("ISO/IEC 42001", "AI management system"), ("NIST AI RMF, ISO/IEC 23894", "AI risk management"), ("Bahrain PDPL, ISO/IEC 27701", "Privacy and data protection"), ("EU AI Act, iGA AI Policy", "Regulatory expectations"), ("IIA Three Lines Model", "Roles and oversight")]
sw5 = (CW - 4 * 90000) // 5
for i, (h, d) in enumerate(std):
    x = L + i * (sw5 + 90000)
    shp(s, RR, x, 5060000, sw5, 720000, PLUM, r=0.12)
    txt(s, x + 70000, 5060000, sw5 - 140000, 720000, [[(h, True)], [(d, False)]], size=10, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, spacing=0)
footer(s); add(s)

# ====================================================================== 6 WS1 methodology
s = blank(WHITE)
header(s, "Workstream 1  ·  Assess", "Current-state assessment: methodology")
steps_list(s, L, 1500000, 5300000, [("Document review", "AI and data policies, risk and security standards, procurement and vendor terms, project and architecture records."),
                                    ("Stakeholder interviews", "Executive sponsor, Risk and Compliance, IT, Data, Security, Legal and Privacy, and key business units."),
                                    ("AI use-case discovery", "Build a baseline inventory of AI in use or planned - including AI embedded in vendor tools and shadow AI."),
                                    ("Maturity assessment", "Score controls and oversight across six domains using GT's AI Readiness & Risk Assessment method."),
                                    ("Gap analysis and priorities", "Rank gaps by risk and effort against the target framework; confirm with the sponsor.")], step_h=740000, col=TEAL)
x2 = L + 5700000; w2 = R - x2
txt(s, x2, 1450000, w2, 300000, [[("WHAT WE ASSESS - SIX DOMAINS", True)]], size=10.5, color=TEAL)
doms = [("AI governance", "structure, policy, oversight, assurance"), ("AI risk & security", "risk framework, third parties, security"), ("Training & awareness", "literacy and role-based skills"),
        ("Strategy & value", "ownership, portfolio, benefits"), ("Data & technology", "data governance, architecture, models"), ("AI privacy & data quality", "PDPL, minimisation, data quality")]
dw2 = (w2 - 120000) // 2
for i, (h, d) in enumerate(doms):
    x = x2 + (i % 2) * (dw2 + 120000); y = 1780000 + (i // 2) * 800000
    shp(s, RR, x, y, dw2, 700000, MIST, r=0.12); shp(s, RECT, x, y + 80000, 60000, 540000, ACC[i % 5])
    txt(s, x + 140000, y, dw2 - 200000, 700000, [[(h, True)], [(d, False)]], size=10.5, color=PLUM, anchor=MSO_ANCHOR.MIDDLE, spacing=0)
deliverable_chips(s, x2, 4300000, "D1 Current-state report  ·  D2 AI inventory baseline  ·  D3 Gap analysis", w2)
band(s, 5400000, [[("Evidence-based: ", True), ("every finding is tied to a document, an interview or an observed control - not an opinion.", False)]], h=520000, size=11.5)
footer(s); add(s)

# ====================================================================== 7 illustrative: maturity scorecard
s = blank(MIST)
header(s, "Illustrative deliverable", "Current-state maturity scorecard and gap view", "Illustrative layout with fictitious scores. Domains, scales and targets are agreed with STC Bahrain.")
rows = [("AI governance", 2.0, 3.5), ("AI risk & security", 1.5, 3.5), ("Training & awareness", 2.5, 3.5), ("Strategy & value", 2.0, 3.0), ("Data & technology", 2.5, 3.5), ("AI privacy & data quality", 1.5, 3.5)]
sx, sy, sw_ = L, 1750000, 7000000
shp(s, RR, sx, sy, sw_, 4250000, WHITE, line=LAV, r=0.03)
txt(s, sx + 200000, sy + 80000, 3000000, 300000, [[("Maturity by domain (1 = initial, 4 = optimised)", True)]], size=11, color=PLUM)
bx = sx + 2600000; bwid = 3900000
for i, (nm, cur, tgt) in enumerate(rows):
    y = sy + 520000 + i * 600000
    txt(s, sx + 200000, y, 2350000, 400000, [[(nm, True)]], size=11, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    shp(s, RR, bx, y + 120000, bwid, 160000, LAV, r=0.5)
    gap = tgt - cur
    col = CORAL if gap >= 2 else (GOLD if gap >= 1.5 else GREEN)
    shp(s, RR, bx, y + 120000, int(bwid * cur / 4), 160000, col, r=0.5)
    shp(s, RECT, bx + int(bwid * tgt / 4) - 15000, y + 40000, 30000, 320000, PLUM)
    txt(s, bx + bwid + 50000, y, 400000, 400000, [[(f"{cur:.1f}", True)]], size=11, color=col, anchor=MSO_ANCHOR.MIDDLE)
shp(s, RECT, sx + 200000, sy + 4050000 - 130000, 30000, 200000, PLUM); txt(s, sx + 260000, sy + 3880000, 2500000, 260000, "Target maturity", size=9, color=GREY)
x2 = sx + sw_ + 200000; w2 = R - x2
shp(s, RR, x2, sy, w2, 4250000, PLUM, r=0.04)
txt(s, x2 + 200000, sy + 100000, w2 - 400000, 320000, [[("Top gaps (illustrative)", True)]], size=13, color=WHITE)
for i, (h, d) in enumerate([("No single owner for AI", "decisions sit with individual teams"), ("No AI inventory", "AI in vendor tools not visible"), ("Privacy not tailored to AI", "impact assessment not applied"), ("Vendor AI not assessed", "contracts silent on AI use of data")]):
    y = sy + 560000 + i * 900000
    shp(s, OVAL, x2 + 200000, y + 40000, 340000, 340000, ACC[i]); txt(s, x2 + 200000, y + 40000, 340000, 340000, [[(str(i + 1), True)]], size=12, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x2 + 650000, y, w2 - 850000, 760000, [[(h, True)], [(d, False)]], size=11, color=WHITE, spacing=1)
badge(s)
footer(s); add(s)

# ====================================================================== 8 WS2 methodology
s = blank(WHITE)
header(s, "Workstream 2  ·  Develop", "AI governance framework: methodology")
steps_list(s, L, 1500000, 5400000, [("Standards and regulatory baseline", "Map ISO/IEC 42001, NIST AI RMF, ISO/IEC 23894, PDPL, EU AI Act and iGA AI Policy into one requirements set."),
                                    ("Principles and architecture", "Agree responsible-AI principles and the framework components with the sponsor."),
                                    ("Risk tiering and control requirements", "Define AI risk tiers, impact assessment and the controls each tier must meet."),
                                    ("Policy suite and procedures", "Draft policy, standards and procedures - one purpose per document - with STC Bahrain co-authoring."),
                                    ("Test and refine", "Pilot the intake and tiering on real use cases; adjust before approval.")], step_h=800000)
x2 = L + 5800000; w2 = R - x2
txt(s, x2, 1450000, w2, 300000, [[("HOW THE FRAMEWORK IS BUILT", True)]], size=10.5, color=TEAL)
for i, (h, d, col) in enumerate([("Principles", "Why and what: the commitments STC Bahrain makes on AI", GT), ("Policy and standards", "What must be true: mandatory requirements", VIO),
                                 ("Procedures and tools", "How to do it: intake, assessment, approval, monitoring", TEAL), ("Templates", "Forms, registers and checklists teams actually use", CORAL)]):
    y = 1780000 + i * 760000
    shp(s, RR, x2, y, w2, 680000, col, r=0.1)
    txt(s, x2 + 150000, y, 1800000, 680000, [[(h, True)]], size=12, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x2 + 2000000, y, w2 - 2100000, 680000, d, size=10.5, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
deliverable_chips(s, x2, 4900000, "D4 Framework  ·  D5 Policy  ·  D6 Tiering method  ·  D7 Controls  ·  D8 Procedures", w2)
footer(s); add(s)

# ====================================================================== 9 illustrative framework on a page
s = blank(MIST)
header(s, "Illustrative deliverable", "AI governance framework on a page", "Illustrative structure; components are tailored to STC Bahrain's context and approved by the sponsor.")
shp(s, RR, L, 1700000, CW, 640000, PLUM, r=0.15)
txt(s, L + 200000, 1700000, 1800000, 640000, [[("PRINCIPLES", True)]], size=11, color=TEAL, anchor=MSO_ANCHOR.MIDDLE)
pr = ["Accountable", "Fair", "Transparent", "Safe & reliable", "Private & secure", "Human-centred"]
pw6 = (CW - 2000000 - 5 * 80000) // 6
for i, p_ in enumerate(pr):
    pill(s, L + 1900000 + i * (pw6 + 80000), 1830000, pw6, 380000, p_, ACC[i % 5], size=10)
comps = [("Governance & accountability", "Committee, owners, decision rights", "ic_org", TEAL), ("Policy & standards", "Policy suite, acceptable use", "ic_docs", VIO), ("Risk & impact assessment", "Tiering, impact and privacy assessment", "ic_risk", GT), ("Lifecycle controls", "Design, build, test, deploy, retire", "ic_gears", CORAL),
         ("Third-party AI", "Vendor due diligence, contract terms", "ic_people", VIO), ("Data & privacy", "Minimisation, quality, PDPL", "ic_lock", TEAL), ("Monitoring & incidents", "KRIs, drift, issues, escalation", "ic_eye", CORAL), ("Training & culture", "Literacy, role-based skills", "ic_person", GT)]
cwid = (CW - 3 * 130000) // 4
for i, (h, d, ic, col) in enumerate(comps):
    x = L + (i % 4) * (cwid + 130000); y = 2500000 + (i // 4) * 1500000
    shp(s, RR, x, y, cwid, 1380000, WHITE, line=LAV, r=0.06); shp(s, RECT, x, y, cwid, 70000, col)
    icon(s, ic, x + 130000, y + 190000, 460000, fill=col)
    txt(s, x + 700000, y + 130000, cwid - 780000, 640000, [[(h, True)]], size=12, color=PLUM, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x + 130000, y + 800000, cwid - 260000, 520000, d, size=10.5, color=GREY)
shp(s, RR, L, 5550000, CW, 520000, LAV, r=0.2)
txt(s, L + 200000, 5550000, CW - 400000, 520000, [[("ENABLERS   ", True), ("AI inventory and register  ·  Tooling and templates  ·  Reporting and KRIs  ·  Independent assurance", False)]], size=11.5, color=GT, anchor=MSO_ANCHOR.MIDDLE)
badge(s)
footer(s); add(s)

# ====================================================================== 10 illustrative crosswalk
s = blank(WHITE)
header(s, "Illustrative deliverable", "Standards and regulatory alignment map", "Each framework component is traced to the requirements it satisfies. Illustrative extract; the full map is delivered with the framework (D7).")
rows = [["Framework component", "ISO/IEC 42001", "NIST AI RMF", "EU AI Act", "Bahrain PDPL / ISO/IEC 27701"],
        ["Governance & accountability", "Cl. 5 leadership; A.3 internal organisation", "GOVERN", "Art. 26 deployer duties", "Accountability; privacy lead / DPG"],
        ["Policy & standards", "A.2 AI policies; cl. 5.2", "GOVERN", "Art. 4 AI literacy", "Privacy policy and notices"],
        ["Risk & impact assessment", "Cl. 6.1; A.5 impact assessment", "MAP, MEASURE", "Art. 9 risk mgmt; Art. 27", "Impact assessment for high-risk processing"],
        ["Lifecycle controls", "A.6 AI system life cycle", "MEASURE, MANAGE", "Art. 14 human oversight", "Privacy by design"],
        ["Third-party AI", "A.10 third-party relationships", "GOVERN (supply chain)", "Art. 25 value chain", "Processor terms; transfers"],
        ["Data & privacy", "A.7 data for AI systems", "MAP, MEASURE", "Art. 10 data governance", "Minimisation, quality, rights"],
        ["Monitoring & incidents", "Cl. 9 evaluation; cl. 10", "MANAGE", "Art. 72-73 monitoring, incidents", "Breach handling"],
        ["Training & culture", "Cl. 7.2 competence", "GOVERN", "Art. 4 AI literacy", "Staff awareness"]]
table(s, L, 1800000, CW, rows, [2.3, 2.6, 1.8, 2.2, 2.7], size=10, rowh=470000)
badge(s)
footer(s); add(s)

# ====================================================================== 11 WS3 methodology (structure)
s = blank(WHITE)
header(s, "Workstream 3  ·  Define", "Governance structure, roles and oversight: methodology")
steps_list(s, L, 1500000, 5000000, [("Review existing governance", "Boards, committees and delegated authorities; we build on what exists rather than duplicate it."),
                                    ("Design the structure", "Committee, AI office or centre of excellence, and links to Risk, Security, Privacy and Group."),
                                    ("Define roles and RACI", "Responsibilities across the three lines for each AI activity, with named role holders."),
                                    ("Set oversight requirements", "Approval authority by risk tier, reporting cadence, KRIs and escalation triggers."),
                                    ("Validate and embed", "Walk through with owners; agree the operating calendar and charters.")], step_h=800000)
x2 = L + 5300000; w2 = R - x2
txt(s, x2, 1450000, w2, 300000, [[("ILLUSTRATIVE OPERATING STRUCTURE", True)]], size=10.5, color=TEAL)
shp(s, RR, x2, 1780000, w2, 560000, PLUM, r=0.2); txt(s, x2, 1780000, w2, 560000, [[("Board / Executive Committee  -  oversight and risk appetite", True)]], size=11.5, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
shp(s, RR, x2 + 500000, 2480000, w2 - 1000000, 560000, GT, r=0.2); txt(s, x2 + 500000, 2480000, w2 - 1000000, 560000, [[("AI Governance Committee  -  decisions and approvals", True)]], size=11.5, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
shp(s, RR, x2 + 1000000, 3180000, w2 - 2000000, 480000, VIO, r=0.2); txt(s, x2 + 1000000, 3180000, w2 - 2000000, 480000, [[("AI office / centre of excellence", True)]], size=11, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
lw3 = (w2 - 2 * 90000) // 3
for i, (h, d, col) in enumerate([("1st line", "Business and technology own and operate AI", TEAL), ("2nd line", "Risk, Compliance, Privacy, Security challenge and set standards", GOLD), ("3rd line", "Internal Audit provides independent assurance", CORAL)]):
    x = x2 + i * (lw3 + 90000)
    shp(s, RR, x, 3800000, lw3, 1500000, WHITE, line=LAV, r=0.06); shp(s, RECT, x, 3800000, lw3, 80000, col)
    txt(s, x + 90000, 3920000, lw3 - 180000, 300000, [[(h, True)]], size=12, color=PLUM)
    txt(s, x + 90000, 4240000, lw3 - 180000, 1000000, d, size=10, color=GREY)
deliverable_chips(s, x2, 5450000, "D9 Structure and charters  ·  D10 RACI  ·  D11 Reporting", w2)
badge(s)
footer(s); add(s)

# ====================================================================== 12 illustrative RACI
s = blank(MIST)
header(s, "Illustrative deliverable", "Roles and responsibilities (RACI) for AI activities", "R = responsible, A = accountable, C = consulted, I = informed. Illustrative; role names and allocations are agreed with STC Bahrain.")
roles = ["Board / ExCo", "AI Governance Committee", "AI office / CoE", "Business owner", "IT / Data", "Risk & Compliance", "Privacy / Legal", "Internal Audit"]
acts = [("Approve AI governance policy", "A R C C C C C I".split()), ("Register an AI use case", "- I A R C I I -".replace("-", "").split() if False else ["", "I", "A", "R", "C", "I", "I", ""]),
        ("Assess AI risk and tier", ["", "I", "C", "R", "C", "A", "C", ""]), ("Privacy impact assessment", ["", "I", "C", "R", "C", "C", "A", ""]),
        ("Approve high-risk AI use", ["I", "A", "R", "C", "C", "C", "C", ""]), ("Monitor performance and issues", ["", "I", "C", "R", "A", "C", "I", ""]),
        ("Report AI incidents", ["I", "A", "R", "R", "C", "C", "C", ""]), ("Independent assurance review", ["I", "I", "C", "", "", "", "", "A"])]
acts[0] = ("Approve AI governance policy", ["A", "R", "C", "C", "C", "C", "C", "I"])
tx, ty = L, 1850000; c0 = 3000000; cw8 = (CW - c0) // 8
shp(s, RECT, tx, ty, CW, 560000, GT)
txt(s, tx + 100000, ty, c0 - 100000, 560000, [[("Activity", True)]], size=11, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
for j, r_ in enumerate(roles):
    txt(s, tx + c0 + j * cw8, ty, cw8, 560000, [[(r_, True)]], size=8.5, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
CC = {"A": CORAL, "R": TEAL, "C": GOLD, "I": VIO}
for i, (a_, vals) in enumerate(acts):
    y = ty + 560000 + i * 480000
    shp(s, RECT, tx, y, CW, 480000, WHITE if i % 2 == 0 else LAV)
    txt(s, tx + 100000, y, c0 - 100000, 480000, a_, size=11, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    for j, v in enumerate(vals):
        if v: pill(s, tx + c0 + j * cw8 + cw8 // 2 - 190000, y + 90000, 380000, 300000, v, CC[v], size=10.5)
badge(s)
footer(s); add(s)

# ====================================================================== 13 illustrative lifecycle + approval
s = blank(WHITE)
header(s, "Illustrative deliverable", "AI use-case lifecycle and approval by risk tier", "Illustrative workflow; tiers, thresholds and approvers are set with STC Bahrain.")
w = chevrons(s, 1750000, ["Intake", "Risk tier", "Assess", "Approve", "Deploy", "Monitor"], h=560000, size=12)
dsc = ["Owner registers the use case in the AI register", "Quick screen sets the risk tier: low to critical", "Impact, privacy, security and vendor checks by tier", "Approval authority depends on the tier", "Controls verified before go-live", "KRIs, drift, incidents and periodic review"]
for i, d in enumerate(dsc):
    x = L + i * (w - 50000) + 20000
    txt(s, x, 2400000, w - 90000, 700000, d, size=10, color=GREY, align=PP_ALIGN.CENTER)
rows = [["Risk tier", "Typical AI use", "Assessments required", "Approval", "Review"],
        ["Low", "Drafting aids, internal productivity", "Registration and quick screen", "Business owner", "Annual"],
        ["Medium", "Customer-facing assistants, internal analytics", "Risk assessment; privacy screen; vendor check", "AI office", "Semi-annual"],
        ["High", "Decisions affecting customers or staff; sensitive data", "Full risk and privacy impact assessment; testing; human oversight design", "AI Governance Committee", "Quarterly"],
        ["Critical", "Autonomous action on customers, network or money", "All of the above plus independent review", "Committee, escalation to ExCo", "Continuous"]]
fills = {(1, 0): RGBColor(0xC6, 0xE0, 0xB4), (2, 0): RGBColor(0xFF, 0xE6, 0x99), (3, 0): RGBColor(0xF4, 0xB1, 0x83), (4, 0): RGBColor(0xE0, 0x66, 0x66)}
table(s, L, 3250000, CW, rows, [1.0, 3.0, 3.6, 2.2, 1.2], size=10, rowh=520000, fills=fills)
badge(s)
footer(s); add(s)

# ====================================================================== 14 documentation suite
s = blank(MIST)
header(s, "Framework documentation", "A clear suite: one purpose per document", "Each document is drafted with STC Bahrain's teams, tested on real use cases and delivered as editable Word and Excel files that STC Bahrain owns.")
docs = [("AI Governance Policy", "Board-level mandate: principles, scope, roles", "D5", TEAL), ("Responsible-AI Principles", "Commitments and what they mean in practice", "D5", VIO), ("AI Risk Tiering & Impact Assessment Method", "Tiers, criteria, assessment templates", "D6", GT),
        ("AI Control Standard", "Required controls by tier, mapped to standards", "D7", CORAL), ("Use-Case Intake, Approval & Monitoring Procedure", "Step-by-step workflow, forms, registers", "D8", TEAL), ("Third-Party AI Standard", "Due diligence and contract requirements", "D7", VIO),
        ("Acceptable Use Standard", "What staff may and may not do with AI tools", "D5", GT), ("Governance Charters and RACI", "Committee charter, roles and decision rights", "D9-D10", CORAL)]
dwd = (CW - 3 * 130000) // 4
for i, (h, d, did, col) in enumerate(docs):
    x = L + (i % 4) * (dwd + 130000); y = 1900000 + (i // 4) * 2150000
    shp(s, RR, x, y, dwd, 1980000, WHITE, line=LAV, r=0.05); shp(s, RECT, x, y, dwd, 70000, col)
    pill(s, x + 130000, y + 190000, 700000, 280000, did, col, size=9.5)
    txt(s, x + 130000, y + 560000, dwd - 260000, 760000, [[(h, True)]], size=12.5, color=PLUM)
    txt(s, x + 130000, y + 1330000, dwd - 260000, 620000, d, size=10.5, color=GREY)
footer(s); add(s)

# ====================================================================== 15 deliverables table
s = blank(WHITE)
header(s, "Our deliverables", "Twelve deliverables across the three workstreams", "All provided as editable Word, Excel and PowerPoint files and become STC Bahrain's property. Each key deliverable goes through two to three review cycles.")
D = [("D1", "Current-state AI governance assessment report", "WS1", "Word / PPT"), ("D2", "AI inventory and use-case baseline", "WS1", "Excel"), ("D3", "Gap analysis and priority recommendations", "WS1", "Word / Excel"),
     ("D4", "AI governance framework (principles, components, mapping)", "WS2", "Word / PPT"), ("D5", "AI governance policy, principles and acceptable use", "WS2", "Word"), ("D6", "AI risk tiering and impact assessment methodology", "WS2", "Word / Excel"),
     ("D7", "Control requirements and standards alignment map", "WS2", "Excel / Word"), ("D8", "Use-case intake, approval and monitoring procedures", "WS2-3", "Word / Excel"), ("D9", "Governance structure and committee charters", "WS3", "Word"),
     ("D10", "Roles, responsibilities (RACI) and oversight requirements", "WS3", "Excel / Word"), ("D11", "Reporting and escalation model with KRIs", "WS3", "Word / PPT"), ("D12", "Implementation roadmap and handover pack", "All", "PPT / Word")]
hw = (CW - 150000) // 2
for k in range(2):
    rows = [["ID", "Deliverable", "WS", "Format"]] + [list(r_) for r_ in D[k * 6:(k + 1) * 6]]
    table(s, L + k * (hw + 150000), 1900000, hw, rows, [0.6, 4.6, 0.8, 1.5], size=10.5, rowh=520000)
band(s, 5700000, [[("Roadmap: ", True), ("D12 turns the framework into a sequenced plan - quick wins, 6-12 month actions and the resources needed to embed it.", False)]], h=480000, size=11)
footer(s); add(s)

# ====================================================================== 16-19 sample deliverables
def sample_slide(n, title_sub, pages, snaps, big_stamp=True):
    s = blank(MIST)
    header(s, "Sample deliverables (illustrative)", f"Sample deliverables  ({n}/4)", title_sub)
    for (x, y, w, h, t, k, secs, col) in pages:
        docpage(s, x, y, w, h, t, k, secs, col)
    snapshot(s, R - 3900000, 1700000, 3900000, snaps)
    if big_stamp: stamp(s, L + 1900000, 4900000, 3600000, 30, -10)
    else: badge(s)
    footer(s); add(s)


sample_slide(1, "Illustrative extracts of the AI Governance Policy and Responsible-AI Principles. Wording is tailored to STC Bahrain and developed with its teams.",
    [(L, 1700000, 3400000, 4400000, "AI Governance Policy", "Draft for approval", [("1. Purpose and scope", ["This policy sets how STC Bahrain governs the", "design, acquisition and use of AI.", 80]), ("2. Policy statements", ["2.1 Every AI system has a named owner.", "2.2 AI use is risk-tiered before approval.", "2.3 Personal data in AI follows the PDPL.", "2.4 Material decisions keep human oversight.", 70]),
        ("3. Roles and responsibilities", [60, 85, 50]), ("4. Exceptions and review", [75, 55])], GT),
     (L + 3600000, 1700000, 3400000, 4400000, "Responsible-AI Principles", "Draft for approval", [("Our commitments", ["Accountable  -  a person is answerable for every AI system", "Fair  -  we test for and address bias", "Transparent  -  people know when AI is used", "Safe & reliable  -  we test before and monitor after", "Private & secure  -  data is minimised and protected", "Human-centred  -  people can review and contest"]), ("What this means in practice", [80, 65, 75])], VIO)],
    [("ic_docs", "Policy and principles (D5)", "Board-level mandate, principles, scope and roles."), ("ic_check", "Acceptable-use standard (D5)", "Clear dos and don'ts for staff using AI tools."), ("ic_org", "Framework document (D4)", "How the components fit together and map to standards.")])

sample_slide(2, "Illustrative extracts of the AI Governance Committee charter and the AI use-case register. Fictitious data.",
    [(L, 1700000, 3400000, 4400000, "AI Governance Committee Charter", "Draft for approval", [("1. Purpose", ["Oversee AI use at STC Bahrain and approve", "high-risk AI use cases.", 70]), ("2. Membership", ["Chair: executive sponsor", "Members: Risk, Compliance, Privacy, IT/Data,", "Security, Business, Internal Audit (observer)"]), ("3. Authority", ["Approve high-risk and critical AI use", "Set AI risk appetite thresholds for ExCo", 60]), ("4. Meetings and reporting", ["Monthly; quarterly report to ExCo", 55])], GT),
     (L + 3600000, 1700000, 3400000, 4400000, "AI Use-Case Register (extract)", "Fictitious data", [("Register", ["UC-001  Customer assistant       Medium   Owner: Care", "UC-002  Churn prediction          Medium   Owner: Marketing", "UC-003  Network anomaly alerts    Low      Owner: Network", "UC-004  Credit scoring            High     Owner: Finance", "UC-005  Staff document search     Low      Owner: IT"]), ("Status", ["Approved: 3   In review: 1   Pending: 1", 80, 60]), ("Open actions", [70, 50])], VIO)],
    [("ic_org", "Governance structure (D9)", "Committee charter, membership, authority and cadence."), ("ic_data", "AI register (D2, D8)", "Single inventory with owner, tier, status and review date."), ("ic_doccheck", "RACI (D10)", "Who is responsible, accountable, consulted and informed.")])

sample_slide(3, "Illustrative extract of the AI use-case intake and risk assessment template, with the resulting tier. Fictitious data.",
    [(L, 1700000, 3400000, 4400000, "AI Use-Case Intake Form", "Template", [("A. Use case", ["Name: Customer service assistant", "Business owner: Customer Care", "Purpose: answer billing questions"]), ("B. Data and model", ["Personal data used:       Yes", "Sensitive data:           No", "Vendor / built in-house:  Vendor", "Human review of outputs:  Sampled"]), ("C. Impact", ["Affects customers directly:   Yes", "Automated decisions:          No", 65])], GT),
     (L + 3600000, 1700000, 3400000, 4400000, "Risk Assessment Result", "Fictitious data", [("Tier", ["MEDIUM  -  approval by AI office", "Risk score 11 / 25", 55]), ("Required controls", ["Privacy impact screen completed", "Vendor AI due diligence", "Human escalation route for customers", "Quarterly monitoring of answer quality"]), ("Decision", ["Approved with conditions - 2 open actions", 70])], VIO)],
    [("ic_search", "Intake and tiering (D6, D8)", "A short form sets the tier and the checks required."), ("ic_risk", "Impact assessment (D6)", "Structured risk and privacy assessment by tier."), ("ic_gears", "Control requirements (D7)", "Controls each tier must meet, mapped to standards.")])

sample_slide(4, "Illustrative extract of the AI governance dashboard for the committee and ExCo. Fictitious data.",
    [(L, 1700000, 7000000, 4400000, "AI Governance Dashboard  -  Q1 (illustrative)", "Committee / ExCo report", [("", [])], GT)],
    [("ic_eye", "Reporting model (D11)", "KRIs, thresholds and escalation to the committee and ExCo."), ("ic_check", "Operating calendar (D12)", "Meeting cadence, reporting dates and review cycles."), ("ic_bulb", "Roadmap (D12)", "Sequenced actions to embed the framework.")], big_stamp=False)
# dashboard content on the last sample slide
s = list(dc.NEW)[-1]
kp = [("38", "AI use cases registered", TEAL), ("5", "High / critical", CORAL), ("92%", "Reviews on time", GREEN), ("2", "Open incidents", GOLD)]
kw = (7000000 - 5 * 120000) // 4
for i, (v, l_, col) in enumerate(kp):
    x = L + 120000 + i * (kw + 120000)
    shp(s, RR, x, 2550000, kw, 1000000, MIST, r=0.1); shp(s, RECT, x, 2610000, 60000, 880000, col)
    txt(s, x + 120000, 2580000, kw - 160000, 560000, [[(v, True)]], size=26, color=col); txt(s, x + 120000, 3150000, kw - 160000, 340000, l_, size=9.5, color=GREY)
txt(s, L + 150000, 3650000, 3200000, 280000, [[("AI use cases by risk tier", True)]], size=10.5, color=PLUM)
for i, (nm, n_, col) in enumerate([("Low", 16, GREEN), ("Medium", 17, GOLD), ("High", 4, CORAL), ("Critical", 1, RGBColor(0xC0, 0x39, 0x2B))]):
    y = 3980000 + i * 400000
    txt(s, L + 150000, y, 900000, 340000, nm, size=10, color=INK, anchor=MSO_ANCHOR.MIDDLE); shp(s, RR, L + 1050000, y + 70000, int(2300000 * n_ / 17), 200000, col, r=0.5)
    txt(s, L + 1100000 + int(2300000 * n_ / 17), y, 500000, 340000, str(n_), size=10, color=INK, anchor=MSO_ANCHOR.MIDDLE)
txt(s, L + 3700000, 3650000, 3200000, 280000, [[("Key risk indicators", True)]], size=10.5, color=PLUM)
for i, (nm, st, col) in enumerate([("AI without a named owner", "0  Within appetite", GREEN), ("High-risk AI without PIA", "1  Above threshold", CORAL), ("Vendor AI not assessed", "3  Watch", GOLD), ("Staff AI training completion", "78%  Watch", GOLD)]):
    y = 3980000 + i * 400000
    txt(s, L + 3700000, y, 2000000, 340000, nm, size=10, color=INK, anchor=MSO_ANCHOR.MIDDLE); pill(s, L + 5750000, y + 40000, 1100000, 270000, st.split("  ")[0], col, size=9.5)

# ====================================================================== 20 stakeholder engagement
s = blank(WHITE)
header(s, "Stakeholder engagement", "Who we work with, and how", "Core engagement on site in Bahrain with remote support where practical. Indicative; agreed at kick-off.")
rows = [["Stakeholder group", "Role in the engagement", "How we engage", "Indicative sessions"],
        ["Executive sponsor / ExCo", "Direction, approvals, risk appetite", "Kick-off, steering checkpoints, approval workshop", "4"],
        ["Risk & Compliance", "Day-to-day counterpart; co-author of the framework", "Weekly working sessions", "Weekly"],
        ["IT, Data & Security", "Inventory, architecture, security and data controls", "Interviews, control walkthroughs", "4-6"],
        ["Legal & Privacy (DPG)", "PDPL, contracts, impact assessment design", "Working sessions, review of drafts", "3-4"],
        ["Business units (care, network, sales, finance)", "Use cases, workflows, practicality", "Interviews, use-case workshops", "5-8"],
        ["Procurement & vendor management", "Third-party AI due diligence and terms", "Interview, review of templates", "1-2"],
        ["HR & Internal Audit", "Training, acceptable use; assurance model", "Interviews, review sessions", "2"]]
table(s, L, 1900000, CW, rows, [2.6, 3.4, 3.2, 1.2], size=10.5, rowh=510000)
band(s, 5800000 - 250000, [[("Our principles: ", True), ("pre-reads for every session; decisions captured in writing; drafts co-authored with your teams so the framework is owned from day one.", False)]], h=500000, size=11)
footer(s); add(s)

# ====================================================================== 21 timeline
s = blank(MIST)
header(s, "Engagement plan", "Proposed timeline", "Indicative 12-week plan with four stage gates. Final timetable agreed at mobilisation.")
gx = L + 2500000; gw = CW - 2500000; wk = gw // 12
for k in range(12):
    box(s, gx + k * wk, 1700000, wk - 15000, 320000, fill=PLUM if k % 2 == 0 else GT, text=f"W{k + 1}", size=9.5, bold=True, color=WHITE)
bars = [("Phase 1  Mobilise", TEAL, 0, 2), ("Phase 2  Assess (WS1)", VIO, 1.5, 3.5), ("Phase 3  Design: framework (WS2)", GT, 4, 6), ("Phase 3  Design: structures (WS3)", GT, 5, 5), ("Phase 4  Validate & hand over", CORAL, 9, 3),
        ("Stakeholder engagement", GOLD, 0, 12), ("PMO and quality assurance", LAV, 0, 12)]
for i, (nm, col, st, du) in enumerate(bars):
    y = 2150000 + i * 520000
    txt(s, L, y, 2450000, 440000, [[(nm, True)]], size=10.5, color=PLUM, anchor=MSO_ANCHOR.MIDDLE)
    shp(s, RECT, gx, y + 440000, gw, 8000, LAV)
    shp(s, RR, gx + int(st * wk), y + 70000, int(du * wk) - 20000, 300000, col, r=0.4)
gates = [("G1", "Workplan agreed", 2), ("G2", "Baseline accepted", 5), ("G3", "Framework accepted", 10), ("G4", "Handover complete", 12)]
y = 2150000 + 7 * 520000
txt(s, L, y, 2450000, 440000, [[("Stage gates", True)]], size=10.5, color=PLUM, anchor=MSO_ANCHOR.MIDDLE)
for g, nm, wkn in gates:
    xx = gx + int(wkn * wk) - 150000
    shp(s, MSO_SHAPE.DIAMOND, xx, y + 90000, 300000, 300000, GOLD)
    txt(s, min(xx - 750000, R - 1800000), y + 400000, 1800000, 300000, [[(f"{g}  {nm}", False)]], size=8.5, color=GREY, align=PP_ALIGN.CENTER if wkn < 12 else PP_ALIGN.RIGHT)
footer(s); add(s)

# ====================================================================== 22 assumptions
s = blank(WHITE)
header(s, "Assumptions and dependencies", "What our plan relies on")
cw2 = (CW - 170000) // 2
card(s, L, 1500000, cw2, 4500000, "Scope assumptions", ["Scope covers STC Bahrain; Group-level policies are considered where they apply but are not redesigned",
                                                        "The framework applies to AI developed, procured or embedded in tools used by STC Bahrain",
                                                        "Assessment is based on documents, interviews and walkthroughs; it is not a technical audit or testing of individual AI systems",
                                                        "Implementation of the framework is outside this scope; a roadmap is provided", "Deliverables are in English"], TEAL, ic="ic_doccheck", size=13, bullet=True, spacing=9)
card(s, L + cw2 + 170000, 1500000, cw2, 4500000, "What we need from STC Bahrain", ["An executive sponsor and a day-to-day coordinator in Risk or Compliance",
                                                                                    "Timely access to documents and stakeholders, with sessions scheduled in the first two weeks",
                                                                                    "Information on known AI use cases and vendor platforms with AI features",
                                                                                    "Decisions and review comments within agreed turnaround times (about five working days)",
                                                                                    "Alignment with STC Group requirements where applicable"], VIO, ic="ic_people", size=13, bullet=True, spacing=9)
footer(s); add(s)

# ====================================================================== 23 team
s = blank(MIST)
header(s, "Our engagement team", "A team that combines governance, technology and privacy depth", "Named team and profiles to be confirmed at proposal submission.")
team = [("Engagement Partner", "Overall accountability, quality review at each stage gate, sponsor relationship", GT), ("Director, Technology Advisory", "Methodology, framework design and standards alignment; lead for steering sessions", VIO),
        ("Manager, AI Governance", "Day-to-day delivery lead; workshops, drafting and review cycles", TEAL), ("Privacy & Data Protection specialist", "PDPL, impact assessments, ISO/IEC 27701 alignment", CORAL),
        ("Consultants", "Assessment, inventory, documentation and templates", GOLD)]
tw5 = (CW - 4 * 120000) // 5
for i, (h, d, col) in enumerate(team):
    x = L + i * (tw5 + 120000)
    shp(s, RR, x, 1900000, tw5, 3000000, WHITE, line=LAV, r=0.05); shp(s, RECT, x, 1900000, tw5, 70000, col)
    shp(s, OVAL, x + tw5 // 2 - 380000, 2150000, 760000, 760000, col)
    icon(s, "ic_person", x + tw5 // 2 - 300000, 2230000, 600000)
    txt(s, x + 80000, 3050000, tw5 - 160000, 600000, [[(h, True)]], size=11.5, color=PLUM, align=PP_ALIGN.CENTER)
    txt(s, x + 100000, 3650000, tw5 - 200000, 1200000, d, size=10, color=GREY, align=PP_ALIGN.CENTER)
band(s, 5200000, [[("Supported by ", True), ("our wider privacy, cyber governance and risk teams, and the global network's AI governance practice, for specialist input and quality review.", False)]], h=560000, size=11.5)
footer(s); add(s)

# ====================================================================== 24 why GT
s = blank(WHITE)
header(s, "Why Grant Thornton", "Ready-built AI governance toolkit and local depth")
why = [("AI governance toolkit", "GT AI Risk Assessment Framework and Toolkit, AI Readiness & Risk Assessment method, and an AI Security & Agent Audit Checklist - already built and tested.", "ic_docs", TEAL),
       ("Privacy and security depth", "PDPL privacy compliance, ISO/IEC 27701 and ISO/IEC 27001 programmes, and cyber GRC services for Bahrain organisations.", "ic_lock", VIO),
       ("Standards-led, practical", "Aligned to ISO/IEC 42001, NIST AI RMF and the EU AI Act, and written so teams can actually use it - tiered and proportionate.", "ic_doccheck", GT),
       ("Local and connected", "Bahrain-based team with access to Grant Thornton's global network for specialist AI, risk and regulatory input.", "ic_people", CORAL)]
ww = (CW - 130000) // 2
for i, (h, d, ic, col) in enumerate(why):
    card(s, L + (i % 2) * (ww + 130000), 1500000 + (i // 2) * 2300000, ww, 2150000, h, d, col, ic=ic, size=14, head_size=16)
footer(s); add(s)

# ====================================================================== 25 next steps
s = blank(NIGHT)
shp(s, OVAL, 7600000, -2300000, 6400000, 6400000, VIO, 20); shp(s, OVAL, -1600000, 4600000, 4200000, 4200000, TEAL, 12)
header(s, "Next steps", "Getting started", dark=True)
ns = [("1", "Confirm scope and sponsor", "Agree the scope, the executive sponsor and the day-to-day coordinator.", TEAL), ("2", "Mobilise", "Share the document and AI-inventory request; schedule stakeholder sessions.", VIO),
      ("3", "Kick off", "Hold the kick-off, confirm the workplan and begin the current-state assessment.", CORAL)]
nw = (CW - 2 * 200000) // 3
for i, (n, h, d, col) in enumerate(ns):
    x = L + i * (nw + 200000)
    shp(s, RR, x, 1900000, nw, 2500000, WHITE, 10, r=0.05); shp(s, RECT, x, 1900000, nw, 80000, col)
    txt(s, x + 200000, 2050000, 900000, 700000, [[(n, True)]], size=38, color=col)
    txt(s, x + 200000, 2850000, nw - 400000, 400000, [[(h, True)]], size=17, color=WHITE)
    txt(s, x + 200000, 3350000, nw - 400000, 900000, d, size=12.5, color=LAV)
shp(s, RR, L, 4750000, CW, 800000, GOLD, r=0.15)
txt(s, L + 250000, 4750000, CW - 500000, 800000, [[("We look forward to supporting STC Bahrain in building an AI governance framework that is trusted, proportionate and ready to operate.", True)]], size=14, color=NIGHT, anchor=MSO_ANCHOR.MIDDLE)
footer(s, True); add(s)

ty = duplicate(S_THANKS)
add(ty)
dc.finish(OUT)
