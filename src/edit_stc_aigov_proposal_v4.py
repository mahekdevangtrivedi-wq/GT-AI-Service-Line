# -*- coding: utf-8 -*-
"""v4 edits to the user's STC Bahrain AI governance proposal:
 - slide 'Our Detailed Approach' rebuilt as three phase rows (Assess / Design / Validate & Handover), readable font sizes, real bullets
 - engagement shortened to 6 weeks (timeline, scope slide); validate & handover stays 2-3 days
 - assumptions reworded (highlights kept); review cycles generalised to 'multiple'
Usage: edit_stc_aigov_proposal_v4.py IN.pptx OUT.pptx"""
import sys, copy, re
from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

IN, OUT = sys.argv[1], sys.argv[2]
prs = Presentation(IN); S = list(prs.slides)
PLUM = RGBColor(0x33, 0x28, 0x5B); GT = RGBColor(0x4F, 0x2D, 0x7F); VIO = RGBColor(0x7B, 0x5B, 0xA6); TEAL = RGBColor(0x00, 0xA7, 0xB5)
GOLD = RGBColor(0xF2, 0xB1, 0x3C); CORAL = RGBColor(0xE8, 0x70, 0x5F); MIST = RGBColor(0xF6, 0xF2, 0xFB); INK = RGBColor(0x22, 0x26, 0x2C); WHITE = RGBColor(255, 255, 255)


def setpara(p, text):
    pe = p._p; r0 = pe.find(qn("a:r")); rpr = copy.deepcopy(r0.find(qn("a:rPr"))) if r0 is not None and r0.find(qn("a:rPr")) is not None else None
    for ch in list(pe):
        if ch.tag in (qn("a:r"), qn("a:br"), qn("a:fld")): pe.remove(ch)
    end = pe.find(qn("a:endParaRPr")); r = etree.Element(qn("a:r"))
    if rpr is not None: r.append(rpr)
    etree.SubElement(r, qn("a:t")).text = text
    (end.addprevious(r) if end is not None else pe.append(r))


def title(slide): return next((sh.text_frame.text.strip() for sh in slide.shapes if sh.has_text_frame and sh.name == "Rectangle 41"), "")


def by_title(t): return [s for s in S if title(s) == t][0]


def find(slide, start):
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip().startswith(start): return sh
    raise KeyError(start)


# ------------------------------------------------------------------ 1. assumptions (slide 8): reword, keep highlights
s8 = by_title("Scope Assumptions & Limitations")
box8 = [sh for sh in s8.shapes if sh.has_text_frame and "day-to-day coordinator" in sh.text_frame.text][0]
for p in box8.text_frame.paragraphs:
    t = p.text
    if t.startswith("STC Bahrain will nominate"):
        hl = [r for r in p.runs if r.text.strip().startswith("and make stakeholders")][0]
        hl.text = "and stakeholder sessions will be scheduled jointly at the start of the engagement."
    elif t.startswith("STC Bahrain will share its policies"):
        runs = p.runs; runs[0].text = "STC Bahrain will share its policies, the data inventory and details of known AI use cases and AI-enabled vendor platforms, and review comments will be exchanged promptly to keep to the agreed timeline."
        for r in runs[1:]: r.text = ""
    elif t.startswith("Each key deliverable"):
        runs = p.runs; runs[0].text = "Each key deliverable goes through multiple review cycles until agreed; final approval rests with STC Bahrain's delegation of authority."
        for r in runs[1:]: r.text = ""

# ------------------------------------------------------------------ 2. generalise review cycles everywhere
n_fix = 0
for sl in S:
    def shapes(sh_list):
        for sh in sh_list:
            yield sh
            if sh.shape_type == 6: yield from shapes(sh.shapes)
    for sh in shapes(sl.shapes):
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    for old, new in (("two to three review cycles", "multiple review cycles"), ("Two to three review cycles", "Multiple review cycles")):
                        if old in r.text: r.text = r.text.replace(old, new); n_fix += 1
        elif getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for c in row.cells:
                    for p in c.text_frame.paragraphs:
                        for r in p.runs:
                            if "two to three review cycles" in r.text: r.text = r.text.replace("two to three review cycles", "multiple review cycles"); n_fix += 1
print("review-cycle wording fixed in", n_fix, "runs")

# ------------------------------------------------------------------ 3. scope slide (7): 6 weeks
s7 = by_title("Scope of Work") if False else [s for s in S if title(s) == "Scope of Work" and any(sh.has_text_frame and sh.text_frame.text.startswith("Weeks 1-3") for sh in s.shapes)][0]
setpara(find(s7, "Weeks 1-3").text_frame.paragraphs[0], "Weeks 1-2")
setpara(find(s7, "Weeks 4-7").text_frame.paragraphs[0], "Weeks 3-6")
setpara(find(s7, "Final 2-3 days").text_frame.paragraphs[0], "Final 2-3 days (week 6)")

# ------------------------------------------------------------------ 4. timeline: 6 weeks
tl = by_title("Proposed Timeline")
setpara(find(tl, "Indicative plan").text_frame.paragraphs[0], "Indicative plan: 6 weeks from mobilisation, four phases and four stage gates. Final timetable agreed at mobilisation.")
setpara(find(tl, "~2 months").text_frame.paragraphs[0], "6 weeks")
W6 = find(tl, "W6")
gx = 1618488; gw = 10204704; wk = gw // 6
for sh in list(tl.shapes):
    if sh.has_text_frame and re.fullmatch(r"W\d", sh.text_frame.text.strip()):
        n = int(sh.text_frame.text.strip()[1])
        if n > 6: sh._element.getparent().remove(sh._element)
        else: sh.left = Emu(gx + (n - 1) * wk); sh.width = Emu(wk - 12000)
m1 = find(tl, "Month 1"); m2 = find(tl, "Month 2")
m1.left = Emu(gx); m1.width = Emu(3 * wk - 12000); setpara(m1.text_frame.paragraphs[0], "Weeks 1-3")
m2.left = Emu(gx + 3 * wk); m2.width = Emu(3 * wk - 12000); setpara(m2.text_frame.paragraphs[0], "Weeks 4-6")
dividers = sorted([sh for sh in tl.shapes if sh.width == 8000 and sh.height >= 2900000], key=lambda x: x.left)
for k, sh in enumerate(dividers): sh.left = Emu(gx + k * 3 * wk - 4000)
bars = {"Mobilise": (0, 1, "Week 1"), "Assess · D1": (0, 2, "Weeks 1-2"), "Design: D2 Framework": (2, 3.5, "Weeks 3-6"), "Design: D2 Structures": (2, 3.5, "Weeks 3-6"), "Handover": (5.5, 0.5, None)}
for name, (st, du, wtxt) in bars.items():
    b = find(tl, name); b.left = Emu(gx + int(st * wk) + 6000); b.width = Emu(int(du * wk) - 18000)
    if wtxt: setpara(b.text_frame.paragraphs[1], wtxt)
# gates: box (rounded rect), diamond and text move together
GATES = [("G1", 1, "G1  ·  Week 1"), ("G2", 2, "G2  ·  Week 2"), ("G3", 5, "G3  ·  Week 5"), ("G4", 6, "G4  ·  Week 6")]
gwid = 2150000; right_edge = 11777472 + 45720
for key, wkn, label in GATES:
    tb = find(tl, key); old_box = tb.left - 280000; top = tb.top
    new_box = min(max(gx + int(wkn * wk) - gwid // 2, gx), right_edge - gwid)
    d = new_box - old_box
    for sh in tl.shapes:
        if sh.top in (top, top + 120000) and sh.left in (old_box, old_box + 70000, tb.left): sh.left = Emu(sh.left + d)
    setpara(tb.text_frame.paragraphs[0], label)

# ------------------------------------------------------------------ 5. approach slide (three phase rows)
ap = by_title("Our Detailed Approach")
for sh in list(ap.shapes):
    if sh.shape_type == 6 or (sh.has_text_frame and sh.text_frame.text.strip() == "Current State Assessment"): sh._element.getparent().remove(sh._element)
tabs = [sh for sh in ap.shapes if sh.has_text_frame and sh.text_frame.text.startswith("Phase")]
ROW = [(1200000, 1690000, "Phase 1 - Assess (Weeks 1-2)"), (3000000, 1690000, "Phase 2 - Design (Weeks 3-6)"), (4800000, 1420000, "Phase 3 - Validate & Handover (2-3 days)")]
for tab, (y, h, lab) in zip(tabs, ROW):
    tab.left = Emu(70000); tab.width = Emu(280000); tab.top = Emu(y); tab.height = Emu(h)
    setpara(tab.text_frame.paragraphs[0], lab)
    for r in tab.text_frame.paragraphs[0].runs: r.font.size = Pt(8); r.font.bold = True


def rect(x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE):
    r = ap.shapes.add_shape(shape, Emu(x), Emu(y), Emu(w), Emu(h)); r.fill.solid(); r.fill.fore_color.rgb = fill; r.line.fill.background(); r.shadow.inherit = False
    return r


def label(x, y, w, h, text, size, bold, color, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT, margin=60000):
    tb = ap.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h)); tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Emu(margin); tf.margin_top = tf.margin_bottom = Emu(20000)
    p = tf.paragraphs[0]; p.alignment = align; r = p.add_run(); r.text = text; r.font.name = "Arial"; r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color
    return tb


def bullets(x, y, w, h, items, size=9):
    tb = ap.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h)); tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = Emu(50000); tf.margin_top = Emu(30000)
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(2)
        pPr = p._p.get_or_add_pPr(); pPr.set("marL", "150000"); pPr.set("indent", "-150000")
        etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial"); etree.SubElement(pPr, qn("a:buChar")).set("char", "•")
        r = p.add_run(); r.text = it; r.font.name = "Arial"; r.font.size = Pt(size); r.font.color.rgb = INK
    return tb


L0 = 411480; CWD = 11365992; PW = 3721997; PX = [411480, 4233477, 8055474]; HC = [PLUM, GT, TEAL]
CHEV = [PLUM, GT, VIO, TEAL, GOLD, CORAL]


def row(y, steps, panels, body_h, chev_cols=None):
    n = len(steps); ov = 60000; cw_ = (CWD + (n - 1) * ov) // n
    for i, st in enumerate(steps):
        shp_ = rect(L0 + i * (cw_ - ov), y, cw_, 270000, (chev_cols or CHEV)[i % 6], MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
        tf = shp_.text_frame; tf.margin_left = tf.margin_right = Emu(20000); tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; r = p.add_run(); r.text = st; r.font.name = "Arial"; r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = WHITE
    hy = y + 320000
    for i, (hd, pts) in enumerate(panels):
        rect(PX[i], hy, PW, 250000, HC[i])
        label(PX[i] + 40000, hy, PW - 80000, 250000, hd, 10, True, WHITE)
        rect(PX[i], hy + 250000, PW, body_h, MIST)
        bullets(PX[i] + 10000, hy + 280000, PW - 20000, body_h - 40000, pts)


row(1200000, ["Document review", "Stakeholder interviews", "AI discovery", "Maturity assessment", "Gap analysis", "Findings and plan"],
    [("What we review", ["Data Governance Policy and Framework (July 2024), data roles and responsibilities, and the data inventory", "Privacy, risk, security and procurement policies relevant to AI", "Committees, charters, and AI project, architecture and vendor records"]),
     ("Who we engage", ["Executive sponsor, CEO Office and Data Governance Steering Committee members", "GRC, Legal & Regulatory Affairs, and Technology (IT incl. Data Engineering, Network, Cyber Security)", "Consumer, Business & Wholesale, Digital & CEX, Finance, HR and Internal Audit"]),
     ("How we assess", ["Six domains: governance, risk & security, training, strategy & value, data & technology, privacy & data quality", "Scored against ISO/IEC 42001, NIST AI RMF and PDPL; gaps ranked by risk and effort", "Findings validated with the sponsor before the baseline is final"])], 1120000)
row(3000000, ["Requirements baseline", "Principles & architecture", "Risk tiering & controls", "Policy, structure & RACI", "Oversight & KRIs", "Pilot & refine"],
    [("What we build on", ["ISO/IEC 42001, 23894, 27090, EN 18286, IEEE 2863 and the NIST AI RMF", "Bahrain PDPL, ISO/IEC 27701 and the EU AI Act", "STC Bahrain's Data Governance Policy, Steering Committee and the findings from D1"]),
     ("How we co-design", ["Working sessions with GRC, Legal & Regulatory Affairs, Cyber Security, IT and the business units", "Sponsor agrees principles and architecture before drafting; Internal Audit shapes the assurance model", "Pilot on real use cases before approval"]),
     ("How the framework is built", ["Principles, policy and standards, procedures and templates, with one purpose per document", "Risk tiers, approval by tier, RACI, committee charters, KRIs and escalation routes", "Builds on the existing Steering Committee and delegated authorities"])], 1120000)
row(4800000, ["Final review", "1-day workshop", "Handover"],
    [("Review and approval pack", ["Walk the sponsor through the final D1 and D2 and close open comments", "Approval pack: framework, policy, RACI and KRI model as editable files"]),
     ("Workshop with the Data Engineering team", ["How the framework is run: AI register, intake, risk tiering, approval and monitoring", "How data feeds the KRIs and reports; owners, cadence and tooling needs"]),
     ("Handover to STC Bahrain", ["Editable files, templates and registers handed over", "Owners and operating calendar confirmed; stage gate G4 sign-off"])], 850000, chev_cols=[PLUM, GT, TEAL])
prs.save(OUT); print("saved", OUT)
