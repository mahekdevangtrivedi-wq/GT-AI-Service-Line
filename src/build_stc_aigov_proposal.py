# -*- coding: utf-8 -*-
"""Proposal: AI Governance Framework development for STC Bahrain.

Usage: build_stc_aigov_proposal.py TEMPLATE.pptx SAMPLES_PNG_DIR OUT.pptx
TEMPLATE.pptx is the Grant Thornton technical-proposal deck whose layouts (cover, index, separator, banner heading) and
reusable slides (letter, team, credentials, about, closing) are used; all other slides are replaced.
SAMPLES_PNG_DIR holds the rendered sample deliverables (see build_stc_samples.py). All figures in samples are fictitious."""
import sys, os, copy, re
from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from PIL import Image, ImageFilter
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import deck_common as dc
from deck_common import txt, box, table, RGBColor

KAT, PNGDIR, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
prs = Presentation(KAT); dc.prs = prs
SRC = list(prs.slides)
LAYOUT = {"Blank Slide - Heading": SRC[8].slide_layout, "1_Separator Slide": SRC[3].slide_layout}   # layout names are not unique in the template
SW, SH = prs.slide_width, prs.slide_height
L, R = 411480, 11777472; CW = R - L

PLUM = RGBColor(0x33, 0x28, 0x5B); GT = RGBColor(0x4F, 0x2D, 0x7F); VIO = RGBColor(0x7B, 0x5B, 0xA6); TEAL = RGBColor(0x00, 0xA7, 0xB5)
CORAL = RGBColor(0xE8, 0x70, 0x5F); GOLD = RGBColor(0xF2, 0xB1, 0x3C); GREEN = RGBColor(0x5B, 0xA8, 0x5B)
MIST = RGBColor(0xF6, 0xF2, 0xFB); LAV = RGBColor(0xE6, 0xDD, 0xF3); GREYBG = RGBColor(0xF2, 0xF0, 0xEE); WHITE = RGBColor(255, 255, 255)
INK = RGBColor(0x22, 0x26, 0x2C); GREY = RGBColor(0x6B, 0x6B, 0x75)
RR = MSO_SHAPE.ROUNDED_RECTANGLE; RECT = MSO_SHAPE.RECTANGLE; OVAL = MSO_SHAPE.OVAL
ACC = [GT, TEAL, VIO, CORAL, GOLD]
ORDER = []          # slides in final order
SEPS = {}           # section title -> slide


# ---------------------------------------------------------------- text helpers
def _rpr(p):
    r = p._p.find(qn("a:r")); return copy.deepcopy(r.find(qn("a:rPr"))) if r is not None and r.find(qn("a:rPr")) is not None else None


def setpara(p, text):
    """Replace a paragraph's text, keeping its first run's formatting; '\\n' gives line breaks."""
    rpr = _rpr(p); pe = p._p
    for ch in list(pe):
        if ch.tag in (qn("a:r"), qn("a:br"), qn("a:fld")): pe.remove(ch)
    end = pe.find(qn("a:endParaRPr"))
    for i, part in enumerate(text.split("\n")):
        if i:
            br = etree.Element(qn("a:br"))
            if rpr is not None: br.append(copy.deepcopy(rpr))
            (end.addprevious(br) if end is not None else pe.append(br))
        r = etree.Element(qn("a:r"))
        if rpr is not None: r.append(copy.deepcopy(rpr))
        t = etree.SubElement(r, qn("a:t")); t.text = part
        (end.addprevious(r) if end is not None else pe.append(r))


def settext(sh, text):
    tf = sh.text_frame
    for p in tf.paragraphs[1:]: p._p.getparent().remove(p._p)
    setpara(tf.paragraphs[0], text)


def set_nonempty(sh, texts):
    """Rewrite the n-th non-empty paragraph with texts[n] (None keeps it); extra non-empty paragraphs are removed."""
    ne = [p for p in sh.text_frame.paragraphs if p.text.strip()]
    for i, p in enumerate(ne):
        if i >= len(texts): p._p.getparent().remove(p._p)
        elif texts[i] is not None: setpara(p, texts[i])


def shape_named(slide, name):
    return [sh for sh in slide.shapes if sh.name == name][0]


def walk(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6: yield from walk(sh.shapes)


# ---------------------------------------------------------------- slide factories
def new_slide(layout):
    s = prs.slides.add_slide(LAYOUT[layout])
    for sh in list(s.shapes): sh._element.getparent().remove(sh._element)
    return s


def clone(src_slide, name, dst, text=None):
    el = copy.deepcopy(shape_named(src_slide, name)._element)
    dst.shapes._spTree.append(el)
    sh = dst.shapes[-1]
    if text is not None: settext(sh, text)
    return sh


def head(title, tag=None, sub=None):
    s = new_slide("Blank Slide - Heading")
    clone(SRC[8], "Rectangle 41", s, title)
    if tag: clone(SRC[8], "Rectangle 3", s, tag)
    clone(SRC[8], "Slide Number Placeholder 1", s)
    if sub: clone(SRC[29], "Rectangle 5", s, sub)
    ORDER.append(s)
    return s


def sep(title):
    s = new_slide("1_Separator Slide")
    clone(SRC[3], "TextBox 13", s, title)
    clone(SRC[3], "Slide Number Placeholder 1", s)
    ORDER.append(s); SEPS[title] = s
    return s


# ---------------------------------------------------------------- drawing helpers
def alpha(shape, pct):
    clr = shape.fill._xPr.find(qn("a:solidFill"))[0]
    for a in clr.findall(qn("a:alpha")): clr.remove(a)
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(pct * 1000)))


def shp(s, kind, x, y, w, h, fill, line=None, r=None):
    sh = box(s, x, y, w, h, fill=fill, shape=kind, line=line)
    if r is not None and kind == RR: sh.adjustments[0] = r
    return sh


def pill(s, x, y, w, h, text, fill, color=WHITE, size=10):
    return box(s, x, y, w, h, fill=fill, shape=RR, radius=0.5, text=text, size=size, bold=True, color=color)


def icon(s, name, x, y, d, fill=None):
    if fill is not None: box(s, x, y, d, d, fill=fill, shape=OVAL)
    pad = int(d * 0.2) if fill is not None else 0
    return s.shapes.add_picture(os.path.join(ASSETS, name + ".png"), Emu(x + pad), Emu(y + pad), width=Emu(d - 2 * pad), height=Emu(d - 2 * pad))


def strip(s, x, y, w, h, text, fill=PLUM, size=11, align=PP_ALIGN.LEFT):
    box(s, x, y, w, h, fill=fill, text=text, size=size, bold=True, color=WHITE, align=align)


def bullets_box(s, x, y, w, h, head_text, items, head_fill=PLUM, size=10, body=MIST):
    strip(s, x, y, w, 290000, head_text, head_fill, size=11)
    shp(s, RECT, x, y + 290000, w, h - 290000, body)
    txt(s, x + 70000, y + 340000, w - 140000, h - 380000, items, size=size, bullet=True, spacing=3, color=INK)


def chevrons(s, y, items, h=330000, size=10.5):
    n = len(items); gap = -60000; w = (CW - gap * (n - 1)) // n
    cols = [PLUM, GT, VIO, TEAL, GOLD, CORAL]
    for i, t in enumerate(items):
        box(s, L + i * (w + gap), y, w, h, fill=cols[i % 6], text=t, size=size, bold=True, color=WHITE, shape=MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)


def note(s, y, text):
    txt(s, L, y, CW, 260000, [[(text, False)]], size=9.5, color=GREY)


# ====================================================================== 1 cover
cover = SRC[0]
settext(shape_named(cover, "TextBox 11"), "STC Bahrain")
set_nonempty(shape_named(cover, "TextBox 12"), ["Technical Proposal for AI Governance\nFramework Development"])
settext(shape_named(cover, "TextBox 13"), "December 2026")
ORDER.append(cover)

# ====================================================================== 2 index (filled at the end)
index_slide = SRC[1]; ORDER.append(index_slide)

# ====================================================================== 3 commitment
s = SRC[2]
set_nonempty(shape_named(s, "Rectangle 8"), [
    "Dear STC Bahrain Team,",
    "Thank you for the opportunity to present this proposal for the development of an AI Governance Framework for STC Bahrain. We believe STC Bahrain and Grant Thornton Bahrain are a strong fit, and we are excited about helping you build a practical, well-governed approach to AI that enables adoption while managing risk. We combine AI governance, privacy and risk expertise with a tested toolkit for assessing and governing AI.",
    "Our proposal sets out our understanding, scope of work, approach and methodology, project plan and deliverables with illustrative samples, and the team and experience we bring.",
    "Our value proposition is simple and follows the three principles highlighted next.",
    "The right people with the right experience",
    "The engagement will be led by senior members of the Grant Thornton team, supported by practitioners in technology advisory, privacy and risk working with your Risk, Compliance, Legal and IT functions.",
    "The right approach",
    "We bring a standards-led approach based on ISO/IEC 42001, the NIST AI Risk Management Framework and the Bahrain PDPL, with a risk-tiered design so that governance is proportionate and workable."])
set_nonempty(shape_named(s, "Rectangle 9"), [
    None,
    "Our delivery is milestone-based with defined review cycles and four stage gates over eight weeks, so you know what you will receive and when. Every deliverable will be provided in editable Word, Excel and PowerPoint formats and will become the property of STC Bahrain.",
    "Our promise is to provide you with seamless, consistent, high-quality client service, drawing on our network, and to leave STC Bahrain able to operate its AI governance framework independently.",
    None, None])
set_nonempty(shape_named(s, "Rectangle 10"), ["December 2026", "GTB/------------/26", "Executive Management", "STC Bahrain", "Kingdom of Bahrain"])
set_nonempty(shape_named(s, "Rectangle 6"), ["Jatin Karia", "Senior Partner", "Grant Thornton Bahrain"])
for sh in walk(s.shapes):
    if sh.shape_type != 6 and sh.has_text_frame and "Grant Thornton Qatar" in sh.text_frame.text and "Al Rayyan" in sh.text_frame.text:
        set_nonempty(sh, ["Grant Thornton Bahrain", "Kingdom of Bahrain"])
ORDER.append(s)

# ====================================================================== body slides (v1 design under the template's banner headings)
BAN = 1160000; FOOT = 6440000
NIGHT = RGBColor(0x1A, 0x0F, 0x2E); PLUM2 = RGBColor(0x2E, 0x1A, 0x47); INK2 = RGBColor(0x22, 0x1B, 0x30); GREY2 = RGBColor(0x6B, 0x65, 0x78)


def hd(title, tag=None, sub=None, bg=None, dark=False):
    s = head(title, tag)
    if bg is not None: shp(s, RECT, 0, BAN, SW, FOOT - BAN, bg)
    if sub: txt(s, L, 1230000, CW, 400000, sub, size=12.5, color=LAV if dark else GREY2)
    return s


def card(s, x, y, w, h, head_t, body, accent, ic=None, size=11.5, head_size=14, bullet=False, spacing=3, head_h=480000):
    shp(s, RR, x, y, w, h, WHITE, line=LAV, r=0.04)
    shp(s, RECT, x, y, w, 70000, accent)
    ty = y + 160000
    if ic:
        icon(s, ic, x + 130000, ty, 440000, fill=accent); tx = x + 690000; tw = w - 770000
    else:
        tx = x + 130000; tw = w - 260000
    txt(s, tx, ty - 30000, tw, head_h - 40000, [[(head_t, True)]], size=head_size, color=PLUM2, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x + 130000, ty + head_h, w - 260000, h - (ty - y) - head_h - 50000, body, size=size, bullet=bullet, spacing=spacing, color=INK2)


def band(s, y, text, fill=PLUM2, h=520000, size=12):
    shp(s, RR, L, y, CW, h, fill, r=0.2)
    txt(s, L + 220000, y, CW - 440000, h, text if isinstance(text, list) else [[(text, False)]], size=size, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)


def chev(s, y, items, h=620000, size=12):
    n = len(items); gap = -50000; w = (CW - gap * (n - 1)) // n
    for i, t in enumerate(items):
        box(s, L + i * (w + gap), y, w, h, fill=ACC[i % 5], text=t, size=size, bold=True, color=WHITE, shape=MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
    return w


def steps_list(s, x, y, w, steps, step_h=640000, col=VIO):
    for i, (h_, d_) in enumerate(steps):
        yy = y + i * step_h
        shp(s, OVAL, x, yy + 40000, 420000, 420000, col)
        txt(s, x, yy + 40000, 420000, 420000, [[(str(i + 1), True)]], size=13, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        txt(s, x + 520000, yy, w - 520000, 260000, [[(h_, True)]], size=12.5, color=PLUM2)
        txt(s, x + 520000, yy + 255000, w - 520000, step_h - 250000, d_, size=10.5, color=GREY2)


def chips(s, x, y, ids, w=3000000, h=520000):
    shp(s, RR, x, y, w, h, LAV, r=0.2)
    txt(s, x + 130000, y, w - 200000, h, [[("Deliverables  ", True), (ids, False)]], size=11, color=GT, anchor=MSO_ANCHOR.MIDDLE)


# ====================================================================== EXECUTIVE SUMMARY
sep("Executive\nSummary")
s = hd("Executive Summary", bg=MIST)
cw3 = (CW - 2 * 170000) // 3
ctx = [("AI is entering the telecom value chain", ["Customer-care assistants and next-best-offer engines", "Network operations, fault prediction and optimisation", "Fraud, revenue assurance and credit risk", "AI features embedded in vendor platforms and tools"], "ic_ai", TEAL),
       ("Expectations are rising", ["Bahrain PDPL applies whenever AI processes personal data", "International standards such as ISO/IEC 42001 and NIST AI RMF are shaping practice", "The EU AI Act matters for cross-border activity"], "ic_doccheck", VIO),
       ("Governance should enable adoption", ["Clear ownership for every AI system", "Risk-based approvals: light for low risk, rigorous for high risk", "Consistent controls across business units, vendors and Group"], "ic_org", GT)]
for i, (h_, pts, ic, col) in enumerate(ctx):
    card(s, L + i * (cw3 + 170000), 1400000, cw3, 2550000, h_, pts, col, ic=ic, size=12, bullet=True, spacing=5)
shp(s, RR, L, 4150000, CW, 2150000, PLUM2, r=0.05)
txt(s, L + 250000, 4220000, CW - 500000, 340000, [[("WHAT STC BAHRAIN NEEDS", True)]], size=11, color=TEAL)
need = [("Aligned", "to international standards, leading practice and regulatory expectations"), ("Proportionate", "risk-tiered so governance scales with the risk of each AI use"),
        ("Operable", "defined roles, forums and workflows that teams can follow from day one"), ("Evidenced", "assurance, reporting and records that withstand scrutiny")]
nw = (CW - 500000 - 3 * 150000) // 4
for i, (h_, d_) in enumerate(need):
    x = L + 250000 + i * (nw + 150000)
    shp(s, RECT, x, 4620000, nw, 40000, ACC[i])
    txt(s, x, 4700000, nw, 340000, [[(h_, True)]], size=15, color=WHITE)
    txt(s, x, 5050000, nw, 700000, d_, size=11, color=LAV)
txt(s, L + 250000, 5700000, CW - 500000, 480000, [[("In this engagement: ", True), ("3 workstreams  ·  6 deliverables  ·  8 weeks  ·  4 stage gates  ·  2 review cycles per key deliverable", False)]], size=12, color=GOLD, anchor=MSO_ANCHOR.MIDDLE)

# ====================================================================== SCOPE OF WORK
sep("Scope of Work")
s = hd("Scope of Work", bg=NIGHT, dark=True)
sc = [("01", "Assess", "Identify and assess existing AI-related controls, governance practices and oversight mechanisms.", "Where STC Bahrain stands today", TEAL),
      ("02", "Develop", "Develop an AI governance framework aligned with relevant international standards, leading practices and regulatory expectations.", "The framework STC Bahrain will operate", VIO),
      ("03", "Define", "Define governance structures, roles, responsibilities and oversight requirements for AI initiatives and solutions.", "Who decides, who owns, who checks", CORAL)]
sw3 = (CW - 2 * 200000) // 3
for i, (n, h_, d_, o, col) in enumerate(sc):
    x = L + i * (sw3 + 200000); y = 1500000
    shp(s, RR, x, y, sw3, 3500000, WHITE, r=0.05); alpha(s.shapes[-1], 10); shp(s, RECT, x, y, sw3, 80000, col)
    txt(s, x + 200000, y + 150000, 1300000, 700000, [[(n, True)]], size=40, color=col)
    txt(s, x + 200000, y + 900000, sw3 - 400000, 420000, [[(h_, True)]], size=22, color=WHITE)
    txt(s, x + 200000, y + 1400000, sw3 - 400000, 1300000, d_, size=13, color=LAV)
    pill(s, x + 200000, y + 2900000, sw3 - 400000, 340000, o, col, size=10.5)
    if i < 2: shp(s, MSO_SHAPE.RIGHT_ARROW, x + sw3 + 30000, y + 1600000, 140000, 300000, GOLD)
shp(s, RR, L, 5250000, CW, 700000, GOLD, r=0.2)
txt(s, L + 250000, 5250000, CW - 500000, 700000, [[("Outcome: ", True), ("an approved AI governance framework, with clear structures and oversight, that STC Bahrain can run from day one.", False)]], size=13.5, color=NIGHT, anchor=MSO_ANCHOR.MIDDLE)

s = hd("Scope Assumptions & Limitations")
cw2 = (CW - 170000) // 2
card(s, L, 1400000, cw2, 4800000, "Scope assumptions", ["Scope covers STC Bahrain; Group-level policies are considered where they apply but are not redesigned", "The framework applies to AI developed, procured or embedded in tools used by STC Bahrain",
                                                        "Assessment is based on documents, interviews and walkthroughs; it is not a technical audit or testing of individual AI systems", "Implementation of the framework is outside this scope; a roadmap is provided",
                                                        "Deliverables are in English and go through two review cycles"], TEAL, ic="ic_doccheck", size=13, bullet=True, spacing=9)
card(s, L + cw2 + 170000, 1400000, cw2, 4800000, "What we need from STC Bahrain", ["An executive sponsor and a day-to-day coordinator in Risk or Compliance, named at kick-off", "Stakeholder sessions scheduled in the first two weeks and documents shared in week 1",
                                                                                    "Information on known AI use cases and vendor platforms with AI features", "Decisions and review comments within about three working days, to hold the eight-week plan",
                                                                                    "Alignment with STC Group requirements where applicable"], VIO, ic="ic_people", size=13, bullet=True, spacing=9)

# ====================================================================== OUR APPROACH
sep("Our Approach")
s = hd("Our Overall Approach", bg=MIST, sub="Indicative duration eight weeks (two months) from mobilisation; phases overlap so that findings shape the design as it develops.")
w = chev(s, 1750000, ["1  Mobilise", "2  Assess", "3  Design", "4  Validate & hand over"], h=600000, size=13)
phs = [("Week 1", ["Kick-off and sponsor alignment", "Document and AI-inventory request", "Stakeholder map and interview plan"], "Workplan, stakeholder map"),
       ("Weeks 2-4", ["Review of policies, controls and oversight", "Interviews and AI use-case discovery", "Maturity assessment and gap analysis"], "Current-state report, inventory"),
       ("Weeks 4-7", ["Framework, principles and policy suite", "Risk tiering and control requirements", "Structures, roles, RACI and reporting"], "Framework and structures"),
       ("Weeks 7-8", ["Workshops with owners and committee", "Approval pack and roadmap", "Handover to the team"], "Approved framework")]
for i, (wk, pts, out) in enumerate(phs):
    x = L + i * (w - 50000) + 25000; ww = w - 100000
    shp(s, RR, x, 2450000, ww, 2150000, WHITE, line=LAV, r=0.04)
    txt(s, x + 100000, 2500000, ww - 200000, 260000, [[(wk, True)]], size=10.5, color=ACC[i % 5])
    txt(s, x + 100000, 2780000, ww - 200000, 1250000, pts, size=10.5, bullet=True, spacing=3, color=INK2)
    shp(s, RR, x + 80000, 4060000, ww - 160000, 440000, LAV, r=0.3); txt(s, x + 80000, 4060000, ww - 160000, 440000, [[(out, True)]], size=10, color=GT, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
txt(s, L, 4750000, CW, 300000, [[("WHAT WE DRAW ON", True)]], size=10.5, color=TEAL)
std = [("ISO/IEC 42001", "AI management system"), ("NIST AI RMF, ISO/IEC 23894", "AI risk management"), ("Bahrain PDPL, ISO/IEC 27701", "Privacy and data protection"), ("EU AI Act", "Regulatory expectations"), ("IIA Three Lines Model", "Roles and oversight")]
sw5 = (CW - 4 * 90000) // 5
for i, (h_, d_) in enumerate(std):
    x = L + i * (sw5 + 90000)
    shp(s, RR, x, 5060000, sw5, 720000, PLUM2, r=0.12)
    txt(s, x + 70000, 5060000, sw5 - 140000, 720000, [[(h_, True)], [(d_, False)]], size=10, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, spacing=0)

# ====================================================================== OUR METHODOLOGY
sep("Our Methodology")
s = hd("Current-State Assessment Methodology", "(WS1)", bg=WHITE)
steps_list(s, L, 1400000, 5300000, [("Document review", "AI and data policies, risk and security standards, procurement and vendor terms, project and architecture records."),
                                    ("Stakeholder interviews", "Executive sponsor, Risk and Compliance, IT, Data, Security, Legal and Privacy, and key business units."),
                                    ("AI use-case discovery", "Build a baseline inventory of AI in use or planned, including AI embedded in vendor tools and shadow AI."),
                                    ("Maturity assessment", "Score controls and oversight across six domains using GT's AI Readiness & Risk Assessment method."),
                                    ("Gap analysis and priorities", "Rank gaps by risk and effort against the target framework; confirm with the sponsor.")], step_h=760000, col=TEAL)
x2 = L + 5700000; w2 = R - x2
txt(s, x2, 1350000, w2, 300000, [[("WHAT WE ASSESS - SIX DOMAINS", True)]], size=10.5, color=TEAL)
doms = [("AI governance", "structure, policy, oversight, assurance"), ("AI risk & security", "risk framework, third parties, security"), ("Training & awareness", "literacy and role-based skills"),
        ("Strategy & value", "ownership, portfolio, benefits"), ("Data & technology", "data governance, architecture, models"), ("AI privacy & data quality", "PDPL, minimisation, data quality")]
dw2 = (w2 - 120000) // 2
for i, (h_, d_) in enumerate(doms):
    x = x2 + (i % 2) * (dw2 + 120000); y = 1680000 + (i // 2) * 800000
    shp(s, RR, x, y, dw2, 700000, MIST, r=0.12); shp(s, RECT, x, y + 80000, 60000, 540000, ACC[i % 5])
    txt(s, x + 140000, y, dw2 - 200000, 700000, [[(h_, True)], [(d_, False)]], size=10.5, color=PLUM2, anchor=MSO_ANCHOR.MIDDLE, spacing=0)
chips(s, x2, 4200000, "D1 Current-state assessment report  ·  D2 AI inventory and use-case baseline", w2)
band(s, 5500000, [[("Evidence-based: ", True), ("every finding is tied to a document, an interview or an observed control, not an opinion.", False)]], h=520000, size=11.5)

s = hd("AI Governance Framework Methodology", "(WS2)", bg=WHITE)
steps_list(s, L, 1400000, 5400000, [("Standards and regulatory baseline", "Map ISO/IEC 42001, NIST AI RMF, ISO/IEC 23894, PDPL and the EU AI Act into one requirements set."),
                                    ("Principles and architecture", "Agree responsible-AI principles and the framework components with the sponsor."),
                                    ("Risk tiering and control requirements", "Define AI risk tiers, impact assessment and the controls each tier must meet."),
                                    ("Policy suite and procedures", "Draft policy, standards and procedures, one purpose per document, with STC Bahrain co-authoring."),
                                    ("Test and refine", "Pilot the intake and tiering on real use cases; adjust before approval.")], step_h=800000)
x2 = L + 5800000; w2 = R - x2
txt(s, x2, 1350000, w2, 300000, [[("HOW THE FRAMEWORK IS BUILT", True)]], size=10.5, color=TEAL)
for i, (h_, d_, col) in enumerate([("Principles", "Why and what: the commitments STC Bahrain makes on AI", GT), ("Policy and standards", "What must be true: mandatory requirements", VIO),
                                   ("Procedures and tools", "How to do it: intake, assessment, approval, monitoring", TEAL), ("Templates", "Forms, registers and checklists teams actually use", CORAL)]):
    y = 1680000 + i * 760000
    shp(s, RR, x2, y, w2, 680000, col, r=0.1)
    txt(s, x2 + 150000, y, 1800000, 680000, [[(h_, True)]], size=12, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x2 + 2000000, y, w2 - 2100000, 680000, d_, size=10.5, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
chips(s, x2, 4800000, "D3 AI governance framework (3.1 Policy, principles and acceptable use; 3.2 Control requirements and alignment map)  ·  D5 Risk tiering and impact assessment methodology (5.1 Intake, approval and monitoring procedures)", w2, h=900000)

s = hd("Governance Structure and Oversight Methodology", "(WS3)", bg=WHITE)
steps_list(s, L, 1400000, 5000000, [("Review existing governance", "Boards, committees and delegated authorities; we build on what exists rather than duplicate it."),
                                    ("Design the structure", "Committee, AI office or centre of excellence, and links to Risk, Security, Privacy and Group."),
                                    ("Define roles and RACI", "Responsibilities across the three lines for each AI activity, with named role holders."),
                                    ("Set oversight requirements", "Approval authority by risk tier, reporting cadence, KRIs and escalation triggers."),
                                    ("Validate and embed", "Walk through with owners; agree the operating calendar and charters.")], step_h=800000)
x2 = L + 5300000; w2 = R - x2
txt(s, x2, 1350000, w2, 300000, [[("ILLUSTRATIVE OPERATING STRUCTURE", True)]], size=10.5, color=TEAL)
shp(s, RR, x2, 1680000, w2, 560000, PLUM2, r=0.2); txt(s, x2, 1680000, w2, 560000, [[("Board / Executive Committee  -  oversight and risk appetite", True)]], size=11.5, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
shp(s, RR, x2 + 500000, 2380000, w2 - 1000000, 560000, GT, r=0.2); txt(s, x2 + 500000, 2380000, w2 - 1000000, 560000, [[("AI Governance Committee  -  decisions and approvals", True)]], size=11.5, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
shp(s, RR, x2 + 1000000, 3080000, w2 - 2000000, 480000, VIO, r=0.2); txt(s, x2 + 1000000, 3080000, w2 - 2000000, 480000, [[("AI office / centre of excellence", True)]], size=11, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
lw3 = (w2 - 2 * 90000) // 3
for i, (h_, d_, col) in enumerate([("1st line", "Business and technology own and operate AI", TEAL), ("2nd line", "Risk, Compliance, Privacy, Security challenge and set standards", GOLD), ("3rd line", "Internal Audit provides independent assurance", CORAL)]):
    x = x2 + i * (lw3 + 90000)
    shp(s, RR, x, 3700000, lw3, 1450000, WHITE, line=LAV, r=0.06); shp(s, RECT, x, 3700000, lw3, 80000, col)
    txt(s, x + 90000, 3820000, lw3 - 180000, 300000, [[(h_, True)]], size=12, color=PLUM2)
    txt(s, x + 90000, 4140000, lw3 - 180000, 1000000, d_, size=10, color=GREY2)
chips(s, x2, 5300000, "D4 Governance structure and roles, responsibilities (RACI)  ·  D6 Reporting and escalation model with KRIs", w2, h=700000)

s = hd("Stakeholder Engagement Model", bg=WHITE, sub="Core engagement on site in Bahrain with remote support where practical. Indicative; agreed at kick-off.")
rows = [["Stakeholder group", "Role in the engagement", "How we engage", "Indicative sessions"],
        ["Executive sponsor / ExCo", "Direction, approvals, risk appetite", "Kick-off, steering checkpoints, approval workshop", "3"],
        ["Risk & Compliance", "Day-to-day counterpart; co-author of the framework", "Weekly working sessions", "Weekly"],
        ["IT, Data & Security", "Inventory, architecture, security and data controls", "Interviews, control walkthroughs", "4-6"],
        ["Legal & Privacy (DPG)", "PDPL, contracts, impact assessment design", "Working sessions, review of drafts", "3-4"],
        ["Business units (care, network, sales, finance)", "Use cases, workflows, practicality", "Interviews, use-case workshops", "4-6"],
        ["Procurement & vendor management", "Third-party AI due diligence and terms", "Interview, review of templates", "1-2"],
        ["HR & Internal Audit", "Training, acceptable use; assurance model", "Interviews, review sessions", "2"]]
table(s, L, 1800000, CW, rows, [2.6, 3.4, 3.2, 1.2], size=10.5, rowh=440000)
band(s, 5500000, [[("Our principles: ", True), ("pre-reads for every session; decisions captured in writing; drafts co-authored with your teams so the framework is owned from day one.", False)]], h=520000, size=11)

# ====================================================================== PROJECT PLAN AND DELIVERABLES
sep("Project Plan and\nDeliverables")
s = hd("Proposed Timeline", bg=MIST, sub="Indicative eight-week (two-month) plan with four stage gates. Final timetable agreed at mobilisation.")
gx = L + 2500000; gw = CW - 2500000; wk = gw // 8
for m in range(2):
    box(s, gx + m * 4 * wk, 1560000, 4 * wk - 15000, 220000, fill=GT, text=f"Month {m + 1}", size=10, bold=True, color=WHITE)
for k in range(8):
    box(s, gx + k * wk, 1800000, wk - 15000, 280000, fill=PLUM2 if k % 2 == 0 else VIO, text=f"W{k + 1}", size=10, bold=True, color=WHITE)
bars = [("Phase 1  Mobilise", TEAL, 0, 1), ("Phase 2  Assess (WS1)", VIO, 1, 3), ("Phase 3  Design: framework (WS2)", GT, 3, 4), ("Phase 3  Design: structures (WS3)", GT, 4, 3), ("Phase 4  Validate & hand over", CORAL, 6, 2),
        ("Stakeholder engagement", GOLD, 0, 8), ("PMO and quality assurance", LAV, 0, 8)]
for i, (nm, col, st, du) in enumerate(bars):
    y = 2170000 + i * 480000
    txt(s, L, y, 2450000, 400000, [[(nm, True)]], size=10.5, color=PLUM2, anchor=MSO_ANCHOR.MIDDLE)
    shp(s, RECT, gx, y + 410000, gw, 8000, LAV)
    shp(s, RR, gx + int(st * wk) + 10000, y + 60000, int(du * wk) - 35000, 290000, col, r=0.4)
gates = [("G1", "Workplan agreed", 1), ("G2", "Baseline accepted", 4), ("G3", "Framework accepted", 7), ("G4", "Handover complete", 8)]
y = 2170000 + 7 * 480000
txt(s, L, y, 2450000, 400000, [[("Stage gates", True)]], size=10.5, color=PLUM2, anchor=MSO_ANCHOR.MIDDLE)
for g, nm, wkn in gates:
    xx = gx + int(wkn * wk) - 150000
    shp(s, MSO_SHAPE.DIAMOND, xx, y + 60000, 300000, 300000, GOLD)
    row_off = 370000 if g in ("G1", "G3") else 560000
    txt(s, min(xx - 750000, R - 1800000), y + row_off, 1800000, 200000, [[(f"{g}  {nm}  (W{wkn})", False)]], size=8.5, color=GREY2, align=PP_ALIGN.CENTER if wkn < 8 else PP_ALIGN.RIGHT)

s = hd("Our Deliverables", bg=WHITE, sub="Six deliverables across the three workstreams, provided as editable Word, Excel and PowerPoint files that become STC Bahrain's property.")
DEL = [("D1", "Current-State AI Governance Assessment Report", ["Maturity by domain, findings and evidence", "Gap analysis and priority recommendations"], "Word / PPT", "WS1  Assess", TEAL),
       ("D2", "AI Inventory and Use-Case Baseline", ["AI in use or planned, including AI in vendor tools", "Owner, data, vendor and status for each use case"], "Excel", "WS1  Assess", TEAL),
       ("D3", "AI Governance Framework (Principles, Components, Mapping)", ["D3.1  AI governance policy, principles and acceptable use", "D3.2  Control requirements and standards alignment map"], "Word / Excel", "WS2  Develop", VIO),
       ("D4", "Governance Structure and Roles, Responsibilities (RACI)", ["Committee, AI office and links to Group", "RACI across the three lines and charters"], "Excel / Word", "WS3  Define", CORAL),
       ("D5", "AI Risk Tiering and Impact Assessment Methodology", ["Tier criteria, scoring and assessment templates", "D5.1  Use-case intake, approval and monitoring procedures"], "Word / Excel", "WS2  Develop", VIO),
       ("D6", "Reporting and Escalation Model with KRIs", ["KRIs, thresholds and escalation triggers", "Committee and ExCo dashboard and reporting calendar"], "Word / PPT / Excel", "WS3  Define", CORAL)]
dw3 = (CW - 2 * 130000) // 3
for i, (did, t_, subs, fmt, wsn, col) in enumerate(DEL):
    x = L + (i % 3) * (dw3 + 130000); y = 1750000 + (i // 3) * 2170000
    shp(s, RR, x, y, dw3, 2050000, WHITE, line=LAV, r=0.05); shp(s, RECT, x, y, dw3, 70000, col)
    pill(s, x + 130000, y + 170000, 640000, 290000, did, col, size=11)
    pill(s, x + 850000, y + 170000, dw3 - 980000, 290000, wsn + "  ·  " + fmt, LAV, color=GT, size=9)
    txt(s, x + 130000, y + 540000, dw3 - 260000, 640000, [[(t_, True)]], size=12.5, color=PLUM2)
    txt(s, x + 130000, y + 1200000, dw3 - 260000, 820000, subs, size=10.5, bullet=True, spacing=3, color=GREY2)
txt(s, L, 6100000, CW, 260000, [[("Illustrative samples of each deliverable follow. They use fictitious data and are blurred for confidentiality.", False)]], size=10, color=GREY2)

# ---------------------------------------------------------------- sample deliverables
TMP = os.path.join(os.path.dirname(os.path.abspath(OUT)) or ".", "_blur"); os.makedirs(TMP, exist_ok=True)
SAMPLE_SLIDES = []


def blurred(name):
    im = Image.open(os.path.join(PNGDIR, name + "_sharp.png")); out = os.path.join(TMP, name + "_b.png")
    im.filter(ImageFilter.GaussianBlur(3.2)).save(out); return out, im.size


def sample(n, sub, imgs, snaps):
    s = head("Sample Deliverables (Illustrative)", f"({n}/5)", sub)
    SAMPLE_SLIDES.append(s)
    bw, bh = 3560000, 4300000
    for (bx, by), name in zip([(411480, 1740000), (4040000, 1740000)], imgs):
        p, (iw, ih) = blurred(name)
        sc_ = min(bw / iw, bh / ih); w_ = int(iw * sc_); h_ = int(ih * sc_)
        x = bx + (bw - w_) // 2; y = by + (bh - h_) // 2
        pic = s.shapes.add_picture(p, Emu(x), Emu(y), Emu(w_), Emu(h_)); pic.line.color.rgb = LAV; pic.line.width = Pt(1)
        st = clone(SRC[29], "TextBox 8", s); st.left = x + w_ // 2 - st.width // 2; st.top = y + h_ // 2 - st.height // 2
    box(s, 7750000, 1740000, 4027472, 292608, fill=PLUM, text="Deliverable Snapshot", size=12.5, bold=True, color=WHITE)
    n_ = len(snaps); pitch = 3900000 // n_
    for i, (ic, t_, d_) in enumerate(snaps):
        y = 2133000 + i * pitch
        shp(s, RR, 8120000, y, 3657472, pitch - 120000, GREYBG, r=0.12)
        icon(s, ic, 7750000, y + (pitch - 120000 - 548640) // 2, 548640, fill=ACC[i % 5])
        txt(s, 8330000, y + 20000, 3380000, pitch - 160000, [[(t_ + ": ", True), (d_, False)]], size=10, color=INK, anchor=MSO_ANCHOR.MIDDLE)


sample(1, "Illustrative extracts of the Current-State Assessment Report (Word) and its maturity scorecard (Excel). Fictitious data; blurred for confidentiality.",
       ["s5_report", "s2_maturity"],
       [("ic_doccheck", "D1 Assessment report", "Executive summary, maturity by domain, key findings and priority recommendations."), ("ic_risk", "D1 Maturity scorecard", "Control-level scores, current versus target and gap rating."),
        ("ic_check", "Review", "Findings validated with the sponsor and Risk and Compliance before the baseline is final.")])
sample(2, "Illustrative extracts of the AI inventory and use-case register (Excel) and the AI Governance Framework document (Word). Fictitious data; blurred for confidentiality.",
       ["s3_register", "s1_framework"],
       [("ic_data", "D2 AI inventory and register", "Single register with owner, vendor, personal data, risk tier, status and next review date."), ("ic_org", "D3 AI governance framework", "Principles and components on a page, and how they fit together."),
        ("ic_search", "How it is built", "Inventory from documents, interviews and vendor review; framework co-designed with STC Bahrain teams.")])
sample(3, "Illustrative extracts of the AI Governance Policy (Word) and the control requirements and standards alignment map (Excel). Fictitious data; blurred for confidentiality.",
       ["s1_policy", "s2_alignment"],
       [("ic_docs", "D3.1 Policy, principles and acceptable use", "Board-level mandate, policy statements, roles and exceptions."), ("ic_layers", "D3.2 Control requirements and alignment map", "Each requirement traced to ISO/IEC 42001, NIST AI RMF, EU AI Act and PDPL, by risk tier."),
        ("ic_check", "Format", "Editable Word and Excel files that STC Bahrain owns and maintains.")])
sample(4, "Illustrative extracts of the roles and responsibilities (RACI) matrix and the AI risk tiering matrix (Excel). Fictitious data; blurred for confidentiality.",
       ["s4_raci", "s3_tiering"],
       [("ic_people", "D4 Governance structure and RACI", "Who is responsible, accountable, consulted and informed for each AI activity, plus committee charters."), ("ic_risk", "D5 Risk tiering and impact assessment", "Heat map, tier criteria, approval levels and screening questions."),
        ("ic_gears", "Proportionate by design", "Light governance for low-risk AI and rigorous review for high and critical use.")])
sample(5, "Illustrative extracts of the intake, approval and monitoring procedure (Word) and the AI governance dashboard (Excel). Fictitious data; blurred for confidentiality.",
       ["s5_procedure", "s4_dashboard"],
       [("ic_gears", "D5.1 Intake, approval and monitoring procedure", "Seven-step workflow with owners, outputs and approval by tier."), ("ic_eye", "D6 Reporting and escalation model", "KRIs, thresholds, status and trend for the committee and ExCo."),
        ("ic_bulb", "Operating calendar", "Reporting dates and review cycles that embed the framework.")])

# ====================================================================== ENGAGEMENT TEAM, CREDENTIALS, ABOUT, CLOSING
sep("Our Engagement\nTeam")
for i in range(34, 40): ORDER.append(SRC[i])
sep("Our Credentials")
for i in (41, 53, 55, 56, 57, 58): ORDER.append(SRC[i])
sep("About Grant Thornton")
for i in (60, 61, 62, 63): ORDER.append(SRC[i])
cl = SRC[64]
for nm in ("Picture 2", "Group 17", "Group 28", "Group 29", "Group 35", "Group 37", "Picture 10", "TextBox 11", "Group 6", "TextBox 9"):
    for sh in list(cl.shapes):
        if sh.name == nm and not (nm == "TextBox 9" and sh.has_text_frame and "CONNECT" in sh.text_frame.text):
            sh._element.getparent().remove(sh._element)
for sh in cl.shapes:
    if sh.has_text_frame:
        t = sh.text_frame.text
        if "contactus@" in t: settext(sh, "jatin.karia@bh.gt.com")
        elif t.startswith("Visit"):
            settext(sh, "Visit grantthornton.bh\nto learn more about our services"); sh.left = 675090

tb = txt(cl, 6900000, 2500000, 4800000, 900000, [[("Thank you", True)]], size=48, color=GT)
txt(cl, 6900000, 3500000, 4800000, 800000, "We look forward to supporting STC Bahrain in building an AI governance framework that is trusted, proportionate and ready to operate.", size=16, color=GREY)
ORDER.append(cl)

# ---------------------------------------------------------------- index
pos = {id(sl): i + 1 for i, sl in enumerate(ORDER)}
tbl = [sh for sh in index_slide.shapes if sh.has_table][0].table
trs = list(tbl._tbl.tr_lst)
for i in (6, 1): tbl._tbl.remove(trs[i])
entries = [("Our commitment", pos[id(SRC[2])]), ("Executive Summary", pos[id(SEPS["Executive\nSummary"])]), ("Scope of Work", pos[id(SEPS["Scope of Work"])]), ("Our Approach", pos[id(SEPS["Our Approach"])]),
           ("Our Methodology", pos[id(SEPS["Our Methodology"])]), ("Project Plan and Deliverables", pos[id(SEPS["Project Plan and\nDeliverables"])]), ("Engagement Team", pos[id(SEPS["Our Engagement\nTeam"])]),
           ("Our Credentials", pos[id(SEPS["Our Credentials"])]), ("About Grant Thornton", pos[id(SEPS["About Grant Thornton"])])]
for r, (t_, n_) in enumerate(entries):
    for c, v in ((0, t_), (1, str(n_))):
        p = tbl.cell(r, c).text_frame.paragraphs[0]; setpara(p, v)
# ---------------------------------------------------------------- finish: order, drop, rebrand footers
lst = prs.slides._sldIdLst
by_part = {}
for sldId in list(lst): by_part[id(prs.part.related_part(sldId.get(qn("r:id")))._element)] = sldId
keep = {id(sl._element) for sl in ORDER}
for sldId in list(lst): lst.remove(sldId)
for sl in ORDER: lst.append(by_part[id(sl._element)])
for rel in list(prs.part.rels.values()):
    if rel.reltype.endswith("/slide") and id(rel.target_part._element) not in keep: prs.part.drop_rel(rel.rId)


def rebrand(root):
    for p_ in root.iter(qn("a:p")):
        ts = list(p_.iter(qn("a:t"))); joined = "".join(t.text or "" for t in ts)
        if "Qatar" in joined or "GTQatar" in joined:
            new = joined.replace("Grant Thornton Qatar", "Grant Thornton Bahrain").replace("Qatar", "Bahrain")
            ts[0].text = new
            for t in ts[1:]: t.text = ""


for sl in ORDER: rebrand(sl._element)
for m in prs.slide_masters:
    rebrand(m._element)
    for lay in m.slide_layouts: rebrand(lay._element)
prs.save(OUT)
print("saved", OUT, len(ORDER), "slides")
