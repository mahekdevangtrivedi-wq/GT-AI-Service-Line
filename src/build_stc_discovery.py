# -*- coding: utf-8 -*-
"""STC Bahrain - AI & automation discovery session deck (general discussion, 10 open questions, three brainstorming lenses).

Usage: build_stc_discovery.py PROPOSAL_DECK.pptx OUT.pptx
The cover, thank-you slide and the proposal footer (copyright, slide number, Grant Thornton logo) are taken from the proposal deck."""
import sys, os, math, copy
from lxml import etree
from pptx.util import Emu, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import deck_common as dc
from deck_common import txt, box, duplicate, find, set_text, RGBColor
from stc_questions import QUESTIONS, LENSES

SRC, OUT = sys.argv[1], sys.argv[2]
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
dc.init_user(SRC)
slides = list(dc.prs.slides)
S_THANKS = slides[-1]
SW, SH = dc.prs.slide_width, dc.prs.slide_height
add = dc.NEW.append

NIGHT = RGBColor(0x1A, 0x0F, 0x2E); PLUM = RGBColor(0x2E, 0x1A, 0x47); GT = RGBColor(0x4F, 0x2D, 0x7F); VIO = RGBColor(0x7B, 0x5B, 0xA6)
TEAL = RGBColor(0x00, 0xA7, 0xB5); CORAL = RGBColor(0xE8, 0x70, 0x5F); GOLD = RGBColor(0xF2, 0xB1, 0x3C)
MIST = RGBColor(0xF6, 0xF2, 0xFB); LAV = RGBColor(0xE6, 0xDD, 0xF3); WHITE = RGBColor(255, 255, 255); INK = RGBColor(0x22, 0x1B, 0x30); GREY = RGBColor(0x6B, 0x65, 0x78)
LENS_COL = [GT, TEAL, CORAL]
LENS_IC = ["ic_repeat", "ic_clock", "ic_layers"]
RR = MSO_SHAPE.ROUNDED_RECTANGLE


def alpha(shape, pct):
    """Make a solid fill translucent (pct = opacity 0-100)."""
    clr = shape.fill._xPr.find(qn("a:solidFill"))[0]
    for a in clr.findall(qn("a:alpha")): clr.remove(a)
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int(pct * 1000)))


def shp(s, kind, x, y, w, h, fill, op=None, line=None):
    sh = box(s, x, y, w, h, fill=fill, shape=kind, line=line)
    if op is not None: alpha(sh, op)
    return sh


def pill(s, x, y, w, h, text, fill, color=WHITE, size=10, bold=True):
    return box(s, x, y, w, h, fill=fill, shape=RR, radius=0.5, text=text, size=size, bold=bold, color=color)


def icon(s, name, x, y, d, fill=None):
    if fill is not None: box(s, x, y, d, d, fill=fill, shape=MSO_SHAPE.OVAL)
    pad = int(d * 0.2) if fill is not None else 0
    return s.shapes.add_picture(os.path.join(ASSETS, name + ".png"), Emu(x + pad), Emu(y + pad), width=Emu(d - 2 * pad), height=Emu(d - 2 * pad))


def spaced(t): return " ".join(t) if False else t


def blank(bg=MIST):
    """Content slide with the proposal footer (copyright, line, slide number, logo) drawn last so it stays on top."""
    s = dc.prs.slides.add_slide(dc.S_CONTENT.slide_layout)
    for sh in list(s.shapes): sh._element.getparent().remove(sh._element)
    if bg is not None: shp(s, MSO_SHAPE.RECTANGLE, 0, 0, SW, SH, bg)
    return s


def footer(s, dark=False):
    if dark:   # white plate behind the logo, white footer text
        lg = [sh for sh in dc.S_CONTENT.shapes if sh.name == "Picture 6"][0]
        shp(s, RR, lg.left - 90000, lg.top - 50000, lg.width + 180000, lg.height + 100000, WHITE).adjustments[0] = 0.3
    dc.clone_shapes(dc.S_CONTENT, s, names={"Copyright", "Straight Connector 4", "Slide Number Placeholder 1", "Picture 6"})
    cps = [sh for sh in s.shapes if sh.name == "Copyright"]
    if cps: set_text(cps[-1], "\u00a9 2026 Grant Thornton Bahrain. All rights reserved")
    if dark:
        for sh in s.shapes:
            if sh.has_text_frame and sh.name in ("Copyright", "Slide Number Placeholder 1"):
                for p_ in sh.text_frame.paragraphs:
                    for r_ in p_.runs: r_.font.color.rgb = WHITE


# ============================================================ 1 cover (custom)
s = blank(NIGHT)
shp(s, MSO_SHAPE.OVAL, 6400000, -1600000, 7600000, 7600000, VIO, 20); shp(s, MSO_SHAPE.OVAL, -1800000, 4200000, 4600000, 4600000, TEAL, 14)
for k in range(1, 4):   # orbit rings
    d = 2600000 + k * 1250000
    ring = shp(s, MSO_SHAPE.OVAL, 8700000 - d // 2, 3250000 - d // 2, d, d, None, line=LAV); alpha_line = ring.line; alpha_line.width = Pt(0.75)
cx, cy, r = 8700000, 3250000, 1150000
for (dx, dy), col in zip([(0, -640000), (-700000, 500000), (700000, 500000)], LENS_COL):
    shp(s, MSO_SHAPE.OVAL, cx + dx - r, cy + dy - r, 2 * r, 2 * r, col, 62)
for (dx, dy), (name, _) in zip([(0, -1030000), (-1180000, 800000), (1180000, 800000)], LENSES):
    txt(s, cx + dx - 700000, cy + dy - 160000, 1400000, 320000, [[(name.upper(), True)]], size=11, color=WHITE, align=PP_ALIGN.CENTER)
shp(s, MSO_SHAPE.OVAL, cx - 190000, cy + 20000 - 190000, 380000, 380000, GOLD)
for ang, dist, dd, col in [(-35, 2150000, 150000, TEAL), (60, 2350000, 110000, GOLD), (150, 2200000, 130000, CORAL), (215, 2500000, 100000, LAV)]:
    shp(s, MSO_SHAPE.OVAL, int(cx + dist * math.cos(math.radians(ang))) - dd // 2, int(cy + dist * math.sin(math.radians(ang))) - dd // 2, dd, dd, col)
shp(s, MSO_SHAPE.RECTANGLE, 700000, 1300000, 80000, 2500000, TEAL)
txt(s, 950000, 1250000, 5600000, 320000, [[("DISCOVERY SESSION", True)]], size=13, color=TEAL)
txt(s, 950000, 1620000, 6000000, 1800000, [[("AI & Automation", True)], [("at STC Bahrain", True)]], size=44, color=WHITE, spacing=0)
txt(s, 950000, 3480000, 4700000, 800000, "A conversation about where AI and automation could fit into how you work.", size=16, color=LAV)
for k, (nm, _) in enumerate(LENSES):
    pill(s, 950000 + k * 1500000, 4450000, 1380000, 380000, nm, LENS_COL[k] if k else VIO, size=11)
txt(s, 950000, 5350000, 6000000, 320000, [[("Grant Thornton Bahrain", True)], [("AI Governance, Risk & Compliance", False)]], size=12, color=LAV, spacing=1)
footer(s, True); add(s)

# ============================================================ 2 purpose
s = blank(NIGHT)
shp(s, MSO_SHAPE.OVAL, 7200000, -2200000, 6200000, 6200000, VIO, 22); shp(s, MSO_SHAPE.OVAL, 9400000, 3200000, 4400000, 4400000, TEAL, 18)
shp(s, MSO_SHAPE.OVAL, -1500000, 4300000, 3600000, 3600000, CORAL, 14)
txt(s, 700000, 560000, 6000000, 300000, [[("TODAY'S SESSION", True)]], size=12, color=TEAL)
txt(s, 700000, 900000, 7800000, 1500000, [[("A conversation,", True)], [("not a pitch.", True)]], size=44, color=WHITE, spacing=0)
txt(s, 700000, 2450000, 6400000, 900000, "We would like to understand how STC Bahrain works today and where AI and automation could genuinely help - in your words, from your point of view.", size=15, color=LAV)
cards = [("01", "Listen", "Ten open questions about your vision, processes and priorities. No right or wrong answers.", TEAL),
         ("02", "Explore", "Use three simple lenses - repetitive, time, resource - to spot where AI and automation could fit.", VIO),
         ("03", "Agree", "Leave with a shared view of the most promising areas and the sensible next step.", CORAL)]
cw_ = 3350000
for i, (n, h, d, col) in enumerate(cards):
    x = 700000 + i * (cw_ + 190000); y = 3750000
    shp(s, RR, x, y, cw_, 2150000, WHITE, 9).adjustments[0] = 0.07
    shp(s, MSO_SHAPE.RECTANGLE, x + 220000, y, 560000, 60000, col)
    txt(s, x + 180000, y + 130000, 1200000, 600000, [[(n, True)]], size=30, color=col)
    txt(s, x + 180000, y + 720000, cw_ - 360000, 380000, [[(h, True)]], size=18, color=WHITE)
    txt(s, x + 180000, y + 1150000, cw_ - 360000, 950000, d, size=12, color=LAV)
footer(s, True); add(s)

# ============================================================ 3 automation vs AI
s = blank(MIST)
txt(s, 700000, 420000, 9000000, 300000, [[("TWO KINDS OF OPPORTUNITY", True)]], size=12, color=TEAL)
txt(s, 700000, 720000, 10800000, 700000, [[("Automation and AI solve different problems - we will listen for both", True)]], size=26, color=PLUM)
pw = 5350000; py = 1700000; ph = 3350000
for k, (head, tag, col, line1, pts, ex) in enumerate([
        ("AUTOMATION", "Do it the same way, every time", TEAL, "Rules-based, repeatable, structured work",
         ["Hand-offs between systems and teams", "Re-keying, reconciliations, recurring reports", "Routine approvals and checks"],
         "e.g. order-to-activation steps, billing reconciliations, ticket routing"),
        ("AI", "Understand, predict, generate", VIO, "Judgement, patterns, language and large volumes of data",
         ["Reading and summarising documents or conversations", "Predicting demand, churn, faults or fraud", "Assisting customers and staff in natural language"],
         "e.g. customer-service assistants, anomaly detection, forecasting")]):
    x = 700000 + k * (pw + 400000)
    shp(s, RR, x, py, pw, ph, WHITE, line=LAV).adjustments[0] = 0.04
    shp(s, MSO_SHAPE.RECTANGLE, x, py, pw, 110000, col)
    pill(s, x + 250000, py + 300000, 1700000, 340000, head, col, size=12)
    txt(s, x + 250000, py + 720000, pw - 500000, 450000, [[(tag, True)]], size=20, color=PLUM)
    txt(s, x + 250000, py + 1180000, pw - 500000, 380000, line1, size=12.5, color=GREY)
    txt(s, x + 250000, py + 1620000, pw - 500000, 1100000, pts, size=13, color=INK, bullet=True, spacing=6)
    txt(s, x + 250000, py + ph - 520000, pw - 500000, 420000, [[(ex, False)]], size=10.5, color=col)
mid = 700000 + pw + 200000
shp(s, MSO_SHAPE.OVAL, mid - 330000, py + ph // 2 - 330000, 660000, 660000, GOLD)
txt(s, mid - 330000, py + ph // 2 - 330000, 660000, 660000, [[("+", True)]], size=34, color=NIGHT, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
shp(s, RR, 700000, 5250000, 10800000, 560000, PLUM).adjustments[0] = 0.3
txt(s, 900000, 5250000, 10400000, 560000, [[("Often best together: ", True), ("AI understands the request or the data - automation carries out the steps.", False)]], size=14, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
footer(s); add(s)

# ============================================================ 4 three lenses (venn)
s = blank(WHITE)
txt(s, 700000, 420000, 9000000, 300000, [[("HOW TO BRAINSTORM", True)]], size=12, color=TEAL)
txt(s, 700000, 720000, 10800000, 700000, [[("Three lenses to spot where AI and automation fit", True)]], size=28, color=PLUM)
cx, cy, r = 3000000, 3750000, 1250000
for (dx, dy), col in zip([(0, -720000), (-780000, 560000), (780000, 560000)], LENS_COL):
    shp(s, MSO_SHAPE.OVAL, cx + dx - r, cy + dy - r, 2 * r, 2 * r, col, 58)
for (dx, dy), (name, _), col in zip([(0, -1180000), (-1300000, 880000), (1300000, 880000)], LENSES, LENS_COL):
    txt(s, cx + dx - 800000, cy + dy - 170000, 1600000, 340000, [[(name.upper(), True)]], size=14, color=WHITE, align=PP_ALIGN.CENTER)
shp(s, MSO_SHAPE.OVAL, cx - 560000, cy + 20000 - 380000, 1120000, 760000, GOLD)
txt(s, cx - 560000, cy + 20000 - 380000, 1120000, 760000, [[("Best first", True)], [("candidates", True)]], size=11, color=NIGHT, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, spacing=0)
prompts = [("Repetitive", "Is it done the same way, again and again?", "Re-keying data, copy-paste, recurring reports, reconciliations, routine requests."),
           ("Time", "Does it take longer than it should?", "Queues, hand-offs, waiting for approvals, slow turnaround for customers or colleagues."),
           ("Resource", "Does it use more people, effort or systems than it should?", "Heavy manual effort, stretched teams, costly or fragile technical resources.")]
for i, (nm, q, d) in enumerate(prompts):
    y = 1750000 + i * 1380000; col = LENS_COL[i]
    shp(s, RR, 5900000, y, 5600000, 1230000, MIST).adjustments[0] = 0.08
    shp(s, MSO_SHAPE.RECTANGLE, 5900000, y + 120000, 70000, 990000, col)
    icon(s, LENS_IC[i], 6150000, y + 270000, 690000, fill=col)
    txt(s, 7050000, y + 100000, 4350000, 380000, [[(q, True)]], size=14, color=PLUM)
    txt(s, 7050000, y + 560000, 4350000, 640000, d, size=11.5, color=GREY)
footer(s); add(s)

# ============================================================ 5 the ten questions at a glance
s = blank(NIGHT)
shp(s, MSO_SHAPE.OVAL, 8800000, -2400000, 5600000, 5600000, VIO, 20); shp(s, MSO_SHAPE.OVAL, -1800000, 4600000, 4200000, 4200000, TEAL, 14)
txt(s, 700000, 420000, 9000000, 300000, [[("THE CONVERSATION", True)]], size=12, color=TEAL)
txt(s, 700000, 720000, 10800000, 700000, [[("Ten questions, one thread", True)]], size=30, color=WHITE)
tw_, th_ = 2050000, 1900000; gx = 150000
SIGCOL = {"AI + AUTOMATION": VIO, "AUTOMATION": TEAL, "AI": GOLD, "CURRENT STATE": GT, "READINESS": CORAL, "PRIORITY": CORAL}
for i, (theme, q, sig, hints) in enumerate(QUESTIONS):
    x = 700000 + (i % 5) * (tw_ + gx); y = 1650000 + (i // 5) * (th_ + 180000)
    shp(s, RR, x, y, tw_, th_, WHITE, 10).adjustments[0] = 0.07
    txt(s, x + 140000, y + 90000, tw_ - 280000, 700000, [[(f"{i + 1:02d}", True)]], size=34, color=TEAL if i % 2 == 0 else GOLD)
    txt(s, x + 140000, y + 840000, tw_ - 280000, 520000, [[(theme, True)]], size=15, color=WHITE)
    pill(s, x + 140000, y + 1400000, tw_ - 280000, 300000, sig, SIGCOL.get(sig, VIO), color=NIGHT if sig == "AI" else WHITE, size=8.5)
footer(s, True); add(s)

# ============================================================ 6-15 one slide per question
n = len(QUESTIONS)
for i, (theme, q, sig, hints) in enumerate(QUESTIONS):
    s = blank(MIST)
    pw_ = 3700000
    shp(s, MSO_SHAPE.RECTANGLE, 0, 0, pw_, SH, NIGHT)
    shp(s, MSO_SHAPE.OVAL, -900000, 4500000, 3000000, 3000000, VIO, 30); shp(s, MSO_SHAPE.OVAL, 1500000, -1100000, 2200000, 2200000, TEAL, 24)
    txt(s, 420000, 420000, 3000000, 280000, [[("QUESTION", True)]], size=11, color=TEAL)
    txt(s, 380000, 640000, 3200000, 1600000, [[(f"{i + 1:02d}", True)]], size=96, color=WHITE)
    txt(s, 420000, 2250000, 3000000, 300000, f"of {n}", size=12, color=LAV)
    pill(s, 420000, 2850000, 2500000, 360000, theme.upper(), TEAL, size=10.5)
    txt(s, 420000, 3520000, 3000000, 260000, [[("LISTEN FOR", True)]], size=9, color=LAV)
    pill(s, 420000, 3800000, 2500000, 320000, sig, SIGCOL.get(sig, VIO), color=NIGHT if sig == "AI" else WHITE, size=9.5)
    for k in range(n):
        d = 190000 if k == i else 110000
        shp(s, MSO_SHAPE.OVAL, 420000 + k * 290000 + (190000 - d) // 2, 5650000 + (190000 - d) // 2, d, d, TEAL if k == i else VIO, None if k == i else 60)
    x0 = pw_ + 520000; w0 = SW - x0 - 560000
    txt(s, x0, 480000, w0, 280000, [[("THE QUESTION", True)]], size=11, color=TEAL)
    qs = 28 if len(q) < 110 else (25 if len(q) < 135 else (22 if len(q) < 175 else 20))
    txt(s, x0, 780000, w0, 1950000, [[(q, True)]], size=qs, color=PLUM)
    txt(s, x0, 2850000, w0, 280000, [[("WHILE THEY ANSWER, THINK ABOUT", True)]], size=10, color=GREY)
    for k, ((name, _), col) in enumerate(zip(LENSES, LENS_COL)):
        y = 3200000 + k * 900000
        shp(s, RR, x0, y, w0, 800000, WHITE, line=LAV).adjustments[0] = 0.12
        shp(s, MSO_SHAPE.RECTANGLE, x0, y + 90000, 70000, 620000, col)
        icon(s, LENS_IC[k], x0 + 230000, y + 120000, 560000, fill=col)
        txt(s, x0 + 930000, y + 70000, 1250000, 660000, [[(name.upper(), True)]], size=11.5, color=col, anchor=MSO_ANCHOR.MIDDLE)
        txt(s, x0 + 2150000, y + 70000, w0 - 2250000, 660000, hints[k], size=13, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    footer(s); add(s)

# ============================================================ 16 after the session
s = blank(WHITE)
txt(s, 700000, 420000, 9000000, 300000, [[("AFTER TODAY", True)]], size=12, color=TEAL)
txt(s, 700000, 720000, 10800000, 700000, [[("From conversation to a shortlist of opportunities", True)]], size=28, color=PLUM)
steps = [("1", "Capture", "We write up what we heard, grouped by repetitive, time and resource.", TEAL, "ic_docs"),
         ("2", "Map", "Opportunities are placed on an AI and automation opportunity map by process and function.", VIO, "ic_search"),
         ("3", "Prioritise", "Each idea is weighed on value, feasibility, data readiness and risk.", GT, "ic_target"),
         ("4", "Agree the next step", "A focused follow-up - for example a deeper workshop on the top two or three areas.", CORAL, "ic_bulb")]
sw_ = 2550000
for i, (nn, h, d, col, ic) in enumerate(steps):
    x = 700000 + i * (sw_ + 200000); y = 1900000
    shp(s, MSO_SHAPE.OVAL, x, y, 760000, 760000, col)
    icon(s, ic, x + 120000, y + 120000, 520000)
    if i < 3:
        shp(s, MSO_SHAPE.RECTANGLE, x + 860000, y + 360000, sw_ - 760000, 30000, LAV)
    txt(s, x, y + 900000, sw_, 300000, [[(f"STEP {nn}", True)]], size=10.5, color=col)
    txt(s, x, y + 1200000, sw_, 480000, [[(h, True)]], size=19, color=PLUM)
    txt(s, x, y + 1750000, sw_ - 120000, 1300000, d, size=12.5, color=GREY)
shp(s, RR, 700000, 5000000, 10800000, 820000, NIGHT).adjustments[0] = 0.15
txt(s, 950000, 5000000, 10300000, 820000, [[("Where we can help: ", True), ("AI governance and risk, AI privacy and data quality, training and awareness, AI strategy and roadmap, and AI and automation opportunity discovery.", False)]],
    size=13, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
footer(s); add(s)

# ============================================================ 17 thank you
ty = duplicate(S_THANKS)
set_text(find(ty, "Thank You"), "Thank you")
add(ty)
dc.finish(OUT)
