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
from deck_common import box, table, RGBColor


def txt(slide, x, y, w, h, paras, size=11, color=None, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, bullet=False, spacing=2):
    """Text box; bullet=True uses real paragraph bullets with a hanging indent (no typed bullet characters)."""
    tb = dc.txt(slide, x, y, w, h, paras, size=size, color=color if color is not None else dc.BLACK, bold=bold, align=align, anchor=anchor, bullet=False, spacing=spacing)
    if bullet:
        for para in tb.text_frame.paragraphs:
            pPr = para._p.get_or_add_pPr()
            pPr.set("marL", "171450"); pPr.set("indent", "-171450")
            for tag, attrs in (("a:buFont", {"typeface": "Arial"}), ("a:buChar", {"char": "\u2022"})):
                el = etree.SubElement(pPr, qn(tag))
                for k, v in attrs.items(): el.set(k, v)
    return tb

KAT, PNGDIR, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
prs = Presentation(KAT); dc.prs = prs
SRC = list(prs.slides)
_bg = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "cover_bg.jpg"), "rb").read()
for _sh in SRC[0].slide_layout.shapes:      # cover and divider layouts share one skyline image: replace it with the abstract background
    if _sh.name == "Picture 3": prs.part.package  # noqa
    if _sh.name == "Picture 3": _sh.part.related_part(_sh._element.blipFill.blip.rEmbed)._blob = _bg
LAYOUT = {"Blank Slide - Heading": SRC[8].slide_layout, "1_Separator Slide": SRC[3].slide_layout}   # layout names are not unique in the template
SW, SH = prs.slide_width, prs.slide_height
for _sh in SRC[3].slide_layout.shapes:
    if _sh.name == "Rectangle 12":
        for _a in _sh._element.spPr.iter(qn("a:alpha")): _a.set("val", "30000")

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


def wicon(s, name, x, y, d):
    """Light line symbol on a dark panel: white icon inside a white outline ring (no filled circle)."""
    ring = box(s, x, y, d, d, fill=None, shape=OVAL, line=WHITE); ring.line.width = Pt(2)
    pad = int(d * 0.2)
    return s.shapes.add_picture(os.path.join(ASSETS, name + ".png"), Emu(x + pad), Emu(y + pad), width=Emu(d - 2 * pad), height=Emu(d - 2 * pad))


def strip(s, x, y, w, h, text, fill=PLUM, size=11, align=PP_ALIGN.LEFT):
    return box(s, x, y, w, h, fill=fill, text=text, size=size, bold=True, color=WHITE, align=align)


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
    "Our delivery is milestone-based with defined review cycles and four stage gates, so you know what you will receive and when. Every deliverable will be provided in editable Word, Excel and PowerPoint formats and will become the property of STC Bahrain.",
    "Our promise is to provide you with seamless, consistent, high-quality client service, drawing on our network, and to leave STC Bahrain able to operate its AI governance framework independently.",
    None, None])
set_nonempty(shape_named(s, "Rectangle 10"), ["December 2026", "GTB/------------/26", "Executive Management", "STC Bahrain", "Kingdom of Bahrain"])
set_nonempty(shape_named(s, "Rectangle 6"), ["Jatin Karia", "Senior Partner", "Grant Thornton Bahrain"])
for sh in walk(s.shapes):
    if sh.shape_type != 6 and sh.has_text_frame and "Grant Thornton Qatar" in sh.text_frame.text and "Al Rayyan" in sh.text_frame.text:
        set_nonempty(sh, ["Grant Thornton Bahrain", "Kingdom of Bahrain"])
ORDER.append(s)

# ====================================================================== EXECUTIVE SUMMARY
sep("Executive\nSummary")
s = head("Executive Summary", "(1/3)")
shp(s, RR, L, 1300000, CW, 780000, GT, r=0.12)
wicon(s, "ic_org", L + 150000, 1425000, 530000)
txt(s, L + 850000, 1300000, CW - 1050000, 780000, [[("STC Bahrain (stc BH) is a telecommunications operator in the Kingdom of Bahrain, regulated by the Telecommunications Regulatory Authority (TRA). This engagement will assess its existing AI-related controls and oversight, develop an AI governance framework aligned with international standards and regulatory expectations, and define the governance structures, roles and oversight for AI initiatives and solutions.", True)]], size=10.5, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)


def panel(x, y, w, h, title, tw=None):
    shp(s, RECT, x, y, w, h, GT)
    box(s, x + 70000, y + 60000, tw if tw else w - 140000, 270000, fill=LAV, text=title, size=10.5, bold=True, color=INK)


y1, h1 = 2160000, 2450000
wA, wB = 2350000, 1700000; wC = CW - wA - wB - 2 * 80000
xA, xB, xC = L, L + wA + 80000, L + wA + wB + 160000
panel(xA, y1, wA, h1, "Organisation")
wicon(s, "ic_org", xA + 200000, y1 + 520000, 560000)
txt(s, xA + 850000, y1 + 480000, wA - 900000, 700000, [[("HQ", True)], [("Kingdom of Bahrain", False)]], size=10.5, color=WHITE, anchor=MSO_ANCHOR.MIDDLE, spacing=0)
txt(s, xA + 80000, y1 + 1250000, wA - 160000, 1150000, ["Led by the CEO, with the CEO Office and ten functional units", "Board committees: Audit; Executive; Nomination, Remuneration and Governance"], size=9.5, bullet=True, spacing=4, color=WHITE)
panel(xB, y1, wB, h1, "Footprint")
for k, (v, l_) in enumerate([("10", "Functional units"), ("30+", "Systems in the data inventory")]):
    yy = y1 + 470000 + k * 980000
    txt(s, xB, yy, wB, 520000, [[(v, True)]], size=28, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s, xB + 50000, yy + 520000, wB - 100000, 300000, l_, size=9.5, color=WHITE, align=PP_ALIGN.CENTER)
    if k == 0: shp(s, RECT, xB + 300000, yy + 900000, wB - 600000, 12000, LAV)
panel(xC, y1, wC, h1, "Functional Units and Departments in Scope", tw=4300000)
UN = [("Strategy & Regulatory", "Legal & Regulatory Affairs; Strategy Planning & Management; Corporate CEX Performance"),
      ("Consumer", "Consumer Sales; Consumer Products & Marketing; Consumer Growth & Planning; InsurTech"),
      ("Business & Wholesale", "Business Solutions; Business Sales; Business & Wholesale Operations; Business & Wholesale Growth & Planning; Carrier & Wholesale"),
      ("Digital & CEX", "Digital & Experience; Marcom & Branding; Customer Care"),
      ("Technology", "Information Technology; Network; Technology Planning & Performance; Cyber Security"),
      ("Human Resources", "HR Excellence; HR Services; Facility Management"),
      ("Finance", "Business Finance; Finance Operations; Procurement; Business Assurance"),
      ("Government Affairs", "PR & ESG; Government Relations & VIP Services"),
      ("Governance, Risk & Compliance", "Corporate Governance & Compliance; Quality & Risk Management"),
      ("Internal Audit", "Finance & Operations Audit; Technology Audit")]
colw = (wC - 3 * 80000) // 2
for c_, (a_, b_) in enumerate([(0, 4), (4, 10)]):
    paras = []
    for n_ in range(a_, b_):
        paras.append([(f"{n_ + 1}. {UN[n_][0]}", True)]); paras.append([(UN[n_][1], False)])
    txt(s, xC + 80000 + c_ * (colw + 80000), y1 + 400000, colw, h1 - 440000, paras, size=8.5, color=WHITE, spacing=1)
y2, h2 = y1 + h1 + 80000, 1330000
wD = 4500000; wE = CW - wD - 80000; xE = L + wD + 80000
panel(L, y2, wD, h2, "Existing Governance Foundation", tw=3500000)
for k, (ic_, t_) in enumerate([("ic_docs", "Data Governance Policy (July 2024) and Steering Committee"), ("ic_data", "Data owner, steward, custodian and quality analyst roles")]):
    yy = y2 + 420000 + k * 450000
    wicon(s, ic_, L + 120000, yy, 380000)
    txt(s, L + 600000, yy - 20000, wD - 700000, 420000, [[(t_, True)]], size=9.5, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
panel(xE, y2, wE, h2, "Key Considerations", tw=3000000)
kc = ["AI is entering customer care, network operations, fraud and revenue assurance, and vendor platforms",
      "Personal data in customer, billing and network systems brings PDPL and TRA requirements into AI use",
      "ISO/IEC 42001, the NIST AI RMF and the EU AI Act are shaping practice",
      "The existing Data Governance Policy, Steering Committee and data roles can be extended to AI",
      "The framework must be risk-tiered, proportionate and operable by the business units",
      "About two months, three workstreams, six deliverables and four stage gates"]
kw = (wE - 240000) // 2
txt(s, xE + 80000, y2 + 400000, kw, h2 - 430000, kc[:3], size=8.5, bullet=True, spacing=2, color=WHITE)
txt(s, xE + 160000 + kw, y2 + 400000, kw, h2 - 430000, kc[3:], size=8.5, bullet=True, spacing=2, color=WHITE)
shp(s, RECT, L, y2 + h2 + 70000, CW, 400000, GT)
txt(s, L + 80000, y2 + h2 + 70000, CW - 160000, 400000, [[("*The scope outlined above reflects our current understanding based on STC Bahrain's functional structure (2026), data inventory and data governance documents. Any additional requirements or clarifications will be assessed and agreed during mobilisation.", False)]], size=9, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
for sh_ in list(s.shapes)[-1:]: pass


s = head("Executive Summary", "(2/3)")
shp(s, RR, L, 1330000, CW, 700000, PLUM, r=0.1)
wicon(s, "ic_org", L + 150000, 1425000, 510000)
txt(s, L + 820000, 1330000, CW - 1000000, 700000, [[("STC Bahrain (stc BH) is a telecommunications operator in the Kingdom of Bahrain, regulated by the Telecommunications Regulatory Authority (TRA). Led by the CEO, it is organised into ten functional units plus the CEO Office. Its customer, network, billing and enterprise systems serve consumer, business and wholesale customers, and many process personal data.", True)]], size=10.5, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
box(s, L, 2110000, 4300000, 250000, fill=LAV, shape=RR, radius=0.5, text="Functional units and departments in scope", size=10.5, bold=True, color=PLUM)
SECT = [("Strategy & Regulatory", PLUM, ["Legal & Regulatory Affairs", "Strategy Planning & Management", "Corporate CEX Performance"]),
        ("Consumer", TEAL, ["Consumer Sales", "Consumer Products & Marketing", "Consumer Growth & Planning", "InsurTech"]),
        ("Business & Wholesale", VIO, ["Business Solutions", "Business Sales", "Business & Wholesale Operations", "Business & Wholesale Growth & Planning", "Carrier & Wholesale"]),
        ("Digital & CEX", CORAL, ["Digital & Experience", "Marcom & Branding", "Customer Care"]),
        ("Technology", GT, ["Information Technology", "Network", "Technology Planning & Performance", "Cyber Security"]),
        ("Human Resources", VIO, ["HR Excellence", "HR Services", "Facility Management"]),
        ("Finance", TEAL, ["Business Finance", "Finance Operations", "Procurement", "Business Assurance"]),
        ("Government Affairs", CORAL, ["PR & ESG", "Government Relations & VIP Services"]),
        ("Governance, Risk & Compliance", PLUM, ["Corporate Governance & Compliance", "Quality & Risk Management"]),
        ("Internal Audit", GT, ["Finance & Operations Audit", "Technology Audit"])]
sw5_ = (CW - 4 * 90000) // 5
for i, (nm, col, deps) in enumerate(SECT):
    x = L + (i % 5) * (sw5_ + 90000); y = 2420000 + (i // 5) * 1560000
    strip(s, x, y, sw5_, 300000, nm, col, size=10)
    shp(s, RECT, x, y + 300000, sw5_, 1200000, MIST)
    txt(s, x + 50000, y + 345000, sw5_ - 100000, 1150000, deps, size=9.5, bullet=True, spacing=3, color=INK)
hw2 = (CW - 100000) // 2
strip(s, L, 5600000, hw2, 250000, "Board committees", GOLD, size=10).text_frame.paragraphs[0].runs[0].font.color.rgb = INK
shp(s, RECT, L, 5850000, hw2, 340000, GREYBG)
txt(s, L + 60000, 5850000, hw2 - 120000, 340000, "Audit Committee; Executive Committee; Nomination, Remuneration and Governance Committee", size=9, color=INK, anchor=MSO_ANCHOR.MIDDLE)
strip(s, L + hw2 + 100000, 5600000, hw2, 250000, "Existing data governance foundation", GOLD, size=10).text_frame.paragraphs[0].runs[0].font.color.rgb = INK
shp(s, RECT, L + hw2 + 100000, 5850000, hw2, 340000, GREYBG)
txt(s, L + hw2 + 160000, 5850000, hw2 - 120000, 340000, "Data Governance Policy (July 2024), Steering Committee, data roles and a data inventory of 30+ systems", size=9, color=INK, anchor=MSO_ANCHOR.MIDDLE)
txt(s, L, 6215000, CW, 220000, [[("Source: STC Bahrain functional structure (2026), data inventory and data governance documents; confirmed with STC Bahrain at mobilisation.", False)]], size=8.5, color=GREY)


s = head("Executive Summary", "(3/3)")
cwid = (CW - 150000) // 2
strip(s, L, 1330000, cwid, 290000, "Our understanding of STC Bahrain's needs")
shp(s, RECT, L, 1620000, cwid, 2480000, MIST)
txt(s, L + 80000, 1680000, cwid - 160000, 2400000, [
    [("AI is entering the telecom value chain: ", True), ("customer-care assistants, network operations, fraud and revenue assurance, and AI features embedded in vendor platforms.", False)],
    [("Expectations are rising: ", True), ("the Bahrain PDPL applies whenever AI processes personal data, and international standards such as ISO/IEC 42001 and the NIST AI RMF, and the EU AI Act, are shaping practice.", False)],
    [("A foundation exists: ", True), ("the Data Governance Policy, Steering Committee and data roles give a base that AI governance can extend rather than duplicate.", False)],
    [("STC Bahrain needs a framework that is ", False), ("aligned, proportionate, operable and evidenced.", True)]], size=11.5, bullet=True, spacing=7, color=INK)
x2 = L + cwid + 150000
strip(s, x2, 1330000, cwid, 290000, "Objectives of the engagement")
shp(s, RECT, x2, 1620000, cwid, 2480000, GREYBG)
for i, (h_, d_) in enumerate([("Assess", "Identify and assess existing AI-related controls, governance practices and oversight mechanisms."),
                              ("Develop", "Develop an AI governance framework aligned with international standards, leading practices and regulatory expectations."),
                              ("Define", "Define governance structures, roles, responsibilities and oversight requirements for AI initiatives and solutions.")]):
    y = 1700000 + i * 780000
    shp(s, OVAL, x2 + 100000, y + 90000, 420000, 420000, ACC[i])
    txt(s, x2 + 100000, y + 90000, 420000, 420000, [[(str(i + 1), True)]], size=13, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x2 + 640000, y, cwid - 760000, 740000, [[(h_ + ": ", True), (d_, False)]], size=10.5, color=INK, anchor=MSO_ANCHOR.MIDDLE)
stats = [("3", "Workstreams", "Assess, Develop, Define"), ("6", "Deliverables", "Word, Excel and PowerPoint"), ("~8 weeks", "Engagement duration", "About two months"), ("4", "Stage gates", "Workplan to handover"), ("2-3", "Review cycles", "Per key deliverable")]
sw5 = (CW - 4 * 100000) // 5
shp(s, RECT, L, 4250000, CW, 1050000, MIST)
for i, (v, l_, d_) in enumerate(stats):
    x = L + i * (sw5 + 100000)
    txt(s, x, 4290000, sw5, 420000, [[(v, True)]], size=20, color=GT, align=PP_ALIGN.CENTER)
    txt(s, x, 4730000, sw5, 240000, [[(l_, True)]], size=10, color=INK, align=PP_ALIGN.CENTER)
    txt(s, x, 4960000, sw5, 240000, d_, size=9, color=GREY, align=PP_ALIGN.CENTER)
shp(s, RR, L, 5450000, CW, 800000, PLUM, r=0.08)
txt(s, L + 200000, 5450000, CW - 400000, 800000, [[("Our reading of the engagement: ", True), ("this is not a policy-writing exercise. STC Bahrain needs an AI governance framework that people will actually use, starting from what is already in place, with clear structures and oversight, so that AI can be adopted with confidence from day one.", False)]], size=11, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)


# ====================================================================== SCOPE OF WORK
sep("Scope of Work")
WS = [
    ("WS1:", "Current-State Assessment (Assess)", "To identify and assess STC Bahrain's existing AI-related controls, governance practices and oversight mechanisms, establish an evidence-based baseline and confirm priorities for the framework.",
     [("ic_docs", "Review STC Bahrain's Data Governance Policy, data inventory and the privacy, risk, security and procurement policies relevant to AI"), ("ic_people", "Interview stakeholders in Strategy & Regulatory, GRC, Technology, Digital & CEX, Finance, HR, Internal Audit and the Consumer and Business & Wholesale units"),
      ("ic_search", "Discover and inventory AI systems in use or planned, including AI embedded in vendor tools"), ("ic_doccheck", "Assess controls and oversight across six domains against the target standards and score maturity"),
      ("ic_risk", "Identify gaps, risks and dependencies, ranked by impact and effort"), ("ic_check", "Confirm findings with the sponsor and agree priorities for the framework design")],
     ["D1  Current-State AI Governance Assessment Report", "D2  AI Inventory and Use-Case Baseline"]),
    ("WS2:", "AI Governance Framework (Develop)", "To develop an AI governance framework aligned with relevant international standards, leading practices and regulatory expectations, which STC Bahrain can operate and evidence.",
     [("ic_doccheck", "Establish the requirements baseline from ISO/IEC 42001, NIST AI RMF, ISO/IEC 23894, PDPL and the EU AI Act"), ("ic_org", "Define responsible-AI principles and the framework architecture with the sponsor"),
      ("ic_risk", "Design the AI risk tiering and impact assessment methodology"), ("ic_gears", "Specify control requirements by risk tier and map them to the standards"),
      ("ic_docs", "Draft policy, standards, procedures and templates, co-authored with STC Bahrain teams"), ("ic_target", "Pilot intake and tiering on real use cases and refine before approval")],
     ["D3  AI Governance Framework (principles, components, mapping)", "D3.1  AI Governance Policy, Principles and Acceptable Use", "D3.2  Control Requirements and Standards Alignment Map", "D5  AI Risk Tiering and Impact Assessment Methodology", "D5.1  Use-Case Intake, Approval and Monitoring Procedures"]),
    ("WS3:", "Governance Structures and Oversight (Define)", "To define governance structures, roles, responsibilities and oversight requirements for AI initiatives and solutions, so that accountability is clear from idea to retirement.",
     [("ic_org", "Review the Data Governance Steering Committee, data roles and other committees and reporting lines, building on what exists"), ("ic_layers", "Design the governance structure: committee, AI office and links to the Steering Committee, Risk, Security and Privacy"),
      ("ic_people", "Define roles and responsibilities (RACI) across the three lines for each AI activity"), ("ic_eye", "Set oversight requirements: approval authority by tier, reporting cadence, KRIs and escalation"),
      ("ic_docs", "Draft committee charters and the reporting and escalation model with KRIs"), ("ic_bulb", "Walk through with unit and department owners and confirm how the structure will operate day to day")],
     ["D4  Governance Structure and Roles, Responsibilities (RACI)", "D6  Reporting and Escalation Model with KRIs"]),
]
for k, (tagw, name, obj, acts, dels) in enumerate(WS):
    s = head("Scope of Work", f"({k + 1}/3)")
    box(s, L, 1308950, 1051560, 292608, fill=PLUM, text=tagw, size=11, bold=True, color=WHITE)
    box(s, 1508760, 1308950, R - 1508760, 292608, fill=GT, text=name, size=11, bold=True, color=WHITE, shape=MSO_SHAPE.PENTAGON, align=PP_ALIGN.LEFT)
    box(s, L, 1656422, 1051560, 438912, fill=PLUM, text="Objectives", size=10.5, bold=True, color=WHITE)
    box(s, 1508760, 1656422, R - 1508760, 438912, fill=GT, text=obj, size=10.5, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    box(s, L, 2168486, CW, 237744, fill=GT, shape=RR, radius=0.5, text="Detailed Activities", size=10, bold=True, color=WHITE)
    shp(s, RECT, L, 2479382, CW, 2697480, WHITE, line=GT)
    for i, (ic, t_) in enumerate(acts):
        x = 530352 + (i % 3) * 3749040; y = 2589110 + (i // 3) * 1280160
        shp(s, RR, x, y, 3639312, 1170432, GREYBG, r=0.12)
        icon(s, ic, x + 90000, y + 320000, 530352, fill=ACC[i % 5])
        txt(s, x + 710000, y + 40000, 2830000, 1090000, t_, size=10, color=INK, anchor=MSO_ANCHOR.MIDDLE)
    shp(s, RR, 2081107, 5286590, R - 2081107, 923544 + 90000, GREYBG, r=0.1)
    box(s, L + 30000, 5380000, 1560000, 650000, fill=TEAL, text="Deliverables", size=11, bold=True, color=WHITE, shape=MSO_SHAPE.PENTAGON)
    two = len(dels) > 3
    for i, d_ in enumerate(dels):
        cx = 2200000 + (i // 3) * 4950000 if two else 2200000
        cy = 5330000 + (i % 3) * 270000 if two else 5330000 + i * 280000
        txt(s, cx, cy, 4900000 if two else 9400000, 260000, [[(d_, False)]], size=10, color=INK)

# ---------------------------------------------------------------- assumptions
s = head("Scope Assumptions & Limitations")
shp(s, RECT, L, 1330000, CW, 4950000, WHITE, line=PLUM)
shp(s, RECT, L + 45000, 1375000, CW - 90000, 4860000, None, line=VIO)
ASM = [("Scope assumptions", [
    "The engagement scope is limited to STC Bahrain; Group-level policies are considered where they apply but are not redesigned.",
    "The framework applies to AI developed, procured or embedded in tools used by STC Bahrain, and builds on the existing Data Governance Policy, Steering Committee and data roles.",
    "The assessment is based on documents, interviews and walkthroughs with the unit and department stakeholders identified in the Executive Summary; it is not a technical audit or testing of individual AI systems.",
    "STC Bahrain will nominate an executive sponsor and a day-to-day coordinator (GRC: Corporate Governance & Compliance or Quality & Risk Management) and make stakeholders available in the first two weeks.",
    "STC Bahrain will share its policies, the data inventory, known AI use cases and vendor platforms with AI features, and provide review comments within about five working days.",
    "Each key deliverable goes through two to three review cycles; final approval rests with STC Bahrain's delegation of authority.",
    "Workshops and interviews are held on site in Bahrain where practical, with limited remote support.",
    "Confidential STC Bahrain information is handled under the agreed confidentiality terms and is not uploaded to public AI platforms."]),
       ("Out of scope", [
    "Implementation of the framework, selection or configuration of AI governance tooling, and remediation of identified gaps.",
    "Technical testing, bias or security assessment of individual AI models, and legal advice on regulatory interpretation.",
    "Ownership of AI risks and decisions, which remains with STC Bahrain."])]
y = 1450000
for hd_, items in ASM:
    shp(s, MSO_SHAPE.RIGHT_ARROW, L + 150000, y + 50000, 150000, 140000, TEAL)
    txt(s, L + 380000, y, CW - 600000, 250000, [[(hd_, True)]], size=12, color=GT)
    y += 280000
    lines = sum(1 + len(it) // 165 for it in items)
    hh = lines * 150000 + len(items) * 50000
    txt(s, L + 380000, y, CW - 640000, hh, [[(it, False)] for it in items], size=10.5, color=INK, bullet=True, spacing=4)
    y += hh + 170000
shp(s, MSO_SHAPE.RIGHT_ARROW, L + 150000, y + 50000, 150000, 140000, TEAL)
txt(s, L + 380000, y, CW - 600000, 250000, [[("All deliverables will be submitted in English.", True)]], size=12, color=GT)

# ====================================================================== OUR APPROACH
sep("Our Approach")
s = head("Our Overall Approach")
shp(s, RR, L, 1320000, CW, 440000, LAV, r=0.15)
txt(s, L + 120000, 1320000, CW - 240000, 440000, [[("Our approach is based on ", False), ("ISO/IEC 42001", True), (" and the ", False), ("NIST AI Risk Management Framework", True), (", with the ", False), ("Bahrain PDPL and ISO/IEC 27701", True), (" for privacy, tailored to STC Bahrain's context through risk-tiered design.", False)]], size=10.5, color=PLUM, anchor=MSO_ANCHOR.MIDDLE)
shp(s, RR, L, 1850000, CW, 1000000, WHITE, line=LAV, r=0.05)
phs = [("Mobilise", "Week 1", "Sponsor alignment, workplan, document and AI-inventory request"), ("Assess", "Weeks 1-3", "WS1  Current-state assessment, maturity and gaps"),
       ("Design", "Weeks 4-6", "WS2 Framework and WS3 structures, roles and oversight"), ("Validate & hand over", "Weeks 7-8", "Workshops, approval pack and handover to the team")]
pw = CW // 4
for i, (n_, wk, d_) in enumerate(phs):
    x = L + i * pw
    shp(s, OVAL, x + 150000, 1920000, 330000, 330000, ACC[i])
    txt(s, x + 150000, 1920000, 330000, 330000, [[(str(i + 1), True)]], size=12, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, x + 560000, 1900000, pw - 600000, 230000, [[(n_, True)]], size=11, color=PLUM)
    txt(s, x + 560000, 2120000, pw - 600000, 200000, wk, size=9, color=GREY)
    txt(s, x + 150000, 2380000, pw - 250000, 450000, d_, size=9, color=INK)
    if i < 3: shp(s, MSO_SHAPE.CHEVRON, x + pw - 90000, 2000000, 140000, 260000, LAV)
cw3 = (CW - 2 * 100000) // 3
pan = [("ISO/IEC 42001 and 23894", "AI management system and AI risk management", PLUM, ["Structure for policy, roles, risk assessment, impact assessment and lifecycle controls", "We use it for: control requirements, management-system structure and evidence", "Where: framework architecture, control standard, alignment map"]),
       ("NIST AI RMF", "Govern, Map, Measure, Manage", GT, ["Practical functions for identifying, measuring and managing AI risk", "We use it for: risk tiering, maturity scoring and monitoring design", "Where: assessment method, tiering, KRIs"]),
       ("Bahrain PDPL and ISO/IEC 27701", "Privacy and data protection", TEAL, ["Personal data obligations when AI processes personal data, incl. transfers and rights", "We use it for: privacy impact assessment and data-quality controls", "Where: impact assessment, data and privacy controls"])]
for i, (h_, sub_, col, pts) in enumerate(pan):
    x = L + i * (cw3 + 100000)
    strip(s, x, 2980000, cw3, 480000, [[(h_, True)], [(sub_, False)]], col, size=10.5)
    shp(s, RECT, x, 3460000, cw3, 1380000, MIST)
    txt(s, x + 70000, 3500000, cw3 - 140000, 1320000, pts, size=9.5, bullet=True, spacing=3, color=INK)
txt(s, L, 4930000, CW, 260000, [[("Running across all phases", True)]], size=11, color=PLUM)
runs = [("Governance & PMO", "Weekly check-ins, steering checkpoints, four stage gates and quality review by Partner and Director", PLUM), ("Stakeholder collaboration", "GRC, Legal & Regulatory Affairs, Cyber Security, Information Technology and the business units co-author drafts", TEAL),
        ("Standards & quality", "Requirements traced to standards; two to three review cycles per key deliverable", VIO), ("Capability transfer", "Co-delivery with STC Bahrain teams so the framework is owned from day one", CORAL)]
rw = (CW - 3 * 90000) // 4
for i, (h_, d_, col) in enumerate(runs):
    x = L + i * (rw + 90000)
    strip(s, x, 5200000, rw, 260000, h_, col, size=10)
    shp(s, RECT, x, 5460000, rw, 800000, GREYBG)
    txt(s, x + 60000, 5490000, rw - 120000, 750000, d_, size=9, color=INK)

# ====================================================================== OUR METHODOLOGY
sep("Our Methodology")


SMP = {"D1": [1, 3], "D2": [4], "D3": [2], "D3.1": [2], "D3.2": [3], "D4": [5], "D5": [4], "D6": [5]}   # sample slide (1-5) that illustrates each deliverable
SAMPLE_REFS = []


def method(title, tag, stages, panels, outputs, foot=None, panel_h=1950000):
    s = head(title, tag)
    chevrons(s, 1330000, stages)
    pw_ = (CW - 2 * 100000) // 3; y0 = 1800000
    for i, (h_, pts) in enumerate(panels):
        x = L + i * (pw_ + 100000)
        bullets_box(s, x, y0, pw_, panel_h, h_, pts, head_fill=[PLUM, GT, TEAL][i], size=10.5)
    ty = y0 + panel_h + 150000
    n = len(outputs); rowh = min(480000, (6250000 - ty - (500000 if foot else 0)) // (n + 1))
    rows = [["Output", "Content", "Deliverable", "Sample"]] + [[o[0], o[1], o[2], "-"] for o in outputs]
    t = table(s, L, ty, CW, rows, [3.0, 7.0, 1.2, 1.1], size=10, rowh=rowh)
    for r, o in enumerate(outputs, 1):
        if o[2] in SMP: SAMPLE_REFS.append((t.cell(r, 3), SMP[o[2]]))
    if foot: note(s, ty + rowh * (n + 1) + 70000, foot)
    return s


method("Current-State Assessment Methodology", "(WS1)",
       ["Document review", "Stakeholder interviews", "AI discovery", "Maturity assessment", "Gap analysis", "Findings and plan"],
       [("What we review", ["Data Governance Policy and Framework (July 2024), data roles and responsibilities, and the data inventory", "Privacy, risk, security and procurement policies relevant to AI", "Existing committees, charters and delegated authorities", "Project, architecture and vendor records for AI systems"]),
        ("Who we engage", ["Executive sponsor, CEO Office and Data Governance Steering Committee members", "Strategy & Regulatory (Legal & Regulatory Affairs) and GRC (Corporate Governance & Compliance, Quality & Risk Management)", "Technology: Information Technology (incl. Data Engineering), Network, Technology Planning & Performance, Cyber Security", "Consumer, Business & Wholesale, Digital & CEX; Finance (incl. Procurement), HR and Internal Audit"]),
        ("How we assess", ["Six domains: governance, risk & security, training, strategy & value, data & technology, privacy & data quality", "Controls scored against ISO/IEC 42001, NIST AI RMF and PDPL expectations", "Gaps ranked by risk, effort and dependency", "Findings validated with the sponsor before the baseline is final"])],
       [("Current-state AI governance assessment report", "Maturity by domain (current versus target), gaps ranked by impact and effort, quick wins and priority recommendations, with evidence references", "D1"), ("AI inventory and use-case baseline", "Register of AI in use or planned, including AI in vendor tools, with owner, data and vendor details", "D2")], foot="Evidence-based: every finding is tied to a document, an interview or an observed control, not an opinion.")

method("AI Governance Framework Methodology", "(WS2)",
       ["Requirements baseline", "Principles and architecture", "Risk tiering", "Control requirements", "Policy suite", "Pilot and refine"],
       [("What we build on", ["ISO/IEC 42001 and 23894; NIST AI RMF", "Bahrain PDPL and ISO/IEC 27701", "EU AI Act for cross-border or EU-linked activity", "STC Bahrain's Data Governance Policy and findings from WS1"]),
        ("How we co-design", ["Working sessions with GRC, Legal & Regulatory Affairs, Cyber Security, Information Technology and the business units", "Principles and architecture agreed with the sponsor before drafting", "Pilot on real use cases before approval"]),
        ("How the framework is built", ["Principles: why and what we commit to", "Policy and standards: what must be true", "Procedures and tools: how to do it (intake, assessment, approval, monitoring)", "Templates: forms, registers and checklists teams actually use"])],
       [("AI governance framework", "Principles, components and how they fit together, mapped to standards", "D3"), ("Policy, principles and acceptable use", "Board-level mandate, responsible-AI principles and staff dos and don'ts", "D3.1"),
        ("Control requirements and alignment map", "Controls by tier traced to ISO/IEC 42001, NIST AI RMF, EU AI Act and PDPL", "D3.2"), ("Risk tiering and impact assessment methodology", "Tier criteria, scoring, impact and privacy assessment templates", "D5"),
        ("Intake, approval and monitoring procedures", "Step-by-step workflow, forms and registers for the AI lifecycle", "D5.1")], panel_h=1750000)

method("Governance Structures and Oversight Methodology", "(WS3)",
       ["Review existing", "Design structure", "Roles and RACI", "Oversight requirements", "Reporting model", "Validate with owners"],
       [("What we review", ["Data Governance Steering Committee, its charter and the data roles (owner, steward, custodian, quality analyst)", "Risk, compliance, privacy and audit reporting lines", "Existing escalation routes and management information", "Group governance requirements that apply to STC Bahrain"]),
        ("Who we engage", ["Executive sponsor, CEO Office and Steering Committee members", "GRC, Legal & Regulatory Affairs, Cyber Security and Information Technology", "Unit and department owners of current and planned AI use cases (Consumer, Business & Wholesale, Digital & CEX, Technology, Finance, HR)", "Internal Audit (Finance & Operations Audit, Technology Audit) for the assurance model; Audit and Executive Committees for oversight lines"]),
        ("How we define", ["Structure sized to STC Bahrain: committee, AI office or centre of excellence, links to the Steering Committee and Group", "RACI across the three lines for each AI activity", "Approval authority and review cadence by risk tier", "KRIs, thresholds and escalation triggers"])],
       [("Governance structure and roles, responsibilities (RACI)", "Operating structure, committee charters, roles and decision rights, and approval and oversight requirements by risk tier", "D4"),
        ("Reporting and escalation model with KRIs", "KRIs, thresholds, dashboard design and escalation routes to the committee and ExCo", "D6")], foot="Structures build on the existing Steering Committee and delegated authorities rather than duplicating them; roles are defined for each AI activity.")

# ---------------------------------------------------------------- stakeholder model
s = head("Stakeholder Engagement Model", sub="Core engagement is on site in Bahrain, with limited remote support where practical. Indicative programme; the final stakeholder list is confirmed at mobilisation.")
rows = [["Stakeholder group", "Role in the engagement", "How we engage", "Indicative sessions"],
        ["Executive sponsor, CEO Office and Data Governance Steering Committee", "Sponsor and challenge; set risk appetite; approve framework and structures", "Kick-off, steering checkpoints, approval workshop", "~4"],
        ["GRC: Corporate Governance & Compliance; Quality & Risk Management (project leads)", "Day-to-day counterparts; co-authors of the framework", "Weekly working sessions, review of drafts", "Weekly"],
        ["Technology: Information Technology (incl. Data Engineering), Network, Technology Planning & Performance, Cyber Security", "AI and system inventory, architecture, security and data controls", "Interviews, control walkthroughs", "~5-6"],
        ["Strategy & Regulatory: Legal & Regulatory Affairs, and the Data Protection Guardian role", "PDPL and TRA requirements, contract terms, impact assessment design", "Working sessions, review of drafts", "~3-4"],
        ["Business units: Consumer, Business & Wholesale, Digital & CEX (incl. Customer Care)", "Use cases, workflows, practicality of controls", "Interviews, use-case workshops and walkthroughs", "~6-8"],
        ["Finance: Business Finance, Finance Operations, Procurement, Business Assurance", "Finance risk, third-party AI due diligence and terms", "Interviews, review of templates", "~2"],
        ["HR (HR Excellence, HR Services) and Internal Audit (Finance & Operations Audit, Technology Audit)", "Training and acceptable use; assurance model", "Interviews, review sessions", "~3"]]
table(s, L, 1650000, CW, rows, [3.6, 3.8, 3.0, 1.1], size=9.5, rowh=500000)
box(s, L, 5750000, CW, 520000, fill=LAV, text=[[("Our engagement principles: ", True), ("send pre-reads for every session so time is used for discussion; keep workshops short and focused; capture decisions in writing; and co-author drafts with your teams so the framework is owned from day one.", False)]], size=10, color=PLUM, align=PP_ALIGN.LEFT)

# ====================================================================== PROJECT PLAN AND DELIVERABLES
sep("Project Plan and\nDeliverables")
s = head("Proposed Timeline", sub="Indicative plan: 8 weeks (about two months) from mobilisation, four phases and four stage gates. Final timetable agreed at mobilisation.")
NW = 8
gx = 1618488; gw = R - gx + 45720; wk = gw // NW
for m in range(2):
    box(s, gx + m * 4 * wk, 1630000, 4 * wk - 12000, 190000, fill=None, text=f"Month {m + 1}  ·  Weeks {m * 4 + 1}-{m * 4 + 4}", size=9, bold=True, color=PLUM)
for k in range(NW):
    box(s, gx + k * wk, 1830000, wk - 12000, 150000, fill=LAV, text=f"W{k + 1}", size=7.5, color=PLUM)
for m in range(3):
    shp(s, RECT, gx + m * 4 * wk - 4000, 1830000, 8000, 3000000, GREYBG)
box(s, 365760, 2010000, R - 365760, 250000, fill=PLUM)
txt(s, 420000, 2010000, 7000000, 250000, [[("AI Governance Framework: STC Bahrain", True)]], size=10, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
txt(s, R - 3700000, 2010000, 3650000, 250000, [[("~2 months  ·  8 weeks", True)]], size=10, color=WHITE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
box(s, 402336, 2340000, 1188720, 800000, fill=PLUM, text="Phases", size=10, bold=True, color=WHITE)
bars = [("Mobilise\nWeek 1", TEAL, 0, 1, 0), ("Design: Framework · WS2\nWeeks 4-6", GT, 3, 3, 0), ("Validate & hand over\nWeeks 7-8", CORAL, 6, 2, 0),
        ("Assess · WS1\nWeeks 1-3", VIO, 0, 3, 1), ("Define: Structures · WS3\nWeeks 4-6", GOLD, 3, 3, 1)]
for nm, col, st, du, row in bars:
    box(s, gx + int(st * wk) + 6000, 2350000 + row * 410000, int(du * wk) - 18000, 380000, fill=col, shape=RR, radius=0.25, text=nm.split("\n"), size=9, bold=True, color=(WHITE if col != GOLD else INK))
box(s, 402336, 3220000, 1188720, 250000, fill=TEAL, text="Stakeholders", size=9, bold=True, color=WHITE)
box(s, gx, 3220000, R - gx + 45720, 250000, fill=RGBColor(0xCC, 0xEC, 0xEF), text="Stakeholder engagement: interviews, use-case workshops and weekly working sessions with GRC throughout", size=9, bold=True, color=INK, align=PP_ALIGN.LEFT)
box(s, 402336, 3530000, 1188720, 250000, fill=PLUM, text="PMO", size=9, bold=True, color=WHITE)
box(s, gx, 3530000, R - gx + 45720, 250000, fill=GT, text="PMO: mobilisation and kick-off (week 1), then project governance, steering and quality assurance (continuous)", size=9, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
box(s, 402336, 3860000, 1188720, 850000, fill=PLUM, text="Gates", size=10, bold=True, color=WHITE)
gates = [("G1  ·  Week 1", "Workplan and scope agreed", 1, 0), ("G2  ·  Week 3", "Baseline and gaps accepted", 3, 1), ("G3  ·  Week 6", "Framework and structures approved", 6, 0), ("G4  ·  Week 8", "Handover accepted", 8, 1)]
gwid = 2150000
for g, d_, wkn, row in gates:
    x = min(max(gx + int(wkn * wk) - gwid // 2, gx), R - gwid + 45720); y = 3870000 + row * 440000
    shp(s, RR, x, y, gwid, 400000, WHITE, line=GOLD, r=0.2)
    shp(s, MSO_SHAPE.DIAMOND, x + 70000, y + 120000, 160000, 160000, GOLD)
    txt(s, x + 280000, y, gwid - 320000, 400000, [[(g, True)], [(d_, False)]], size=8.5, color=INK, anchor=MSO_ANCHOR.MIDDLE, spacing=0)
box(s, 402336, 4830000, 1188720, 300000, fill=PLUM, text="Project Manager", size=9, bold=True, color=WHITE)
box(s, gx, 4830000, R - gx + 45720, 300000, fill=VIO, text="Project Manager: day-to-day delivery, planning, workshops, coordination and client interface", size=9, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
for i, (c_, t_) in enumerate([(TEAL, "Consultant team (Manager, Senior Consultant, Associate)"), (VIO, "Project Manager"), (GOLD, "Partner and Director: quality review at each stage gate")]):
    x = [411480, 4200000, 6200000][i]
    shp(s, OVAL, x, 5240000, 110000, 110000, c_); txt(s, x + 160000, 5190000, 3900000, 220000, t_, size=9, color=INK)
for i, (h_, d_) in enumerate([("Start and mobilisation", "Team mobilised within one week of contract signature; kick-off with the sponsor in week 1."), ("Overlap by design", "Phases overlap so that each builds on the last: for example, framework drafting starts while the baseline is being validated."),
                              ("Review cycles", "Two to three review cycles per key deliverable, with final approval under STC Bahrain's delegation of authority.")]):
    x = L + i * ((CW - 2 * 120000) // 3 + 120000); w_ = (CW - 2 * 120000) // 3
    strip(s, x, 5520000, w_, 260000, h_, [PLUM, GT, TEAL][i], size=10)
    shp(s, RECT, x, 5780000, w_, 520000, GREYBG); txt(s, x + 60000, 5800000, w_ - 120000, 490000, d_, size=9, color=INK)

# ---------------------------------------------------------------- deliverables (simple table)
s = head("Our Deliverables", sub="Six deliverables across the three workstreams, provided as editable Word, Excel and PowerPoint files that become STC Bahrain's property. Each key deliverable goes through two to three review cycles.")
DEL = [("D1", "Current-State AI Governance Assessment Report", "WS1  Assess", "Word / PPT", [1, 3], True),
       ("D2", "AI Inventory and Use-Case Baseline", "WS1  Assess", "Excel", [4], True),
       ("D3", "AI Governance Framework (principles, components, mapping)", "WS2  Develop", "Word / PPT", [2], True),
       ("D3.1", "AI governance policy, principles and acceptable use", "WS2  Develop", "Word", [2], False),
       ("D3.2", "Control requirements and standards alignment map", "WS2  Develop", "Excel / Word", [3], False),
       ("D4", "Governance Structure and Roles, Responsibilities (RACI)", "WS3  Define", "Excel / Word", [5], True),
       ("D5", "AI Risk Tiering and Impact Assessment Methodology", "WS2  Develop", "Word / Excel", [4], True),
       ("D5.1", "Use-case intake, approval and monitoring procedures", "WS2  Develop", "Word / Excel", [], False),
       ("D6", "Reporting and Escalation Model with KRIs", "WS3  Define", "Word / PPT / Excel", [5], True)]
rows = [["ID", "Deliverable", "Workstream", "Format", "Illustrative sample"]] + [[d[0], d[1] if d[5] else "      " + d[1], d[2], d[3], "-"] for d in DEL]
fills = {(r, c): (LAV if DEL[r - 1][5] else WHITE) for r in range(1, len(rows)) for c in range(5)}
dt = table(s, L, 1850000, CW, rows, [0.7, 6.2, 1.7, 1.9, 1.7], size=11, rowh=445000, fills=fills)
DEL_REFS = []
for r, d in enumerate(DEL, 1):
    for c in range(5):
        for run in dt.cell(r, c).text_frame.paragraphs[0].runs:
            run.font.bold = bool(d[5] and c in (0, 1)); run.font.color.rgb = PLUM if (d[5] and c == 0) else INK
    DEL_REFS.append((dt.cell(r, 4), d[4]))
DEL_SLIDE = s


# ---------------------------------------------------------------- sample deliverables
TMP = os.path.join(os.path.dirname(os.path.abspath(OUT)) or ".", "_blur"); os.makedirs(TMP, exist_ok=True)
SAMPLE_SLIDES = []


def blurred(name):
    im = Image.open(os.path.join(PNGDIR, name + "_sharp.png")); out = os.path.join(TMP, name + "_b.png")
    im.filter(ImageFilter.GaussianBlur(3.2)).save(out); return out, im.size


def sample(n, sub, imgs, snaps, caps=None):
    s = head("Sample Deliverables (Illustrative)", f"({n}/5)", sub)
    SAMPLE_SLIDES.append(s)
    three = len(imgs) == 3
    bw, bh = (2170000, 4279392) if three else (3291840, 4279392)
    slots = [(411480 + k * 2270000, 1783080) for k in range(3)] if three else [(411480, 1783080), (3840480, 1783080)]
    for k, ((bx, by), name) in enumerate(zip(slots, imgs)):
        p, (iw, ih) = blurred(name)
        sc = min(bw / iw, bh / ih); w = int(iw * sc); h = int(ih * sc)
        x = bx + (bw - w) // 2; y = by + 60000 if three else by + (bh - h) // 2
        if caps: txt(s, bx, y + h + 90000, bw, 420000, [[(caps[k], True)]], size=10, color=GT, align=PP_ALIGN.CENTER)
        pic = s.shapes.add_picture(p, Emu(x), Emu(y), Emu(w), Emu(h)); pic.line.color.rgb = LAV; pic.line.width = Pt(1)
        st = clone(SRC[29], "TextBox 8", s); st.left = x + w // 2 - st.width // 2; st.top = y + h // 2 - st.height // 2
    box(s, 7315200, 1783080, 4462272, 292608, fill=PLUM, text="Deliverable Snapshot", size=12.5, bold=True, color=WHITE)
    for i, (ic, t_, d_) in enumerate(snaps):
        y = 2176272 + i * 950000
        shp(s, RR, 7772400, y, 4005072, 830000, GREYBG, r=0.12)
        icon(s, ic, 7315200, y + 140000, 548640, fill=ACC[i % 5])
        txt(s, 7990000, y + 20000, 3700000, 790000, [[(t_ + ": ", True), (d_, False)]], size=10, color=INK, anchor=MSO_ANCHOR.MIDDLE)


sample(1, "Illustrative pages of the AI Readiness & Risk Assessment report produced during the current-state assessment, from a sample with illustrative answers. Blurred for confidentiality.",
       ["s0_p1", "s0_p2", "s0_p5"],
       [("ic_doccheck", "Readiness Assessment Report (D1)", "Executive summary, overall readiness, maturity level and the pathway on the AI adoption maturity curve."), ("ic_layers", "Readiness by Domain (D1)", "Scores and maturity across six domains, with what is at risk if a domain is not strengthened."),
        ("ic_risk", "AI Use and Inherent Risk Profile (D1)", "Risk tier from how AI is used and what it affects, combined into the overall AI risk exposure."), ("ic_target", "Priorities and Roadmap (D1)", "Top-5 priority actions and a suggested roadmap by horizon, tied to the gaps found.")],
       caps=["Page 1 - Executive summary & maturity curve", "Page 2 - Readiness by domain", "Page 5 - Priorities & roadmap"])
sample(2, "Illustrative extracts of the AI Governance Policy (Word) and the AI Governance Framework document (Word). Blurred for confidentiality; final content is tailored to STC Bahrain and developed with its teams.",
       ["s1_policy", "s1_framework"],
       [("ic_docs", "AI Governance Policy (D3.1)", "Board-level mandate, principles, scope, policy statements and roles."), ("ic_check", "Acceptable Use Standard (D3.1)", "Clear dos and don'ts for staff using AI tools."),
        ("ic_org", "AI Governance Framework (D3)", "Principles and components on a page, and how they map to standards."), ("ic_gears", "Procedures (D5.1)", "Intake, approval and monitoring workflow with forms and registers.")])
sample(3, "Illustrative extracts of the current-state maturity scorecard and the control requirements and standards alignment map (Excel). Fictitious data; blurred for confidentiality.",
       ["s2_maturity", "s2_alignment"],
       [("ic_doccheck", "Current-State Assessment (D1)", "Maturity by domain, current versus target, with observations and evidence."), ("ic_risk", "Gaps and Priorities (D1)", "Prioritised gaps with impact, effort and dependencies."),
        ("ic_layers", "Standards Alignment Map (D3.2)", "Each control requirement traced to ISO/IEC 42001, NIST AI RMF, EU AI Act and PDPL."), ("ic_data", "AI Inventory Baseline (D2)", "Register of AI in use or planned, including AI in vendor tools.")])
sample(4, "Illustrative extracts of the AI risk tiering matrix and the AI use-case register (Excel). Fictitious data; blurred for confidentiality.",
       ["s3_tiering", "s3_register"],
       [("ic_risk", "Risk Tiering Methodology (D5)", "Heat map, tier criteria, approval levels and screening questions."), ("ic_search", "Impact Assessment (D5)", "Structured risk and privacy impact assessment by tier."),
        ("ic_data", "AI Use-Case Register (D2, D5.1)", "Single inventory with owner, tier, status and review date."), ("ic_gears", "Control Requirements (D3.2)", "Controls each tier must meet, traced to the standards.")])
sample(5, "Illustrative extracts of the RACI matrix and the AI governance dashboard for the committee and ExCo (Excel). Fictitious data; blurred for confidentiality.",
       ["s4_raci", "s4_dashboard"],
       [("ic_org", "Governance Structure (D4)", "Operating structure, committee charters, membership, authority and cadence."), ("ic_people", "RACI and Oversight (D4)", "Who is responsible, accountable, consulted and informed, by AI activity."),
        ("ic_eye", "Reporting Model (D6)", "KRIs, thresholds and the committee and ExCo dashboard."), ("ic_gears", "Escalation Model (D6)", "Thresholds and escalation routes from KRIs to the committee and ExCo.")])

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
for ref, smp in SAMPLE_REFS:
    nums = [pos[id(SAMPLE_SLIDES[n - 1])] for n in smp]
    ref.text_frame.paragraphs[0].runs[0].text = ("Slide " if len(nums) < 2 else "Slides ") + " and ".join(str(n) for n in nums)
# sample slide references on the deliverables slide
for cell, smp in DEL_REFS:
    nums = [pos[id(SAMPLE_SLIDES[n - 1])] for n in smp]
    if nums: cell.text_frame.paragraphs[0].runs[0].text = ("Slide " if len(nums) < 2 else "Slides ") + " and ".join(str(n) for n in nums)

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
