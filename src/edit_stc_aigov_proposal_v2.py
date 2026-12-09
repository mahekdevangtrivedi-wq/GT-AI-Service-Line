# -*- coding: utf-8 -*-
"""In-place edits to the user's edited STC Bahrain AI governance proposal (two deliverables D1 and D2 with D2.1-D2.4,
scope slide replacing the three scope slides, framework-input key considerations, extra standards).
Usage: edit_stc_aigov_proposal_v2.py IN.pptx OUT.pptx"""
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
PLUM = RGBColor(0x33, 0x28, 0x5B); GT = RGBColor(0x4F, 0x2D, 0x7F); TEAL = RGBColor(0x00, 0xA7, 0xB5)
MIST = RGBColor(0xF6, 0xF2, 0xFB); INK = RGBColor(0x22, 0x26, 0x2C); WHITE = RGBColor(255, 255, 255)


def setpara(p, text):
    pe = p._p; r0 = pe.find(qn("a:r")); rpr = copy.deepcopy(r0.find(qn("a:rPr"))) if r0 is not None and r0.find(qn("a:rPr")) is not None else None
    for ch in list(pe):
        if ch.tag in (qn("a:r"), qn("a:br"), qn("a:fld")): pe.remove(ch)
    end = pe.find(qn("a:endParaRPr")); r = etree.Element(qn("a:r"))
    if rpr is not None: r.append(rpr)
    etree.SubElement(r, qn("a:t")).text = text
    (end.addprevious(r) if end is not None else pe.append(r))


def shp_by_text(slide, start):
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip().startswith(start): return sh
    raise KeyError(start)


def run_replace(slide, old, new):
    n = 0
    for sh in slide.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if old in r.text: r.text = r.text.replace(old, new); n += 1
    assert n, old
    return n


def table_of(slide):
    return [sh for sh in slide.shapes if getattr(sh, "has_table", False) and sh.has_table][0].table


def cell_set(tbl, r, c, text): setpara(tbl.cell(r, c).text_frame.paragraphs[0], text)


def del_rows(tbl, rows):
    trs = list(tbl._tbl.tr_lst)
    for r in sorted(rows, reverse=True): tbl._tbl.remove(trs[r])


# ------------------------------------------------------------------ executive summary: key considerations = inputs to the framework
s5 = S[4]
kc1 = shp_by_text(s5, "AI is entering"); kc2 = shp_by_text(s5, "The existing Data Governance Policy")
ps1, ps2 = kc1.text_frame.paragraphs, kc2.text_frame.paragraphs
setpara(ps1[2], "Data is classified Internal or Restricted, so AI use should follow classification-based access rules")
setpara(ps2[0], "Named data owners, stewards and custodians for each system can anchor accountability for AI")
setpara(ps2[1], "Cloud-hosted platforms and external processors call for third-party AI due diligence and contract terms")
setpara(ps2[2], "AI use spans most business units, so approvals must work across units")

# ------------------------------------------------------------------ scope slide (converted from "Our Overall Approach")
s12 = S[11]
setpara(shp_by_text(s12, "Our Overall Approach").text_frame.paragraphs[0], "Scope of Work")
setpara(shp_by_text(s12, "Our approach is based").text_frame.paragraphs[0], "The scope covers two deliverables across four phases: D1, the current-state AI governance assessment, and D2, the AI governance framework. It is built on ISO/IEC 42001, the NIST AI RMF, the Bahrain PDPL and further standards, tailored to STC Bahrain's context through risk-tiered design.")
setpara(shp_by_text(s12, "Assess").text_frame.paragraphs[0], "Assess  ·  D1")
setpara(shp_by_text(s12, "Design").text_frame.paragraphs[0], "Design  ·  D2")
setpara(shp_by_text(s12, "WS1  Current-state").text_frame.paragraphs[0], "D1  Current-state AI governance assessment report: maturity, AI inventory, gaps and priorities")
setpara(shp_by_text(s12, "WS2 Framework").text_frame.paragraphs[0], "D2  AI governance framework with policy, structures and RACI, risk tiering, procedures and KRIs")
# compress the three standards panels, add three more standards, compress "running across" row
for sh in s12.shapes:
    if sh.top == 3460000 and sh.height == 1380000: sh.height = Emu(1020000)
    elif sh.top == 3500000 and sh.height == 1320000: sh.height = Emu(980000)
    elif sh.top == 4930000: sh.top = Emu(5390000); sh.height = Emu(230000)
    elif sh.top == 5200000: sh.top = Emu(5630000); sh.height = Emu(240000)
    elif sh.top == 5460000: sh.top = Emu(5870000); sh.height = Emu(500000)
    elif sh.top == 5490000: sh.top = Emu(5890000); sh.height = Emu(460000)


def rect(slide, x, y, w, h, fill):
    r = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(x), Emu(y), Emu(w), Emu(h)); r.fill.solid(); r.fill.fore_color.rgb = fill; r.line.fill.background(); r.shadow.inherit = False
    return r


def label(slide, x, y, w, h, text, size, bold, color, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h)); tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Emu(60000); tf.margin_top = tf.margin_bottom = Emu(20000)
    p = tf.paragraphs[0]; p.alignment = align; r = p.add_run(); r.text = text; r.font.name = "Arial"; r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color
    return tb


extra = [("ISO/IEC 27090", "AI cybersecurity", "Guidance on security threats and failures in AI systems; used for AI security controls and vendor requirements.", PLUM),
         ("EN 18286", "EU AI Act quality management", "Quality management system requirements for AI providers; used for lifecycle, testing and quality controls.", GT),
         ("IEEE 2863", "Organisational AI governance", "Practice for governing AI at organisational level; used for roles, accountability and oversight.", TEAL)]
for k, (nm, sub, body, col) in enumerate(extra):
    x = [411480, 4233477, 8055474][k]; w = 3721997
    rect(s12, x, 4540000, w, 300000, col)
    label(s12, x + 40000, 4540000, w - 80000, 300000, nm + "  ·  " + sub, 10, True, WHITE)
    rect(s12, x, 4840000, w, 500000, MIST)
    label(s12, x + 40000, 4845000, w - 80000, 490000, body, 9, False, INK, anchor=MSO_ANCHOR.TOP)

# ------------------------------------------------------------------ methodology slides
for sl, old, new in ((S[13], "(WS1)", "(D1)"), (S[14], "(WS2)", "(D2)"), (S[15], "(WS3)", "(D2)")):
    run_replace(sl, old, new)
run_replace(S[14], "WS1", "D1")
def stretch(slide, shift=300000):
    for sh in slide.shapes:
        if sh.top == 2090000 or sh.top == 2140000: sh.height = Emu(sh.height + shift)
        elif 3800000 <= sh.top < 6000000: sh.top = Emu(sh.top + shift)


stretch(S[13]); stretch(S[15])
t = table_of(S[13])                                   # WS1: D1 only (inventory folded into D1)
cell_set(t, 1, 1, "Maturity by domain (current versus target), AI inventory and use-case baseline, gaps ranked by impact and effort, quick wins and priority recommendations, with evidence references")
del_rows(t, [2])
t = table_of(S[14])                                   # WS2
cell_set(t, 1, 1, "Principles, components and how they fit together, mapped to standards (including control requirements and the standards alignment map)"); cell_set(t, 1, 2, "D2")
cell_set(t, 2, 2, "D2.1")
cell_set(t, 4, 0, "Risk tiering and impact assessment methodology, with intake, approval and monitoring procedures")
cell_set(t, 4, 1, "Tier criteria, scoring, impact and privacy assessment templates; step-by-step intake, approval and monitoring workflow with forms and registers"); cell_set(t, 4, 2, "D2.4")
del_rows(t, [3, 5])
t = table_of(S[15])                                   # WS3
cell_set(t, 1, 2, "D2.2"); cell_set(t, 2, 2, "D2.3")

# ------------------------------------------------------------------ timeline labels
for old, new in (("Design: Framework · WS2", "Design: D2 Framework"), ("Assess · WS1", "Assess · D1"), ("Define: Structures · WS3", "Design: D2 Structures")):
    sh = shp_by_text(S[18], old); setpara(sh.text_frame.paragraphs[0], new)

# ------------------------------------------------------------------ deliverables table
s20 = S[19]
setpara(shp_by_text(s20, "Six deliverables").text_frame.paragraphs[0], "Two deliverables, D1 and D2, with D2 made up of four components, provided as editable Word, Excel and PowerPoint files that become STC Bahrain's property. Each key deliverable goes through two to three review cycles.")
t = table_of(s20)
cell_set(t, 0, 2, "Phase")
tr_sub = copy.deepcopy(list(t._tbl.tr_lst)[8])        # sub-row style (D5.1)
t._tbl.append(tr_sub)                                 # one more sub row at the end (row index 10)
rows = {1: ("D1", "Current-State AI Governance Assessment Report", "Assess", "Word / PPT"),
        3: ("D2", "AI Governance Framework (principles, components, mapping)", "Design", "Word / PPT"),
        4: ("D2.1", "      AI governance policy, principles and acceptable use", "Design", "Word"),
        5: ("D2.2", "      Governance Structure and Roles, Responsibilities (RACI)", "Design", "Excel / Word"),
        8: ("D2.3", "      Reporting and Escalation Model with KRIs", "Design", "Word / PPT / Excel"),
        10: ("D2.4", "      AI Risk Tiering and Impact Assessment Methodology, with use-case intake, approval and monitoring procedures", "Design", "Word / Excel")}
for r, vals in rows.items():
    for c, v in enumerate(vals): cell_set(t, r, c, v)
del_rows(t, [2, 6, 7, 9])
DEL_TABLE = t

# ------------------------------------------------------------------ sample snapshot labels
for sl, pairs in ((S[21], [("(D3.1)", "(D2.1)"), ("(D3)", "(D2)"), ("(D5.1)", "(D2.4)")]),
                  (S[22], [("(D3.2)", "(D2)"), ("(D2)", "(D1)")]),
                  (S[23], [("(D2, D5.1)", "(D1, D2.4)"), ("(D5)", "(D2.4)"), ("(D3.2)", "(D2)")]),
                  (S[24], [("(D4)", "(D2.2)"), ("(D6)", "(D2.3)")])):
    for sh in sl.shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    for old, new in pairs:
                        if old in r.text: r.text = r.text.replace(old, new); break

# ------------------------------------------------------------------ remove scope slides 7-9 and the "Our Approach" divider; scope slide goes after the Scope divider
lst = prs.slides._sldIdLst; ids = list(lst)
drop = {6, 7, 8, 10}
order = [i for i in range(len(ids)) if i not in drop and i != 11]
order.insert(order.index(9), 11)
for el in ids: lst.remove(el)
for i in order: lst.append(ids[i])
for i in drop:
    prs.part.drop_rel(ids[i].get(qn("r:id")))
final = [S[i] for i in order]
pos = {id(sl._element): k + 1 for k, sl in enumerate(final)}


def slide_text(sl):
    return " ".join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame)


samples = {}
for sl in final:
    m = re.search(r"\((\d)/5\)", slide_text(sl))
    if m and "Sample Deliverables" in slide_text(sl): samples[int(m.group(1))] = pos[id(sl._element)]
print("sample slides:", samples)
REF = {"D1": [1, 3], "D2": [2, 3], "D2.1": [2], "D2.2": [5], "D2.3": [5], "D2.4": [4]}


def ref_text(did):
    nums = [samples[n] for n in REF[did]]
    return ("Slide " if len(nums) < 2 else "Slides ") + " and ".join(str(n) for n in nums)


for sl, col in ((S[13], 3), (S[14], 3), (S[15], 3), (S[19], 4)):
    t = table_of(sl)
    for r in range(1, len(t.rows)):
        did = t.cell(r, 2 if col == 3 else 0).text_frame.text.strip()
        if did in REF: cell_set(t, r, col, ref_text(did))

# ------------------------------------------------------------------ table of contents
toc = table_of(S[1]); trs = list(toc._tbl.tr_lst)
seps = {}
for sl in final:
    if sl.slide_layout.name.startswith("1_Separator"):
        seps[re.sub(r"\W", "", slide_text(sl).split("\n")[0].replace("\x0b", " ")).lower()] = pos[id(sl._element)]
drop_tr = []
for r, tr in enumerate(trs):
    name = toc.cell(r, 0).text_frame.text.strip()
    key = re.sub(r"\W", "", name).lower()
    if name.lower().startswith("our approach"): drop_tr.append(tr); continue
    if name.lower().startswith("our commitment"): continue
    hit = [v for k, v in seps.items() if key in k or k in key]
    if hit: cell_set(toc, r, 1, str(min(hit)))
    else: print("TOC no match:", name)
for tr in drop_tr: toc._tbl.remove(tr)
prs.save(OUT); print("saved", OUT, len(final), "slides")
