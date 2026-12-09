# -*- coding: utf-8 -*-
"""Timeline tweak: Validate & hand over is a 1-day workshop with the Data Engineering team plus handover (2-3 days at the end of week 8);
design runs weeks 4-7; total stays 8 weeks. Usage: edit_stc_aigov_proposal_v3.py IN.pptx OUT.pptx"""
import sys, copy
from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.oxml.ns import qn

IN, OUT = sys.argv[1], sys.argv[2]
prs = Presentation(IN)
S = list(prs.slides)


def setpara(p, text):
    pe = p._p; r0 = pe.find(qn("a:r")); rpr = copy.deepcopy(r0.find(qn("a:rPr"))) if r0 is not None and r0.find(qn("a:rPr")) is not None else None
    for ch in list(pe):
        if ch.tag in (qn("a:r"), qn("a:br"), qn("a:fld")): pe.remove(ch)
    end = pe.find(qn("a:endParaRPr")); r = etree.Element(qn("a:r"))
    if rpr is not None: r.append(rpr)
    etree.SubElement(r, qn("a:t")).text = text
    (end.addprevious(r) if end is not None else pe.append(r))


def find(slide, start):
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip().startswith(start): return sh
    raise KeyError(start)


def title(slide):
    return next((sh.text_frame.text.strip() for sh in slide.shapes if sh.has_text_frame and sh.name == "Rectangle 41"), "")


scope = [s for s in S if title(s) == "Scope of Work" and any(sh.has_text_frame and sh.text_frame.text.strip().startswith("Validate & hand over") for sh in s.shapes)][0]
setpara(find(scope, "Weeks 4-6").text_frame.paragraphs[0], "Weeks 4-7")
setpara(find(scope, "Weeks 7-8").text_frame.paragraphs[0], "Final 2-3 days (week 8)")
setpara(find(scope, "Workshops, approval pack").text_frame.paragraphs[0], "One-day workshop with the Data Engineering team on how the framework is run, then handover")

tl = [s for s in S if title(s) == "Proposed Timeline"][0]
val = find(tl, "Validate & hand over")
wk = (val.width + 18000) // 2; gx = val.left - 6 * wk - 6000
for start in ("Design: D2 Framework", "Design: D2 Structures"):
    b = find(tl, start); b.width = Emu(int(4.5 * wk) - 18000)
    setpara(b.text_frame.paragraphs[1], "Weeks 4-7")
val.left = Emu(gx + int(7.5 * wk) + 6000); val.width = Emu(int(0.5 * wk) - 12000)
setpara(val.text_frame.paragraphs[0], "Handover"); setpara(val.text_frame.paragraphs[1], "2-3 days")
val.text_frame.margin_left = val.text_frame.margin_right = Emu(0); val.text_frame.word_wrap = False
for p in val.text_frame.paragraphs:
    for r in p.runs: r.font.size = Pt(7.5)
# G3 moves from week 6 to week 7 (box, diamond and text)
g3 = find(tl, "G3"); box_left = g3.left - 280000
for sh in tl.shapes:
    if sh.top in (g3.top, g3.top + 120000) and sh.left in (box_left, box_left + 70000, g3.left): sh.left = Emu(sh.left + wk)
setpara(g3.text_frame.paragraphs[0], "G3  ·  Week 7")
prs.save(OUT); print("saved", OUT)
