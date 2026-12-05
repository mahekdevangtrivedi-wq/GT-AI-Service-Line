# -*- coding: utf-8 -*-
"""Observer Question Sheet for the STC Bahrain discovery session, built on the formatting of the example sheet.

Usage: build_stc_observer.py EXAMPLE.docx OUT.docx
Each question is followed by a bordered note box (as in the example); a grey line under the question lists what to listen for."""
import sys, os, copy, re
import docx
from docx.oxml.ns import qn
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from stc_questions import QUESTIONS, PARTS

EX, OUT = sys.argv[1], sys.argv[2]
d = docx.Document(EX)
body = d.element.body
paras = [e for e in body if e.tag == qn("w:p")]
tbls = [e for e in body if e.tag == qn("w:tbl")]
T_HDR, T_TITLE, T_INSTR, T_SEC, T_SUB, T_Q = [copy.deepcopy(paras[i]) for i in range(6)]
T_BOX = copy.deepcopy(tbls[0])
sect = body.find(qn("w:sectPr"))
for e in list(body):
    if e is not sect: body.remove(e)


def set_runs(p, texts):
    runs = p.findall(qn("w:r"))
    for r, t in zip(runs, texts):
        for x in r.findall(qn("w:t")): r.remove(x)
        te = docx.oxml.OxmlElement("w:t"); te.text = t; te.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); r.append(te)
    for r in runs[len(texts):]: p.remove(r)
    return p


def add(el): sect.addprevious(el)


def para_from(tpl, texts):
    p = copy.deepcopy(tpl); set_runs(p, texts); return p


def spacer():
    p = copy.deepcopy(T_INSTR); set_runs(p, [" "])
    pPr = p.find(qn("w:pPr"))
    if pPr is not None:
        for sp in pPr.findall(qn("w:spacing")): pPr.remove(sp)
        sp = docx.oxml.OxmlElement("w:spacing"); sp.set(qn("w:after"), "0"); sp.set(qn("w:before"), "0"); sp.set(qn("w:line"), "200"); sp.set(qn("w:lineRule"), "exact"); pPr.append(sp)
    return p


def box(height_cm):
    t = copy.deepcopy(T_BOX)
    for tr in t.iter(qn("w:trHeight")): tr.set(qn("w:val"), str(int(height_cm * 567)))
    trPr = t.find(".//" + qn("w:trPr"))
    if trPr is not None and trPr.find(qn("w:cantSplit")) is None: trPr.insert(0, docx.oxml.OxmlElement("w:cantSplit"))
    return t


def small_line(text):
    p = copy.deepcopy(T_INSTR)
    set_runs(p, [text])
    for r in p.iter(qn("w:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None: rPr = docx.oxml.OxmlElement("w:rPr"); r.insert(0, rPr)
        for tag in ("w:sz", "w:szCs"):
            for x in rPr.findall(qn(tag)): rPr.remove(x)
            e = docx.oxml.OxmlElement(tag); e.set(qn("w:val"), "17"); rPr.append(e)
    pPr = p.find(qn("w:pPr"))
    if pPr is not None:
        for sp in pPr.findall(qn("w:spacing")): pPr.remove(sp)
        sp = docx.oxml.OxmlElement("w:spacing"); sp.set(qn("w:after"), "50"); sp.set(qn("w:before"), "0"); pPr.append(sp)
        if pPr.find(qn("w:keepNext")) is None: pPr.insert(0, docx.oxml.OxmlElement("w:keepNext"))
    return p


add(para_from(T_HDR, ["AI & Automation Discovery Session  ·  STC Bahrain"]))
add(para_from(T_TITLE, ["Observer Question Sheet"]))
add(para_from(T_INSTR, ["Record your observations under each question. Tick what you hear: repetitive, time or resource, and whether it points to automation, AI or both."]))
for part, name, sub, idx in PARTS:
    add(para_from(T_SEC, [f"{part}  ·  {name}"]))
    add(para_from(T_SUB, [sub]))
    for i in idx:
        theme, q, sig, hints = QUESTIONS[i]
        add(para_from(T_Q, [f"{i + 1}.", f"  {q}"]))
        add(small_line("Listen for:   ☐ Repetitive    ☐ Time    ☐ Resource      |      Points to:   ☐ Automation    ☐ AI"))
        add(box(3.5)); add(spacer())
add(para_from(T_SEC, ["Observer summary"]))
add(para_from(T_SUB, ["Complete straight after the session"]))
for k, t in enumerate(["Most promising processes or areas heard (note the lens: repetitive, time, resource)", "Blockers, concerns or sensitivities raised", "Agreed next steps and owners"]):
    add(para_from(T_Q, [f"{k + 1}.", f"  {t}"]))
    add(box(3.5)); add(spacer())
# footer: drop the version text
for sec in d.sections:
    for p in sec.footer.paragraphs:
        for r in p.runs:
            if "Version" in r.text: r.text = "STC Bahrain discovery  ·  Page "
d.save(OUT)
print("saved", OUT)
