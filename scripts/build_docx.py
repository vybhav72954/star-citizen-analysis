#!/usr/bin/env python
# Assembles output/opinion_piece.docx as a complete report:
#   title page -> opinion piece -> Appendix A/B -> References.
# Human, academic look: real Word headings, justified Times New Roman, captioned figures,
# shaded native tables. Parses a small markdown subset from opinion_piece.md and appendix.md.
import os, re
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

NAVY = RGBColor(0x1F, 0x38, 0x64)

doc = Document()
for s in doc.sections:
    s.top_margin = s.bottom_margin = Inches(1.0)
    s.left_margin = s.right_margin = Inches(1.0)
normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"; normal.font.size = Pt(12)
normal.paragraph_format.line_spacing = 1.5; normal.paragraph_format.space_after = Pt(6)

def add_inline(p, text):
    for tok in re.split(r"(\*\*.+?\*\*|\*[^*]+?\*)", text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            p.add_run(tok[2:-2]).bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            p.add_run(tok[1:-1]).italic = True
        else:
            p.add_run(tok)

def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)

def render_blocks(md, skip_title=False):
    for blk in re.split(r"\n\s*\n", md.strip()):
        lines = blk.split("\n"); first = lines[0]
        if first.startswith("# "):
            if skip_title:
                continue
            p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(first[2:].strip()); r.bold = True; r.font.size = Pt(18)
            p.paragraph_format.space_after = Pt(2)
        elif first.startswith("### "):
            if skip_title:
                continue
            p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(first[4:].strip()); r.italic = True; r.font.size = Pt(12.5)
            p.paragraph_format.space_after = Pt(14)
        elif first.startswith("## "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12); p.paragraph_format.space_after = Pt(4)
            r = p.add_run(first[3:].strip()); r.bold = True; r.font.size = Pt(13); r.font.color.rgb = NAVY
        elif first.startswith("!["):
            m = re.match(r"!\[(.*)\]\((.*)\)", first)
            cap, src = m.group(1), m.group(2)
            pimg = doc.add_paragraph(); pimg.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pimg.add_run().add_picture(os.path.join("output", src), width=Inches(5.9))
            pimg.paragraph_format.space_before = Pt(6)
            pc = doc.add_paragraph(); pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rc = pc.add_run(cap); rc.italic = True; rc.font.size = Pt(9.5)
            pc.paragraph_format.space_after = Pt(12)
        elif first.startswith("|"):
            rows = [l for l in lines if l.strip().startswith("|")]
            cells = lambda l: [c.strip() for c in l.strip().strip("|").split("|")]
            header = cells(rows[0]); body = [cells(r) for r in rows[2:]]
            t = doc.add_table(rows=1, cols=len(header))
            try:
                t.style = "Table Grid"
            except KeyError:
                pass
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            for i, h in enumerate(header):
                c = t.rows[0].cells[i]; c.text = ""
                run = c.paragraphs[0].add_run(h); run.bold = True; run.font.size = Pt(10.5)
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); shade(c, "1F3864")
            for ri, brow in enumerate(body):
                rc = t.add_row().cells
                for i, val in enumerate(brow):
                    rc[i].text = ""
                    run = rc[i].paragraphs[0].add_run(val); run.font.size = Pt(10)
                    if ri % 2 == 1:
                        shade(rc[i], "F2F2F2")
            doc.add_paragraph().paragraph_format.space_after = Pt(8)
        elif first.startswith("**Table"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(4)
            add_inline(p, blk.replace("\n", " "))
            for r in p.runs:
                r.font.size = Pt(10)
        else:
            p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            add_inline(p, blk.replace("\n", " "))

def title_page():
    for _ in range(3):
        doc.add_paragraph()
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("The Project That Refuses to Ship"); r.bold = True; r.font.size = Pt(24)
    p2 = doc.add_paragraph(); p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p2.add_run("Star Citizen (2012-2026): Catastrophic Failure, or a Radical "
                   "Redefinition of What a “Project” Even Is?")
    r.italic = True; r.font.size = Pt(13)
    p2.paragraph_format.space_after = Pt(48)
    meta = ["Vybhav Chaturvedi", "Roll No. 25BM6JP60",
            "Project Management  |  Instructor: Prof. Megha Sharma",
            "Post Graduate Diploma in Business Analytics, Indian Institute of Management Calcutta",
            "12 June 2026"]
    for i, line in enumerate(meta):
        pm = doc.add_paragraph(); pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rr = pm.add_run(line); rr.font.size = Pt(12)
        if i == 0:
            rr.bold = True; rr.font.size = Pt(13)
        pm.paragraph_format.space_after = Pt(2)
    doc.add_paragraph().paragraph_format.space_after = Pt(24)
    ph = doc.add_paragraph(); ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rh = ph.add_run("Abstract"); rh.bold = True; rh.font.size = Pt(12); rh.font.color.rgb = NAVY
    abstract = ("Announced in 2012 as a crowdfunded space simulator with a $500,000 goal and a 2014 "
        "delivery date, Star Citizen has since crossed one billion dollars in crowdfunding from over 6.5 million "
        "registered accounts, yet it remains an unreleased alpha fourteen years on. It is unquestionably "
        "a project, with a defined start, a unique deliverable, sponsors, resources, and constraints, but "
        "it has subverted the single trait that separates a project from an ongoing operation, namely a "
        "finite end. This piece argues that Cloud Imperium has, whether by accident or by design, turned "
        "the act of never finishing into a sustainable business model. Applying scope and charter "
        "analysis, the variation-to-chaos lens of De Meyer, Loch, and Pich, Pinto's critique of project "
        "plans, and an illustrative earned value reading against the 2012 baseline, it recasts the crowd "
        "of backers as an unconventional sponsor and governance mechanism. It closes, deliberately "
        "unresolved: when the funding never stops, does a project ever have to end?")
    pa = doc.add_paragraph(); pa.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pa.add_run(abstract).font.size = Pt(11)
    pa.paragraph_format.left_indent = Inches(0.4); pa.paragraph_format.right_indent = Inches(0.4)

def references_section():
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("References"); r.bold = True; r.font.size = Pt(14); r.font.color.rgb = NAVY
    raw = open("output/references.md", encoding="utf-8").read()
    body = raw.split("---", 1)[1] if "---" in raw else raw
    for blk in re.split(r"\n\s*\n", body.strip()):
        line = blk.replace("\n", " ").strip()
        if not re.match(r"\[\d+\]", line):  # only numbered IEEE entries
            continue
        pr = doc.add_paragraph(); pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pr.paragraph_format.left_indent = Inches(0.5)
        pr.paragraph_format.first_line_indent = Inches(-0.5)
        pr.paragraph_format.line_spacing = 1.5; pr.paragraph_format.space_after = Pt(6)
        add_inline(pr, line)
        for rn in pr.runs:
            rn.font.size = Pt(11)

title_page()
doc.add_page_break()
render_blocks(open("output/opinion_piece.md", encoding="utf-8").read(), skip_title=True)
doc.add_page_break()
render_blocks(open("output/appendix.md", encoding="utf-8").read())
doc.add_page_break()
references_section()

import sys
out_path = sys.argv[1] if len(sys.argv) > 1 else "output/opinion_piece.docx"
doc.save(out_path)
print("WROTE", out_path)
print("paragraphs:", len(doc.paragraphs), "| tables:", len(doc.tables), "| images:", len(doc.inline_shapes))
