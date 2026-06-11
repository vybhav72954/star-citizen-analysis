#!/usr/bin/env python
# Automated slice of the CLAUDE.md §9 self-audit. Prints PASS/FAIL per check.
import re, io, sys
from docx import Document

def read(p): return io.open(p, encoding="utf-8").read()

essay = read("output/opinion_piece.md")
appendix = read("output/appendix.md")
refs = read("output/references.md")
DOCX = sys.argv[1] if len(sys.argv) > 1 else "output/opinion_piece.docx"

results = []
def check(name, ok, detail=""):
    results.append((ok, name, detail))

# --- em dashes (must be 0 everywhere) ---
for label, txt in [("opinion_piece.md", essay), ("appendix.md", appendix), ("references.md", refs)]:
    n = txt.count("—")
    check("No em dashes in %s" % label, n == 0, "found %d" % n)

# --- essay word count (body prose only) ---
def is_prose(line):
    s = line.strip()
    if not s: return False
    if s.startswith(("#", "##", "###", "!", "|", "**Table")): return False
    return True
words = sum(len(l.split()) for l in essay.splitlines() if is_prose(l))
check("Essay body word count in 4,000-5,000 (target ~4,500)", 4000 <= words <= 5000, "%d words" % words)

# --- citation integrity ---
TOKEN = re.compile(r"\[(\d+)\]")
cited_order = []
for m in TOKEN.finditer(essay + "\n" + appendix):
    n = int(m.group(1))
    if n not in cited_order: cited_order.append(n)
cited = set(cited_order)
ref_nums = set(int(m.group(1)) for m in re.finditer(r"^\[(\d+)\]", refs, re.M))
check("Every cited [n] has a reference entry", cited <= ref_nums, "missing %s" % sorted(cited - ref_nums))
check("No dead reference entries (all cited)", ref_nums <= cited, "uncited %s" % sorted(ref_nums - cited))
check("Citations ascending by first appearance (IEEE)", cited_order == sorted(cited_order),
      "order %s" % cited_order)

# --- closing question is the final line ---
last = [l.strip() for l in essay.splitlines() if l.strip()][-1]
check("Closing question preserved as final line",
      last.endswith("does a project ever have to end?"), last[-60:])

# --- frameworks all used ---
fw = ["Larson", "Nieto-Rodriguez", "Budzier", "Flyvbjerg", "Mankins", "Pinto", "Rigby",
      "De Meyer", "Kerrissey", "Lencioni", "earned value", "Mähring", "Edmondson"]
missing_fw = [f for f in fw if f.lower() not in essay.lower()]
check("All named frameworks used in essay", not missing_fw, "missing %s" % missing_fw)

# --- figure / table counts ---
figs = len(re.findall(r"!\[Figure", essay)) + len(re.findall(r"!\[Figure", appendix))
tabs = len(re.findall(r"\*\*Table", essay)) + len(re.findall(r"\*\*Table", appendix))
check("Figures present (expect 7)", figs == 7, "%d" % figs)
check("Tables present (expect 8)", tabs == 8, "%d" % tabs)

# --- tone: no emoji / no prose exclamation / no LinkedIn phrases ---
banned = ["game-changer", "revolutionary", "in today's world", "synergy", "paradigm shift", "ecosystem"]
hit = [b for b in banned if b in essay.lower()]
check("No banned LinkedIn-tone phrases", not hit, "%s" % hit)
prose_excl = sum(l.count("!") for l in essay.splitlines() if is_prose(l))
check("No exclamation points in prose", prose_excl == 0, "%d" % prose_excl)

# --- docx structural check ---
doc = Document(DOCX)
dm = sum(p.text.count("—") for p in doc.paragraphs)
for t in doc.tables:
    for row in t.rows:
        for c in row.cells:
            dm += c.text.count("—")
check("No em dashes in docx", dm == 0, "found %d" % dm)
check("Docx has 8 tables", len(doc.tables) == 8, "%d" % len(doc.tables))
check("Docx has 7 images", len(doc.inline_shapes) == 7, "%d" % len(doc.inline_shapes))

print("\n=== §9 automated audit ===")
for ok, name, detail in results:
    print(("PASS" if ok else "FAIL"), "|", name, ("" if ok else "-> " + detail))
print("\nWords:", words, "| Figures:", figs, "| Tables:", tabs, "| Refs:", len(ref_nums))
print("ALL PASS" if all(o for o, _, _ in results) else "SOME FAILED")
