#!/usr/bin/env python
# Renumbers IEEE citation markers [n] to strict order-of-first-appearance across
# opinion_piece.md then appendix.md, and reorders references.md to match.
# Idempotent: running it again on already-ordered files is a no-op.
import re, io

ESSAY = "output/opinion_piece.md"
APPENDIX = "output/appendix.md"
REFS = "output/references.md"
TOKEN = re.compile(r"\[(\d+)\]")

def read(p):
    return io.open(p, encoding="utf-8").read()

def write(p, s):
    io.open(p, "w", encoding="utf-8", newline="\n").write(s)

essay, appendix = read(ESSAY), read(APPENDIX)

# 1. First-appearance order across essay then appendix.
order = []
for m in TOKEN.finditer(essay + "\n" + appendix):
    n = int(m.group(1))
    if n not in order:
        order.append(n)
old_to_new = {old: i + 1 for i, old in enumerate(order)}

def remap(text):
    # placeholder pass to avoid collisions (e.g. 6->7 and 7->8)
    text = TOKEN.sub(lambda m: "\x00%s\x00" % m.group(1), text)
    return re.sub(r"\x00(\d+)\x00",
                  lambda m: "[%d]" % old_to_new[int(m.group(1))], text)

write(ESSAY, remap(essay))
write(APPENDIX, remap(appendix))

# 2. Reorder references.md by new number.
raw = read(REFS)
head, _, body = raw.partition("---")
entries = {}
for blk in re.split(r"\n\s*\n", body.strip()):
    one = " ".join(blk.split("\n")).strip()
    m = re.match(r"\[(\d+)\]\s+(.*)$", one)
    if m:
        entries[int(m.group(1))] = m.group(2)

missing = sorted(set(entries) - set(old_to_new))
uncited = sorted(set(old_to_new) - set(entries))
lines = [head.rstrip() + "\n\n---\n"]
for old in sorted(entries, key=lambda o: old_to_new.get(o, 999)):
    lines.append("\n[%d] %s\n" % (old_to_new[old], entries[old]))
write(REFS, "".join(lines))

print("citations in document:", len(order))
print("old -> new map:", {k: old_to_new[k] for k in sorted(old_to_new)})
if missing:
    print("WARNING: cited but no reference entry:", missing)
if uncited:
    print("WARNING: reference entry never cited (old #):", uncited)
print("OK" if not missing and not uncited else "CHECK WARNINGS")
