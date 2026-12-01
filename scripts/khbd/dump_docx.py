"""In nhanh nội dung một file .docx theo thứ tự (đoạn văn, bảng, ảnh) để rà soát.

    python scripts/khbd/dump_docx.py <file.docx> [--max 400]
"""
import argparse, sys
from docx import Document
from docx.oxml.ns import qn

ap = argparse.ArgumentParser()
ap.add_argument("file")
ap.add_argument("--max", type=int, default=400)
a = ap.parse_args()
sys.stdout.reconfigure(encoding="utf-8")
doc = Document(a.file)
n = 0
for el in doc.element.body.iterchildren():
    tag = el.tag.split("}")[-1]
    if tag == "p":
        t = "".join(x.text or "" for x in el.iter(qn("w:t"))).strip()
        img = len(list(el.iter(qn("w:drawing"))))
        if t or img:
            print(("[IMG] " * img) + t); n += 1
    elif tag == "tbl":
        rows = el.findall(qn("w:tr"))
        print(f"[TABLE {len(rows)} rows]")
        for r in rows:
            cells = []
            for c in r.findall(qn("w:tc")):
                t = " / ".join("".join(x.text or "" for x in p.iter(qn("w:t"))).strip() for p in c.findall(qn("w:p")))
                img = len(list(c.iter(qn("w:drawing"))))
                cells.append(("[IMG] " * img) + t.strip(" /"))
            print("  | " + " || ".join(cells)); n += 1
    if n >= a.max:
        print("..."); break
