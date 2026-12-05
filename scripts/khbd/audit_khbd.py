"""Audit all KHBD Tin hoc .docx files: repetition of competencies, images, knowledge wrap-ups,
activity similarity, SGK page refs, font conformity. Read-only."""
import sys, re, json, glob, os, collections
from docx import Document
from docx.oxml.ns import qn

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "KHBD_Tin_học")
OUT = sys.argv[1] if len(sys.argv) > 1 else "audit.json"

def norm(s):
    s = re.sub(r"\(Đạt được thông qua[^)]*\)", "", s)
    s = re.sub(r"\(HĐ[^)]*\)", "", s)
    s = re.sub(r"\s+", " ", s).strip(" .;:-+").lower()
    return s

def all_paragraph_texts(doc):
    body = doc.element.body
    for p in body.iter(qn("w:p")):
        t = "".join(x.text or "" for x in p.iter(qn("w:t")))
        if t.strip():
            yield t.strip()

def shingles(text, k=5):
    w = re.findall(r"\w+", text.lower())
    return {" ".join(w[i:i + k]) for i in range(max(0, len(w) - k + 1))}

files = sorted(glob.glob(os.path.join(ROOT, "**", "*.docx"), recursive=True))
files = [f for f in files if not os.path.basename(f).startswith("~$")]
rows = []
for f in files:
    try:
        doc = Document(f)
    except Exception as e:
        rows.append({"file": f, "error": str(e)}); continue
    paras = list(all_paragraph_texts(doc))
    text = "\n".join(paras)
    # objectives block = from "I." heading to "II." heading
    start = next((i for i, t in enumerate(paras) if re.match(r"^I\.\s", t)), None)
    end = next((i for i, t in enumerate(paras) if re.match(r"^II\.\s", t)), None)
    obj = paras[start:end] if start is not None and end and end > start else []
    comp = [t for t in obj if re.match(r"^[-+•]\s*", t) and len(t) > 25]
    body = doc.element.body
    imgs = len(list(body.iter(qn("w:drawing"))))
    # activity text = everything after "III." / "IV." heading
    act_i = next((i for i, t in enumerate(paras) if re.match(r"^(III|IV)\.\s", t) and re.search(r"(Tiến trình|HOẠT ĐỘNG)", t, re.I)), None)
    act = "\n".join(paras[act_i:]) if act_i is not None else ""
    fonts = collections.Counter()
    sizes = collections.Counter()
    for r in body.iter(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        if rpr is None: continue
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None and rf.get(qn("w:ascii")): fonts[rf.get(qn("w:ascii"))] += 1
        sz = rpr.find(qn("w:sz"))
        if sz is not None: sizes[sz.get(qn("w:val"))] += 1
    m = re.search(r"Lớp_(\w+?)[\\/]", f)
    tm = re.search(r"Tiet(\d+)", os.path.basename(f))
    rows.append({
        "file": f.replace("D:\\UNIGO\\", ""),
        "grade": m.group(1) if m else "?",
        "tiet": int(tm.group(1)) if tm else None,
        "comp": [norm(c) for c in comp],
        "n_comp": len(comp),
        "has_nls": bool(re.search(r"Miền\s+[IVX]+", text)),
        "has_ai": bool(re.search(r"Năng lực AI|2\.4\.", text)),
        "imgs": imgs,
        "chot": len(re.findall(r"(Chốt kiến thức|Kết luận|Ghi nhớ|chốt lại)", act, re.I)),
        "sgk_refs": len(re.findall(r"Trang SGK", text)),
        "act_len": len(act),
        "shingles": list(shingles(act)),
        "fonts": dict(fonts), "sizes": dict(sizes),
    })

# repetition: competency line shared by >= 3 lessons of the same grade
by_grade = collections.defaultdict(list)
for r in rows:
    if "error" not in r: by_grade[r["grade"]].append(r)
summary = {}
for g, rs in sorted(by_grade.items()):
    cnt = collections.Counter(c for r in rs for c in set(r["comp"]))
    tot = sum(len(r["comp"]) for r in rs) or 1
    rep = sum(1 for r in rs for c in r["comp"] if cnt[c] >= 3)
    top = [(c[:110], n) for c, n in cnt.most_common(4)]
    rs_sorted = sorted(rs, key=lambda r: (r["tiet"] is None, r["tiet"]))
    sims = []
    for a, b in zip(rs_sorted, rs_sorted[1:]):
        A, B = set(a["shingles"]), set(b["shingles"])
        if A and B: sims.append(len(A & B) / len(A | B))
    nonTNR = sum(v for r in rs for k, v in r["fonts"].items() if k != "Times New Roman")
    allf = sum(v for r in rs for v in r["fonts"].values()) or 1
    summary[g] = {
        "files": len(rs),
        "competency_lines": tot,
        "pct_lines_repeated_in_3plus_lessons": round(100 * rep / tot, 1),
        "top_repeated": top,
        "pct_files_with_images": round(100 * sum(1 for r in rs if r["imgs"] > 0) / len(rs), 1),
        "avg_images": round(sum(r["imgs"] for r in rs) / len(rs), 1),
        "pct_files_with_wrapup": round(100 * sum(1 for r in rs if r["chot"] > 0) / len(rs), 1),
        "pct_files_with_sgk_page_refs": round(100 * sum(1 for r in rs if r["sgk_refs"] > 0) / len(rs), 1),
        "pct_with_nls": round(100 * sum(1 for r in rs if r["has_nls"]) / len(rs), 1),
        "avg_activity_similarity_consecutive": round(100 * sum(sims) / len(sims), 1) if sims else None,
        "pct_runs_non_TNR_font": round(100 * nonTNR / allf, 1),
    }
for r in rows: r.pop("shingles", None)
json.dump({"summary": summary, "rows": rows}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(json.dumps(summary, ensure_ascii=False, indent=1))
