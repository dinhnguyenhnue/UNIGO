"""Nguồn SGK chính thức (SGK_json) cho một bài: mục tiêu, toàn văn có đánh dấu khối, hình, trang.

    python scripts/khbd/sgk_source.py --grade 7 --lesson 9 [--out file.md]

Toàn văn dùng các khối :::objectives / :::activity / :::note (hộp kiến thức) / :::figure /
:::question ... và mốc <!-- page:N --> (trang PDF). Trang in = trang PDF - offset lấy từ
manifest (references/sgk_json_manifest.json) khi có.
"""
import argparse, json, os, re, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))  # gốc repo (chạy được cả trong worktree)
BOOKS = {
    3: r"SGK\SGK_json\th-full\03-sgk-tin-hoc-3_full.json",
    4: r"SGK\SGK_json\th-full\04-sgk-tin-hoc-4_full.json",
    5: r"SGK\SGK_json\th-full\05-sgk-tin-hoc-5_full.json",
    6: r"SGK\SGK_json\thcs-full\06-sgk-tin-hoc-6_full.json",
    7: r"SGK\SGK_json\thcs-full\07-sgk-tin-hoc-7_full.json",
    8: r"SGK\SGK_json\thcs-full\08-sgk-tin-hoc-8_full.json",
}
MANIFEST = os.path.join(ROOT, ".agents", "skills", "tao-khbd", "references", "sgk_json_manifest.json")


def lesson_code(lesson_id):
    m = re.search(r"BAI(\d+)([A-Za-z]?)$", lesson_id or "")
    return (str(int(m.group(1))) + m.group(2).lower()) if m else None


def load_lesson(grade, lesson):
    book = json.load(open(os.path.join(ROOT, BOOKS[grade]), encoding="utf-8"))
    want = str(lesson).strip().lower()
    for L in book["lessons"]:
        code = lesson_code(L["metadata"].get("lesson_id"))
        if code == want or want in L["metadata"].get("lesson_title", "").lower():
            return L
    raise SystemExit(f"Không tìm thấy bài {lesson} lớp {grade}")


def printed_pages(grade, lesson_id):
    try:
        man = json.load(open(MANIFEST, encoding="utf-8"))
    except Exception:
        return None
    items = man.get(str(grade)) or man.get(f"grade_{grade}") or man.get("grades", {}).get(str(grade)) or []
    if isinstance(items, dict):
        items = items.get("lessons", [])
    for it in items:
        if isinstance(it, dict) and it.get("lesson_id") == lesson_id:
            return it
    return None


def figures(transcript):
    """[(caption, pdf_page)] theo thứ tự xuất hiện."""
    out, page = [], None
    for line in transcript.splitlines():
        m = re.match(r"<!--\s*page:(\d+)\s*-->", line.strip())
        if m:
            page = int(m.group(1)); continue
        m = re.match(r"(Hình\s+\d+[.\d]*\.?.*)", line.strip())
        if m and page is not None:
            out.append((m.group(1).strip(), page))
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--grade", type=int, required=True)
    ap.add_argument("--lesson", required=True)
    ap.add_argument("--out")
    a = ap.parse_args()
    L = load_lesson(a.grade, a.lesson)
    md = L["metadata"]
    info = printed_pages(a.grade, md["lesson_id"])
    lines = [f"# Lớp {a.grade} — {md['lesson_title']} ({md['lesson_id']})", f"Chủ đề: {md.get('topic')}"]
    if info:
        lines.append("Manifest: " + json.dumps({k: v for k, v in info.items() if 'page' in k}, ensure_ascii=False))
    lines.append("## Hình (caption, trang PDF theo mốc trong JSON)")
    lines += [f"- {c} — page {p}" for c, p in figures(L["full_transcript"])]
    lines.append("## Toàn văn")
    lines.append(L["full_transcript"])
    text = "\n".join(lines)
    if a.out:
        open(a.out, "w", encoding="utf-8").write(text)
    else:
        sys.stdout.reconfigure(encoding="utf-8"); print(text)
