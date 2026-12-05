"""Lập danh sách tiết cần soạn KHBD Tin học trong một khoảng tuần, gộp các lớp cùng khối dạy cùng tiết PPCT.

    python scripts/khbd/plan_term.py --from 21 --to 35 --grades 3 4 5 6 7 8 --out scripts/khbd/plan_hk2.json

Mỗi mục: khối, tiết PPCT, tên bài theo lịch, tuần, các lớp và ngày dạy từng lớp, ngày soạn (thứ Bảy
trước tuần dạy sớm nhất), loại tiết (bai_hoc / on_tap / danh_gia) và đường dẫn file KHBD hiện có (nếu có).
"""
import argparse, glob, json, os, re, sys

sys.path.insert(0, os.path.dirname(__file__))
from schedule import tin_schedule  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))  # gốc repo (chạy được cả trong worktree)


def grade_of(lop):
    m = re.match(r"\s*(\d)", lop)
    return int(m.group(1)) if m else None


def kind(lesson):
    l = lesson.lower()
    if "ôn tập" in l:
        return "on_tap"
    if "đánh giá định kỳ" in l or "kiểm tra" in l:
        return "danh_gia"
    return "bai_hoc"


def existing_file(grade, ppct):
    hits = glob.glob(os.path.join(ROOT, "KHBD_Tin_học", f"Lớp_{grade}", "**", f"KHBD_*Tiet{ppct:02d}_*.docx"), recursive=True)
    return os.path.relpath(hits[0], ROOT) if hits else None


def build(w0, w1, grades):
    items = {}
    for lop, slots in tin_schedule().items():
        g = grade_of(lop)
        if g not in grades:
            continue
        for s in slots:
            if not (w0 <= s["week"] <= w1):
                continue
            key = (g, s["ppct"])
            it = items.setdefault(key, {"grade": g, "ppct": s["ppct"], "lesson": s["lesson"], "kind": kind(s["lesson"]),
                                        "week": s["week"], "prep_date": s["prep_date"], "classes": {}})
            it["classes"][lop] = s["date"]
            if s["week"] < it["week"]:
                it["week"], it["prep_date"] = s["week"], s["prep_date"]
    out = []
    for (g, p), it in sorted(items.items()):
        it["existing"] = existing_file(g, p)
        out.append(it)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--from", dest="w0", type=int, required=True)
    ap.add_argument("--to", dest="w1", type=int, required=True)
    ap.add_argument("--grades", type=int, nargs="+", default=[3, 4, 5, 6, 7, 8])
    ap.add_argument("--out")
    a = ap.parse_args()
    plan = build(a.w0, a.w1, a.grades)
    sys.stdout.reconfigure(encoding="utf-8")
    if a.out:
        json.dump(plan, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    for it in plan:
        print(f"L{it['grade']} PPCT {it['ppct']:>2} T{it['week']:02} {it['kind']:8} {', '.join(f'{k} {v}' for k, v in it['classes'].items())}  | {it['lesson']}  | {'có file' if it['existing'] else 'CHƯA CÓ FILE'}")
