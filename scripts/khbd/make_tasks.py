"""Tạo đề bài giao việc cho từng khối từ plan (plan_term.py), bỏ tiết Đánh giá định kỳ và các tiết đã có spec.

    python scripts/khbd/make_tasks.py scripts/khbd/plan_hk2.json --outdir .agents/runs/_tasks
"""
import argparse, glob, json, os, re, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))  # gốc repo (chạy được cả trong worktree)


def done_ppct(grade):
    out = set()
    for p in glob.glob(os.path.join(ROOT, "scripts", "khbd", "specs", f"lop{grade}", "*.json")):
        try:
            out.add(json.load(open(p, encoding="utf-8"))["ppct"])
        except Exception:
            pass
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("plan")
    ap.add_argument("--outdir", required=True)
    a = ap.parse_args()
    plan = json.load(open(a.plan, encoding="utf-8"))
    os.makedirs(a.outdir, exist_ok=True)
    sys.stdout.reconfigure(encoding="utf-8")
    for g in sorted({it["grade"] for it in plan}):
        done = done_ppct(g)
        items = [it for it in plan if it["grade"] == g and it["kind"] != "danh_gia" and it["ppct"] not in done]
        if not items:
            continue
        lines = [f"Khối lớp: {g}. Soạn {len(items)} KHBD theo `scripts/khbd/BRIEF_AGENT.md` (đọc toàn bộ trước khi làm).", "",
                 "| PPCT | Tuần | Loại | Bài theo lịch | Lớp – ngày dạy | Ngày soạn | File cần ghi đè (output) |", "|---|---|---|---|---|---|---|"]
        for it in items:
            kind = "tong_ket" if "tổng kết" in it["lesson"].lower() else it["kind"]
            dates = "; ".join(f"{k}: {v}" for k, v in it["classes"].items())
            out = (it["existing"] or "(tạo mới trong Tuần_XX tương ứng)").replace("\\", "/")
            lines.append(f"| {it['ppct']} | {it['week']} | {kind} | {it['lesson']} | {dates} | {it['prep_date']} | {out} |")
        lines += ["", "Các tiết đã có spec (đọc để không lặp năng lực): " + ", ".join(str(x) for x in sorted(done)) if done else ""]
        path = os.path.join(a.outdir, f"task_lop{g}.md")
        open(path, "w", encoding="utf-8").write("\n".join(lines))
        print(path, len(items))
