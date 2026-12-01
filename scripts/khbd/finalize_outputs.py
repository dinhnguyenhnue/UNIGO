"""Chuẩn hoá đường dẫn KHBD theo lịch rồi xuất lại.

Mỗi spec → KHBD_Tin_học/Lớp_G/Tuần_WW/KHBD_Tin_hoc_Lớp_G_TietPP_<tên bài theo lịch>.docx
(tuần và tên bài lấy từ plan_term.py, tức Lịch báo giảng hiện hành). Nếu spec đang ghi vào một file khác
(file cũ đặt theo lịch cũ), spec được sửa trường "output", file mới được xuất, và file cũ — vốn đã bị
ghi đè bằng nội dung mới — được xoá để không còn bản trùng sai tên. File cũ không thuộc spec nào giữ nguyên.

    python scripts/khbd/finalize_outputs.py scripts/khbd/plan_hk2.json [--dry-run]
"""
import argparse, glob, json, os, re, sys, unicodedata

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from render_khbd import render  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))


def slug(text):
    t = text.replace("đ", "d").replace("Đ", "D")
    t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode()
    t = re.sub(r"[^A-Za-z0-9-]+", "_", t)
    return re.sub(r"_+", "_", t).strip("_")


def canonical(grade, week, ppct, lesson):
    return f"KHBD_Tin_học/Lớp_{grade}/Tuần_{week:02d}/KHBD_Tin_hoc_Lớp_{grade}_Tiet{ppct:02d}_{slug(lesson)}.docx"


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("plan")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    plan = {(it["grade"], it["ppct"]): it for it in json.load(open(a.plan, encoding="utf-8"))}
    specs = sorted(glob.glob(os.path.join(ROOT, "scripts", "khbd", "specs", "lop*", "*.json")))
    moves = []
    for p in specs:
        s = json.load(open(p, encoding="utf-8"))
        it = plan.get((int(s["grade"]), int(s["ppct"])))
        if not it:
            print("! không có trong plan:", os.path.basename(p)); continue
        new = canonical(it["grade"], it["week"], it["ppct"], it["lesson"])
        olds = {s["output"].replace("\\", "/")}
        if it.get("existing"):                      # file cũ mà đề bài giao ghi đè
            olds.add(it["existing"].replace("\\", "/"))
        if s.get("week") != it["week"]:
            s["week"] = it["week"]
        s["output"] = new
        if not a.dry_run:
            json.dump(s, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            render(p)
        for old in olds:
            if old != new:
                moves.append((old, new))
    targets = {n for _, n in moves} | {json.load(open(p, encoding="utf-8"))["output"] for p in specs}
    for old, new in moves:
        full = os.path.join(ROOT, old)
        state = "giữ (là đích của spec khác)" if old in targets else ("xoá" if os.path.exists(full) else "không còn")
        print(f"{old}\n   → {new}   [file cũ: {state}]")
        if state == "xoá" and not a.dry_run:
            os.remove(full)
    print(f"{len(specs)} spec, {len(moves)} file đổi tên/thư mục")
