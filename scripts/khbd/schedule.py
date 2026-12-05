"""Lịch dạy Tin học theo Lịch báo giảng (nguồn chuẩn: scripts/generate_lbg.py).

Xuất từng tiết Tin học của mỗi lớp: tuần, thứ, ngày dạy, ngày soạn (thứ Bảy tuần trước),
số tiết PPCT và tên bài. Dùng làm đầu vào cho pipeline KHBD.

    python scripts/khbd/schedule.py --out data.json          # toàn bộ năm
    python scripts/khbd/schedule.py --class 7A1 --week 20     # in nhanh một tuần
"""
import argparse, json, os, sys
from datetime import timedelta

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import generate_lbg as lbg  # noqa: E402

THU = {0: "Thứ Hai", 1: "Thứ Ba", 2: "Thứ Tư", 3: "Thứ Năm", 4: "Thứ Sáu"}


def tin_schedule(max_week=35):
    """Trả về {lớp: [ {week, day, date, prep_date, ppct, lesson}, ... ]} theo thứ tự thời gian."""
    slots = lbg.build_sequential_schedule(max_week)
    out = {}
    for (w, is_sang, day_idx, tiet), (ppct, mon_lbl, lop, lesson, dd) in slots.items():
        if not ppct or "Phòng Tin học" not in (dd or ""):
            continue  # chỉ giữ tiết Tin học (Robotics dùng Bộ Kit)
        start, _ = lbg.week_dates(w)
        d = start + timedelta(days=day_idx)
        prep = start - timedelta(days=2)  # thứ Bảy tuần trước
        out.setdefault(lop.strip(), []).append({
            "week": w, "day": THU[day_idx], "session": "Sáng" if is_sang else "Chiều", "tiet_tkb": tiet,
            "date": d.strftime("%d/%m/%Y"), "prep_date": prep.strftime("%d/%m/%Y"),
            "ppct": int(ppct), "lesson": lesson,
        })
    for lop in out:
        out[lop].sort(key=lambda s: (s["week"], list(THU.values()).index(s["day"]), s["session"] != "Sáng", s["tiet_tkb"]))
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out")
    ap.add_argument("--class", dest="lop")
    ap.add_argument("--week", type=int)
    a = ap.parse_args()
    data = tin_schedule()
    if a.out:
        json.dump(data, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    rows = [(lop, s) for lop, ss in data.items() for s in ss
            if (not a.lop or lop == a.lop) and (not a.week or s["week"] == a.week)]
    sys.stdout.reconfigure(encoding="utf-8")
    for lop, s in rows[:200]:
        print(f'{lop:5} T{s["week"]:02} {s["day"]:8} {s["date"]}  PPCT {s["ppct"]:>2}  {s["lesson"]}')
