"""Tra mô tả Năng lực số (TT 02/2025 – CV 3456) theo thành tố và lớp, từ cv3456_full_data.json.

    python scripts/khbd/nls_lookup.py --list                 # liệt kê thành tố
    python scripts/khbd/nls_lookup.py --code 3.1 --grade 7   # mô tả đúng bậc của lớp 7

Dữ liệu chia mô tả theo dải lớp: L1-3 (Bậc 1), L4-5 (Bậc 2), L6-7 (Bậc 3), L8-9 (Bậc 4).
"""
import argparse, json, os, sys

DATA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".agents", "skills", "tao-khbd", "references", "cv3456_full_data.json")
BANDS = [("L1-3", 1, 3, 1), ("L4-5", 4, 5, 2), ("L6-7", 6, 7, 3), ("L8-9", 8, 9, 4)]


def band(grade):
    g = 1 if str(grade).upper().startswith("T") else int(grade)   # Tiền TH dùng dải L1-3
    for key, lo, hi, bac in BANDS:
        if lo <= g <= hi:
            return key, bac
    raise ValueError(grade)


def load():
    return json.load(open(DATA, encoding="utf-8"))


def lookup(code, grade, data=None):
    """→ {'code','name','mien','bac','descriptors':[...]} cho thành tố code ở lớp grade."""
    data = data or load()
    key = next((k for k in data if k.split(" ", 1)[0].rstrip(".") == code), None)
    if not key:
        raise KeyError(f"Không có thành tố {code}")
    e = data[key]
    bkey, bac = band(grade)
    lines = [l.strip(" -,.") for l in e["descriptors"][bkey].splitlines() if l.strip(" -,.")]
    return {"code": code, "name": key.split(" ", 1)[1].strip(), "mien": e["mien"], "bac": bac, "descriptors": lines}


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--code")
    ap.add_argument("--grade")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    if a.list or not a.code:
        for k, v in load().items():
            print(f"{k}  [{v['mien']}]")
        sys.exit()
    print(json.dumps(lookup(a.code, a.grade), ensure_ascii=False, indent=1))
