"""Đo câu lặp giữa các spec cùng khối (phát hiện nội dung rập khuôn sinh hàng loạt).

    python scripts/khbd/dup_lines.py scripts/khbd/specs/lop8

In: tổng số dòng nội dung, số dòng xuất hiện ở ≥ 3 spec, và các dòng lặp nhiều nhất.
"""
import collections, glob, json, os, re, sys


def lines_of(s):
    out = []
    for a in s["activities"]:
        for k in ("muc_tieu", "noi_dung", "san_pham", "danh_gia"):
            out.append(a[k])
        for st in a["steps"]:
            out += [l for l in st["lines"] if isinstance(l, str)]
        out += [l for l in a["ket_qua"] if isinstance(l, str)]
    for k in ("nl_dac_thu", "nls", "nl_chung", "pham_chat"):
        out += [it["text"] for it in s[k]]
    return [re.sub(r"\s+", " ", l).strip(" -.").lower() for l in out if len(l) > 30]


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    d = sys.argv[1]
    specs = {os.path.basename(p): json.load(open(p, encoding="utf-8")) for p in glob.glob(os.path.join(d, "*.json"))}
    cnt = collections.Counter()
    total = 0
    for s in specs.values():
        ls = set(lines_of(s)); total += len(ls); cnt.update(ls)
    rep = {l: n for l, n in cnt.items() if n >= 3}
    print(f"{d}: {len(specs)} spec, {total} dòng nội dung, {sum(rep.values())} dòng nằm trong nhóm lặp ≥3 spec ({100 * sum(rep.values()) / max(total, 1):.1f}%)")
    for l, n in sorted(rep.items(), key=lambda x: -x[1])[:6]:
        print(f"  x{n}: {l[:120]}")
