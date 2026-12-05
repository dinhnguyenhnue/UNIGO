"""Kiểm định KHBD: nội dung (spec) + trình bày (docx). Trả về mã lỗi ≠ 0 nếu có lỗi nghiêm trọng.

    python scripts/khbd/check_khbd.py scripts/khbd/specs/lop7/*.json

Nội dung:
- Đủ 4 hoạt động; mỗi hoạt động có mục tiêu ≠ nội dung, có tham chiếu trang SGK (lớp 3–8),
  Hoạt động 2 có hình SGK và có "Chốt kiến thức"; có phân hoá (Mức cơ bản / Mức nâng cao).
- Mọi năng lực/phẩm chất gắn hoạt động hợp lệ; tổng thời lượng = thời lượng tiết.
- Không câu năng lực/phẩm chất nào trùng với tiết khác cùng khối (đọc mọi spec cùng thư mục).
- Không dùng câu khuôn mẫu đã thấy ở bộ KHBD cũ (danh sách BOILERPLATE).
Trình bày (file docx đã xuất):
- Header còn logo; toàn bộ chữ Times New Roman; cỡ 13 (cho phép 14 ở tiêu đề TH, 12 ở chú thích hình).
- Bảng đầu bài & bảng chữ ký không viền; bảng hoạt động có viền đơn; ≥ 1 hình trong bài.
"""
import glob, json, os, re, sys
from docx import Document
from docx.oxml.ns import qn

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))  # gốc repo (chạy được cả trong worktree)
BOILERPLATE = [
    "GV chiếu hình ảnh/video tình huống dẫn nhập", "Hiểu rõ các nguyên lý", "Theo các em, làm thế nào để giải quyết vấn đề",
    "pending_NLS", "(BẮT BUỘC)", "Tâm thế sẵn sàng", "Nắm vững trình tự các bước", "Chưa gán mã",
    "Khai thác thông tin số, dữ liệu đa phương tiện an toàn phục vụ bài học",
]


def norm(t):
    return re.sub(r"\s+", " ", t).strip(" .").lower()


def check_spec(path, all_specs):
    s = json.load(open(path, encoding="utf-8"))
    errs, warns = [], []
    acts = s["activities"]
    if len(acts) != 4:
        errs.append(f"cần 4 hoạt động, có {len(acts)}")
    if sum(a["minutes"] for a in acts) != s.get("duration", 45):
        errs.append(f"tổng thời lượng {sum(a['minutes'] for a in acts)} ≠ {s.get('duration')}")
    # Tiết ôn tập / tổng kết (kind = on_tap | tong_ket) không có trang SGK mới: không bắt buộc hình ở HĐ2.
    has_sgk = str(s["grade"]).isdigit() and 3 <= int(s["grade"]) <= 8 and s.get("kind", "bai_hoc") == "bai_hoc"
    for n, a in enumerate(acts, 1):
        if norm(a["muc_tieu"]) == norm(a["noi_dung"]):
            errs.append(f"HĐ{n}: mục tiêu trùng nội dung")
        blob = json.dumps(a, ensure_ascii=False)
        if has_sgk and not re.search(r"(SGK|trang|tr\.)\s*\d", blob):
            warns.append(f"HĐ{n}: chưa ghi trang SGK")
        for b in BOILERPLATE:
            if b.lower() in blob.lower():
                errs.append(f"HĐ{n}: câu khuôn mẫu “{b}”")
    is_thcs = str(s["grade"]).isdigit() and int(s["grade"]) >= 6
    if is_thcs and re.search(r"rubric|mục IV", json.dumps(acts, ensure_ascii=False), re.I):
        errs.append("THCS không có mục Rubric/mục IV (mẫu Phụ lục IV CV 5512) nhưng hoạt động vẫn nhắc tới")
    if has_sgk and not any("fig" in json.dumps(st, ensure_ascii=False) for st in acts[1]["steps"]):
        errs.append("HĐ2: chưa có hình SGK")
    if not any("Chốt kiến thức" in l for l in acts[1]["ket_qua"] if isinstance(l, str)):
        errs.append("HĐ2: thiếu Chốt kiến thức")
    if not re.search(r"Mức cơ bản", json.dumps(acts, ensure_ascii=False)) or not re.search(r"Mức nâng cao", json.dumps(acts, ensure_ascii=False)):
        warns.append("chưa có phân hoá Mức cơ bản / Mức nâng cao")
    items = s["nl_dac_thu"] + s["nls"] + s["nl_chung"] + s["pham_chat"] + s.get("nl_ai", [])
    for it in items:
        bad = [a for a in it["acts"] if a not in range(1, len(acts) + 1)]
        if bad or not it["acts"]:
            errs.append(f"năng lực “{it['text'][:40]}…” gắn hoạt động không hợp lệ {it['acts']}")
    # trùng lặp với tiết khác cùng khối
    mine = {norm(it["text"]) for it in items}
    for other, os_ in all_specs.items():
        if other == path or os_["grade"] != s["grade"]:
            continue
        theirs = {norm(it["text"]) for it in os_["nl_dac_thu"] + os_["nls"] + os_["nl_chung"] + os_["pham_chat"] + os_.get("nl_ai", [])}
        dup = mine & theirs
        if dup:
            errs.append(f"{len(dup)} câu năng lực trùng với {os.path.basename(other)}")
    pairs = [(it["code"], it.get("desc", 0)) for it in s["nls"]]
    for other, os_ in all_specs.items():
        if other != path and os_["grade"] == s["grade"] and os_["lesson_no"] == s["lesson_no"]:
            same = set(pairs) & {(it["code"], it.get("desc", 0)) for it in os_["nls"]}
            if same:
                warns.append(f"NLS {same} lặp với tiết cùng bài {os.path.basename(other)}")
    return s, errs, warns


def check_docx(path, level, kind="bai_hoc"):
    errs, warns = [], []
    d = Document(path)
    if not list(d.sections[0].header._element.iter(qn("w:drawing"))):
        errs.append("header mất logo")
    bad_font, bad_size = 0, set()
    for r in d.element.body.iter(qn("w:r")):
        if not "".join(t.text or "" for t in r.iter(qn("w:t"))).strip():
            continue
        rpr = r.find(qn("w:rPr"))
        rf = rpr.find(qn("w:rFonts")) if rpr is not None else None
        if rf is None or rf.get(qn("w:ascii")) != "Times New Roman":
            bad_font += 1
        sz = rpr.find(qn("w:sz")) if rpr is not None else None
        v = int(sz.get(qn("w:val"))) / 2 if sz is not None else None
        if v not in (13, 12, 14):
            bad_size.add(v)
    if bad_font:
        errs.append(f"{bad_font} đoạn chữ không phải Times New Roman")
    if bad_size:
        errs.append(f"cỡ chữ lạ: {bad_size}")
    tables = d.tables

    def border(t):
        b = t._tbl.tblPr.find(qn("w:tblBorders"))
        return None if b is None else b.find(qn("w:top")).get(qn("w:val"))
    if border(tables[0]) != "nil":
        errs.append("bảng thông tin đầu bài phải không viền")
    if border(tables[-1]) != "nil":
        errs.append("bảng chữ ký phải không viền")
    for t in tables[1:-1]:
        if border(t) != "single":
            errs.append("bảng nội dung thiếu viền"); break
    n_img = len(list(d.element.body.iter(qn("w:drawing"))))
    if n_img == 0 and kind == "bai_hoc":
        errs.append("không có hình nào trong bài")
    return errs, warns, n_img


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    paths = [p for a in sys.argv[1:] for p in glob.glob(a)]
    # đọc mọi spec cùng thư mục để so trùng lặp
    pool = {}
    for p in {os.path.dirname(p) for p in paths}:
        for q in glob.glob(os.path.join(p, "*.json")):
            pool[q] = json.load(open(q, encoding="utf-8"))
    total = 0
    for p in paths:
        s, e1, w1 = check_spec(p, pool)
        level = "TH" if int(str(s["grade"]).replace("TT", "0")) <= 5 else "THCS"
        out = os.path.join(ROOT, s["output"])
        # Lớp 1, 2, Tiền TH không có SGK → không bắt buộc hình (kind "khong_sgk" bỏ yêu cầu hình trong docx)
        no_sgk = not (str(s["grade"]).isdigit() and 3 <= int(s["grade"]) <= 8)
        kind = "khong_sgk" if no_sgk else s.get("kind", "bai_hoc")
        e2, w2, n = check_docx(out, level, kind) if os.path.exists(out) else (["chưa xuất file docx"], [], 0)
        errs, warns = e1 + e2, w1 + w2
        total += len(errs)
        print(f"{'ĐẠT ' if not errs else 'LỖI '} {os.path.basename(p)}  ({n} hình)")
        for e in errs: print("   ✗", e)
        for w in warns: print("   !", w)
    sys.exit(1 if total else 0)
