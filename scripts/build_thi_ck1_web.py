"""Dựng dữ liệu trang thi cuối kì (Website_on_tap/GK1/thi-cuoi-ki.html) từ đề + đáp án .docx.

Đầu ra:
  GK1/thi-ck1-data.js           chỉ danh sách lớp/học sinh + khối nào có đề (KHÔNG có câu hỏi, đáp án)
  (hình trong đề được nhúng dạng data URI vào thi-ck1-data.js để luôn hiện, không phụ thuộc thư mục)
  Website_on_tap/Google_Apps_Script_Thi_CK1.gs  dán vào Apps Script: câu hỏi, đáp án, hướng dẫn chấm.
    Đặt NGOÀI GK1 vì GK1 được đồng bộ công khai lên GitHub Pages. Trang thi chỉ nhận đề từ Apps Script
    khi giáo viên đã mở bài thi.

Chạy: python scripts/build_thi_ck1_web.py
Thêm khối mới (vd lớp 9): đặt De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_9.docx và Dap_an_Cuoi_ki_1_Tin_hoc_Lop_9.docx
vào đúng thư mục rồi thêm 9 vào GRADES.
"""
import base64, io, json, re, sys
from pathlib import Path
import docx
from docx.table import Table
from docx.text.paragraph import Paragraph
sys.path.insert(0, str(Path(__file__).resolve().parent))
from thi_ck1_ui import UI

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "Kiemtra_danhgia" / "Cuoi_ki_1_Tin_hoc"
WEB = ROOT / "Website_on_tap" / "GK1"
GRADES = [1, 2, 3, 4, 5, 6, 7, 8, 9]
IMAGES = {}  # tên hình -> data URI
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

def blocks(path):
    """Duyệt thân tài liệu theo thứ tự: ('p', text, [ảnh bytes]) hoặc ('row', [ô])."""
    d = docx.Document(path)
    for el in d.element.body:
        if el.tag.endswith("}p"):
            imgs = []
            for blip in el.xpath(".//a:blip"):
                rid = blip.get(NS_R + "embed")
                if rid and rid in d.part.related_parts:
                    part = d.part.related_parts[rid]
                    imgs.append((part.blob, Path(part.partname).suffix))
            yield ("p", Paragraph(el, d).text, imgs)
        elif el.tag.endswith("}tbl"):
            for r in Table(el, d).rows:
                cells, seen = [], set()
                for c in r.cells:
                    if id(c._tc) in seen:
                        continue
                    seen.add(id(c._tc))
                    cells.append(c.text.strip())
                yield ("row", cells, [])

OPT = re.compile(r"(?:^|\t|\s{2,})\s*([A-D])\.\s+")

def split_opts(line):
    parts = OPT.split(line.strip())
    # parts = ['', 'A', 'text', 'B', 'text', ...]
    return [(parts[i], parts[i + 1].strip()) for i in range(1, len(parts) - 1, 2)]

def shrink(blob, mime):
    """Thu nhỏ hình về rộng tối đa 1200px và chọn bản nhẹ nhất (giữ nguyên / JPEG q85) để trang tải nhanh."""
    from PIL import Image
    im = Image.open(io.BytesIO(blob))
    best = (len(blob), mime, blob)
    if im.width > 1200:
        im = im.resize((1200, round(im.height * 1200 / im.width)), Image.LANCZOS)
        b = io.BytesIO(); im.save(b, "PNG", optimize=True); best = min(best, (len(b.getvalue()), "image/png", b.getvalue()))
    b = io.BytesIO(); im.convert("RGB").save(b, "JPEG", quality=85, optimize=True)
    if len(b.getvalue()) < best[0] * 0.7:
        best = (len(b.getvalue()), "image/jpeg", b.getvalue())
    return f"data:{best[1]};base64," + base64.b64encode(best[2]).decode()

def parse_de(grade):
    path = SRC / "De_kiem_tra_Cuoi_ki_1" / f"De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_{grade}.docx"
    items, essays, section, cur = [], [], None, None
    meta = {"title": f"Tin học {grade}", "minutes": 45}
    img_n, pending_figs, last_fig = 0, [], None
    for kind, text, imgs in blocks(path):
        m = re.search(r"Thời gian làm bài:\s*(\d+)", " ".join(text) if kind == "row" else text)
        if m and section is None:
            meta["minutes"] = int(m.group(1))
        if kind != "p":
            continue
        t = text.strip()
        if t.startswith("PHẦN I."):
            section = "tn"; meta["tnHeading"] = t; continue
        if t.startswith("PHẦN II."):
            section = "tl"; meta["tlHeading"] = t; cur = None; continue
        if "HẾT" in t and t.startswith("-"):
            section = None; continue
        if section is None:
            continue
        for blob, ext in imgs:
            img_n += 1
            name = f"lop{grade}_{img_n}"
            mime = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif"}.get(ext.lower())
            assert mime, f"Lớp {grade}: hình {ext} trình duyệt không hiển thị được, đổi sang PNG/JPG trong Word"
            IMAGES[name] = shrink(blob, mime)
            fig = {"type": "fig", "src": name, "caption": ""}
            # Hình ở phần tự luận đi kèm câu tự luận ngay sau nó
            (items.append(fig) if section == "tn" else pending_figs.append(fig))
            last_fig = fig
            cur = None
        if not t:
            continue
        if last_fig and not last_fig["caption"] and t.startswith("Hình"):
            last_fig["caption"] = t; last_fig = None; continue
        last_fig = None
        if section == "tn":
            m = re.match(r"Câu\s+(\d+)\.\s*(.*)", t)
            if m:
                cur = {"type": "mc", "n": int(m.group(1)), "q": m.group(2).strip(), "opts": {}}
                items.append(cur); continue
            if cur is None:
                continue  # dòng hướng dẫn "Em hãy khoanh tròn..."
            opts = split_opts(text)
            if opts:
                cur["opts"].update(dict(opts))
            else:
                cur["q"] += "\n" + t
        else:
            m = re.match(r"Câu\s+(\d+)\s*\(([\d,]+)\s*điểm\)\s*[:.]?\s*(.*)", t)
            if m:
                cur = {"n": int(m.group(1)), "points": float(m.group(2).replace(",", ".")), "q": m.group(3).strip()}
                if pending_figs:
                    cur["figs"] = pending_figs; pending_figs = []
                essays.append(cur)
            elif cur is not None:
                cur["q"] += "\n" + t
    mcs = [i for i in items if i["type"] == "mc"]
    for q in mcs:
        assert sorted(q["opts"]) == list("ABCD"), (grade, q["n"], q["opts"].keys())
        q["opts"] = [q["opts"][k] for k in "ABCD"]
    assert [q["n"] for q in mcs] == list(range(1, len(mcs) + 1)), (grade, [q["n"] for q in mcs])
    assert not pending_figs, f"Lớp {grade}: hình cuối phần tự luận không gắn được vào câu nào"
    return meta, items, essays

def parse_dap_an(grade, n_mc, n_tl):
    path = SRC / "Dap_an_De_kiem_tra_Cuoi_ki_1" / f"Dap_an_Cuoi_ki_1_Tin_hoc_Lop_{grade}.docx"
    key, rubric, header = {}, {}, None
    for kind, cells, _ in blocks(path):
        if kind != "row":
            continue
        if all(re.fullmatch(r"Câu \d+", c) for c in cells) and cells:
            header = [int(c.split()[1]) for c in cells]; continue
        if header and len(cells) == len(header) and all(re.fullmatch(r"[A-D]", c) for c in cells):
            key.update(zip(header, cells)); header = None; continue
        m = re.match(r"Câu\s+(\d+)", cells[0]) if cells else None
        if m and len(cells) >= 2 and len(cells[1]) > 40:
            rubric[int(m.group(1))] = cells[1]
    assert sorted(key) == list(range(1, n_mc + 1)), (grade, sorted(key))
    assert sorted(rubric) == list(range(1, n_tl + 1)), (grade, sorted(rubric))
    return "".join(key[i] for i in range(1, n_mc + 1)), [rubric[i] for i in range(1, n_tl + 1)]

def rosters():
    s = (WEB / "on-tap-tin-hoc-hk1.html").read_text(encoding="utf-8")
    all_r = json.loads(re.search(r"const DEFAULT_ROSTERS=(\{.*?\});", s).group(1))
    classes = json.loads(re.search(r"const GRADE_CLASSES=(\{.*?\});", s).group(1))
    out = {}
    for g in GRADES:
        for c in classes.get(str(g), []):
            out[c] = all_r.get(c, [])
    return out, {str(g): classes.get(str(g), []) for g in GRADES}

def main():
    exams, keys, rubrics = {}, {}, {}
    for g in GRADES:
        de = SRC / "De_kiem_tra_Cuoi_ki_1" / f"De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_{g}.docx"
        if not de.exists():
            print(f"Lớp {g}: chưa có đề, bỏ qua"); continue
        meta, items, essays = parse_de(g)
        n_mc = sum(1 for i in items if i["type"] == "mc")
        key, rub = parse_dap_an(g, n_mc, len(essays))
        for e in essays:  # khung trả lời (ô chọn, ô từng ý) — xem scripts/thi_ck1_ui.py
            ui = UI.get(str(g), {}).get(e["n"])
            if ui: e["ui"] = ui
            if ui and ui.get("fig") and not e.get("figs"):  # hiện lại hình bảng tính ở phần trắc nghiệm
                e["figs"] = [f for f in items if f["type"] == "fig"][:1]
        exams[str(g)] = {**meta, "items": items, "essays": essays}
        keys[str(g)] = key
        rubrics[str(g)] = [{"n": e["n"], "points": e["points"], "q": e["q"], "rubric": r} for e, r in zip(essays, rub)]
        print(f"Lớp {g}: {n_mc} câu TN, {len(essays)} câu TL, {sum(1 for i in items if i['type']=='fig')} hình, đáp án {key}")
    ros, gc = rosters()
    data = {"exams": {g: {"title": e["title"], "minutes": e["minutes"]} for g, e in exams.items()},
            "rosters": ros, "gradeClasses": gc, "images": IMAGES}
    (WEB / "thi-ck1-data.js").write_text(
        "// Tự sinh bởi scripts/build_thi_ck1_web.py — không sửa tay. KHÔNG chứa câu hỏi, đáp án.\n"
        "window.THI_CK1=" + json.dumps(data, ensure_ascii=False, indent=1) + ";\n", encoding="utf-8")
    tpl = (ROOT / "scripts" / "thi_ck1_apps_script.template.gs").read_text(encoding="utf-8")
    gs = tpl.replace("/*__ANSWER_KEYS__*/{}", json.dumps(keys, ensure_ascii=False)) \
            .replace("/*__RUBRICS__*/{}", json.dumps(rubrics, ensure_ascii=False, indent=1)) \
            .replace("/*__EXAMS__*/{}", json.dumps(exams, ensure_ascii=False)) \
            .replace("/*__CLASSES__*/[]", json.dumps([c for g in exams for c in gc.get(g, [])]))
    (WEB.parent / "Google_Apps_Script_Thi_CK1.gs").write_text(gs, encoding="utf-8")
    print("Đã ghi thi-ck1-data.js và Google_Apps_Script_Thi_CK1.gs")

if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
