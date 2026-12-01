"""Xuất KHBD Tin học (.docx) từ file nội dung (spec JSON) theo đúng mẫu UNIGO.

    python scripts/khbd/render_khbd.py scripts/khbd/specs/lop7/L7_B09_T1.json [--out file.docx]

Nội dung (mục tiêu, năng lực, hoạt động, hình SGK...) nằm trong spec; file này chỉ lo trình bày:
- Mẫu: TH = Khung_KHBD_Tieu_hoc_UNIGO.docx, THCS = PL4-Khung kế hoạch bài dạy (THCS).docx
  (giữ nguyên header có logo, footer, khổ giấy; dựng lại toàn bộ phần thân).
- Times New Roman 13pt, giãn dòng 1.15, cách sau 3pt, căn đều; thụt lề theo luật cấp học.
- Bảng thông tin đầu bài & bảng chữ ký: không viền. Bảng hoạt động, ma trận, rubric: viền đơn.
- Năng lực số: lấy đúng mô tả theo bậc từ CV 3456 (nls_lookup.py), ghép với biểu hiện trong bài.
Trong văn bản: **đậm**, *nghiêng*. Một dòng dạng {"fig": "9.2"} chèn hình khai báo trong spec["figures"].
"""
import argparse, json, os, re, sys
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, Emu

sys.path.insert(0, os.path.dirname(__file__))
import nls_lookup  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))  # gốc repo (chạy được cả trong worktree)
TPL = {
    "TH": os.path.join(ROOT, r"Hệ thống mẫu văn bản\Khung_KHBD_Tieu_hoc_UNIGO.docx"),
    "THCS": os.path.join(ROOT, r"Hệ thống mẫu văn bản\PL4-Khung kế hoạch bài dạy (THCS).docx"),
}
MARGINS = {"TH": (3.0, 2.0, 2.0, 2.0), "THCS": (2.54, 1.27, 1.27, 1.27)}   # trái, phải, trên, dưới (cm)
INDENT = {"TH": (457200, 450215), "THCS": (180340, 360045)}                # cấp 1, cấp 2 (EMU)
BULLET_LEFT = 540000
ROMAN = {1: "I", 2: "II", 3: "III", 4: "IV", 5: "V", 6: "VI"}
NL_NAMES = {
    "NLa": "Sử dụng và quản lí các phương tiện công nghệ thông tin và truyền thông",
    "NLb": "Ứng xử phù hợp trong môi trường số",
    "NLc": "Giải quyết vấn đề với sự hỗ trợ của công nghệ thông tin và truyền thông",
    "NLd": "Ứng dụng công nghệ thông tin và truyền thông trong học và tự học",
    "NLe": "Hợp tác trong môi trường số",
}
ACT_TITLES = {
    "TH": ["Khởi động", "Hình thành kiến thức mới", "Luyện tập", "Vận dụng"],
    "THCS": ["Khởi động (Xác định vấn đề/nhiệm vụ học tập/Mở đầu)", "Hình thành kiến thức mới/giải quyết vấn đề",
             "Luyện tập", "Vận dụng"],
}


# ---------------------------------------------------------------- low-level formatting
def font(run, size=13, bold=None, italic=None):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    rpr = run._r.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(k), "Times New Roman")
    if bold is not None: run.bold = bold
    if italic is not None: run.italic = italic


def fmt(p, align="justify", first=0, left=0, after=3, line=1.15):
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_after = Pt(after)
    pf.space_before = Pt(0)
    pf.first_line_indent = Emu(first) if first else None
    pf.left_indent = Emu(left) if left else None
    p.alignment = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "left": WD_ALIGN_PARAGRAPH.LEFT}[align]


TOKEN = re.compile(r"(\*\*.+?\*\*|\*.+?\*)")


def write(p, text, size=13, bold=False, italic=False):
    """Ghi text có **đậm** / *nghiêng* vào đoạn p."""
    for part in TOKEN.split(str(text)):
        if not part:
            continue
        b, i = bold, italic
        if part.startswith("**") and part.endswith("**"):
            part, b = part[2:-2], True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            part, i = part[1:-1], True
        font(p.add_run(part), size, b, i)
    return p


def para(doc, text="", bold=False, italic=False, size=13, **kw):
    p = doc.add_paragraph()
    fmt(p, **kw)
    return write(p, text, size, bold, italic)


def labeled(doc, label, text, first=0):
    """'a) Mục tiêu:' in đậm nghiêng + nội dung thường."""
    p = doc.add_paragraph(); fmt(p, first=first)
    font(p.add_run(label + " "), 13, True, True)
    write(p, text)
    return p


def borders(table, kind):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    b = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{side}")
        if kind == "single":
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4"); e.set(qn("w:space"), "0"); e.set(qn("w:color"), "000000")
        else:
            e.set(qn("w:val"), "nil")
        b.append(e)
    tblPr.append(b)


def widths(table, cms):
    table.autofit = False
    tbl = table._tbl
    grid = tbl.tblGrid
    for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
        if i < len(cms):
            gc.set(qn("w:w"), str(int(cms[i] * 567)))
    for row in table.rows:
        for i, c in enumerate(row.cells):
            if i < len(cms):
                c.width = Cm(cms[i])


def cell_lines(cell, lines, figures, bold=False, align="justify", fig_width=None):
    """Điền danh sách dòng vào ô. Dòng có thể là str hoặc {'fig': key} hoặc {'h': tiêu đề bước}."""
    cell.paragraphs[0]._p.getparent().remove(cell.paragraphs[0]._p)
    for ln in lines:
        p = cell.add_paragraph(); fmt(p, align=align)
        if isinstance(ln, dict) and "fig" in ln:
            add_figure(p, figures[ln["fig"]], ln.get("width_cm") or fig_width)
        elif isinstance(ln, dict) and "h" in ln:
            write(p, ln["h"], bold=True, italic=True)
        else:
            write(p, ln, bold=bold)
    if not cell.paragraphs:
        fmt(cell.add_paragraph())


def add_figure(p, fig, width_cm=None):
    fmt(p, align="center", after=2)
    run = p.add_run()
    run.add_picture(fig["file"], width=Cm(width_cm or fig.get("width_cm", 9)))
    cap = p._p.getparent()
    c = OxmlElement("w:p")
    p._p.addnext(c)
    from docx.text.paragraph import Paragraph
    cp = Paragraph(c, p._parent)
    fmt(cp, align="center")
    write(cp, fig["caption"], size=12, italic=True)


# ---------------------------------------------------------------- document parts
def clear_body(doc):
    body = doc.element.body
    for child in list(body):
        if not child.tag.endswith("sectPr"):
            body.remove(child)


def info_table(doc, s, level):
    t = doc.add_table(rows=3, cols=2)
    borders(t, "nil")
    widths(t, [9.0, 8.0] if level == "TH" else [9.5, 8.5])
    to = "Tổ chuyên môn Tiểu học" if level == "TH" else "Tổ chuyên môn THCS"
    if s.get("teach_dates") and len(s["teach_dates"]) > 1:   # nhiều lớp cùng khối dạy khác ngày
        day = "; ".join(f"{d} ({lop})" for lop, d in sorted(s["teach_dates"].items(), key=lambda kv: kv[1][6:] + kv[1][3:5] + kv[1][:2]))
    else:
        day = s.get("teach_date") or next(iter(s["teach_dates"].values()))
    cells = [("Trường: Tiểu học và THCS UNIGO", f"Ngày soạn: {s['prep_date']}"),
             (f"GV: {s.get('teacher', 'Đậu Đình Nguyên')}", f"Ngày dạy: {day}"),
             (f"Tổ: {to}", f"Lớp: {', '.join(s['classes'])}")]
    for r, (a, b) in enumerate(cells):
        for c, txt in enumerate((a, b)):
            cell = t.rows[r].cells[c]
            p = cell.paragraphs[0]; fmt(p, align="left")
            write(p, txt, bold=(r == 0))


def title_block(doc, s, level):
    tiet = f" (TIẾT {s['tiet_in_lesson']})" if s.get("tiet_total", 1) > 1 else ""
    if s.get("kind", "bai_hoc") == "bai_hoc":
        name = f"BÀI {s['lesson_no']}. {s['lesson_title'].upper()}{tiet}"
    else:   # tiết ôn tập / tổng kết: không thêm chữ "BÀI" và số bài
        no = str(s.get("lesson_no", "")).strip()
        title = s["lesson_title"].upper()
        name = title if not no or no.upper() in title or no[:1].isdigit() else f"{no.upper()}: {title}"
    if level == "TH":
        para(doc, f"KẾ HOẠCH DẠY HỌC MÔN {s.get('subject', 'Tin học').upper()}", bold=True, size=14, align="center")
        if s.get("topic"):
            para(doc, s["topic"].upper(), bold=True, align="center")
        para(doc, f"{name} (Tiết: {s['ppct']} theo PPCT)", bold=True, align="center", after=6)
    else:
        para(doc, f"TÊN BÀI DẠY: {name}", bold=True, align="center")
        para(doc, f"Môn học: {s.get('subject', 'Tin học')}", bold=True, italic=True, align="center")
        para(doc, f"Thời lượng: 1 tiết ({s.get('duration', 45)} phút)", bold=True, italic=True, align="center")
        para(doc, f"Tiết theo PPCT: {s['ppct']}", bold=True, align="center", after=6)


def acts_note(acts):
    if not acts:
        return ""
    return " (Đạt được thông qua " + ", ".join(f"Hoạt động {a}" for a in acts) + ")"


def nls_line(item, grade):
    info = nls_lookup.lookup(item["code"], grade)
    mien_no, mien_name = info["mien"].split(". ", 1)
    desc = info["descriptors"][item.get("desc", 0)]
    return (f"- Miền {ROMAN[int(mien_no)]}. {mien_name} (thành tố {info['code']}. {info['name']} – Bậc {info['bac']}): "
            f"{desc}. *Biểu hiện trong bài:* {item['text'].rstrip('.')}.{acts_note(item['acts'])}.")


def objectives(doc, s, level):
    l1, l2 = INDENT[level]
    grade = s["grade"]
    if level == "TH":
        para(doc, "I. YÊU CẦU CẦN ĐẠT", bold=True)
        para(doc, "- Sau bài học này em sẽ:", first=l1)
        for y in s["yccd"]:
            para(doc, f"+ {y}", left=BULLET_LEFT)
    else:
        para(doc, "I. Mục tiêu", bold=True)
    para(doc, "1. Kiến thức:", bold=True, first=l1)
    for k in s["knowledge"]:
        para(doc, f"- {k}", left=BULLET_LEFT)
    para(doc, "2. Năng lực:", bold=True, first=l1)
    para(doc, "2.1. Năng lực đặc thù (Tin học):", bold=True, first=l2)
    for it in s["nl_dac_thu"]:
        para(doc, f"- {it['code']} ({NL_NAMES[it['code']]}): {it['text'].rstrip('.')}.{acts_note(it['acts'])}.", left=BULLET_LEFT)
    para(doc, "2.2. Năng lực số (Thông tư 02/2025/TT-BGDĐT – CV 3456):", bold=True, first=l2)
    for it in s["nls"]:
        para(doc, nls_line(it, grade), left=BULLET_LEFT)
    para(doc, "2.3. Năng lực chung:", bold=True, first=l2)
    for it in s["nl_chung"]:
        para(doc, f"- {it['name']}: {it['text'].rstrip('.')}.{acts_note(it['acts'])}.", left=BULLET_LEFT)
    if s.get("nl_ai"):
        para(doc, "2.4. Năng lực trí tuệ nhân tạo (QĐ 2422/QĐ-BGDĐT):", bold=True, first=l2)
        for it in s["nl_ai"]:
            para(doc, f"- {it['code']}: {it['text'].rstrip('.')}.{acts_note(it['acts'])}.", left=BULLET_LEFT)
    para(doc, "3. Phẩm chất:", bold=True, first=l1)
    for it in s["pham_chat"]:
        para(doc, f"- {it['name']}: {it['text'].rstrip('.')}.{acts_note(it['acts'])}.", left=BULLET_LEFT)
    # Không có "Ma trận kết nối Mục tiêu – Hoạt động – Sản phẩm – Phương pháp đánh giá":
    # mẫu công văn (Phụ lục IV CV 5512) không có mục này (yêu cầu của GV, 12/2026).


def competencies_by_act(s):
    """{số HĐ: [mã năng lực đạt được]} để lập ma trận từ chính dữ liệu bài."""
    out = {}
    for it in s["nl_dac_thu"]:
        for a in it["acts"]: out.setdefault(a, []).append(it["code"])
    for it in s["nls"]:
        for a in it["acts"]: out.setdefault(a, []).append(f"NLS {it['code']}")
    for it in s["nl_chung"]:
        for a in it["acts"]: out.setdefault(a, []).append(it["name"])
    for it in s.get("nl_ai", []):
        for a in it["acts"]: out.setdefault(a, []).append(f"AI {it['code']}")
    for it in s["pham_chat"]:
        for a in it["acts"]: out.setdefault(a, []).append(it["name"])
    return out


def matrix(doc, s, level, l1):
    para(doc, "4. Ma trận kết nối Mục tiêu – Hoạt động – Sản phẩm – Phương pháp đánh giá:", bold=True, first=l1)
    t = doc.add_table(rows=1, cols=4)
    borders(t, "single")
    widths(t, [3.4, 5.0, 4.3, 4.3] if level == "TH" else [3.6, 5.4, 4.6, 4.6])
    for i, h in enumerate(["Hoạt động", "Mục tiêu & năng lực trọng tâm", "Sản phẩm học tập", "Phương pháp & công cụ đánh giá"]):
        cell_lines(t.rows[0].cells[i], [f"**{h}**"], {}, align="center")
    comp = competencies_by_act(s)
    for n, a in enumerate(s["activities"], 1):
        r = t.add_row().cells
        cell_lines(r[0], [f"**Hoạt động {n}. {ACT_TITLES['TH'][n - 1]}** ({a['minutes']} phút)"], {}, align="left")
        cell_lines(r[1], [a["muc_tieu"], "*" + "; ".join(comp.get(n, [])) + "*"], {}, align="left")
        cell_lines(r[2], [a["san_pham"]], {}, align="left")
        cell_lines(r[3], [a["danh_gia"]], {}, align="left")


def equipment(doc, s, level):
    l1 = INDENT[level][0]
    if level == "TH":
        para(doc, "II. THIẾT BỊ DẠY HỌC VÀ HỌC LIỆU", bold=True)
        para(doc, "1. Đối với giáo viên:", bold=True, first=l1)
        for x in s["equipment"]["gv"]: para(doc, f"- {x}", left=BULLET_LEFT)
        para(doc, "2. Đối với học sinh:", bold=True, first=l1)
        for x in s["equipment"]["hs"]: para(doc, f"- {x}", left=BULLET_LEFT)
        para(doc, "III. PHƯƠNG PHÁP VÀ KĨ THUẬT DẠY HỌC CHỦ ĐẠO", bold=True)
        for x in s["methods"]: para(doc, f"- {x}", left=BULLET_LEFT)
    else:
        para(doc, "II. Thiết bị dạy học và học liệu:", bold=True)
        para(doc, "1. Thiết bị:", bold=True, first=l1)
        for x in s["equipment"]["gv"]: para(doc, f"- {x}", left=BULLET_LEFT)
        para(doc, "2. Học liệu:", bold=True, first=l1)
        for x in s["equipment"]["hs"]: para(doc, f"- {x}", left=BULLET_LEFT)
        if s.get("methods"):
            para(doc, "3. Phương pháp và kĩ thuật dạy học chủ đạo:", bold=True, first=l1)
            for x in s["methods"]: para(doc, f"- {x}", left=BULLET_LEFT)


def activities(doc, s, level, figures):
    l1 = INDENT[level][0]
    para(doc, "IV. TIẾN TRÌNH DẠY HỌC" if level == "TH" else "III. Tiến trình dạy học", bold=True)
    col = [8.6, 8.4] if level == "TH" else [9.8, 8.2]
    for n, a in enumerate(s["activities"], 1):
        head = f"Hoạt động {n}. {ACT_TITLES[level][n - 1]} ({a['minutes']} phút)"
        para(doc, head if level == "TH" else f"{n}. {head}", bold=True, first=0 if level == "TH" else 0)
        labeled(doc, "a) Mục tiêu:", a["muc_tieu"], first=l1)
        labeled(doc, "b) Nội dung:", a["noi_dung"], first=l1)
        labeled(doc, "c) Sản phẩm:", a["san_pham"], first=l1)
        labeled(doc, "d) Tổ chức thực hiện:", "", first=l1)
        t = doc.add_table(rows=2, cols=2)
        borders(t, "single")
        widths(t, col)
        cell_lines(t.rows[0].cells[0], ["**HOẠT ĐỘNG CỦA GV – HS**"], {}, align="center")
        cell_lines(t.rows[0].cells[1], ["**KẾT QUẢ CẦN ĐẠT**"], {}, align="center")
        left = []
        for st in a["steps"]:
            left.append({"h": st["name"]})
            left += st["lines"]
        cell_lines(t.rows[1].cells[0], left, figures, align="left", fig_width=col[0] - 0.6)
        cell_lines(t.rows[1].cells[1], a["ket_qua"], figures, align="left", fig_width=col[1] - 0.6)
        labeled(doc, "e) Đánh giá kết quả hoạt động:", a["danh_gia"], first=l1)


def rubric_and_sign(doc, s, level):
    l1 = INDENT[level][0]
    # Rubric chỉ có ở Tiểu học (mục V trong mẫu của trường). THCS theo mẫu công văn (Phụ lục IV CV 5512):
    # sau Tiến trình dạy học là Rút kinh nghiệm và chữ ký, không có mục đánh giá riêng (GV yêu cầu 12/2026).
    if level == "TH" and s.get("rubric"):
        para(doc, "V. ĐÁNH GIÁ VÀ ĐIỀU CHỈNH SAU BÀI DẠY", bold=True)
        para(doc, "1. Bảng tiêu chí đánh giá theo mức độ (Rubric):", bold=True, first=l1)
        t = doc.add_table(rows=1, cols=4)
        borders(t, "single")
        widths(t, [4.0, 4.4, 4.3, 4.3])
        for i, h in enumerate(["Tiêu chí", "Hoàn thành tốt (T)", "Hoàn thành (H)", "Cần cố gắng (C)"]):
            cell_lines(t.rows[0].cells[i], [f"**{h}**"], {}, align="center")
        for r in s["rubric"]:
            c = t.add_row().cells
            for i, k in enumerate(("tieu_chi", "T", "H", "C")):
                cell_lines(c[i], [f"**{r[k]}**" if k == "tieu_chi" else r[k]], {}, align="left")
    para(doc, "RÚT KINH NGHIỆM SAU BÀI DẠY:", bold=True)
    for _ in range(2):
        para(doc, "." * 128, align="left")
    sig = doc.add_table(rows=3, cols=3)
    borders(sig, "nil")
    widths(sig, [5.7, 5.7, 5.7] if level == "TH" else [6.0, 6.0, 6.0])
    rows = [("DUYỆT CỦA BGH", "DUYỆT CỦA TỔ CM", "NGƯỜI SOẠN"),
            ("(Ký, ghi rõ họ tên)",) * 3,
            ("", "", s.get("teacher", "Đậu Đình Nguyên"))]
    for r, vals in enumerate(rows):
        for c, v in enumerate(vals):
            cell = sig.rows[r].cells[c]
            p = cell.paragraphs[0]; fmt(p, align="center")
            if r == 2:
                for _ in range(3):
                    p = cell.add_paragraph(); fmt(p, align="center")
            write(p, v, bold=(r != 1 and bool(v)), italic=(r == 1))


def render(spec_path, out=None):
    s = json.load(open(spec_path, encoding="utf-8"))
    level = "TH" if s["grade"] in ("TT", 1, 2, 3, 4, 5) or str(s["grade"]).startswith("T") else "THCS"
    base = os.path.dirname(os.path.abspath(spec_path))
    figures = {}
    src = dict(s.get("figures", {}))
    if s.get("figures_from"):
        src = {**json.load(open(os.path.join(ROOT, s["figures_from"]), encoding="utf-8")), **src}
    for k, f in src.items():
        path = f["file"] if os.path.isabs(f["file"]) else os.path.join(ROOT, f["file"])
        figures[k] = {**f, "file": path}
    doc = Document(TPL[level])
    clear_body(doc)
    sec = doc.sections[0]
    l, r, t, b = MARGINS[level]
    sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = Cm(l), Cm(r), Cm(t), Cm(b)
    info_table(doc, s, level)
    title_block(doc, s, level)
    objectives(doc, s, level)
    equipment(doc, s, level)
    activities(doc, s, level, figures)
    rubric_and_sign(doc, s, level)
    out = out or os.path.join(ROOT, s["output"])
    os.makedirs(os.path.dirname(out), exist_ok=True)
    import time
    for attempt in range(5):   # Windows: file có thể bị khoá tạm thời (quét virus, đồng bộ, Word)
        try:
            doc.save(out)
            return out
        except OSError:
            time.sleep(1.5)
    out = out.replace(".docx", "_new.docx")
    doc.save(out)
    print("! file đích đang bị khoá, đã lưu sang", out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("specs", nargs="+")
    ap.add_argument("--out")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    for sp in a.specs:
        print("→", render(sp, a.out if len(a.specs) == 1 else None))
