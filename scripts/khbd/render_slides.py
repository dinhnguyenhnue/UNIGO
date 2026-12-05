"""Xuất slide bài giảng (.pptx, dành cho HỌC SINH) từ file nội dung slide JSON, trên mẫu `Mẫu slide UNIGO.pptx`.

    python scripts/khbd/render_slides.py scripts/khbd/slides/lop7/L7_B09_T1.json

Nguyên tắc: logo (góc trái trên, tới Y=1.09in) và thanh chân trang (từ Y=6.43in) nằm ở slide master — không che;
tiêu đề slide ở dải X 1.30–12.85in, Y 0.28–0.95in; nội dung trong Y 1.15–6.30in. Chữ tự co để không tràn khung.
Hình lấy từ hình SGK đã cắt (figures.json của bài). Câu hỏi/đáp án hiện lần lượt theo click.

Loại slide ("type"): cover, question, explore, steps, knowledge, quiz, truefalse, practice, apply, selfcheck, summary, thanks.
Trong chữ: **đậm**.
"""
import copy, json, math, os, re, sys
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))
TEMPLATE = os.path.join(ROOT, "Hệ thống mẫu văn bản", "Mẫu slide UNIGO.pptx")
FONT = "Arial"
SAFE_TOP, SAFE_BOTTOM, SAFE_L, SAFE_R = 1.15, 6.30, 0.50, 12.85
PALETTES = {   # primary, accent, soft background, dark text
    "TH": [("1E88E5", "FB8C00", "E3F2FD"), ("43A047", "F4511E", "E8F5E9"), ("8E24AA", "FFB300", "F3E5F5"), ("00897B", "E53935", "E0F2F1")],
    "THCS": [("1A237E", "00ACC1", "E8EAF6"), ("004D40", "F9A825", "E0F2F1"), ("311B92", "FF7043", "EDE7F6"), ("0D47A1", "43A047", "E3F2FD")],
}
DARK, WHITE, ORANGE, ORANGE_SOFT = "1A2744", "FFFFFF", "EF6C00", "FFF3E0"


def rgb(h):
    return RGBColor.from_string(h)


# ------------------------------------------------------------------ text helpers
TOKEN = re.compile(r"(\*\*.+?\*\*)")
EMOJI = re.compile("[\U00010000-\U0010FFFF]")


def clean(t):
    return EMOJI.sub("", str(t)).replace("\x0b", " ")


def est_lines(text, width_in, pt):
    per_line = max(8, int(width_in * 72 / (pt * 0.52)))
    return sum(max(1, math.ceil(len(clean(p)) / per_line)) for p in str(text).split("\n"))


def fit_pt(paras, width_in, height_in, start, minimum):
    pt = start
    while pt > minimum:
        need = sum(est_lines(p, width_in - 0.25, pt) for p in paras) * pt / 72 * 1.25 + 0.15 + 0.06 * len(paras)
        if need <= height_in:
            break
        pt -= 1
    return pt


def fill(shape, paras, pt, color=DARK, bold=False, align="left", anchor="top", bullet=None):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.12)
    tf.margin_top = tf.margin_bottom = Inches(0.06)
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE}[anchor]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER}[align]
        p.space_after = Pt(6)
        text = clean(para)
        if bullet:
            text = f"{bullet} {text}"
        for part in TOKEN.split(text):
            if not part:
                continue
            b = bold or (part.startswith("**") and part.endswith("**"))
            r = p.add_run()
            r.text = part[2:-2] if part.startswith("**") and part.endswith("**") else part
            r.font.name, r.font.size, r.font.bold = FONT, Pt(pt), b
            r.font.color.rgb = rgb(color)


def box(slide, l, t, w, h, fill_hex=None, line_hex=None, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08):
    t = max(t, SAFE_TOP) if t >= 1.0 else t
    h = min(h, SAFE_BOTTOM - t) if t >= 1.0 else h
    s = slide.shapes.add_shape(shape, Inches(l), Inches(t), Inches(w), Inches(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    if fill_hex:
        s.fill.solid(); s.fill.fore_color.rgb = rgb(fill_hex)
    else:
        s.fill.background()
    if line_hex:
        s.line.color.rgb = rgb(line_hex); s.line.width = Pt(1.5)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    return s


def text_card(slide, l, t, w, h, paras, fill_hex, color, start=20, minimum=14, **kw):
    s = box(slide, l, t, w, h, fill_hex, kw.pop("line_hex", None))
    hh = Emu(s.height).inches
    fill(s, paras, fit_pt(paras, w, hh, start, minimum), color, **kw)
    return s


def picture(slide, path, l, t, w, h):
    """Chèn ảnh giữ tỉ lệ, căn giữa trong khung (l, t, w, h)."""
    t = max(t, SAFE_TOP); h = min(h, SAFE_BOTTOM - t)
    with Image.open(path) as im:
        iw, ih = im.size
    r = min(w / iw, h / ih)
    pw, ph = iw * r, ih * r
    return slide.shapes.add_picture(path, Inches(l + (w - pw) / 2), Inches(t + (h - ph) / 2), Inches(pw), Inches(ph))


def caption(slide, text, l, t, w):
    s = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(0.32))
    fill(s, [text], 12, "546E7A", align="center")
    return s


# ------------------------------------------------------------------ animation / transition
P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def transition(slide, kind="fade"):
    sld = slide._element
    old = sld.find(qn("p:transition"))
    if old is not None:
        sld.remove(old)
    tr = etree.SubElement(sld, qn("p:transition"), spd="med")
    etree.SubElement(tr, qn(f"p:{kind}"))
    # p:transition must come before p:timing
    timing = sld.find(qn("p:timing"))
    if timing is not None:
        sld.remove(timing); sld.append(timing)


def appear_on_click(slide, groups):
    """groups: danh sách nhóm shape; mỗi nhóm hiện cùng lúc sau 1 click, theo thứ tự."""
    groups = [g for g in groups if g]
    if not groups:
        return
    sld = slide._element
    old = sld.find(qn("p:timing"))
    if old is not None:
        sld.remove(old)
    nid = [2]

    def cid():
        nid[0] += 1
        return str(nid[0])
    timing = etree.SubElement(sld, qn("p:timing"))
    root = etree.SubElement(etree.SubElement(timing, qn("p:tnLst")), qn("p:par"))
    rc = etree.SubElement(root, qn("p:cTn"), id="1", dur="indefinite", restart="never", nodeType="tmRoot")
    seq = etree.SubElement(etree.SubElement(rc, qn("p:childTnLst")), qn("p:seq"), concurrent="1", nextAc="seek")
    sc = etree.SubElement(seq, qn("p:cTn"), id="2", dur="indefinite", nodeType="mainSeq")
    clicks = etree.SubElement(sc, qn("p:childTnLst"))
    for g in groups:
        par = etree.SubElement(clicks, qn("p:par"))
        c1 = etree.SubElement(par, qn("p:cTn"), id=cid(), fill="hold")
        etree.SubElement(etree.SubElement(c1, qn("p:stCondLst")), qn("p:cond"), delay="indefinite")
        inner = etree.SubElement(etree.SubElement(etree.SubElement(c1, qn("p:childTnLst")), qn("p:par")), qn("p:cTn"), id=cid(), fill="hold")
        etree.SubElement(etree.SubElement(inner, qn("p:stCondLst")), qn("p:cond"), delay="0")
        lst = etree.SubElement(inner, qn("p:childTnLst"))
        for i, shp in enumerate(g):
            p3 = etree.SubElement(lst, qn("p:par"))
            c3 = etree.SubElement(p3, qn("p:cTn"), id=cid(), presetID="10", presetClass="entr", presetSubtype="0",
                                  fill="hold", nodeType="clickEffect" if i == 0 else "withEffect")
            etree.SubElement(etree.SubElement(c3, qn("p:stCondLst")), qn("p:cond"), delay="0")
            ch = etree.SubElement(c3, qn("p:childTnLst"))
            st = etree.SubElement(ch, qn("p:set"))
            bh = etree.SubElement(st, qn("p:cBhvr"))
            c4 = etree.SubElement(bh, qn("p:cTn"), id=cid(), dur="1", fill="hold")
            etree.SubElement(etree.SubElement(c4, qn("p:stCondLst")), qn("p:cond"), delay="0")
            etree.SubElement(etree.SubElement(bh, qn("p:tgtEl")), qn("p:spTgt"), spid=str(shp.shape_id))
            etree.SubElement(etree.SubElement(bh, qn("p:attrNameLst")), qn("p:attrName")).text = "style.visibility"
            etree.SubElement(etree.SubElement(st, qn("p:to")), qn("p:strVal"), val="visible")
            fade = etree.SubElement(ch, qn("p:animEffect"), transition="in", filter="fade")
            fb = etree.SubElement(fade, qn("p:cBhvr"))
            etree.SubElement(fb, qn("p:cTn"), id=cid(), dur="400")
            etree.SubElement(etree.SubElement(fb, qn("p:tgtEl")), qn("p:spTgt"), spid=str(shp.shape_id))
    prev = etree.SubElement(seq, qn("p:prevCondLst"))
    c = etree.SubElement(prev, qn("p:cond"), evt="onPrev", delay="0")
    etree.SubElement(etree.SubElement(c, qn("p:tgtEl")), qn("p:sldTgt"))
    nxt = etree.SubElement(seq, qn("p:nextCondLst"))
    c = etree.SubElement(nxt, qn("p:cond"), evt="onNext", delay="0")
    etree.SubElement(etree.SubElement(c, qn("p:tgtEl")), qn("p:sldTgt"))


# ------------------------------------------------------------------ slide kinds
class Deck:
    def __init__(self, spec):
        self.s = spec
        self.level = "TH" if str(spec["grade"]).upper().startswith("T") or int(spec["grade"]) <= 5 else "THCS"
        pal = PALETTES[self.level]
        self.primary, self.accent, self.soft = pal[(int(re.sub(r"\D", "", str(spec["lesson_no"])) or 0) + int(str(spec["grade"]).replace("TT", "0"))) % len(pal)]
        self.body_pt = 22 if self.level == "TH" else 20
        self.prs = Presentation(TEMPLATE)
        sl = self.prs.slides._sldIdLst
        for sid in list(sl):   # bỏ các slide mẫu
            self.prs.part.drop_rel(sid.get(qn("r:id"))); sl.remove(sid)
        self.blank = self.prs.slide_layouts[6]
        self.figs = {}
        if spec.get("figures_from"):
            for k, f in json.load(open(os.path.join(ROOT, spec["figures_from"]), encoding="utf-8")).items():
                self.figs[k] = {**f, "file": os.path.join(ROOT, f["file"])}

    def new(self, title, badge=None):
        sl = self.prs.slides.add_slide(self.blank)
        for ph in list(sl.placeholders):
            ph._element.getparent().remove(ph._element)
        if title:
            bar = box(sl, 1.30, 0.30, 11.55, 0.66, self.primary, radius=0.3)
            fill(bar, [title], fit_pt([title], 11.0, 0.62, 26, 18), WHITE, bold=True, anchor="middle")
        if badge:
            b = box(sl, SAFE_L, 1.22, 2.6, 0.42, self.accent, radius=0.5)
            fill(b, [badge], 14, WHITE, bold=True, align="center", anchor="middle")
        transition(sl, self.s.get("transition", "fade"))
        return sl

    def aspect(self, key):
        with Image.open(self.figs[key]["file"]) as im:
            return im.width / im.height

    def wide(self, keys):
        """Hình (hoặc chồng hình) rộng ngang → bố cục xếp chồng: hình phủ ngang ở trên, chữ ở dưới."""
        keys = [k for k in keys if k]
        return bool(keys) and min(self.aspect(k) for k in keys) >= 1.9

    def row_cards(self, sl, items, top, bottom, fill_hex, line_hex, start=None, prefix=None):
        n = len(items); gap = 0.2
        w = (12.35 - gap * (n - 1)) / n
        out = []
        for i, it in enumerate(items):
            txt = f"{prefix(i)} {it}" if prefix else it
            out.append(text_card(sl, SAFE_L + i * (w + gap), top, w, bottom - top, [txt], fill_hex, DARK,
                                 start=start or self.body_pt, minimum=14, line_hex=line_hex, anchor="middle"))
        return out

    def stacked_figs(self, sl, keys, top, max_h):
        """Xếp các hình rộng thành một hàng (hoặc một hình) phủ ngang; trả về đáy vùng hình."""
        if len(keys) == 1:
            h = min(max_h, 12.35 / self.aspect(keys[0]) + 0.34)
            self.fig(sl, keys[0], SAFE_L, top, 12.35, h)
            return top + h
        w = (12.35 - 0.25) / len(keys)
        h = min(max_h, max(w / self.aspect(k) for k in keys) + 0.34)
        for i, k in enumerate(keys):
            self.fig(sl, k, SAFE_L + i * (w + 0.25), top, w, h)
        return top + h

    def fig(self, sl, key, l, t, w, h, cap=True):
        f = self.figs[key]
        ch = 0.34 if cap else 0
        pic = picture(sl, f["file"], l, t, w, h - ch)
        if cap:
            caption(sl, re.sub(r"\s*\(SGK.*$", "", f["caption"]) + f" – SGK tr.{f['printed_page']}", l, t + h - ch, w)
        return pic

    # --- kinds
    def cover(self, d):
        if d.get("fig") and self.wide([d["fig"]]):
            sl = self.new(None)
            band = box(sl, SAFE_L, 1.25, 12.35, 0.7, self.soft, radius=0.3)
            fill(band, [f"{self.s['subject']} {self.s['grade_label']} · {self.s['topic']}"], 20, self.primary, bold=True, align="center", anchor="middle")
            title = box(sl, SAFE_L, 2.05, 12.35, 1.45, self.primary, radius=0.12)
            fill(title, [d["title"]], fit_pt([d["title"]], 12.0, 1.4, 40, 26), WHITE, bold=True, align="center", anchor="middle")
            self.fig(sl, d["fig"], SAFE_L, 3.62, 8.6, 2.65)
            sub = sl.shapes.add_textbox(Inches(9.3), Inches(3.9), Inches(3.55), Inches(2.2))
            fill(sub, d.get("lines", []), 20, DARK, align="center", anchor="middle")
            return
        sl = self.new(None)
        band = box(sl, SAFE_L, 1.25, 12.35, 1.0, self.soft, radius=0.2)
        fill(band, [f"{self.s['subject']} {self.s['grade_label']} · {self.s['topic']}"], 20, self.primary, bold=True, align="center", anchor="middle")
        title = box(sl, SAFE_L, 2.4, 6.6 if d.get("fig") else 12.35, 2.2, self.primary, radius=0.12)
        fill(title, [d["title"]], fit_pt([d["title"]], 6.4, 2.1, 40, 26), WHITE, bold=True, align="center", anchor="middle")
        sub = sl.shapes.add_textbox(Inches(SAFE_L), Inches(4.75), Inches(6.6), Inches(1.2))
        fill(sub, d.get("lines", []), 18, DARK, align="center")
        if d.get("fig"):
            self.fig(sl, d["fig"], 7.3, 2.4, 5.55, 3.85)

    def question(self, d):
        sl = self.new(d["title"], d.get("badge"))
        if d.get("fig") and self.wide([d["fig"]]):
            bottom = self.stacked_figs(sl, [d["fig"]], 1.72, 2.6)
            q = text_card(sl, SAFE_L, bottom + 0.1, 12.35, 1.05, [d["question"]], self.soft, DARK, start=24, minimum=16, line_hex=self.primary, anchor="middle")
            hints = self.row_cards(sl, d.get("hints", []), bottom + 1.25, 6.25, WHITE, self.accent) if d.get("hints") else []
            appear_on_click(sl, [[h] for h in hints])
            return
        has_fig = bool(d.get("fig"))
        w = 5.6 if has_fig else 12.35
        bubble = text_card(sl, SAFE_L, 1.8, w, 1.9, [d["question"]], self.soft, DARK, start=24, minimum=16, line_hex=self.primary)
        groups = []
        if d.get("hints"):
            y = 3.85
            for h in d["hints"]:
                c = text_card(sl, SAFE_L, y, w, 0.72, [h], WHITE, DARK, start=self.body_pt - 2, minimum=14, line_hex=self.accent)
                groups.append([c]); y += 0.82
        if has_fig:
            self.fig(sl, d["fig"], 6.35, 1.75, 6.5, 4.5)
        appear_on_click(sl, groups)

    def explore(self, d):
        sl = self.new(d["title"], d.get("badge"))
        figs = d.get("figs") or ([d["fig"]] if d.get("fig") else [])
        tasks = d.get("tasks", [])
        if figs and self.wide(figs) and len(figs) == 1:
            bottom = self.stacked_figs(sl, figs, 1.72, 3.0)
            cards = self.row_cards(sl, tasks, bottom + 0.12, 6.25, self.soft, self.primary) if tasks else []
            appear_on_click(sl, [[c] for c in cards[1:]])
            return
        fw = 7.6 if tasks else 12.35
        if len(figs) == 1:
            self.fig(sl, figs[0], SAFE_L, 1.75, fw, 4.55)
        elif figs:
            hh = 4.55 / len(figs)
            for i, k in enumerate(figs):
                self.fig(sl, k, SAFE_L, 1.75 + i * hh, fw, hh - 0.05)
        groups = []
        y, x = 1.75, SAFE_L + fw + 0.25
        each = min(1.5, (4.55 - 0.1 * (len(tasks) - 1)) / max(len(tasks), 1))
        for i, tsk in enumerate(tasks):
            c = text_card(sl, x, y, SAFE_R - x, each, [tsk], self.soft, DARK, start=self.body_pt, minimum=14, line_hex=self.primary)
            groups.append([c]); y += each + 0.1
        appear_on_click(sl, groups[1:] if d.get("first_visible", True) else groups)

    def steps(self, d):
        sl = self.new(d["title"], d.get("badge"))
        st = d["steps"]
        has_fig = bool(d.get("fig"))
        top = 1.75
        if has_fig:
            self.fig(sl, d["fig"], 6.9, top, 5.95, 4.55)
            colw, y, groups = 6.15, top, []
            each = min(1.1, (4.55 - 0.18 * (len(st) - 1)) / len(st))
            for i, s_ in enumerate(st):
                num = box(sl, SAFE_L, y, 0.75, each, self.accent, radius=0.3)
                fill(num, [str(i + 1)], 24, WHITE, bold=True, align="center", anchor="middle")
                c = text_card(sl, SAFE_L + 0.85, y, colw - 0.85, each, [s_], self.soft, DARK, start=self.body_pt, minimum=14, anchor="middle")
                groups.append([num, c]); y += each + 0.18
        else:
            n = len(st); gap = 0.35
            w = (12.35 - gap * (n - 1)) / n
            groups = []
            for i, s_ in enumerate(st):
                x = SAFE_L + i * (w + gap)
                num = box(sl, x + w / 2 - 0.4, 1.85, 0.8, 0.8, self.accent, shape=MSO_SHAPE.OVAL)
                fill(num, [str(i + 1)], 26, WHITE, bold=True, align="center", anchor="middle")
                c = text_card(sl, x, 2.8, w, 3.3, [s_], self.soft, DARK, start=self.body_pt, minimum=14, align="center", anchor="middle")
                grp = [num, c]
                if i < n - 1:
                    arr = box(sl, x + w + 0.03, 4.2, gap - 0.06, 0.5, self.primary, shape=MSO_SHAPE.RIGHT_ARROW)
                    grp.append(arr)
                groups.append(grp)
        appear_on_click(sl, groups[1:])

    def knowledge(self, d):
        sl = self.new(d.get("title", "Em ghi nhớ"), d.get("badge"))
        has_fig = bool(d.get("fig"))
        w = 7.9 if has_fig else 12.35
        panel = box(sl, SAFE_L, 1.75, w, 4.5, ORANGE_SOFT, ORANGE, radius=0.06)
        head = box(sl, SAFE_L + 0.25, 1.95, 3.2, 0.55, ORANGE, radius=0.5)
        fill(head, ["GHI NHỚ"], 18, WHITE, bold=True, align="center", anchor="middle")
        pts = d["points"]
        tb = sl.shapes.add_textbox(Inches(SAFE_L + 0.3), Inches(2.65), Inches(w - 0.6), Inches(3.45))
        fill(tb, pts, fit_pt(pts, w - 0.6, 3.45, self.body_pt + 6, 15), DARK, bullet="●")
        if has_fig:
            self.fig(sl, d["fig"], SAFE_L + w + 0.25, 1.75, SAFE_R - SAFE_L - w - 0.25, 4.5)

    def quiz(self, d):
        sl = self.new(d.get("title", "Thử tài em"), d.get("badge", "Câu hỏi nhanh"))
        if d.get("fig") and self.wide([d["fig"]]):
            text_card(sl, SAFE_L, 1.72, 12.35, 0.85, [d["question"]], self.soft, DARK, start=22, minimum=15, line_hex=self.primary, bold=True, anchor="middle")
            bottom = self.stacked_figs(sl, [d["fig"]], 2.65, 1.9)
            cards = self.row_cards(sl, d["options"], bottom + 0.1, 5.55 if d.get("explain") else 6.25, WHITE, self.accent,
                                   prefix=lambda i: f"**{'ABCD'[i]}.**")
            for c in cards:   # chừa chỗ phía trên cho nhãn đáp án ở MỌI thẻ (không lộ đáp án, không che chữ)
                c.text_frame.margin_top = Inches(0.5)
            ans = cards[d["answer"]]
            mark = box(sl, Emu(ans.left).inches + Emu(ans.width).inches - 1.3, Emu(ans.top).inches + 0.06, 1.2, 0.42, "2E7D32", radius=0.5)
            fill(mark, ["✓ Đúng"], 15, WHITE, bold=True, align="center", anchor="middle")
            group = [mark]
            if d.get("explain"):
                exp = sl.shapes.add_textbox(Inches(SAFE_L), Inches(5.65), Inches(12.35), Inches(0.5))
                fill(exp, [d["explain"]], 18, "2E7D32", bold=True)
                group.append(exp)
            appear_on_click(sl, [group])
            return
        has_fig = bool(d.get("fig"))
        w = 7.4 if has_fig else 12.35
        q = text_card(sl, SAFE_L, 1.75, w, 1.25, [d["question"]], self.soft, DARK, start=22, minimum=15, line_hex=self.primary, bold=True)
        opts, groups = d["options"], []
        cw, chh = (w - 0.2) / 2, (1.2 if d.get("explain") else 1.45)
        for i, o in enumerate(opts):
            x = SAFE_L + (i % 2) * (cw + 0.2); y = 3.15 + (i // 2) * (chh + 0.15)
            c = text_card(sl, x, y, cw - 1.3, chh, [f"**{'ABCD'[i]}.** {o}"], WHITE, DARK, start=self.body_pt, minimum=14, line_hex=self.accent, anchor="middle")
            c.width = Inches(cw)                          # khung đủ rộng, chữ đã được co theo bề rộng trừ 1.3in
            c.text_frame.margin_right = Inches(1.4)       # chừa chỗ nhãn "✓ Đúng" ở mọi thẻ
            if i == d["answer"]:
                ans = c
        if has_fig:
            self.fig(sl, d["fig"], SAFE_L + w + 0.25, 1.75, SAFE_R - SAFE_L - w - 0.25, 4.5)
        # đáp án: viền xanh + nhãn "Đúng" hiện sau 1 click
        mark = box(sl, Emu(ans.left).inches + cw - 1.35, Emu(ans.top).inches + 0.08, 1.25, 0.45, "2E7D32", radius=0.5)
        fill(mark, ["✓ Đúng"], 15, WHITE, bold=True, align="center", anchor="middle")
        groups = [[mark]]
        if d.get("explain"):
            exp = sl.shapes.add_textbox(Inches(SAFE_L), Inches(5.85), Inches(w), Inches(0.42))
            fill(exp, [d["explain"]], 15, "2E7D32", bold=True)
            groups[0].append(exp)
        appear_on_click(sl, groups)

    def truefalse(self, d):
        sl = self.new(d.get("title", "Đúng hay sai?"), d.get("badge", "Câu hỏi nhanh"))
        items = d["items"]
        each = min(1.25, (4.5 - 0.12 * (len(items) - 1)) / len(items))
        y, groups = 1.75, []
        for st, ok, why in items:
            c = text_card(sl, SAFE_L, y, 9.6, each, [st], self.soft, DARK, start=self.body_pt, minimum=14, anchor="middle")
            tag = box(sl, 10.3, y, 2.55, each, "2E7D32" if ok else "C62828", radius=0.15)
            fill(tag, [("ĐÚNG" if ok else "SAI") + (f"\n{why}" if why else "")], fit_pt([why or "x"], 2.4, each, 15, 11), WHITE, bold=True, align="center", anchor="middle")
            groups.append([tag]); y += each + 0.12
        appear_on_click(sl, groups)

    def practice(self, d):
        sl = self.new(d.get("title", "Thực hành"), d.get("badge", "Luyện tập"))
        has_fig = bool(d.get("fig"))
        cols = [("MỨC CƠ BẢN", d["basic"], self.primary), ("THỬ THÁCH NÂNG CAO", d.get("advanced", []), self.accent)]
        w_all = 8.0 if has_fig else 12.35
        cw = (w_all - 0.25) / 2
        for i, (head, items, col) in enumerate(cols):
            x = SAFE_L + i * (cw + 0.25)
            h = box(sl, x, 1.75, cw, 0.55, col, radius=0.3)
            fill(h, [head], 17, WHITE, bold=True, align="center", anchor="middle")
            text_card(sl, x, 2.4, cw, 3.85, items, WHITE, DARK, start=self.body_pt + 4, minimum=14, line_hex=col, bullet="•")
        if has_fig:
            self.fig(sl, d["fig"], SAFE_L + w_all + 0.25, 1.75, SAFE_R - SAFE_L - w_all - 0.25, 4.5)

    def apply(self, d):
        sl = self.new(d.get("title", "Vận dụng"), d.get("badge", "Vận dụng"))
        if d.get("fig") and self.wide([d["fig"]]):
            bottom = self.stacked_figs(sl, [d["fig"]], 1.72, 2.4)
            w = 7.6 if d.get("tip") else 12.35
            text_card(sl, SAFE_L, bottom + 0.12, w, 6.25 - bottom - 0.12, [d["situation"]], self.soft, DARK, start=self.body_pt + 1, minimum=15, line_hex=self.primary)
            if d.get("tip"):
                tip = text_card(sl, SAFE_L + w + 0.2, bottom + 0.12, 12.35 - w - 0.2, 6.25 - bottom - 0.12, ["**Gợi ý:** " + d["tip"]], ORANGE_SOFT, DARK, start=self.body_pt - 1, minimum=14, line_hex=ORANGE)
                appear_on_click(sl, [[tip]])
            return
        has_fig = bool(d.get("fig"))
        w = 7.4 if has_fig else 12.35
        text_card(sl, SAFE_L, 1.75, w, 2.6, [d["situation"]], self.soft, DARK, start=self.body_pt + 1, minimum=15, line_hex=self.primary)
        if d.get("tip"):
            tip = text_card(sl, SAFE_L, 4.5, w, 1.75, ["**Gợi ý:** " + d["tip"]], ORANGE_SOFT, DARK, start=self.body_pt - 1, minimum=14, line_hex=ORANGE)
            appear_on_click(sl, [[tip]])
        if has_fig:
            self.fig(sl, d["fig"], SAFE_L + w + 0.25, 1.75, SAFE_R - SAFE_L - w - 0.25, 4.5)

    def selfcheck(self, d):
        sl = self.new(d.get("title", "Em tự đánh giá"), None)
        levels = [("Hoàn thành tốt", "2E7D32"), ("Hoàn thành", "1565C0"), ("Cần cố gắng", "EF6C00")]
        cw = (12.35 - 0.5) / 3
        for i, (name, col) in enumerate(levels):
            x = SAFE_L + i * (cw + 0.25)
            h = box(sl, x, 1.75, cw, 0.6, col, radius=0.3)
            fill(h, [name], 20, WHITE, bold=True, align="center", anchor="middle")
            text_card(sl, x, 2.45, cw, 3.8, d["levels"][i], WHITE, DARK, start=self.body_pt + 4, minimum=14, line_hex=col, bullet="•")

    def summary(self, d):
        sl = self.new(d.get("title", "Tổng kết bài học"), None)
        center = box(sl, 4.7, 3.0, 3.95, 1.5, self.primary, shape=MSO_SHAPE.OVAL)
        fill(center, [d["center"]], fit_pt([d["center"]], 3.4, 1.3, 22, 14), WHITE, bold=True, align="center", anchor="middle")
        pos = [(SAFE_L, 1.75), (8.95, 1.75), (SAFE_L, 4.55), (8.95, 4.55), (4.7, 1.75), (4.7, 4.95)]
        groups = []
        for i, b in enumerate(d["branches"][:6]):
            x, y = pos[i]
            w, h = (3.9, 1.6) if i < 4 else (3.95, 1.1 if i == 4 else 1.25)
            c = text_card(sl, x, y, w, h, [b], self.soft, DARK, start=self.body_pt + 3, minimum=13, line_hex=self.accent, anchor="middle", align="center")
            groups.append([c])
        if d.get("homework"):
            pass
        appear_on_click(sl, groups)

    def thanks(self, d):
        sl = self.new(None)
        b = box(sl, SAFE_L, 1.6, 12.35, 1.6, self.primary, radius=0.15)
        fill(b, [d.get("title", "Các em đã học rất tốt!")], 36, WHITE, bold=True, align="center", anchor="middle")
        if d.get("homework"):
            text_card(sl, 1.5, 3.5, 10.35, 2.6, ["**Nhiệm vụ về nhà:**"] + d["homework"], self.soft, DARK, start=self.body_pt + 4, minimum=15, line_hex=self.accent)

    def build(self):
        for d in self.s["slides"]:
            getattr(self, d["type"])(d)
        return self.prs


def render(spec_path, out=None):
    s = json.load(open(spec_path, encoding="utf-8"))
    deck = Deck(s)
    prs = deck.build()
    out = out or os.path.join(ROOT, s["output"])
    os.makedirs(os.path.dirname(out), exist_ok=True)
    import time
    for _ in range(5):   # Windows: file có thể đang bị khoá tạm thời (PowerPoint xem trước, quét virus)
        try:
            prs.save(out)
            return out
        except OSError:
            time.sleep(2)
    out = out.replace(".pptx", "_new.pptx")
    prs.save(out)
    print("! file đích đang bị khoá, đã lưu sang", out)
    return out


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    for p in sys.argv[1:]:
        print("→", render(p))
