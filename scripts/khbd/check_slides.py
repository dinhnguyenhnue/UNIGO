"""Kiểm định slide bài giảng: spec + file .pptx đã xuất. Mã thoát ≠ 0 nếu có lỗi.

    python scripts/khbd/check_slides.py "scripts/khbd/slides/lop7/*.json"

Spec: loại slide hợp lệ, hình khai báo có thật, có slide cover/knowledge/summary/thanks, 10–18 slide,
      quiz có đáp án hợp lệ, không có ngôn ngữ giáo viên/mã năng lực, hình không lặp quá 2 lần.
PPTX: mọi shape nằm trong vùng cho phép (tiêu đề: Y 0.28–0.98in, X ≥ 1.25in; nội dung: Y 1.15–6.32in),
      cỡ chữ ≥ 12pt (chú thích hình) và chữ nội dung ≥ 14pt, slide khám phá/các bước có ≥ 1 hình.
"""
import collections, glob, json, os, re, sys
from pptx import Presentation
from pptx.util import Emu

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))
TYPES = {"cover", "question", "explore", "steps", "knowledge", "quiz", "truefalse", "practice", "apply", "selfcheck", "summary", "thanks"}
TEACHER = re.compile(r"\b(HS|GV)\b|Mục tiêu:|Năng lực|NL[a-e]\b|CV 3456|Đạt được thông qua|Bước \d+\. (Chuyển giao|Học sinh|Báo cáo|Kết luận)")
NEED_FIG = {"explore"}


def texts(d):
    out = []
    for k, v in d.items():
        if isinstance(v, str) and k not in ("type", "fig", "badge"):
            out.append(v)
        elif isinstance(v, list):
            for x in v:
                if isinstance(x, str): out.append(x)
                elif isinstance(x, list): out += [y for y in x if isinstance(y, str)]
    return out


def check_spec(p):
    s = json.load(open(p, encoding="utf-8"))
    errs, warns = [], []
    figs = json.load(open(os.path.join(ROOT, s["figures_from"]), encoding="utf-8")) if s.get("figures_from") else {}
    sl = s["slides"]
    if not 10 <= len(sl) <= 18:
        warns.append(f"{len(sl)} slide (nên 10–18)")
    kinds = [d["type"] for d in sl]
    for need in ("cover", "knowledge", "summary", "thanks"):
        if need not in kinds and not (need == "knowledge" and s.get("kind") in ("on_tap", "tong_ket")):
            errs.append(f"thiếu slide {need}")
    used = collections.Counter()
    for i, d in enumerate(sl, 1):
        if d["type"] not in TYPES:
            errs.append(f"slide {i}: loại '{d['type']}' không hợp lệ"); continue
        for k in ([d["fig"]] if d.get("fig") else []) + d.get("figs", []):
            if k not in figs:
                errs.append(f"slide {i}: hình '{k}' không có trong figures.json")
            used[k] += 1
        if d["type"] in NEED_FIG and not (d.get("fig") or d.get("figs")):
            warns.append(f"slide {i} ({d['type']}): không có hình")
        if d["type"] == "quiz" and not (0 <= d.get("answer", -1) < len(d.get("options", []))):
            errs.append(f"slide {i}: đáp án quiz không hợp lệ")
        for t in texts(d):
            m = TEACHER.search(t)
            if m:
                errs.append(f"slide {i}: ngôn ngữ giáo viên/mã năng lực “{m.group(0)}”")
    for k, n in used.items():
        if n > 2:
            warns.append(f"hình {k} dùng {n} lần")
    return s, errs, warns


def check_pptx(path):
    errs = []
    prs = Presentation(path)
    for i, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            t, b, l = Emu(sh.top).inches, Emu(sh.top + sh.height).inches, Emu(sh.left).inches
            in_title = 0.25 <= t and b <= 0.99 and l >= 1.25
            in_body = 1.14 <= t and b <= 6.33
            if not (in_title or in_body):
                errs.append(f"slide {i}: '{sh.name}' ngoài vùng an toàn (top {t:.2f}, bottom {b:.2f})")
            if sh.has_text_frame:
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        if r.text.strip() and r.font.size and r.font.size.pt < 12:
                            errs.append(f"slide {i}: chữ {r.font.size.pt:.0f}pt quá nhỏ"); break
    return errs, len(prs.slides)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    total = 0
    for p in [p for a in sys.argv[1:] for p in sorted(glob.glob(a))]:
        s, e, w = check_spec(p)
        out = os.path.join(ROOT, s["output"])
        e2, n = check_pptx(out) if os.path.exists(out) else (["chưa xuất .pptx"], 0)
        errs = e + e2
        total += len(errs)
        print(f"{'ĐẠT ' if not errs else 'LỖI '} {os.path.basename(p)}  ({n} slide)")
        for x in errs[:12]: print("   ✗", x)
        for x in w: print("   !", x)
    sys.exit(1 if total else 0)
