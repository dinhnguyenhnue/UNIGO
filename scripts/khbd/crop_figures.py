"""Cắt / ghép hình SGK cho một bài theo file khai báo, lưu vào KHBD_Tin_học/Lớp_X/_hinh_SGK/Bai_YY/.

    python scripts/khbd/crop_figures.py scripts/khbd/figures/L7_B09.json

Khai báo mỗi hình:
  "9.2": {"src": "SGK/Lớp_7/all_extracted_images/p47_img1_1140x1600.jpeg", "box": [x0,y0,x1,y1],
          "printed_page": 46, "caption": "Hình 9.2. Cửa sổ Format Cells"}
  hoặc ghép nhiều ảnh: "srcs": [...], "layout": "row" | "grid" (2 cột).
Không cắt kèm dòng chú thích in trong SGK (chú thích do KHBD ghi lại, kèm số trang).
"""
import json, os, sys
from PIL import Image

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))  # gốc repo (chạy được cả trong worktree)


def load(p):
    return Image.open(os.path.join(ROOT, p)).convert("RGB")


def combine(imgs, layout, gap=16):
    if layout == "grid":
        cols = 2
        rows = [imgs[i:i + cols] for i in range(0, len(imgs), cols)]
        row_imgs = [combine(r, "row", gap) for r in rows]
        w = max(i.width for i in row_imgs)
        h = sum(i.height for i in row_imgs) + gap * (len(row_imgs) - 1)
        out = Image.new("RGB", (w, h), "white"); y = 0
        for i in row_imgs:
            out.paste(i, (0, y)); y += i.height + gap
        return out
    h = max(i.height for i in imgs)
    imgs = [i.resize((int(i.width * h / i.height), h)) for i in imgs]
    w = sum(i.width for i in imgs) + gap * (len(imgs) - 1)
    out = Image.new("RGB", (w, h), "white"); x = 0
    for i in imgs:
        out.paste(i, (x, 0)); x += i.width + gap
    return out


def build(manifest_path):
    m = json.load(open(manifest_path, encoding="utf-8"))
    out_dir = os.path.join(ROOT, m["out_dir"])
    os.makedirs(out_dir, exist_ok=True)
    done = {}
    for key, f in m["figures"].items():
        if "srcs" in f:
            img = combine([load(p) for p in f["srcs"]], f.get("layout", "row"))
        else:
            img = load(f["src"])
            if f.get("box"):
                img = img.crop(tuple(f["box"]))
        name = f"Hinh_{key.replace('.', '_')}.png"
        path = os.path.join(out_dir, name)
        img.save(path)
        done[key] = {"file": os.path.relpath(path, ROOT), "caption": f"{f['caption']} (SGK {m['book']}, trang {f['printed_page']})",
                     "width_cm": f.get("width_cm", 9), "printed_page": f["printed_page"], "size": img.size}
    json.dump(done, open(os.path.join(out_dir, "figures.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    return done


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    for p in sys.argv[1:]:
        for k, v in build(p).items():
            print(k, v["size"], v["file"])
