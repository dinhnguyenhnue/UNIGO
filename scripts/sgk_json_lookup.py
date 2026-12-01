r"""
sgk_json_lookup.py — Công cụ tra cứu SGK_json chuẩn hóa cho Agent UNIGO
=========================================================================
Giải quyết triệt để các lỗi kỹ thuật khi đọc trực tiếp SGK_json hoặc PDF scan:
  1. Tra chính xác theo mã bài (vd: 8A, 8a, 12) hoặc tên bài, KHÔNG bị lệch
     index ở các khối có chủ đề lựa chọn A/B (Lớp 4, 5, 8).
  2. Trả về số trang in SGK chuẩn xác từ Mục lục gốc (không dùng thẻ
     <!-- page:X --> bị lệch trong JSON).
  3. Tự động lọc bỏ trường `common_misconceptions` (bị nhiễu chéo bài ở Lớp 8).
  4. Hỗ trợ cả khóa `full_transcript` và `full_transcript_md` (Lớp 11 KHMT).
  5. Tự động ghép thêm YCCĐ từ `yccd_khdh_data.json` và phân tiết từ `generate_lbg.py`.
  6. Cảnh báo rõ nếu bài thuộc nhóm dị bản (Tin học 5: Bài 10, 11, 12) cần đọc từ PDF gốc.
  7. Trích xuất ảnh các trang PDF gốc bằng `pypdf` + `Pillow` (vượt lỗi chặn DLL `_mupdf`).

Cách dùng:
  python d:\UNIGO\scripts\sgk_json_lookup.py --grade 6 --list
  python d:\UNIGO\scripts\sgk_json_lookup.py --grade 8 --lesson 12
  python d:\UNIGO\scripts\sgk_json_lookup.py --grade 5 --lesson 10 --extract-pages "d:\UNIGO\KHBD_Tin_học\Lớp_5\Bai10\sgk_pages"
"""

import argparse
import io
import json
import os
import re
import sys

from PIL import Image
from pypdf import PdfReader

sys.stdout.reconfigure(encoding='utf-8')

SGK_JSON_DIR = r'd:\UNIGO\SGK\SGK_json'
SGK_DIR = r'd:\UNIGO\SGK'
MANIFEST_PATH = r'd:\UNIGO\.agents\skills\tao-khbd\references\sgk_json_manifest.json'
YCCD_PATH = r'd:\UNIGO\.agents\skills\tao-khbd\references\yccd_khdh_data.json'

EXTRA_JSON_BOOKS = {
    '9': r'thcs-full\09-sgk-tin-hoc-9_full.json',
    '10': r'thpt-full\10-sgk-tin-hoc-10_full.json',
    '11-khmt': r'thpt-full\11-sgk-tin-hoc-11-dinh-huong-khoa-hoc-may-tinh_full.json',
    '11-ud': r'thpt-full\11-sgk-tin-hoc-11-dinh-huong-tin-hoc-ung-dung_full.json',
    '12-khmt': r'thpt-full\12-sgk-tin-hoc-12-dinh-huong-khoa-hoc-may-tinh_full.json',
    '12-ud': r'thpt-full\12-sgk-tin-hoc-12-dinh-huong-tin-hoc-ung-dung_full.json',
}


def load_manifest():
    with open(MANIFEST_PATH, encoding='utf-8') as f:
        return json.load(f)


def load_json_book(json_rel):
    with open(os.path.join(SGK_JSON_DIR, json_rel), encoding='utf-8') as f:
        return json.load(f)


def resolve_grade_key(grade_arg):
    g = str(grade_arg).strip().lower()
    if g in ('11', '11-khmt', '11khmt'):
        return '11-khmt' if g != '11' else '11-ud'
    if g in ('12', '12-khmt', '12khmt'):
        return '12-khmt' if g != '12' else '12-ud'
    if g in ('11-ud', '11ud'):
        return '11-ud'
    if g in ('12-ud', '12ud'):
        return '12-ud'
    return str(grade_arg).strip()


def match_lesson_from_manifest(entries, query):
    q = query.strip().lower()
    for e in entries:
        if e['lesson_code'].lower() == q or e['lesson_id'].lower() == q:
            return e
    q_norm = re.sub(r'^bài\s*', '', q).strip()
    for e in entries:
        if e['lesson_code'].lower() == q_norm:
            return e
    for e in entries:
        if q_norm and q_norm in e['lesson_title'].lower():
            return e
    return None


def lookup_yccd(grade_str, lesson_code, lesson_title):
    if not os.path.exists(YCCD_PATH):
        return None
    with open(YCCD_PATH, encoding='utf-8') as f:
        ydata = json.load(f)
    cls_key = f'Lớp {grade_str}'
    items = ydata.get('Tin học', {}).get(cls_key, [])
    matches = []
    prefix_pat = re.compile(rf'^bài\s*{re.escape(lesson_code)}\s*[:.]', re.I)
    title_l = lesson_title.lower()
    for it in items:
        b = it.get('bai', '')
        b_l = b.lower()
        if prefix_pat.search(b_l) or title_l in b_l:
            matches.append(it)
        elif it.get('type') == 'lesson':
            # Khối 6-8 dùng trường lesson / ten_bai nếu có
            txt = json.dumps(it, ensure_ascii=False).lower()
            if prefix_pat.search(txt) or title_l in txt:
                matches.append(it)
    return matches or None


def lookup_lbg_periods(grade_str, lesson_code, lesson_title):
    try:
        sys.path.insert(0, r'd:\UNIGO\scripts')
        import generate_lbg as glbg
    except Exception:
        return []
    data = glbg.PPCT_TIN.get(grade_str, {})
    pat = re.compile(rf'^bài\s*{re.escape(lesson_code)}\b', re.I)
    tl = lesson_title.lower()
    res = []
    for k, v in sorted(data.items()):
        if pat.search(v) or tl in v.lower():
            res.append((k, v))
    return res


def extract_pdf_pages_pure_python(pdf_path, page_start, page_end, out_dir, grade_str):
    os.makedirs(out_dir, exist_ok=True)
    reader = PdfReader(pdf_path)
    saved = []
    for pno in range(page_start, min(page_end, len(reader.pages)) + 1):
        page = reader.pages[pno - 1]
        imgs = list(page.images)
        if not imgs:
            continue
        # Grade 3 stores 3 horizontal strips per page
        if grade_str == '3' and len(imgs) >= 2 and all(im.name.startswith('Image') for im in imgs[:3]):
            pil_strips = [Image.open(io.BytesIO(im.data)) for im in imgs]
            w = max(im.width for im in pil_strips)
            h = sum(im.height for im in pil_strips)
            canvas = Image.new('RGB', (w, h), (255, 255, 255))
            y = 0
            for im in pil_strips:
                canvas.paste(im, (0, y))
                y += im.height
            out_p = os.path.join(out_dir, f'pdf_page_{pno:03d}.png')
            canvas.save(out_p)
            saved.append(out_p)
            continue

        # Grade 8 shares XObjects across pages; find the exact /I... Do command in page contents
        if grade_str == '8' and len(imgs) > 10:
            raw = page.get_contents().get_data() if page.get_contents() else b''
            drawn = re.findall(rb'/([A-Za-z0-9_]+)\s+Do', raw)
            target_names = {d.decode() for d in drawn}
            matched = [im for im in imgs if os.path.splitext(im.name)[0] in target_names]
            if matched:
                imgs = matched

        for idx, im in enumerate(imgs):
            if len(im.data) < 15000 and len(imgs) > 1:
                continue
            ext = os.path.splitext(im.name)[1].lower()
            suffix = '' if idx == 0 else f'_{idx}'
            if ext == '.jp2':
                out_p = os.path.join(out_dir, f'pdf_page_{pno:03d}{suffix}.png')
                Image.open(io.BytesIO(im.data)).save(out_p)
            else:
                if ext not in ('.png', '.jpg', '.jpeg'):
                    ext = '.png'
                    out_p = os.path.join(out_dir, f'pdf_page_{pno:03d}{suffix}{ext}')
                    Image.open(io.BytesIO(im.data)).save(out_p)
                else:
                    out_p = os.path.join(out_dir, f'pdf_page_{pno:03d}{suffix}{ext}')
                    with open(out_p, 'wb') as f:
                        f.write(im.data)
            saved.append(out_p)
    return saved


def main():
    parser = argparse.ArgumentParser(description='Tra cứu SGK_json chuẩn hóa cho UNIGO (tránh lệch trang/index/nhiễu)')
    parser.add_argument('--grade', required=True, help='Khối lớp (3..10, 11-khmt, 11-ud, 12-khmt, 12-ud)')
    parser.add_argument('--lesson', help='Mã bài (vd: 1, 8A, 8a, 12) hoặc từ khóa tên bài')
    parser.add_argument('--list', action='store_true', help='Liệt kê mục lục bài học của khối lớp')
    parser.add_argument('--extract-pages', dest='extract_dir', help='Thư mục trích xuất ảnh trang PDF gốc tương ứng (cho Lớp 3-8)')
    args = parser.parse_args()

    gkey = resolve_grade_key(args.grade)
    manifest = load_manifest()

    if gkey in manifest['grades']:
        gcfg = manifest['grades'][gkey]
        jdata = load_json_book(gcfg['json_rel'])
        if args.list:
            print(f"=== MỤC LỤC {jdata.get('title')} (Offset PDF: +{gcfg['pdf_offset']}) ===")
            for e in gcfg['lessons']:
                flag = ' [CẢNH BÁO: DỊ BẢN - DÙNG PDF]' if e['fidelity_status'] != 'exact' else ''
                print(
                    f"  Bài {e['lesson_code']:>3s} | Trang SGK: {e['printed_page_start']:2d}-{e['printed_page_end']:2d} "
                    f"(PDF {e['pdf_page_start']:2d}-{e['pdf_page_end']:2d}) | {e['lesson_id']} | {e['lesson_title']}{flag}"
                )
            return

        if not args.lesson:
            parser.error('Cần truyền --lesson <mã_bài> hoặc --list')

        entry = match_lesson_from_manifest(gcfg['lessons'], args.lesson)
        if not entry:
            print(f"Không tìm thấy bài '{args.lesson}' ở Lớp {gkey}. Chạy --list để xem danh sách.")
            sys.exit(1)

        les = jdata['lessons'][entry['json_index']]
        print('=' * 72)
        print(f"LỚP {gkey} — BÀI {entry['lesson_code']}: {entry['lesson_title']} ({entry['lesson_id']})")
        print(f"Chủ đề: {entry['topic']}")
        print(f"Trang SGK chuẩn (bản in): {entry['printed_page_start']}–{entry['printed_page_end']} (Trang PDF: {entry['pdf_page_start']}–{entry['pdf_page_end']})")
        print(f"NotebookLM ('Notebook dùng chung UNIGO'): PDF={gcfg['notebook_pdf_source_id']} | JSON={gcfg['notebook_json_source_id']}")

        if entry['fidelity_status'] != 'exact':
            print('\n' + '!' * 72)
            print('CẢNH BÁO DỊ BẢN: Nội dung bài này trong SGK_json KHÁC SGK in chính thức tại UNIGO!')
            print('BẮT BUỘC dùng ảnh trang PDF gốc (--extract-pages) hoặc nguồn PDF trên NotebookLM!')
            print('!' * 72)

        lbg_periods = lookup_lbg_periods(gkey, entry['lesson_code'], entry['lesson_title'])
        if lbg_periods:
            print('\n--- Phân phối tiết (generate_lbg.py) ---')
            for k, v in lbg_periods:
                print(f'  PPCT {k}: {v}')

        yccd = lookup_yccd(gkey, entry['lesson_code'], entry['lesson_title'])
        if yccd:
            print('\n--- YCCĐ chính thức từ KHDH (yccd_khdh_data.json) ---')
            for it in yccd:
                print(f"  [{it.get('bai', '')}] (PPCT {it.get('ppct', '')})")
                for line in it.get('yccd', []):
                    print(f'    {line}')

        if entry['fidelity_status'] == 'exact':
            print('\n--- Mục tiêu (learning_objectives) ---')
            for o in les.get('learning_objectives') or []:
                print(f'  - {o}')

            cks = les.get('core_knowledge') or []
            if cks:
                print('\n--- Kiến thức cốt lõi (core_knowledge) ---')
                for ck in cks:
                    if isinstance(ck, dict):
                        print(f"  - {ck.get('concept', '')}: {ck.get('statement', '')}")
                    else:
                        print(f'  - {ck}')

            ft = les.get('full_transcript') or les.get('full_transcript_md') or ''
            # Bỏ tag <!-- page:X --> bị lệch để tránh Agent ghi nhầm số trang SGK
            ft_clean = re.sub(r'\n?<!--\s*page:\d+\s*-->\n?', '\n', ft).strip()
            print('\n--- Toàn văn bài học (đã bỏ tag page lệch & common_misconceptions) ---')
            print(ft_clean)

        if args.extract_dir:
            pdf_path = os.path.join(SGK_DIR, gcfg['pdf_rel'])
            saved = extract_pdf_pages_pure_python(
                pdf_path, entry['pdf_page_start'], entry['pdf_page_end'], args.extract_dir, gkey
            )
            print(f'\n--- Đã trích xuất {len(saved)} ảnh trang PDF gốc (pypdf) ---')
            for sp in saved:
                print(f'  {sp}')
        return

    # Khối 9..12 (chưa có trong manifest lớp 3-8)
    if gkey not in EXTRA_JSON_BOOKS:
        parser.error(f'Không hỗ trợ khối lớp: {args.grade}')
    jdata = load_json_book(EXTRA_JSON_BOOKS[gkey])
    lessons = jdata['lessons']
    if args.list:
        print(f"=== MỤC LỤC {jdata.get('title')} ===")
        for idx, les in enumerate(lessons, 1):
            m = les['metadata']
            print(f"  [{idx:2d}] {m.get('lesson_id')} | {m.get('lesson_title', m.get('lesson_name'))}")
        return
    if not args.lesson:
        parser.error('Cần truyền --lesson <mã_bài> hoặc --list')
    q = args.lesson.strip().lower()
    hit = None
    for les in lessons:
        m = les['metadata']
        lno = str(m.get('lesson_number', ''))
        lid = m.get('lesson_id', '').lower()
        lt = m.get('lesson_title', m.get('lesson_name', '')).lower()
        if q == lno or q == lid or q in lt or lid.endswith(f'bai{q.zfill(2)}'):
            hit = les
            break
    if not hit:
        print(f"Không tìm thấy '{args.lesson}' ở khối {gkey}.")
        sys.exit(1)
    m = hit['metadata']
    print(f"KHỐI {gkey} — {m.get('lesson_title', m.get('lesson_name'))} ({m.get('lesson_id')})")
    if m.get('pages'):
        print(f"Trang sách: {m['pages']}")
    print('\n--- Mục tiêu ---')
    for o in hit.get('learning_objectives') or []:
        print(f'  - {o}')
    ft = hit.get('full_transcript') or hit.get('full_transcript_md') or ''
    print('\n--- Toàn văn ---')
    print(ft.strip())


if __name__ == '__main__':
    main()
