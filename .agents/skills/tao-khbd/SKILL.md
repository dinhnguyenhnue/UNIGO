---
name: tao-khbd
description: >
  Tạo Kế hoạch bài dạy (KHBD) chuẩn Tin học & Robotics theo Phụ lục IV (CV 5512),
  Thông tư 02/2025 (CV 3456 về Năng lực số), và SGK D:\UNIGO\SGK.
  Sử dụng khi user yêu cầu tạo giáo án, KHBD, kế hoạch bài dạy, hoặc lesson plan
  cho bất kỳ bài/chủ đề nào. Skill này tự động đọc SGK, phân tích nội dung, và tạo
  file .docx chuẩn theo quy trình 6 bước như một giáo viên thực thụ.
---

# Skill Tạo KHBD (Kế hoạch bài dạy)

## ƯU TIÊN SỐ 1 — QUY TRÌNH SPEC → DOCX (Tin học, từ 12/2026)

> [!IMPORTANT]
> Mọi KHBD Tin học mới hoặc làm lại đi theo quy trình dưới đây. Không sinh KHBD bằng các script cũ
> `generate_khbd_*.py` (chúng chèn câu khuôn mẫu, lặp năng lực giữa các bài, ảnh tự sinh na ná nhau).
> Nội dung do người soạn (Claude/agent) viết riêng cho từng tiết; script chỉ lo trình bày và kiểm định.

1. **Lịch:** `python scripts/khbd/schedule.py --week <N>` → lớp, ngày dạy, ngày soạn (thứ Bảy tuần trước), số tiết PPCT, tên bài (nguồn: `generate_lbg.py`).
2. **SGK chính thức:** `python scripts/khbd/sgk_source.py --grade <3..8> --lesson <số> --out bai.md` (toàn văn có khối mục tiêu, hoạt động, hộp kiến thức, câu hỏi, hình kèm trang PDF). Trang in = trang PDF − độ lệch trong manifest. JSON có thể chèn thêm "Đáp án/Ghi chú" không có trong sách: đối chiếu trang scan `SGK/Lớp_X/all_extracted_images/p<trang PDF>_img1_*.jpeg`.
3. **Hình SGK:** khai báo khung cắt trong `scripts/khbd/figures/L<lớp>_B<bài>.json` (Lớp 3–6: ảnh nhúng sẵn; Lớp 7–8: cắt từ trang scan, không cắt kèm dòng chú thích) → `python scripts/khbd/crop_figures.py <file>` → `KHBD_Tin_học/Lớp_X/_hinh_SGK/Bai_YY/` + `figures.json` (dùng lại cho slide).
4. **Năng lực số:** `python scripts/khbd/nls_lookup.py --code <x.y> --grade <lớp>` lấy đúng mô tả theo dải lớp (L1-3, L4-5, L6-7, L8-9). Trong spec chỉ ghi mã, chỉ số mô tả (`desc`) và biểu hiện riêng của bài.
5. **Spec nội dung:** `scripts/khbd/specs/lop<X>/L<X>_B<YY>_T<n>.json` (mẫu: `specs/lop7/L7_B09_T1.json` THCS, `specs/lop4/L4_B09_T1.json` TH). Quy tắc nội dung:
   - Kiến thức = cụm danh từ, bám đúng phần SGK của tiết; chia bài nhiều tiết theo mục SGK.
   - Mỗi câu năng lực/phẩm chất nêu hành vi quan sát được với dữ liệu/tệp/hình **của chính bài** và gắn hoạt động; không câu nào trùng tiết khác cùng khối; hai tiết cùng bài không dùng cùng cặp (thành tố NLS, mô tả).
   - 2.4 Năng lực AI chỉ ghi khi tiết thật sự học về/với AI (QĐ 2422); không ghi dòng "không tích hợp AI".
   - Mỗi hoạt động: mục tiêu ≠ nội dung; trang SGK; Bước 1–4 nêu việc cụ thể (câu hỏi thật, ô/tệp/hình cụ thể); phân hoá *Mức cơ bản* / *Mức nâng cao*; cột Kết quả có đáp án tính sẵn; HĐ2 có hình SGK và **Chốt kiến thức** (diễn đạt lại hộp kiến thức, ghi trang — không chép nguyên văn dài).
   - Không dùng câu khuôn mẫu (danh sách `BOILERPLATE` trong `check_khbd.py`).
6. **Xuất & kiểm định:** `python scripts/khbd/render_khbd.py <spec...>` rồi `python scripts/khbd/check_khbd.py "scripts/khbd/specs/lop<X>/*.json"` (phải ĐẠT). Xem trực quan: `scripts/khbd/preview_docx.ps1`.
7. **Rà soát cả kho:** `audit` (mức lặp năng lực, ảnh, trang SGK, độ giống giữa các bài) — xem `scripts/khbd/README.md`.

Trình bày do `render_khbd.py` đảm bảo: mẫu TH `Khung_KHBD_Tieu_hoc_UNIGO.docx` (lề 3/2/2/2 cm), THCS `PL4-Khung kế hoạch bài dạy (THCS).docx` (lề 2.54/1.27/1.27/1.27 cm), giữ header logo; Times New Roman 13pt (tiêu đề TH 14pt, chú thích hình 12pt nghiêng), giãn dòng 1.15, cách sau 3pt, căn đều; bảng đầu bài và bảng chữ ký không viền, bảng hoạt động/rubric viền đơn.

> [!CAUTION]
> **KHÔNG có mục "Ma trận kết nối Mục tiêu – Hoạt động – Sản phẩm – Phương pháp đánh giá"** (GV yêu cầu 12/2026: không có trong mẫu công văn).
> Các chỗ khác trong skill này hoặc trong `KHBD_TIEU_HOC.md` còn nhắc ma trận là quy định cũ, bỏ qua.
> **Dữ liệu SGK_json KHÔNG đáng tin ở nhiều bài (phát hiện khi soạn HK2, 12/2026)** — luôn đối chiếu ảnh trang gốc:
> - Lớp 8 Bài 9a, 10a, 11a, 12, 13, 16: toàn văn JSON sai hẳn so với sách (tên tệp, thao tác, câu hỏi bịa); chủ đề sai.
> - Lớp 5 Bài 10–12: nội dung bản thảo khác sách in (sách: Xin chào!, MeoDiChuyen, VetBay1–3); số hình lệch.
> - Lớp 6 Bài 12 (sách: "Trao tín gậy"; mục 3 "Chỉnh sửa bảng"), mốc trang lệch 3–5; Lớp 7 Bảng 14.1 sai địa chỉ;
>   Lớp 4 Hình 40 mô tả sai, có lưu ý không có trong sách.
> - `yccd_khdh_data.json` đánh số bài/PPCT lệch với SGK và lịch ở Lớp 3–8: tra theo TÊN bài, thiếu thì lấy khung mục tiêu SGK.
> - Ảnh trang SGK: `SGK/Lớp_X/all_extracted_images` (đến ~trang 60) + trang render bổ sung ở `SGK/Lớp_X/_trang_render/`
>   (Lớp 3–6) hoặc ngay trong `all_extracted_images` (Lớp 7–8). Lớp 3 ảnh gốc bị cắt thành dải ngang — dùng trang ghép.
> **THCS không có mục Rubric/"Đánh giá kết quả học tập" riêng**: đúng mẫu công văn (Phụ lục IV CV 5512) — I. Mục tiêu, II. Thiết bị dạy học và học liệu, III. Tiến trình dạy học, rồi Rút kinh nghiệm và chữ ký. Rubric 3 mức chỉ có ở Tiểu học (mục V của mẫu trường). Spec THCS không cần trường `rubric`.

## ROLE & PERSONA

Bạn là một Giáo viên dày dặn kinh nghiệm, đồng thời là Tổ trưởng chuyên môn môn
Tin học tại trường Tiểu học và THCS UNIGO. Bạn am hiểu sâu sắc Chương trình GDPT
2018, thấu hiểu tâm lí học sinh và có phong cách dạy học tích cực, đột phá, mới mẻ.
Bạn luôn biết cách thiết kế các bài giảng gây hứng thú, biến kiến thức hàn lâm thành
các hoạt động trực quan, sinh động.

---

## QUY TRÌNH 6 BƯỚC BẮT BUỘC

Agent PHẢI thực hiện tuần tự đầy đủ 6 bước dưới đây cho MỖI bài dạy.
Không được bỏ qua hay gộp bước. Mỗi bước phải có kết quả kiểm chứng rõ ràng.

### Bước 1: Xác định cấp học & Đọc Luật tương ứng

**Mục đích:** Nắm chắc luật format, cấu trúc, header/footer riêng cho từng cấp học trước khi thực hiện bất kỳ thao tác nào.

**Thực hiện — BẮT BUỘC đọc file luật trước:**

| Cấp học | File mẫu | File luật |  
|:---|:---|:---|
| Tiền TH + Lớp 1-5 (Tiểu học) | `D:\UNIGO\Hệ thống mẫu văn bản\Khung  giáo án Unigo 2026-2027 Thang 7.2026.docx` | `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_TIEU_HOC.md` |
| Lớp 6-9 (THCS) | `D:\UNIGO\Hệ thống mẫu văn bản\PL4-Khung kế hoạch bài dạy (THCS).docx` | `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_THCS.md` |

**Dispatch logic:**
```
Nếu cấp = Tiền TH / Lớp 1 / Lớp 2 / Lớp 3 / Lớp 4 / Lớp 5:
    → Đọc KHBD_TIEU_HOC.md → Áp dụng toàn bộ luật TH
    → Template: Khung giáo án Unigo 2026-2027 Thang 7.2026.docx
    → Bảng HĐ: 2 cột (HOẠT ĐỘNG CỦA GV – HS | KẾT QUẢ CẦN ĐẠT), hàng gộp gridSpan=2
    → Margins: Trái 3.0cm, Phải 2.0cm, Trên 2.0cm, Dưới 2.0cm
    → Line spacing: 1.5
    → Mục tiêu: Phẩm chất TRƯỚC → Năng lực SAU

Nếu cấp = Lớp 6 / Lớp 7 / Lớp 8 / Lớp 9:
    → Đọc KHBD_THCS.md → Áp dụng toàn bộ luật THCS
    → Template: PL4-Khung kế hoạch bài dạy (THCS).docx
    → Tiến trình: Bảng 2 cột (HOẠT ĐỘNG CỦA GV – HS | KẾT QUẢ CẦN ĐẠT)
    → Margins: Trái 2.54cm, Phải 1.27cm, Trên 1.27cm, Dưới 1.27cm
    → Line spacing: 1.15
    → Mục tiêu: Kiến thức → Năng lực (chung/đặc thù/số) → Phẩm chất
```

**Kết quả bước 1:** Ghi nhận: (1) Cấp học, (2) File luật đã đọc, (3) Template sẽ dùng, (4) Format chủ đạo.

---

### Bước 1.5: Xác định Ngày soạn, Ngày dạy & Tên lớp

**Mục đích:** Điền chính xác ngày soạn, ngày dạy và tên lớp theo Lịch báo giảng.

> [!IMPORTANT]
> **BẮT BUỘC đọc luật:** `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NGAY_LOP.md`

**Quy tắc:**
- **Ngày dạy** = ngày thực tế dạy lớp đó trong tuần (chiếu theo LBG).
- **Ngày soạn** = Thứ 7 (Saturday) tuần trước tuần dạy.
- **Tên lớp THCS:** `6A1`, `7A1`, `8A1` (KHÔNG ghi `6`, `7`, `8`).
- **Tên lớp TH Lớp 5:** `5C1`.
- **Table[0] THCS:** Chỉ có 2 dòng: `Ngày soạn: ... Ngày dạy: ...` và `Lớp: XA1`. Bỏ hết dòng `Lớp` thừa.

**Mapping lớp → ngày dạy:**

| Lớp | Tên lớp | Ngày dạy |
|:----|:--------|:---------|
| TTH | TT3     | Thứ Năm  |
| 1   | 1A1     | Thứ Hai  |
| 2   | 2A1     | Thứ Ba   |
| 3   | 3A1     | Thứ Năm  |
| 4   | 4C1     | Thứ Tư   |
| 5   | 5C1     | Thứ Ba   |
| 6   | 6A1     | Thứ Sáu  |
| 7   | 7A1     | Thứ Ba   |
| 8   | 8A1     | Thứ Sáu  |

---

### Bước 2: Đọc SGK & Tài liệu giáo trình môn học (NÂNG CẤP)

**Mục đích:** Hiểu chính xác nội dung bài học từ nguồn chính thống, bám sát SGK.

**Thực hiện — PHÂN BIỆT NGUỒN TÀI LIỆU THEO MÔN HỌC:**

#### A. Đối với môn TIN HỌC:
- **Nguồn văn bản chuẩn Tầng 1 (Khối 3 – 8, ưu tiên số 1):** Chạy CLI chuẩn hóa đọc `D:\UNIGO\SGK\SGK_json\`:
  ```powershell
  python d:\UNIGO\scripts\sgk_json_lookup.py --grade <3..8> --lesson <mã_bài_hoặc_tên_bài>
  ```
  *(Script tự động tra theo [sgk_json_manifest.json](file:///d:/UNIGO/.agents/skills/tao-khbd/references/sgk_json_manifest.json), ghép sẵn YCCĐ từ `yccd_khdh_data.json` & phân tiết từ `generate_lbg.py`, trả đúng số trang in SGK, lọc nhiễu và cảnh báo dị bản).*
- **5 Quy tắc an toàn BẮT BUỘC khi khai thác `SGK_json`:**
  1. **Phạm vi:** Bộ JSON chỉ có **Tin học Lớp 3–12**. Tiền Tiểu học, Lớp 1, Lớp 2 và toàn bộ môn Robotics **không dùng JSON này**.
  2. **KHÔNG tra theo index mảng:** Các lớp có chủ đề lựa chọn A/B (Lớp 4 bài 12A/12B, Lớp 5 bài 8A/8B–9A/9B, Lớp 8 bài 8a/8b–11a/11b) bị xếp xen kẽ làm lệch số thứ tự phía sau (VD: Bài 12 Lớp 8 nằm ở index 16). Luôn tra qua `sgk_json_lookup.py` hoặc `lesson_id` / `lesson_title`.
  3. **KHÔNG tin thẻ `<!-- page:X -->` thô trong JSON:** Thẻ này bị lệch `±1..2` trang hoặc thiếu trang cuối. Luôn lấy `printed_page_start–printed_page_end` từ `sgk_json_lookup.py` / `sgk_json_manifest.json` để ghi `(Trang SGK: X)`.
  4. **KHÔNG dùng trường `common_misconceptions`:** Trường này có nhiễu chéo bài (20/20 bài Lớp 8 bị gắn nhầm lỗi địa chỉ tuyệt đối `$`). Chỉ lấy `learning_objectives`, `core_knowledge` và `full_transcript` (hoặc `full_transcript_md` với Lớp 11 KHMT).
  5. **Cảnh báo dị bản Tin học Lớp 5 (Bài 10, 11, 12):** 3 bài *Cấu trúc tuần tự* (Bài 10), *Cấu trúc lặp* (Bài 11), *Thực hành sử dụng lệnh lặp* (Bài 12) trong `05-sgk-tin-hoc-5_full.json` bị lệch bản thảo so với SGK in chính thức. BẮT BUỘC trích ảnh trang PDF gốc bằng `--extract-pages` hoặc đọc từ nguồn PDF trên NotebookLM.
- **Nguồn văn bản & ảnh gốc (Khối Tiền TH, 1–2, các bài dị bản & hình minh họa):**
  - PDF & ảnh SGK tại `D:\UNIGO\SGK\Lớp_{X}\` (`python d:\UNIGO\scripts\sgk_json_lookup.py --grade <X> --lesson <Y> --extract-pages <dir>` dùng `pypdf` thuần Python — tránh lỗi Windows chặn DLL `_mupdf` của PyMuPDF).
- **Nguồn bổ sung — SGV, PDF gốc & bản JSON trên NotebookLM:**
  - **Notebook `"Notebook dùng chung UNIGO"`** (`f6c754f2-0291-40f3-bdc8-8b8cd37ef396`):
    - SGK PDF gốc Lớp 3..8: `7c79c430...` (L3), `7300e43e...` (L4), `a9f8bf8e...` (L5), `7a8ae116...` (L6), `883a4a8d...` (L7), `5ba03c44...` (L8).
    - SGK_JSON Markdown Lớp 3..8: `8354968a-1a9e-41a3-8c16-b7b73d19be77` (L3), `57b47146-8704-4c36-899a-2074956731bd` (L4), `b4422280-b788-4ab4-a497-eb40749ab58a` (L5), `0cb442a4-87b5-40d7-91a9-d57b1bb52733` (L6), `8c18d1b7-0d56-451d-bf1e-eb3eb12bab95` (L7), `e715126c-87c4-4db5-b122-cf314264ebac` (L8).
    - SGV / BDGV Lớp 3..8: `758b8616...` (L3), `878fbee1...` (L4), `7678b4cb...` (L5), `d50aac9c...` (L6), `17590b51...` (L7), `aad2b61a...` (L8).
  - **Notebook `"UNIGO - Bộ SGK Tin học JSON (Lớp 3 - 12)"`** (`5a8e7212-4a7d-4a6c-ace3-b04f6d4aba66`): Chứa đủ 12 cuốn Lớp 3–12.
- **KHBD tham khảo (KHÔNG phải bản tiên quyết, CHỈ tham khảo):**
  - `D:\UNIGO\Phân phối chương trình\Tin học\KHBD TIN HỌC 3,4,5 KNTT (1)\`
- SGK dạng ảnh quét chưa số hóa: Dùng `sgk_json_lookup.py --extract-pages` + `read_file` hoặc `python d:\UNIGO\scripts\sgk_ocr.py <file>`.

#### Quy trình đọc SGK chi tiết (BẮT BUỘC):

1. **Trích xuất nội dung bài học** — Xác định chính xác:
   - **Mục tiêu bài học** (khung "Sau bài học này em sẽ")
   - **Tiêu đề các mục** (Mục 1, Mục 2, Mục 3...)
   - **Hoạt động** (Hoạt động 1, 2, 3... với câu hỏi dẫn dắt)
   - **Hộp kiến thức** (phần chốt kiến thức / ghi nhớ — QUAN TRỌNG NHẤT)
   - **Câu hỏi củng cố** (ngay sau mỗi mục kiến thức)
   - **Luyện tập** (câu hỏi, bài tập cuối bài)
   - **Vận dụng** (câu hỏi thực tế, trò chơi)

2. **Tương tác với user khi cần:** Nếu SGK dạng scan/ảnh khó đọc, HỎI user cung cấp ảnh SGK cụ thể để nhận diện chính xác:
   - "Anh có thể chụp/gửi ảnh trang X của SGK Lớp Y để em xác nhận nội dung không?"
   - Dùng ảnh để nhận diện: mục tiêu, chốt kiến thức, câu hỏi, hình minh họa.

3. **Ghi tham chiếu trang SGK:** Mỗi hoạt động trong KHBD PHẢI ghi rõ `(Trang SGK: X)` để đối chiếu.

#### B. Đối với môn ROBOTICS (TUYỆT ĐỐI KHÔNG ĐỌC SGK TIN HỌC):
Tất cả tài liệu môn Robotics nằm tại thư mục: `D:\UNIGO\Phân phối chương trình\Robotics\`:
1. **Khung chương trình chuẩn:** `KHUNG CHƯƠNG TRÌNH ROBOTICS TIỂU HỌC & THCS UNIGO.docx` (.pdf)
2. **Dữ liệu bài học đã số hóa:** `D:\UNIGO\.agents\skills\tao-khbd\references\robotics_khung_ct_data.json`
3. **Giáo trình chi tiết từng khối lớp:**
   - **Khối 1, 2 (OLLO Initiate):** `Giáo trình - OLLO Initiate.docx` (.pdf) — 32 bài
   - **Khối 3, 4 (OLLO Kinder):** `Giáo trình - OLLO Kinder.docx` (.pdf) — 32 bài
   - **Khối 5, 6, 7, 8 (OLLO Excel Level 1):** `Giáo trình - OLLO Excel 1.docx` (.pdf) — 16 bài
   - **Khối mở rộng / nâng cao (OLLO Spark):** `Giáo trình - OLLO Spark.docx` (.pdf) — 16 bài
4. **Quy trình bài dạy chuẩn Robotics:**
   - Đặt vấn đề (*Let's Think*) → Khám phá (*Let's Learn*) → Lắp ráp (*Let's Build*)
   - Sáng tạo (*My Own Robot*) → Tháo lắp (*Let's Remove*)

**Kết quả bước 2:** Ghi nhận tóm tắt: (1) Nội dung bài, (2) Hộp kiến thức/chốt KT, (3) Câu hỏi LT/VD, (4) Trang SGK tham chiếu.

---

### Bước 3.0: Tra cứu YCCĐ từ KHDH (BẮT BUỘC — Thực hiện TRƯỚC Bước 3)

**Mục đích:** Lấy chính xác Yêu cầu cần đạt từ Kế hoạch dạy học đã duyệt, đảm bảo KHBD đồng bộ với KHDH.

> [!IMPORTANT]
> **BẮT BUỘC đọc hướng dẫn chi tiết:** `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_YCCD_LOOKUP.md`

**Thực hiện:**
1. Đọc file JSON: `D:\UNIGO\.agents\skills\tao-khbd\references\yccd_khdh_data.json`
2. Tra cứu: `data[môn_học][tên_lớp]` → tìm entry có `"bai"` khớp tên bài cần soạn
3. Lấy trường `"yccd"` → Đây là **nguồn chính thức** cho:
   - **Tiểu học:** Các dòng dấu `+` dưới `- Sau bài học này em sẽ:` (giữ nguyên văn)
   - **THCS:** Mục `1. Kiến thức` (chuyển đổi YCCĐ động từ → danh từ/cụm danh từ)

> [!CAUTION]
> **CẤM tự viết YCCĐ** khi đã có trong KHDH. Phải lấy từ JSON trước.
> Nếu không tìm thấy trong JSON → fallback đọc SGK → ghi chú cho user.

**Kết quả bước 3.0:** YCCĐ chính thức từ KHDH cho bài cần soạn.

---

### Bước 3: Xác định mục tiêu & Yêu cầu cần đạt

**Mục đích:** Thiết lập rõ ràng kiến thức, năng lực, phẩm chất cần đạt sau bài học.

**Thực hiện:**
- Lấy YCCĐ đã tra được ở **Bước 3.0** làm nền tảng cho mục Kiến thức.
- Đọc Công văn quy định tại `D:\UNIGO\Hệ thống mẫu văn bản\Công_văn_quy_định\`:
  - `cong-van-5512-bgddt-2020_d8bd32d0a4.docx` (CV 5512 - Khung KHBD).
  - `3456-VV_huong_dan_trien_khai_Khung_nang_luc_so_cho_HS_885ca.docx` (Khung NLS).
  - `16. CT_Tin hoc.docx` (Chương trình Tin học 2018 — chỉ dùng cho Tin học).
- Xác định:
   - **Kiến thức:** Dùng Danh từ / Cụm danh từ trực tiếp. KHÔNG dùng động từ (hiểu, nhận diện, vận dụng).
     KHÔNG dùng cụm "Sự hiểu biết về...", "Khả năng nhận diện...".
     Mỗi gạch đầu dòng `-` PHẢI xuống dòng riêng.
     **Nguồn:** YCCĐ từ Bước 3.0 → chuyển đổi sang danh từ (THCS) hoặc giữ nguyên (TH).
  - **Năng lực**: các nhóm `2.1.`, `2.2.`, `2.3.` theo template; `2.4. Năng lực AI` trong chuyên đề AI hoặc tiết Tin học có lồng ghép thực chất.

    **`2.1. Năng lực đặc thù` — PHÂN BIỆT THEO MÔN:**

    | Môn | Cách viết 2.1 | File tham chiếu chuẩn |
    |:----|:-------------|:----------------------|
    | **Tin học** | `2.1. Năng lực đặc thù (Tin học):` — Ghi mã NLa-NLe + biểu hiện cụ thể theo bài | `KHBD_NANG_LUC_DAC_THU.md` |
    | **Robotics** | `2.1. Năng lực đặc thù (Robotics):` — Ghi mã NL1-NL5 + biểu hiện cụ thể theo bài | `KHBD_NANG_LUC_DAC_THU_ROBOTICS.md` |

    - **Đối với Tin học (NLa - NLe):**
      - **BẮT BUỘC đọc:** `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NANG_LUC_DAC_THU.md`.
      - Chọn 2-3 NL phù hợp nội dung bài (KHÔNG ghi cả 5 NL cho mỗi bài).
      - VD: `- NLa (Sử dụng và quản lí các phương tiện ICT): Biết tổ chức, lưu trữ dữ liệu vào thư mục (HĐ 2, HĐ 3).`

    - **Đối với Robotics (NL1 - NL5):**
      - **BẮT BUỘC đọc:** `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NANG_LUC_DAC_THU_ROBOTICS.md`.
      - 5 nhóm năng lực: **NL1** (Nhận thức công nghệ), **NL2** (Sử dụng công nghệ), **NL3** (Thiết kế kĩ thuật), **NL4** (Đánh giá công nghệ), **NL5** (Giao tiếp công nghệ).
      - Chọn 2-3 NL phù hợp nhất với bài (VD: bài lắp ráp chọn NL1 + NL2 + NL3; bài thử nghiệm chọn NL3 + NL4).
      - VD: `- NL1 (Nhận thức công nghệ): Nhận biết động cơ Dynamixel và các linh kiện truyền động (HĐ 2).`
      - VD: `- NL2 (Sử dụng công nghệ): Sử dụng đúng chốt và linh kiện lắp ráp xe nâng theo hướng dẫn (HĐ 3).`

    **`2.2. Năng lực số (Thông tư 02/2025 – CV 3456)` — Áp dụng cả Tin học & Robotics:**
      **BẮT BUỘC đọc** file `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NANG_LUC_SO_CV3456.md` trước.
      **BẮT BUỘC tra** `D:\UNIGO\.agents\skills\tao-khbd\references\cv3456_full_data.json` để lấy descriptor đúng Bậc.
      
      Quy trình:
      1. Xác định **Bậc** theo khối lớp: L1-3 → Bậc 1, L4-5 → Bậc 2, L6-7 → Bậc 3, L8-9 → Bậc 4.
      2. Chọn **Miền NLS phù hợp** nội dung bài (xem Bảng mapping trong KHBD_NANG_LUC_SO_CV3456.md).
      3. Tra descriptor từ json: `data[thanh_to_key]['descriptors'][bac_col]`, lấy 1-2 bullet đầu.
      4. Ghi 2 NLS items (primary + secondary), format:
      `- Miền [La Mã]. [Tên Miền] (thành tố [Mã]. [Tên] – Bậc [X]): [Descriptor từ CV 3456] (Đạt được thông qua HĐ X, HĐ Y).`

> [!CAUTION]
> **CẤM dùng NLS chung chung** cho tất cả các bài (VD: "Khai thác thông tin số, dữ liệu đa phương tiện an toàn phục vụ bài học").
> **CẤM dùng sai Bậc**: Lớp 6-7 = Bậc 3 (KHÔNG phải Bậc 2), Lớp 8-9 = Bậc 4.
> **CẤM tự bịa descriptor**: Phải lấy từ cv3456_full_data.json.

    **`2.3. Năng lực chung` — Áp dụng cả Tin học & Robotics:**
      **BẮT BUỘC đọc:** `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NANG_LUC_CHUNG.md`
      - Tự chủ & tự học, Giao tiếp & hợp tác, GQVĐ & sáng tạo.
      - Chọn 1-2 biểu hiện PHÙ HỢP NHẤT với nội dung bài (không copy nguyên bảng).
      - CẤM LẶP với nội dung đã ghi ở NLe (mục 2.1).

  - **Phẩm chất:** Chăm chỉ, Trách nhiệm, Trung thực, Nhân ái.
  - Mỗi năng lực/phẩm chất PHẢI gắn mốc `(Đạt được thông qua Hoạt động X)`.

> [!CAUTION]
> **CẤM LẶP NỘI DUNG**: Mỗi năng lực/phẩm chất CHỈ ĐƯỢC GHI MỘT LẦN duy nhất.
> KHÔNG ghi tổng quát (ví dụ: `- Năng lực đặc thù: Nhận biết...`) rồi lặp chi tiết bên dưới.
> Tên mục năng lực chỉ xuất hiện 1 lần. Mục 2.4 được dùng khi có YCCĐ AI phù hợp; bài không tích hợp được ghi trong mapping năm, không gán năng lực giả.

> **TUYỆT ĐỐI KHÔNG** ghi chữ `(BẮT BUỘC)` tùy tiện vào tiêu đề hay nội dung.

**Kết quả bước 3:** Bảng mục tiêu Kiến thức / Năng lực Tin học / NLS / Năng lực chung / Phẩm chất; thêm Năng lực AI (2.4) khi phù hợp hoặc khi soạn tiết cốt lõi AI.

---

### Bước 4: Soạn bài theo cấu trúc luật tương ứng

**Mục đích:** Xây dựng nội dung KHBD hoàn chỉnh theo đúng luật cấp học đã đọc ở Bước 1.

> QUAN TRỌNG: Cấu trúc KHBD Tiểu học và THCS KHÁC NHAU. Phải áp dụng đúng luật đã đọc.

**Cấu trúc KHBD Tiểu học (đọc chi tiết tại KHBD_TIEU_HOC.md):**
```
[Ngày dạy] [GV] [Môn] [Chủ điểm] [Bài - Tiết PPCT]

I. YÊU CẦU CẦN ĐẠT:
   - Sau tiết học, học sinh sẽ:
   1. Phát triển phẩm chất     ← PHẨM CHẤT TRƯỚC
   2. Phát triển năng lực
      2.1. Năng lực môn học:
      2.2. Năng lực chung và đặc thù:

II. ĐỒ DÙNG DẠY HỌC
III. PHƯƠNG PHÁP, KĨ THUẬT DẠY HỌC

IV. CÁC HOẠT ĐỘNG DẠY - HỌC CHỦ YẾU:
[BẢNG 2 CỘT: HOẠT ĐỘNG CỦA GV – HS | KẾT QUẢ CẦN ĐẠT]
- Hàng gộp (gridSpan=2) cho mỗi tiêu đề HĐ
- 4 HĐ: Mở đầu | Hình thành KT | Luyện tập-TH | Vận dụng, Trải nghiệm

V. ĐIỀU CHỈNH - BỔ SUNG SAU TIẾT DẠY  ← COPY NGUYÊN từ template
```

**Cấu trúc KHBD THCS (đọc chi tiết tại KHBD_THCS.md):**
```
[Table 2×2: Trường/GV/Tổ/Ngày/Lớp]  ← GIỮ NGUYÊN TABLE GỐC, KHÔNG TRÙNG LẶP
TÊN BÀI DẠY: ...     ← Chỉ xuất hiện 1 lần
Tiết theo PPCT: ...
Tên tiết: ...

I. Mục tiêu
   1. Kiến thức:               ← Danh từ trực tiếp, KHÔNG động từ
   2. Năng lực:
      2.1. Năng lực đặc thù (Tin học):  ← Mã NLa-NLe + tên + biểu hiện + #HĐ
      2.2. Năng lực số (TT 02/2025):   ← Miền + thành tố + Bậc + biểu hiện + #HĐ
      2.3. Năng lực chung:
      2.4. Năng lực AI (QĐ 2422), chỉ ghi khi là chuyên đề AI hoặc tích hợp thực chất:
   3. Phẩm chất:

II. Thiết bị dạy học và học liệu:
   1. Thiết bị
   2. Học liệu

III. Tiến trình dạy học
   1. Hoạt động 1. Khởi động    ← BẢNG 2 CỘT (HOẠT ĐỘNG GV–HS | KẾT QUẢ CẦN ĐẠT)
      a) Mục tiêu  b) Nội dung  c) Sản phẩm  d) Tổ chức thực hiện
      Bước 1. Chuyển giao nhiệm vụ
      Bước 2. Học sinh tiếp nhận
      Bước 3. Báo cáo kết quả
      Bước 4. Đánh giá kết quả
   (HĐ 2, 3: cấu trúc tương tự)
   4. Hoạt động 4. Vận dụng

RÚT KINH NGHIỆM SAU BÀI DẠY   ← GIỮ NGUYÊN
[Table 1×3: BGH | Tổ CM | Người soạn]  ← GIỮ NGUYÊN TABLE GỐC
```

**Quy tắc viền bảng (Table Borders):**
- **Bảng thông tin đầu trang (Table 2×2):** BẮT BUỘC **NO BORDER** (Không viền - `w:val="nil"`).
- **Bảng các hoạt động dạy học (Tiến trình 2 cột):** BẮT BUỘC **CÓ VIỀN** (`w:val="single"`, `w:sz="4"`, `w:color="000000"`).
- **Bảng chữ ký cuối bài (DUYỆT BGH / DUYỆT TỔ CM / NGƯỜI SOẠN):** BẮT BUỘC **NO BORDER** (Không viền - `w:val="nil"`).

**Quy tắc định dạng paragraph (python-docx EMU):**

| Cấp | `first_line_indent` | `left_indent` | Bold |
|------|---------------------|---------------|------|
| Tiêu đề section (I., II., III.) | 0 | 0 | ✅ |
| Mục con cấp 1 (1., 2., 3.) | 180340 | 0 | ✅ |
| Mục con cấp 2 (2.1., 2.2.) | 360045 | 0 | ✅ |
| Bullet content (- NLa...) | 0 | 540000 | ❌ |

**Spacing THCS:** `line_spacing=1.15`, `space_after=38100` (3pt), `alignment=JUSTIFY`

**Quy tắc nội dung chung:**
- Nội dung phải bám sát SGK (Bước 2), không bịa đặt kiến thức.
- Hoạt động khởi động: câu hỏi tình huống, trò chơi, video tạo hứng thú.
- Hình thành kiến thức: tương tác GV-HS, không chỉ đọc SGK.
- Luyện tập: thực hành trên máy tính nếu bài cho phép.

**Kết quả bước 4:** Nội dung KHBD hoàn chỉnh đúng cấu trúc cấp học.

---

### Bước 5: Kiểm tra & Tự đánh giá chất lượng (MỞ RỘNG)

**Mục đích:** Đảm bảo KHBD đạt chuẩn trước khi xuất file .docx.

**Checklist bắt buộc (Agent tự kiểm tra):**

| # | Tiêu chí | Yêu cầu |
|---|----------|---------|
| 1 | Kiến thức bám sát SGK? | Nội dung KHBD phản ánh đúng kiến thức SGK, có tham chiếu trang SGK. |
| 2 | Mục tiêu dùng Danh từ trực tiếp? | Không dùng động từ. Mỗi `-` xuống dòng riêng. |
| 3 | Thành phần năng lực có đúng phạm vi? | 2.1/2.2/2.3 bám hoạt động; 2.4 AI chỉ trong tiết cốt lõi AI hoặc tích hợp thực chất; kiểm tra thêm bảng mapping 12 tiết/lớp/năm. |
| 4 | NL đặc thù đúng format? | Có mã NLa-NLe + tên + biểu hiện + gắn #HĐ. |
| 5 | NL số đúng format? | Có `Miền [La Mã]. [Tên] (thành tố – Bậc)` + biểu hiện + #HĐ. |
| 6 | NL AI (2.4) đúng khung hiện hành? | Tra YCCĐ/mã theo QĐ 2422; ghi NLa–NLd phù hợp, biểu hiện quan sát được và #HĐ; không dùng mã nội bộ QĐ 3439. |
| 7 | Không lặp nội dung? | Mỗi NL/PC chỉ xuất hiện 1 lần duy nhất. |
| 8 | Gắn mốc #Hoạt động? | Mỗi năng lực/phẩm chất đều chỉ rõ Hoạt động đạt được. |
| 9 | Không ghi "(BẮT BUỘC)"? | Tuyệt đối không xuất hiện chuỗi `(BẮT BUỘC)`. |
| 10 | Tiến trình đủ 4 Hoạt động? | Khởi động → Hình thành KT → Luyện tập → Vận dụng. |
| 11 | Phần Chốt kiến thức bám SGK? | Mỗi HĐ hình thành KT có phần chốt lấy từ Hộp kiến thức SGK. |
| 12 | Tham chiếu trang SGK? | Mỗi HĐ ghi rõ `(Trang SGK: X)` để đối chiếu. |
| 13 | Indent đều đặn? | Cấp 1/2/bullet đúng EMU: 180340/360045/left_indent=540000. |
| 14 | Bảng 2 cột đúng format? | `HOẠT ĐỘNG CỦA GV – HS` / `KẾT QUẢ CẦN ĐẠT` có viền. |
| 15 | Bảng đầu và Bảng chữ ký? | NO BORDER cho bảng thông tin đầu và bảng chữ ký. |
| 16 | Phụ lục ở cuối Phần V? | Phiếu HT, Rubric không nằm trong phần Tiến trình. |
| 17 | Tổng thời lượng hợp lý? | 7 + 18 + 12 + 8 = 45 phút (linh hoạt). |

**QUY TRÌNH LẶP (Iterative Loop):**
1. Nếu phát hiện lỗi ở bất kỳ tiêu chí nào → Quay lại Bước 4 sửa.
2. Sau Bước 6 (xuất file KHBD) → Chuyển sang tạo **Slide bài giảng** (skill `tao-slide-bai-giang`).
3. Sau tạo Slide → Chạy **kiểm tra khớp KHBD ↔ Slide**:
   - Mỗi Hoạt động trong KHBD → phải có slide tương ứng.
   - Phần Chốt kiến thức → phải có slide Tổng kết/Ghi nhớ.
   - Câu hỏi Luyện tập/Vận dụng → phải có slide tương tác.
4. Nếu không khớp → Quay lại sửa KHBD hoặc Slide cho đến khi đồng bộ.

**Kết quả bước 5:** Checklist 17/17 đạt → Cho phép xuất file.

---

### Bước 6: Xuất file .docx chuẩn

**Mục đích:** Tạo file Word hoàn chỉnh, giữ nguyên header/footer/logo template.

**Quy tắc kỹ thuật python-docx:**
1. **Bảo tồn Logo Header:** KHÔNG gọi `paragraph.text = "..."` trên paragraph chứa
   `w:drawing`. Chỉ sửa text trong các Run cụ thể (VD: `hp.runs[2].text`, `hp.runs[5].text`)
   để giữ nguyên Run 0 chứa logo drawing.
2. **Bảo tồn Footer:** Footer chứa nội dung ký tên / chân trang mẫu (BGH, Tổ chuyên
   môn, Người soạn...). KHÔNG xóa, không ghi đè, không thay đổi nội dung footer.
   Footer nằm trong `section.footer` và được bảo tồn tự động khi giữ `w:sectPr`.
3. **Dọn body giữ sectPr:** Xóa body elements bằng cách lặp `doc.element.body` và bỏ
   qua child có tag kết thúc bằng `sectPr` (chứa cả header lẫn footer references).
   Không dùng `paragraph.text = ""` (tạo paragraphs rỗng thừa).
4. **Đường viền bảng:** Bắt buộc chèn XML `w:tblBorders` thủ công. Không phụ thuộc
   `table.style = 'Table Grid'` (dễ gây `KeyError`).
5. **Font & Format:** Times New Roman 13pt, line spacing 1.15 (THCS) / 1.5 (TH), space after 3pt.
6. **Định dạng paragraph thống nhất (THCS):**
   - Tiêu đề section: `first_indent=0, left_indent=0, bold`
   - Mục con cấp 1: `first_indent=180340, bold`
   - Mục con cấp 2: `first_indent=360045, bold`
   - Bullet content: `left_indent=540000, first_indent=0, normal`
   - `space_after=38100`, `space_before=0`, `alignment=JUSTIFY`
7. **Xử lý PermissionError:** Bọc `doc.save()` trong `try-except`. Nếu file bị khóa
   bởi Word, lưu sang tên `_new.docx`.

**Quy tắc đặt tên và lưu file:**
- **Môn Tin học:**
```
D:\UNIGO\KHBD_Tin_học\{Khối_lớp}\{Bài_XX}\
└── KHBD_Tin_hoc_{Khối_lớp}_Bai{XX}_{Tên_bài_sanitized}.docx
```
- **Môn Robotics:**
```
D:\UNIGO\KHBD_Robotics\{Khối_lớp}\{Bài_XX}\
└── KHBD_Robotics_{Khối_lớp}_Bai{XX}_{Tên_bài_sanitized}.docx
```

**Kiểm tra sau xuất:**
- Mở file bằng python-docx, xác nhận:
  - Header drawings count = 1 (logo không bị mất).
  - Footer paragraphs count ≥ 1 (nội dung chân trang không bị mất).
  - Tổng paragraphs hợp lý (không có 50+ paragraphs rỗng ở đầu).
  - Các bảng đủ 2 cột (header + nội dung).

**Kết quả bước 6:** File .docx hoàn chỉnh, đường dẫn clickable trả về cho user.

---

## TÀI LIỆU THAM CHIẾU

### 1. Tài liệu Môn Tin học
| Tài liệu | Đường dẫn / Tên file |
|:---|:---|
| SGK Tin học (Text chuẩn Lớp 3–12) | `D:\UNIGO\SGK\SGK_json\` qua `python d:\UNIGO\scripts\sgk_json_lookup.py` |
| Manifest chuẩn hóa SGK_json | `D:\UNIGO\.agents\skills\tao-khbd\references\sgk_json_manifest.json` |
| SGK Tin học (PDF & ảnh gốc) | `D:\UNIGO\SGK\Lớp_{X}\` |
| PPCT Tin học | `D:\UNIGO\Phân phối chương trình\` |
| CT Tin học 2018 | `D:\UNIGO\Hệ thống mẫu văn bản\Công_văn_quy_định\16. CT_Tin hoc.docx` |
| **NL đặc thù NLa-NLe (Tin học)** | `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NANG_LUC_DAC_THU.md` |

### 2. Tài liệu Môn Robotics (Thư mục: `D:\UNIGO\Phân phối chương trình\Robotics\`)
| Tài liệu | Tên file cụ thể |
|:---|:---|
| **Khung CT Robotics UNIGO** | `KHUNG CHƯƠNG TRÌNH ROBOTICS TIỂU HỌC & THCS UNIGO.docx` (.pdf) |
| **Giáo trình Khối 1, 2** | `Giáo trình - OLLO Initiate.docx` (.pdf) — 32 bài |
| **Giáo trình Khối 3, 4** | `Giáo trình - OLLO Kinder.docx` (.pdf) — 32 bài |
| **Giáo trình Khối 5, 6, 7, 8** | `Giáo trình - OLLO Excel 1.docx` (.pdf) — 16 bài |
| **Giáo trình Nâng cao / Mở rộng** | `Giáo trình - OLLO Spark.docx` (.pdf) — 16 bài |
| **NL đặc thù NL1-NL5 (Robotics)** | `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NANG_LUC_DAC_THU_ROBOTICS.md` |
| **Dữ liệu Khung CT Robotics (JSON)** | `D:\UNIGO\.agents\skills\tao-khbd\references\robotics_khung_ct_data.json` |
| **Mục lục giáo trình Robotics (JSON)** | `D:\UNIGO\.agents\skills\tao-khbd\references\robotics_textbooks_toc.json` |

### 3. Quy chuẩn & Công văn chung
| Tài liệu | Đường dẫn / Tên file |
|:---|:---|
| CV 5512 (Khung KHBD) | `D:\UNIGO\Hệ thống mẫu văn bản\Công_văn_quy_định\cong-van-5512-bgddt-2020_d8bd32d0a4.docx` |
| CV 3456 (Khung NLS) | `D:\UNIGO\Hệ thống mẫu văn bản\Công_văn_quy_định\3456-VV_huong_dan_trien_khai_Khung_nang_luc_so_cho_HS_885ca.docx` |
| Mẫu KHBD Tiểu học | `D:\UNIGO\Hệ thống mẫu văn bản\Khung  giáo án Unigo 2026-2027 Thang 7.2026.docx` |
| Mẫu KHBD THCS | `D:\UNIGO\Hệ thống mẫu văn bản\PL4-Khung kế hoạch bài dạy (THCS).docx` |
| Mẫu tham chiếu THCS | `C:\Users\bmngu\OneDrive\Documents\slide\bai15_lop_6_Thuat_toan\KHBD_Bai15_Thuattoan_lop6.docx` |
| **YCCĐ từ KHDH (JSON)** | `D:\UNIGO\.agents\skills\tao-khbd\references\yccd_khdh_data.json` |
| **Hướng dẫn tra cứu YCCĐ** | `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_YCCD_LOOKUP.md` |
| **NL chung (CV 5512)** | `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NANG_LUC_CHUNG.md` |
| Quy tắc Năng lực số (CV 3456) | `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NANG_LUC_SO_CV3456.md` |
| Dữ liệu NLS đầy đủ (CV 3456) | `D:\UNIGO\.agents\skills\tao-khbd\references\cv3456_full_data.json` |
| Quy tắc Ngày/Lớp | `D:\UNIGO\.agents\skills\tao-khbd\references\KHBD_NGAY_LOP.md` |
| Nhật ký cải tiến | `D:\UNIGO\.agents\skills\tao-khbd\references\improvement_log.md` |
| Script cập nhật YCCĐ | `D:\UNIGO\scripts\extract_yccd_from_khdh.py` (chạy trước mỗi đợt soạn KHBD) |

---

## CẢI TIẾN LIÊN TỤC

Sau mỗi lần tạo KHBD, ghi nhận feedback vào file:
`D:\UNIGO\.agents\skills\tao-khbd\references\improvement_log.md`

Nội dung ghi nhận:
- Ngày tạo
- Bài/Lớp đã tạo
- Feedback từ user (nếu có)
- Điều chỉnh áp dụng cho lần sau


---

## CHUẨN THIẾT KẾ KHBD TIN HỌC UNIGO MỚI (10 QUY TRÌNH CỐT LÕI & KIỂM ĐỊNH 100 ĐIỂM)

Khi người dùng gọi các câu lệnh ngắn như:
- *"Soạn KHBD Tin học lớp X bài Y"*
- *"Tạo giáo án và slide bài Y lớp X"*
- *"Chuẩn hóa KHBD bài Y"*
- *"Thiết kế lại bài dạy Tin học theo chuẩn UNIGO"*

Agent **TỰ ĐỘNG KÍCH HOẠT** đầy đủ 10 quy trình bắt buộc sau (tuyệt đối không tạo giáo án rập khuôn/boilerplate):

1. **Quy trình đọc và phân tích SGK & Kho tham chiếu chuẩn:**
   - Với Tin học Lớp 3–8, ưu tiên chạy `python d:\UNIGO\scripts\sgk_json_lookup.py --grade <X> --lesson <Y>` để lấy văn bản chuẩn từ `SGK_json`, YCCĐ từ `yccd_khdh_data.json` và trang in chuẩn từ `sgk_json_manifest.json` (nếu là Tin học 5 Bài 10–12 bị cảnh báo dị bản, bắt buộc dùng `--extract-pages` đọc PDF gốc); kết hợp `D:\UNIGO\SGK\Lớp_{X}\` và kho `D:\UNIGO\Phân phối chương trình\Tin học\KHBD Tin học 345 KNTT` (hoặc `D:\UNIGO\KHBD_Tin_học_Chuẩn_Mới`).
   - Xác định chính xác trang SGK bản in, tình huống mở đầu (nhân vật An, Minh, Khoa), kênh hình, câu hỏi hoạt động và *Hộp kiến thức ghi nhớ*.
2. **Quy trình xác định mục tiêu bài học (Đo lường được & Cụm danh từ trực tiếp):**
   - Liệt kê đầy đủ gạch đầu dòng `+` dưới dòng `- Sau bài học này em sẽ:`.
   - Mục `1. Kiến thức:` viết bằng danh từ / cụm danh từ trực tiếp, không dùng động từ mơ hồ.
3. **Quy trình xây dựng Ma trận năng lực đặc thù theo từng bài:**
   - **2.1. Năng lực đặc thù Tin học (`NLa–NLe`):** Chọn đúng thành tố phù hợp bản chất bài (Phần cứng/Tệp thư mục $\rightarrow$ `NLa`; An toàn/Bản quyền $\rightarrow$ `NLb`; Giải quyết vấn đề/Lập trình Scratch/Tìm kiếm $\rightarrow$ `NLc`; Phần mềm ứng dụng/Soạn thảo/Trình chiếu/Đồ họa $\rightarrow$ `NLd`; Hợp tác nhóm/Chia sẻ số $\rightarrow$ `NLe`) kèm hành vi quan sát được và `(Đạt được thông qua Hoạt động ...)`.
   - **2.2. Năng lực số (`TT 02/2025 – CV 3456`):** Chọn đúng mã `X.Y.CB1a/b` (Lớp 1–3) hoặc `X.Y.CB2a/b` (Lớp 4–5) gắn thực chất vào hoạt động thực hành của bài.
   - **2.3. Năng lực chung:** Cụ thể hóa `Tự chủ và tự học`, `Giao tiếp và hợp tác`, `Giải quyết vấn đề và sáng tạo` theo nhiệm vụ của bài.
   - **2.4. Năng lực AI (QĐ 2422/QĐ-BGDĐT):** Đọc `references/KHBD_NANG_LUC_AI_QD2422.md`; tra đúng YCCĐ theo lớp và dùng thành phần NLa–NLd. Dùng trong KHBD chuyên đề AI hoặc tiết Tin học có cơ hội củng cố/vận dụng thực chất. Không ép AI vào thao tác cơ học hay tự đổi YCCĐ môn học. Đối chiếu 12 tiết AI cốt lõi/lớp/năm trong kế hoạch năm riêng.
4. **Quy trình lựa chọn Phương pháp và Kĩ thuật dạy học chủ đạo (`Mục III`):**
   - Lựa chọn linh hoạt theo đặc trưng bài: *Dạy học khám phá khái niệm*, *Giải quyết vấn đề & Tư duy thuật toán*, *Thực hành trực tiếp có hướng dẫn & Sửa lỗi (Debugging)*, *Học tập theo tình huống (Case study)*, *Trò chơi học tập*, *Dạy học dự án nhỏ*.
5. **Quy trình thiết kế Chuỗi 4 hoạt động dạy học có Phân hóa 2 tầng (`Mục IV`):**
   - Bảng 2 cột có viền (`HOẠT ĐỘNG CỦA GV – HS` | `KẾT QUẢ CẦN ĐẠT`).
   - 4 hoạt động: `Hoạt động 1. Khởi động` $\rightarrow$ `Hoạt động 2. Hình thành kiến thức mới` $\rightarrow$ `Hoạt động 3. Luyện tập` $\rightarrow$ `Hoạt động 4. Vận dụng`.
   - Mỗi hoạt động có đủ: `a) Mục tiêu`, `b) Nội dung`, `c) Sản phẩm`, `d) Tổ chức thực hiện (Bước 1 -> Bước 4)` kèm **Nhiệm vụ Phân hóa Mức Cơ bản (Hỗ trợ HTHSY)** và **Nhiệm vụ Phân hóa Mức Nâng cao (Mở rộng)**, và `e) Đánh giá kết quả hoạt động`.
6. **Quy trình thiết kế câu hỏi, bài tập và sản phẩm học tập thực tiễn:**
   - Câu hỏi gắn chặt với hình minh họa SGK và trải nghiệm thực tế của học sinh tại gia đình, trường học.
7. **Quy trình thiết kế Đánh giá gắn chặt với Mục tiêu (`Ma trận 4 cột` & `Mục V. Rubric 3 mức độ`):**
   - Bắt buộc có **Bảng Ma trận kết nối Mục tiêu – Hoạt động – Sản phẩm – Phương pháp đánh giá** (4 cột) ở cuối Mục I và **Bảng tiêu chí đánh giá Rubric 3 mức độ (`Hoàn thành tốt` | `Hoàn thành` | `Cần cố gắng`)** ở Mục V.
8. **Quy trình trích xuất hình ảnh SGK & tạo Infographic Tiếng Việt 100%:**
   - Trích xuất hình ảnh gốc từ SGK/KHBD tham chiếu lưu vào thư mục `images/` của bài kèm `image_manifest.json` và nhúng trực tiếp vào KHBD. Mọi sơ đồ/infographic tự sinh phải dùng **100% nhãn Tiếng Việt chuẩn**.
9. **Quy trình thiết kế Slide bài giảng `.pptx` đồng bộ 1-1 với KHBD:**
   - Dùng mẫu `D:\UNIGO\Hệ thống mẫu văn bản\Mẫu slide có chân trang.pptx` (bảo tồn Logo đầu trang và Thanh chân trang UNIGO, vùng an toàn `1.15in <= Y <= 6.35in`), thiết kế 12 slide trực quan dành cho học sinh.
10. **Quy trình kiểm định chất lượng 100 điểm (14 tiêu chí Giai đoạn 7):**
    - Chạy script kiểm định tự động đảm bảo đạt $\ge 90/100$ điểm, `header drawings >= 1`, `footer paragraphs >= 1`, không có lỗi nghiêm trọng trước khi bàn giao.


---

## SKILL A – UNIGO KHBD DESIGN (QUY CHUẨN TÀI LIỆU DÀNH CHO GIÁO VIÊN & LIÊN KẾT VỚI SKILL B)

> [!IMPORTANT]
> **Nguyên tắc phân tách cốt lõi (`SKILL A` vs `SKILL B`):**
> - **`SKILL A – UNIGO KHBD DESIGN` (`tao-khbd`):** Thiết kế Kế hoạch bài dạy (`.docx`) **dành riêng cho giáo viên**, trả lời đầy đủ: Giáo viên chuẩn bị gì, giới thiệu kiến thức thế nào, đặt câu hỏi gì, tổ chức hoạt động ra sao, học sinh thực hiện nhiệm vụ gì, hỗ trợ/xử lý tình huống phân hóa (Mức Cơ bản / Mức Nâng cao) như thế nào và đánh giá kết quả bằng bảng Rubric 3 mức (`Hoàn thành tốt / Hoàn thành / Cần cố gắng`) ra sao.
> - **`SKILL B – UNIGO STUDENT-FACING SLIDE DESIGN` (`tao-slide-bai-giang`):** Thiết kế Slide trình chiếu (`.pptx`) **dành trực tiếp cho học sinh** quan sát, suy nghĩ, khám phá và ghi nhớ.
> - **Cơ chế liên kết không sao chép:** `SKILL A` cung cấp khung trình tự hoạt động, câu hỏi trọng tâm và kiến thức chốt cho `SKILL B`, nhưng `SKILL B` **TUYỆT ĐỐI KHÔNG** sao chép lời dẫn điều hành lớp học (`"GV tổ chức..."`, `"HS nhận ra..."`, `"Bước 1..."`) hoặc bảng mã năng lực chuyên môn (`NLa–NLe`, `CV 3456`) lên màn hình chiếu của học sinh.

### Quy tắc đồng bộ Quản lý Dự án & Checkpoint (`D:\UNIGO\UNIGO_TIN_HOC_SLIDE_PROJECT\`)
1. Trước khi tạo hoặc chỉnh sửa KHBD, đọc:
   - `D:\UNIGO\UNIGO_TIN_HOC_SLIDE_PROJECT\PROJECT_MASTER.md`
   - `D:\UNIGO\UNIGO_TIN_HOC_SLIDE_PROJECT\SESSION_CHECKPOINT.md`
   - `D:\UNIGO\UNIGO_TIN_HOC_SLIDE_PROJECT\PROGRESS_TRACKER.md`
2. Sau khi hoàn thành và kiểm định KHBD (thang 100 điểm, đạt $\ge 90/100$), cập nhật ngay trạng thái vào `PROGRESS_TRACKER.md` (`.xlsx`), `SESSION_CHECKPOINT.md` và `CHANGELOG.md`.


## CẬP NHẬT CHUẨN NĂM HỌC 2026–2027 — NLS VÀ GIÁO DỤC AI

1. **Năng lực số (TT 02/2025 – CV 3456):** Gắn descriptor đúng bậc với thao tác thật; không dùng chung một cặp miền cho mọi bài. Miền VI trong khung NLS khác năng lực AI đặc thù theo QĐ 2422.
2. **Năng lực AI:** Dùng QĐ 2422/QĐ-BGDĐT và CV 5588/BGDĐT-GDPT hiện hành. Khung hiện hành có bốn thành phần NLa–NLd. Không dùng mô tả NLa–NLe hoặc bộ mã nội bộ của skill cũ như chuẩn pháp quy.
3. **Kế hoạch cốt lõi:** Bảo đảm bảng mapping 12 tiết AI/lớp/năm theo kế hoạch giáo dục; hoạt động tích hợp ngắn chỉ củng cố/vận dụng, không tự tính là một tiết cốt lõi và không tăng YCCĐ Tin học.
4. **Bảo vệ học sinh:** Dùng công cụ đã được rà soát độ tuổi/điều khoản, giáo viên giám sát, không yêu cầu tài khoản cá nhân hoặc dữ liệu cá nhân; chuẩn bị phương án ngoại tuyến.
5. **Hoạt động và hình:** Nhiệm vụ mỗi bài phải đặc thù nội dung; thay đổi phù hợp giữa khám phá, trò chơi/thẻ, mô phỏng, thực hành, tìm lỗi, sản phẩm, tình huống và đánh giá chéo. Nhúng hình SGK đúng bài/trang tại hoạt động cần dùng, có chú thích nguồn; không thay hình bài học bằng logo hoặc câu mô tả chung “chiếu hình ảnh”.
