# Nhật ký cải tiến KHBD (Kế hoạch bài dạy)

## 2026-07-28 - Bài 1 Tin học (Lớp 3, 4, 5, 6, 7, 8)

- **Sản phẩm**: Bộ KHBD .docx + Slide .pptx + Ảnh AI minh họa cho 6 khối lớp
- **Cấu trúc lưu trữ**: 
  `D:\UNIGO\KHBD\<Ten_Mon>_Lop<X>_Bai<YY>_<Ten_bai>\`
  - `KHBD_<Mon>_<Lop>_Bai<YY>_<Ten_bai>.docx`
  - `Slide_<Mon>_<Lop>_Bai<YY>_<Ten_bai>.pptx`
  - `images/` (chứa các file ảnh AI .png)
- **Quy chuẩn căn lề mới (User quy định)**:
  - Font: **Times New Roman**, cỡ **13pt**
  - Lề: **Trái 3.0cm**, **Phải 2.0cm**, **Trên 2.0cm**, **Dưới 2.0cm**
  - Line spacing: 1.15
- **Quy chuẩn Slide**:
  - Font: **Arial**, tiêu đề ≥ 28pt, nội dung ≥ 18pt
  - Chân trang: Thanh xanh "TRƯỜNG TIỂU HỌC VÀ THCS UNIGO"
  - Hiệu ứng: Chuyển trang (Transition XML) + Xuất hiện nội dung (Animation XML)
  - Hình ảnh: Tạo bằng AI (`generate_image`) lưu trong folder `images/`
- **Kết quả**: Hoàn thành 100% đúng tiến độ và tiêu chuẩn Unigo.

## 2026-08-15 - Chuẩn hóa Ngày soạn/Ngày dạy & Tên lớp (Lớp 5-8)

- **Vấn đề**: KHBD tạo ra bị thừa 2 dòng "Lớp" trống trong Table[0] (THCS); Ngày soạn/dạy để trống; Tên lớp ghi sai (ghi "6" thay vì "6A1").
- **Giải pháp**:
  1. Xóa dòng `Lớp` thừa trong Table[0] Row[1] Cell[1] — chỉ giữ 2 paragraphs: `Ngày soạn:... Ngày dạy:...` và `Lớp: XA1`.
  2. Thêm hàm `compute_dates()` tính tự động: Ngày dạy = theo LBG, Ngày soạn = Thứ 7 tuần trước.
  3. Đổi tên lớp THCS: `6→6A1`, `7→7A1`, `8→8A1`; TH: `5→5C1`.
  4. Sửa toàn bộ file cũ (12 file KHBD Lớp 5-8, Tuần 1-3) bằng script `fix_khbd_dates.py`.
- **File đã sửa**:
  - `generate_khbd_all.py`: Thêm `LOP_SCHEDULE`, `compute_dates()`, sửa `create_khbd_thcs()`, sửa `create_khbd_th()`, cập nhật tất cả call sites.
  - `SKILL.md`: Thêm Bước 1.5 quy tắc Ngày/Lớp.
  - Tạo mới `references/KHBD_NGAY_LOP.md`: File tham chiếu luật ngày/lớp.
- **Kết quả**: 12/12 file KHBD đã sửa thành công. Không có file thừa.

## 2026-08-21 - Cập nhật Format KHBD theo 4 Điểm Feedback

- **Vấn đề**:
  1. Phần đầu KHBD (THCS) bị trùng lặp: Lớp xuất hiện 2 lần, tên bài xuất hiện 2 lần (`TÊN BÀI DẠY:` + `Tên tiết:`)
  2. Tên trường viết sai (có lúc `TH&THCS UNIGO`, có lúc `Tiểu học và THCS Unigo`)
  3. Phần Kiến thức dùng động từ (hiểu, nhận diện, vận dụng) và không xuống dòng khi có `-`
  4. Bảng tiến trình dạy học dùng 3 cột (`Bước | GV | HS`) không đúng mẫu mới

- **Giải pháp**:
  1. Bỏ trùng lặp: Lớp chỉ ghi 1 lần trong Table[0], tên bài chỉ 1 lần (`TÊN BÀI DẠY:`), bỏ `Tên tiết:`. Table[0] đổi sang 3×2.
  2. Thống nhất tên trường: `Trường Tiểu học và THCS UNIGO`
  3. Phần Kiến thức: Dùng danh từ/cụm danh từ trực tiếp, KHÔNG dùng "Sự hiểu biết...", "Khả năng nhận diện...". Mỗi `-` xuống dòng riêng.
  4. Đổi bảng sang 2 cột: `HOẠT ĐỘNG CỦA GV – HS` | `KẾT QUẢ CẦN ĐẠT` (áp dụng cả TH + THCS)

- **File đã sửa**:
  - `SKILL.md`: Cập nhật dispatch logic, checklist, cấu trúc bảng
  - `references/KHBD_THCS.md`: Toàn bộ Section C/D/E/F/G
  - `references/KHBD_TIEU_HOC.md`: Section D/E + tên trường
  - `AGENTS.md`: Section IV điểm 1/3/4/6
- **Kết quả**: 4/4 file rules đã cập nhật thành công.


---

## Đợt Kiểm toán & Tái thiết kế Toàn diện Hệ thống KHBD + Slide Tin học Lớp 3, 4, 5 (2026-11-02)
- **Phạm vi kiểm toán:** 105 file gốc tại `D:\UNIGO\Phân phối chương trình\Tin học\KHBD Tin học 345 KNTT` + 111 file hiện hành tại `D:\UNIGO\KHBD_Tin_học` (Lớp 3, 4, 5) + 15 bộ Slide `.pptx`.
- **Phát hiện cốt lõi:** 96/105 bài trong `D:\UNIGO\KHBD_Tin_học` trước đây bị rập khuôn boilerplate 8 dòng; bộ `KHBD Tin học 345 KNTT` có nội dung SGK rất tốt nhưng thiếu 100% mã năng lực đặc thù `NLa–NLe`, thiếu Rubric đánh giá, phân hóa sơ sài 2-3 từ và có lỗi ghi đè câu hỏi khởi động.
- **Kết quả triển khai:**
  1. Giữ nguyên 100% thư mục gốc `KHBD Tin học 345 KNTT`.
  2. Xây dựng mới 105 file KHBD chuẩn UNIGO tại `D:\UNIGO\KHBD_Tin_học_Chuẩn_Mới` và đồng bộ nâng cấp toàn bộ 111 file trong `D:\UNIGO\KHBD_Tin_học\Lớp_3, Lớp_4, Lớp_5`.
  3. Trích xuất 330 hình ảnh SGK gốc + tạo mới 31 sơ đồ Infographic Tiếng Việt 100%.
  4. Xây dựng mới 105 bộ Slide bài giảng `.pptx` (12 slide/bài) đồng bộ 1-1 và nâng cấp toàn bộ các bộ slide hiện có.
  5. Cập nhật đồng bộ 5 Skills: `tao-khbd`, `tao-slide-bai-giang`, `nang-luc-so`, `unigo-giao-vien`, `sgk-ocr`.


---

## 2026-11-30 - Tích hợp Bộ dữ liệu `SGK_json` & Khắc phục 5 lỗi kỹ thuật cho KHBD + Slide

- **Phạm vi kiểm định:** Đối chiếu 1-1 trên NotebookLM (`Notebook dùng chung UNIGO` & `UNIGO - Bộ SGK Tin học JSON (Lớp 3 - 12)`) và kiểm tra trực tiếp 12 file JSON (`d:\UNIGO\SGK\SGK_json\`) với 6 cuốn SGK KNTT PDF gốc Lớp 3–8.
- **Các phát hiện đã xử lý triệt để:**
  1. **PDF scan vs JSON text:** Các file PDF gốc Lớp 3, 6 có `0` ký tự text qua `pypdf`, Lớp 4 lỗi bảng mã font CMap. `SGK_json` giải quyết hoàn toàn việc đọc văn bản tiếng Việt sạch.
  2. **Lệch số trang `<!-- page:X -->`:** Thẻ trang trong JSON bị lệch `±1..2` trang (và thiếu trang cuối ở Lớp 6 Bài 5, 8; nhảy lùi ở cụm 8B/9A Lớp 5) so với trang in SGK gốc. Đã lập bảng trang in chuẩn xác từ Mục lục gốc tại `references/sgk_json_manifest.json`.
  3. **Lệch index bài A/B:** JSON xếp xen kẽ `8A/8B`, `8a/8b..11a/11b` đẩy Bài 12 Lớp 8 sang index 16. `scripts/sgk_json_lookup.py` khóa tra cứu theo `lesson_code` / `lesson_id`, cấm tra theo index.
  4. **Nhiễu `common_misconceptions` & khóa Lớp 11 KHMT:** Đã loại bỏ `common_misconceptions` (20/20 bài Lớp 8 bị lặp lỗi địa chỉ `$`) và hỗ trợ song song `full_transcript_md`.
  5. **Dị bản Tin học 5 (Bài 10, 11, 12):** Ba bài đầu Chủ đề 6 của Lớp 5 trong JSON bị khác bản thảo so với SGK KNTT in chính thức (Bài 13–16 khớp nguyên văn). Manifest gắn cờ `draft_mismatch_use_pdf` và CLI tự cảnh báo + trích xuất trang PDF gốc qua `pypdf` + `Pillow` (vượt lỗi Windows chặn DLL `_mupdf`).
- **Tài sản mới & Skills đã cập nhật:**
  - Tạo mới: `scripts/sgk_json_lookup.py`, `.agents/skills/tao-khbd/references/sgk_json_manifest.json`
  - Cập nhật: `tao-khbd/SKILL.md`, `tao-slide-bai-giang/SKILL.md`, `unigo-giao-vien/SKILL.md`.
