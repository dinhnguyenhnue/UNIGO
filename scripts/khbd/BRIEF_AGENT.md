# Giao việc: soạn KHBD Tin học HK2 theo chuẩn spec → docx

Bạn soạn KHBD cho MỘT khối lớp (danh sách tiết ở cuối đề bài). Làm việc trong worktree hiện tại.
Đọc trước, theo thứ tự:
1. `.agents/AGENTS.md` (quy chuẩn chung UNIGO).
2. `.agents/skills/tao-khbd/SKILL.md`, mục "ƯU TIÊN SỐ 1" (quy trình và quy tắc nội dung — BẮT BUỘC).
3. `scripts/khbd/README.md` (các lệnh).
4. Hai bài mẫu GV đã duyệt: `scripts/khbd/specs/lop7/L7_B09_T1.json` (THCS), `scripts/khbd/specs/lop4/L4_B09_T1.json`
   (Tiểu học). Đọc kĩ cách viết: năng lực nêu hành vi với dữ liệu/tệp/hình của chính bài; mỗi bước nêu việc cụ thể;
   cột Kết quả có đáp án đã tính; phân hoá Mức cơ bản / Mức nâng cao; hình SGK đặt đúng bước.

## Quy trình cho mỗi bài
1. `python scripts/khbd/sgk_source.py --grade <G> --lesson <số bài> --out <tạm>.md` → đọc toàn văn SGK của bài.
   Bài nhiều tiết: chia theo các mục của SGK (tiết 1 thường là phần kiến thức, tiết 2 thực hành/luyện tập/vận dụng),
   hai tiết KHÔNG được lặp nội dung.
2. Hình SGK: xem ảnh trong `SGK/Lớp_<G>/all_extracted_images/` (tên `p<trang PDF>_img<n>_<rộng>x<cao>`).
   Nếu là ảnh nhúng riêng từng hình: dùng trực tiếp ("src", có thể ghép "srcs" + "layout"). Nếu chỉ có ảnh cả trang
   (1140x1600): mở ảnh, xác định khung cắt [x0,y0,x1,y1] KHÔNG lẫn dòng chú thích in. Khai báo ở
   `scripts/khbd/figures/L<G>_B<YY>.json` (mẫu: `figures/L7_B09.json`, `figures/L4_B09.json`), chạy
   `python scripts/khbd/crop_figures.py <file>`, rồi MỞ LẠI từng ảnh đã cắt để kiểm tra đúng hình.
   Trang in = trang PDF − độ lệch ghi ở dòng "Manifest" của sgk_source.
3. Năng lực số: `python scripts/khbd/nls_lookup.py --code <x.y> --grade <G>`; chọn thành tố khớp thao tác thật của tiết.
4. Viết spec `scripts/khbd/specs/lop<G>/L<G>_B<YY>_T<n>.json` (tiết ôn tập: `L<G>_OT<k>.json`, tổng kết: `L<G>_TK.json`).
   Các trường bắt buộc như bài mẫu, thêm:
   - `"kind"`: `"bai_hoc"` | `"on_tap"` | `"tong_ket"`.
   - `"classes"`: danh sách lớp; `"teach_dates"`: {lớp: ngày dạy} lấy từ danh sách tiết; `"prep_date"`, `"ppct"`, `"week"`.
   - `"output"`: đúng đường dẫn file hiện có ghi trong danh sách tiết (ghi đè file cũ).
   - THCS (lớp 6–8): KHÔNG có trường `rubric`; tiết 45 phút. Tiểu học (lớp 3–5): có `rubric` 3–4 tiêu chí; tiết 35 phút.
   - `"yccd"`: lấy từ `.agents/skills/tao-khbd/references/yccd_khdh_data.json` (Tin học → Lớp G → bài tương ứng).
   - `"topic"`: tên chủ đề SGK (ví dụ "Chủ đề 5: Ứng dụng tin học").
5. `python scripts/khbd/render_khbd.py <spec>` rồi `python scripts/khbd/check_khbd.py "scripts/khbd/specs/lop<G>/*.json"`.
   Sửa spec cho tới khi TẤT CẢ đều "ĐẠT" (cảnh báo "!" chấp nhận được nếu có lí do).

## Tiết ôn tập ("Ôn tập Đánh giá định kỳ 3/4") và "Tổng kết năm học"
- Nội dung bám đúng các bài đã học trong giai đoạn đó (xem các tiết PPCT liền trước trong lịch).
- HĐ2: hệ thống hoá kiến thức bằng sơ đồ/bảng do HS lập, có "Chốt kiến thức"; HĐ3: luyện tập câu hỏi kiểu đề đánh giá
  (trắc nghiệm + thực hành trên máy, có đáp án); HĐ4: tự đánh giá, kế hoạch ôn tập. Không cần hình SGK.

## Điều cấm
- Không chép nguyên văn dài từ SGK: diễn đạt lại, ghi số trang. Câu hỏi SGK: dẫn số câu + tóm ý, kèm đáp án.
- Không dùng câu khuôn mẫu (danh sách `BOILERPLATE` trong `check_khbd.py`), không có Ma trận, không ghi
  "(BẮT BUỘC)", không ghi dòng "không tích hợp AI". Năng lực AI (2.4) chỉ khi tiết thật sự học về/với AI (QĐ 2422).
- Không câu năng lực/phẩm chất nào trùng với tiết khác cùng khối (checker kiểm tra).
- KHÔNG sửa các script trong `scripts/khbd/*.py`, không sửa file của khối khác, không commit/merge/push.
  Nếu script lỗi chặn việc của bạn: ghi rõ lỗi trong báo cáo cuối và làm tiếp các bài khác.
- Nếu dữ liệu SGK thiếu/lệch (bài không có trong SGK_json, trang sai): ghi vào báo cáo, không bịa nội dung.

## Báo cáo cuối (tiếng Việt)
Bảng các tiết: tên spec, trạng thái check (ĐẠT/LỖI), số hình; danh sách vấn đề dữ liệu; điều chưa chắc chắn.
