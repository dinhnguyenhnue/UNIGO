# Giao việc: làm slide bài giảng HK2 từ KHBD đã soạn

Bạn làm slide cho MỘT khối lớp. Danh sách tiết = mọi spec KHBD trong `scripts/khbd/specs/lop<G>/` trừ các tiết đã có
spec slide trong `scripts/khbd/slides/lop<G>/`.

Đọc trước:
1. `.agents/skills/tao-slide-bai-giang/SKILL.md`, mục "ƯU TIÊN SỐ 1" (bắt buộc; phần còn lại của skill là tham khảo).
2. Hai spec slide mẫu GV đã duyệt: `scripts/khbd/slides/lop7/L7_B09_T1.json` (THCS), `scripts/khbd/slides/lop4/L4_B09_T1.json`
   (Tiểu học) và mở code `scripts/khbd/render_slides.py` để biết trường của từng loại slide.

Với mỗi tiết:
1. Đọc spec KHBD (mục tiêu, các bước HĐ, cột Kết quả, Chốt kiến thức, phân hoá) và `figures_from` của nó.
2. Viết spec slide `scripts/khbd/slides/lop<G>/<tên spec KHBD>.json`:
   - `grade`, `grade_label` ("lớp 7"), `subject`, `topic`, `lesson_no`, `kind` (copy từ KHBD), `khbd_spec`, `figures_from`;
   - `output`: lấy `output` của KHBD, đổi tiền tố tên file `KHBD_` → `Slide_` và `.docx` → `.pptx`;
   - `slides`: 10–16 slide theo trình tự trong SKILL; tiết ôn tập/tổng kết: sơ đồ hệ thống (summary), câu hỏi trắc nghiệm
     (quiz/truefalse, nhiều slide), thực hành 2 mức, tự đánh giá.
   - Nội dung đúng KHBD và SGK; đáp án lấy từ KHBD; lời dành cho HS; mỗi slide explore có hình SGK.
3. `python scripts/khbd/render_slides.py <spec>`.
Sau mỗi bài (hoặc 3–4 tiết): `python scripts/khbd/check_slides.py "scripts/khbd/slides/lop<G>/*.json"` → sửa tới khi ĐẠT.
Xem trực quan ít nhất 1 bộ cho mỗi bài: `powershell -File scripts/khbd/preview_pptx.ps1 -Pptx <file> -OutDir <thư mục tạm NGOÀI repo>`
rồi `python scripts/khbd/contact_sheet.py <thư mục> <ảnh ra>` và mở ảnh xem. Nếu PowerPoint báo TIMEOUT (máy đang bận do
agent khác) thì thử lại sau vài phút; không cố tắt PowerPoint của người dùng.

Cấm: sửa `scripts/khbd/*.py` hoặc spec KHBD, đụng khối khác, chạy lệnh git, dùng ảnh không phải hình SGK của bài.
Báo cáo cuối (tiếng Việt): bảng tiết – số slide – ĐẠT/LỖI; bộ nào đã xem ảnh; điểm chưa chắc chắn.
