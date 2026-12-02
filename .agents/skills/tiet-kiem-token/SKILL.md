---
name: tiet-kiem-token
description: >
  Quy tắc tiết kiệm token khi làm việc trong repo UNIGO (soạn KHBD, slide, script, giao việc cho agent con).
  Dùng TRƯỚC khi giao việc hàng loạt cho subagent/agent khác, trước khi đọc tài liệu/ảnh dài, hoặc khi người dùng
  nhắc đến hạn mức, token, giới hạn 5 giờ, chạy chậm/tốn kém. Chỉ định khi nào dùng codegraph, ponytail, freellmapi.
---

# Tiết kiệm token — quy tắc vận hành UNIGO

Đo thực tế (12/2026): 6 subagent Opus chạy song song, mỗi agent đọc SGK + KHBD + ảnh trang, tốn ~250–420 nghìn
token/agent và chạm giới hạn 5 giờ 3 lần. Các quy tắc dưới đây nhắm đúng chỗ tốn đó.

## 1. Giao việc cho subagent
- **Chọn model theo loại việc** (tham số `model` của Agent):
  - Soạn nội dung KHBD mới, chia tiết theo SGK, đối chiếu ảnh trang: mặc định (Opus).
  - Làm slide từ KHBD đã duyệt, sửa định dạng, chạy kiểm định, đổi tên file: `sonnet`.
  - Tra cứu/đếm/liệt kê file: `haiku` hoặc tự làm bằng 1 lệnh PowerShell.
- **Tối đa 3 subagent song song**; khối còn lại chạy đợt sau. Đợt nhỏ hoàn thành trọn vẹn tốt hơn 6 đợt bị cắt giữa chừng.
- Prompt giao việc trỏ tới file hướng dẫn có sẵn (`scripts/khbd/BRIEF_*.md`) thay vì chép lại quy tắc.
- Mỗi subagent dùng thư mục tạm riêng (`%TEMP%\<việc>_<lớp>`), tránh ghi đè lẫn nhau rồi phải làm lại.
- Khi subagent dừng vì hạn mức: `SendMessage` để nó làm tiếp, KHÔNG tạo agent mới (agent mới phải đọc lại từ đầu).

## 2. Đọc tài liệu và ảnh
- Không đọc nguyên file .docx/.pptx: dùng `python scripts/khbd/dump_docx.py <file> --max N` hoặc `Select-String` lọc đúng mục.
- SGK: chạy `sgk_source.py --out` một lần, đọc file .md (lưu lại để dùng cho cả KHBD và slide), không đọc lại JSON gốc.
- Ảnh: xem ảnh nhúng nhỏ trước ảnh trang 1140x1600; xem slide qua `contact_sheet.py` (lưới 4 cột, rộng 470px)
  thay vì từng slide; chỉ mở ảnh từng slide khi cần soát chi tiết.
- Kết quả lệnh dài: lọc bằng `Select-String`/`Select-Object -First`, chỉ lấy dòng ĐẠT/LỖI.

## 3. Làm bằng script, không làm bằng hội thoại
- Trình bày (font, lề, viền, vùng an toàn) do `render_khbd.py` / `render_slides.py` lo; người soạn chỉ viết spec JSON.
- Kiểm định do `check_khbd.py`, `check_slides.py`, `dup_lines.py` lo; chỉ đọc phần lỗi.
- Việc lặp lại nhiều lần (đổi tên, dọn file, gom kết quả) viết thành script trong `scripts/khbd/` để lần sau chạy 1 lệnh.

## 4. Công cụ bổ sung (xem skill riêng)
- **codegraph** — chỉ khi sửa/tìm hiểu code trong `scripts/` (tra hàm, ai gọi hàm nào) thay cho grep + đọc nhiều file.
- **ponytail** — khi viết script mới: làm tối thiểu, không thêm tính năng/lớp trừu tượng chưa cần.
- **freellmapi** — giao việc nháp ít rủi ro (tóm tắt, viết lại câu, dịch, sinh câu hỏi trắc nghiệm nháp) cho LLM miễn phí;
  KHÔNG gửi dữ liệu học sinh/giáo viên; Claude vẫn soát kết quả.
