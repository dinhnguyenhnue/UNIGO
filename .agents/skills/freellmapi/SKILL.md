---
name: freellmapi
description: >
  Giao việc nháp ít rủi ro cho các LLM miễn phí qua FreeLLMAPI (một endpoint kiểu OpenAI gom nhiều nhà cung cấp) để tiết
  kiệm hạn mức Claude: tóm tắt, viết lại câu, dịch, sinh câu hỏi trắc nghiệm nháp. Không dùng cho dữ liệu học sinh hay
  nội dung cần độ chính xác cao mà không có Claude soát lại.
---

# FreeLLMAPI — LLM miễn phí cho việc nháp

Mã nguồn: `D:\AI\API\freellmapi` (MIT, https://github.com/tashfeenahmed/freellmapi). Đã có `node_modules`,
CHƯA cấu hình (chưa có `.env`, chưa có key nhà cung cấp) → chưa chạy được.

## Thiết lập (người dùng làm, cần key của chính họ)
- Cách gọn trên Windows: ứng dụng desktop FreeLLMAPI (Microsoft Store) → endpoint `http://127.0.0.1:31415/v1`.
- Hoặc từ mã nguồn: trong `D:\AI\API\freellmapi` chạy `.\scripts\dev-bootstrap.ps1` rồi `npm run dev`
  → dashboard http://localhost:5173, API `http://localhost:3001/v1`.
- Thêm key nhà cung cấp ở trang Keys; lấy "unified key". Lưu key vào biến môi trường `FREELLMAPI_KEY`,
  KHÔNG ghi vào repo.

## Cách dùng (khi đã chạy)
Gọi kiểu OpenAI (`POST {base}/chat/completions`, header `Authorization: Bearer $env:FREELLMAPI_KEY`,
`model` theo danh mục trên dashboard). Chỉ gửi văn bản đã lọc; nhận kết quả về file, Claude đọc phần cần dùng.

## Giới hạn và an toàn
- Không có mô hình hàng đầu; chất lượng giảm cuối ngày khi các mô hình tốt hết hạn mức; không cam kết dịch vụ.
- Bậc miễn phí của nhà cung cấp có thể dùng dữ liệu gửi lên → KHÔNG gửi tên, điểm, danh sách học sinh, thông tin GV,
  tài liệu nội bộ chưa công khai.
- Kết quả là bản nháp: Claude phải soát và kiểm định (check_khbd / check_slides) trước khi đưa vào sản phẩm.
- Không dùng thay Claude cho: soạn KHBD theo SGK, chia tiết, đáp án tính toán, kiểm định cuối.
