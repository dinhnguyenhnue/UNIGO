---
name: ponytail
description: >
  Nguyên tắc viết code tối thiểu (theo Ponytail) — dùng khi viết hoặc sửa script trong UNIGO để không làm thừa:
  ít dòng, ít file, ít lớp trừu tượng, không thêm tính năng chưa được yêu cầu. Giảm token cả lúc viết lẫn lúc đọc lại.
---

# Ponytail — viết ít code nhất đủ dùng

Nguồn: https://github.com/DietrichGebert/ponytail (MIT). Tác giả báo khoảng 54% ít code, 22% ít token trên 12 bài
code (tự công bố); một đánh giá độc lập lưu ý code ngắn có thể bỏ sót trường hợp biên → vẫn phải kiểm định.
`D:\AI\Repos\ponytail` hiện RỖNG; plugin chưa cài (cài cần tải từ mạng → hỏi người dùng). Các nguyên tắc dưới đây
dùng được ngay, không cần cài.

## Nguyên tắc
1. Giải đúng yêu cầu hiện tại; không tham số/tuỳ chọn "để sau dùng".
2. Sửa script có sẵn trước khi tạo script mới; tái dùng hàm trong `scripts/khbd/` (render, check, schedule, sgk_source...).
3. Một hàm một việc, không lớp/kế thừa khi hàm là đủ; không tách file khi < ~300 dòng.
4. Không viết lại thư viện chuẩn; không thêm phụ thuộc mới khi thư viện sẵn có làm được.
5. Chỉ xử lý lỗi thật sự xảy ra (khoá file Windows, thiếu dữ liệu), không bọc try/except mọi chỗ.
6. Docstring ngắn: lệnh chạy + điều cần biết; không chú thích hiển nhiên.
7. Code ngắn vẫn phải qua kiểm định (`check_khbd.py`, `check_slides.py`, chạy thử thật) trước khi báo xong.
