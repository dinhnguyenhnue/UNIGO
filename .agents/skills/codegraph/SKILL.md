---
name: codegraph
description: >
  Tra cứu code bằng đồ thị mã nguồn (codegraph, MCP) thay cho grep và đọc nhiều file — dùng khi cần tìm hàm, ai gọi hàm,
  ảnh hưởng khi sửa trong scripts/ của UNIGO hoặc repo code khác. Kiểm tra đã cài chưa trước khi dùng.
---

# codegraph — tra cứu code tiết kiệm token

Nguồn: https://github.com/colbymchenry/codegraph (MIT, chạy cục bộ: tree-sitter → SQLite, không gửi code lên mạng).
Tác giả báo giảm khoảng 38–60% token cho việc khám phá code (số liệu tự công bố, phụ thuộc kích thước repo).

## Trạng thái trên máy
- `D:\AI\Repos\codegraph` hiện là liên kết Git RỖNG (chưa tải mã nguồn).
- Chưa cài MCP server. Cài cần tải gói từ mạng và sửa `~/.claude.json` → PHẢI hỏi người dùng trước.

## Khi đã cài
1. Trong repo: `codegraph init -i` (lập chỉ mục; chạy lại sau khi sửa nhiều file).
2. Khởi động lại phiên Claude để nạp MCP server.
3. Dùng các công cụ MCP: search (tìm ký hiệu), context, callers, callees, impact (ảnh hưởng khi sửa)
   TRƯỚC khi grep/đọc file. Chỉ đọc đoạn code cụ thể mà công cụ trả về.

## Không dùng khi
- Soạn KHBD/slide, đọc SGK, tài liệu .docx — codegraph chỉ hiểu mã nguồn.
- Repo nhỏ (< 20 file code): grep có giới hạn kết quả đã đủ rẻ.
