---
name: codegraph
description: >
  Tra cứu code bằng đồ thị mã nguồn (codegraph, MCP/CLI) thay cho grep và đọc nhiều file — dùng khi cần tìm hàm, ai gọi
  hàm, ảnh hưởng khi sửa trong scripts/ của UNIGO hoặc repo code khác. Đã cài và đã lập chỉ mục cho D:\UNIGO.
---

# codegraph — tra cứu code tiết kiệm token

Nguồn: https://github.com/colbymchenry/codegraph (MIT, chạy cục bộ: tree-sitter → SQLite). Cài qua npm
(`@colbymchenry/codegraph` 1.6.7, 12/2026), telemetry đã TẮT (`codegraph telemetry off`, MCP chạy `--no-telemetry`).

## Đã thiết lập trong UNIGO
- Chỉ mục: `.codegraph/` (tự bỏ qua trong Git, `--local-only`), ~160 file Python/JS, tự đồng bộ khi file đổi.
- `codegraph.json`: loại `scratch/`, `.agents/runs/`; hạ ưu tiên các bộ sinh KHBD/slide đời cũ
  (`generate_khbd_*`, `generate_slides_*`, `create_slides_*`, `fix_*`...) để `scripts/khbd/` hiện hành lên trước.
- MCP mức dự án: `.mcp.json` (server `codegraph`, công cụ: explore, node, search, callers, impact). Phiên mới sẽ hỏi
  người dùng duyệt server này một lần.

## Dùng thế nào cho rẻ (đo thực tế trên UNIGO)
- **Biết tên hàm/biến** → `codegraph query <tên>` hoặc MCP `codegraph_search`: vài trăm ký tự, rẻ nhất.
- **Xem một hàm + ai gọi nó** → `codegraph node <tên>` / MCP `codegraph_node`, `codegraph_callers`.
- **Sửa hàm, sợ ảnh hưởng** → `codegraph_impact` trước khi sửa.
- **Câu hỏi rộng** ("phần nào lo X") → `codegraph explore "..."` / MCP `codegraph_explore`: trả mã nguồn nguyên văn
  ~20 nghìn ký tự — chỉ dùng khi thật sự cần bức tranh rộng; ghi rõ tên file/hàm trong câu hỏi để thu hẹp.
  Mã nguồn explore trả về coi như đã Read — không đọc lại file đó.
- Sau khi đổi `codegraph.json`: chạy `codegraph index` (lập lại chỉ mục).

## Không dùng khi
- Soạn KHBD/slide, đọc SGK, tài liệu .docx/.pptx — codegraph chỉ hiểu mã nguồn (PowerShell .ps1 không được hỗ trợ).
- Máy khác: cần `npm i -g @colbymchenry/codegraph`, `codegraph telemetry off`, `codegraph init --yes --local-only`.
- Gỡ: `codegraph uninit` (xoá chỉ mục), xoá mục `codegraph` trong `.mcp.json`, `npm rm -g @colbymchenry/codegraph`.
