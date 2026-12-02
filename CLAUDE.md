# UNIGO — Hướng dẫn cho Claude

Bộ quy tắc chung cho mọi agent (Claude, Antigravity, Codex/ChatGPT, Gemini) nằm ở `.agents/AGENTS.md`.
Đây là nguồn duy nhất: muốn đổi quy tắc thì sửa file đó, không chép quy tắc sang đây.

@.agents/AGENTS.md

## Riêng cho Claude

- **Skill:** `.claude/skills` là liên kết (junction) trỏ tới `.agents/skills`, nên Claude dùng chung bộ skill với Antigravity.
  Thêm hoặc sửa skill thì làm trong `.agents/skills`.
  Nếu máy mới chưa có liên kết này, tạo lại bằng PowerShell:
  `New-Item -ItemType Junction -Path .claude\skills -Target .agents\skills`
  (`.claude/skills/` được bỏ qua trong `.gitignore` để Git không chép trùng skill.)
- **Vai trò điều phối:** Claude là agent điều phối. Codex và Antigravity CLI đọc cùng quy chuẩn qua `AGENTS.md` ở gốc repo (file này chỉ trỏ về `.agents/AGENTS.md`).

## Tiết kiệm token

Trước khi giao việc hàng loạt cho subagent/agent khác hoặc đọc tài liệu/ảnh dài: theo skill `tiet-kiem-token`
(chọn model theo loại việc, tối đa 3 subagent song song, đọc qua script/lọc kết quả). Công cụ bổ sung:
skill `codegraph` (tra code), `ponytail` (viết code tối thiểu), `freellmapi` (LLM miễn phí cho việc nháp).

## Giao việc cho agent khác

Luôn giao qua `scripts/delegate.ps1`, không gọi `codex`/`agy` trực tiếp:

```powershell
.\scripts\delegate.ps1 -Agent codex|antigravity -Mode read|write -Task "..."   # hoặc -TaskFile file.md
```

- `read`: chạy chỉ đọc trong repo (Codex `-s read-only`, agy `--mode plan`); script cảnh báo nếu repo bị thay đổi.
- `write`: agent làm trong worktree riêng `D:\UNIGO-worktrees\<run-id>` trên nhánh `agent/<run-id>`, không commit/merge/push.
  Codex dùng `-s workspace-write`; agy dùng `--mode accept-edits` với quyền cấp riêng cho lượt chạy qua `--settings`
  (ghi trong worktree, chỉ vài lệnh đọc, cấm git commit/push/merge và lệnh xóa). Không bao giờ dùng `--dangerously-skip-permissions`.
- Nhật ký và câu trả lời lưu ở `.agents/runs/<run-id>/` (`prompt.md`, `result.md`, `log.txt`, `changes.txt`).
- Việc chạy lâu thì chạy nền, không chờ.

Phân công:
- **Codex (ChatGPT):** viết/sửa và chạy script Python (python-docx, python-pptx, LBG, check cuộc thi), soát code.
- **Antigravity CLI (`agy`, Gemini):** đọc và tóm tắt tài liệu dài, soạn/sửa nội dung văn bản, markdown, HTML website. agy không được chạy Python; việc cần chạy script thì giao Codex.
- **OCR SGK:** chạy pipeline Python `scripts/sgk_pipeline.py` (Gemini API), không qua agent.
- **Claude:** lên kế hoạch, soạn nội dung KHBD/slide theo skill, kiểm tra và ghép kết quả.
- **Gemini CLI:** không dùng được với tài khoản Google cá nhân (đã chuyển sang Antigravity CLI); `-Agent gemini` chỉ chạy khi có `GEMINI_API_KEY`.

Sau một lượt `write`:
1. Xem `changes.txt` và `git -C <worktree> diff`; kiểm tra theo `.agents/AGENTS.md` (chạy script kiểm tra nếu là .docx/.pptx).
2. Đạt: commit trong worktree rồi merge nhánh `agent/<run-id>` vào nhánh đang làm. Không đạt: giao lại kèm nhận xét cụ thể.
3. Dọn: `git worktree remove <worktree>` và `git branch -D agent/<run-id>`.

Lưu ý: worktree chỉ có file đã commit; file bị `.gitignore` (ocr_output, PDF Robotics lớn...) không có ở đó. Việc cần những file này thì giao chế độ `read` hoặc để Claude tự làm.
