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
- **Vai trò điều phối:** Claude là agent điều phối. Codex và Gemini đọc cùng quy chuẩn qua `AGENTS.md` và `GEMINI.md` ở gốc repo (hai file này chỉ trỏ về `.agents/AGENTS.md`).

## Giao việc cho agent khác

Luôn giao qua `scripts/delegate.ps1`, không gọi `codex`/`gemini` trực tiếp:

```powershell
.\scripts\delegate.ps1 -Agent codex|gemini -Mode read|write -Task "..."   # hoặc -TaskFile file.md
```

- `read`: chạy chỉ đọc trong repo; script cảnh báo nếu repo bị thay đổi.
- `write`: agent làm trong worktree riêng `D:\UNIGO-worktrees\<run-id>` trên nhánh `agent/<run-id>`, không commit/merge/push.
- Nhật ký và câu trả lời lưu ở `.agents/runs/<run-id>/` (`prompt.md`, `result.md`, `log.txt`, `changes.txt`).
- Việc chạy lâu thì chạy nền, không chờ.

Phân công:
- **Codex:** viết/sửa script Python (python-docx, python-pptx, LBG, check cuộc thi), soát code.
- **Gemini:** OCR SGK, đọc PDF dài, trích nội dung từ ảnh/scan.
- **Claude:** lên kế hoạch, soạn nội dung KHBD/slide theo skill, kiểm tra và ghép kết quả.
- **Antigravity:** không có CLI; giao việc qua file trong repo, người dùng mở Antigravity làm, Claude soát qua `git diff`.

Sau một lượt `write`:
1. Xem `changes.txt` và `git -C <worktree> diff`; kiểm tra theo `.agents/AGENTS.md` (chạy script kiểm tra nếu là .docx/.pptx).
2. Đạt: commit trong worktree rồi merge nhánh `agent/<run-id>` vào nhánh đang làm. Không đạt: giao lại kèm nhận xét cụ thể.
3. Dọn: `git worktree remove <worktree>` và `git branch -D agent/<run-id>`.

Lưu ý: worktree chỉ có file đã commit; file bị `.gitignore` (ocr_output, PDF Robotics lớn...) không có ở đó. Việc cần những file này thì giao chế độ `read` hoặc để Claude tự làm.
