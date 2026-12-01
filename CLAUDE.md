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
- **Vai trò điều phối:** Claude là agent điều phối. Khi giao việc cho agent khác:
  - Gemini CLI (`gemini -p "..."`) đã cài trên máy, dùng được ngay.
  - Codex CLI (ChatGPT) chưa cài; khi đã cài thì dùng `codex exec "..."`.
  - Antigravity không có lệnh điều khiển trực tiếp: giao việc qua file trong repo, nhận kết quả qua `git diff`.
  - Luôn kiểm tra lại kết quả của agent khác theo đúng quy chuẩn trong `.agents/AGENTS.md` trước khi báo hoàn thành.
