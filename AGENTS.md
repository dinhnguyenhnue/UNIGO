# UNIGO — Điểm vào cho mọi agent (Codex, Antigravity, ...)

**Bắt buộc:** Trước khi làm bất kỳ việc gì trong repo này, đọc toàn bộ và tuân thủ `.agents/AGENTS.md`.
Đó là bộ quy chuẩn duy nhất của UNIGO (định dạng văn bản, KHBD, slide, lịch báo giảng, OCR SGK, Git...).
File này chỉ là lối vào, không chép quy tắc sang đây.

- Skill chi tiết theo từng loại việc nằm trong `.agents/skills/<tên-skill>/SKILL.md`; đọc skill phù hợp trước khi làm.
- Claude là agent điều phối. Khi được giao việc qua `scripts/delegate.ps1`, chỉ làm đúng phạm vi được giao,
  không tự merge vào `main`, không push, không xóa file ngoài phạm vi.
- Kết thúc mỗi việc: tóm tắt ngắn những gì đã làm, file nào đã đổi, và điều gì chưa chắc chắn.
