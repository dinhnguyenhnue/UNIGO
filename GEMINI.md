# UNIGO — Hướng dẫn cho Gemini

Bộ quy chuẩn chung của UNIGO (nguồn duy nhất, sửa ở đó, không chép sang đây):

@.agents/AGENTS.md

## Riêng cho Gemini

- Skill chi tiết theo từng loại việc nằm trong `.agents/skills/<tên-skill>/SKILL.md`; đọc skill phù hợp trước khi làm.
- Claude là agent điều phối. Khi được giao việc qua `scripts/delegate.ps1`, chỉ làm đúng phạm vi được giao,
  không tự merge vào `main`, không push, không xóa file ngoài phạm vi.
- Kết thúc mỗi việc: tóm tắt ngắn những gì đã làm, file nào đã đổi, và điều gì chưa chắc chắn.
