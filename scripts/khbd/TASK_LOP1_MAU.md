Soạn 1 KHBD MẪU Tin học Lớp 1 để giáo viên duyệt (chưa làm hàng loạt).

Tiết: PPCT 20 – "Làm quen lập trình trực quan" – Tuần 21 – lớp 1A1 dạy 21/12/2026, lớp 1C1 dạy 22/12/2026,
ngày soạn 19/12/2026. Tiết 35 phút, mẫu Tiểu học.

Đọc trước (bắt buộc, theo thứ tự):
1. .agents/AGENTS.md
2. .agents/skills/tao-khbd/SKILL.md – mục "ƯU TIÊN SỐ 1" (quy trình spec → docx, quy tắc nội dung)
3. scripts/khbd/BRIEF_AGENT.md và scripts/khbd/README.md
4. Hai spec mẫu GV đã duyệt: scripts/khbd/specs/lop4/L4_B09_T1.json (Tiểu học) và scripts/khbd/specs/lop7/L7_B09_T1.json

Lớp 1 KHÔNG có SGK Tin học chính thức. Nguồn nội dung:
- Tên bài, thứ tự tiết: scripts/generate_lbg.py (PPCT_TIN, lớp 1) và `python scripts/khbd/schedule.py --class 1A1`.
- YCCĐ và chủ đề: .agents/skills/tao-khbd/references/yccd_khdh_data.json → "Tin học" → "Lớp 1" (tra theo TÊN bài).
- Xem các tiết liền trước/sau trong lịch để biết bài này nằm ở đâu trong mạch kiến thức.
- Không có trang SGK nên không ghi "SGK trang"; không tự tạo hay chèn ảnh trang trí. Hoạt động phải hợp lứa tuổi 6 tuổi
  (trò chơi, thẻ hình, nhập vai rô-bốt, thao tác chuột đơn giản), có câu hỏi và đáp án cụ thể, phân hoá Mức cơ bản / Mức nâng cao.
- Năng lực số: `python scripts/khbd/nls_lookup.py --code <x.y> --grade 1` (Bậc 1).

Đầu ra:
- Spec: scripts/khbd/specs/lop1/L1_PPCT20.json (classes ["1A1","1C1"], teach_dates theo hai lớp, kind "bai_hoc",
  có rubric 3 tiêu chí, KHÔNG có ma trận).
- output: KHBD_Tin_học/Lớp_1/Tuần_21/KHBD_Tin_hoc_Lớp_1_Tiet20_Lam_quen_lap_trinh_truc_quan.docx
  (nếu thư mục đã có file KHBD cũ của tiết 20 với tên khác: ghi đè vào ĐÚNG đường dẫn trên và báo lại tên file cũ, không xoá).
- Chạy: python scripts/khbd/render_khbd.py <spec> rồi python scripts/khbd/check_khbd.py "scripts/khbd/specs/lop1/*.json" → phải ĐẠT.

Cấm: sửa scripts/khbd/*.py, sửa file của lớp khác, chạy git commit/push/merge, chép nguyên văn tài liệu có bản quyền.
Báo cáo cuối (tiếng Việt): đường dẫn file, kết quả check, nguồn đã dùng cho từng phần, điểm chưa chắc chắn.
