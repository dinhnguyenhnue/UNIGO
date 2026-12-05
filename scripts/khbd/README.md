# Quy trình KHBD Tin học (spec → docx)

| Bước | Lệnh | Kết quả |
|---|---|---|
| Lịch dạy | `python scripts/khbd/schedule.py --week 22` | Lớp, ngày dạy, ngày soạn, tiết PPCT, tên bài (theo `generate_lbg.py`) |
| SGK chính thức | `python scripts/khbd/sgk_source.py --grade 7 --lesson 9 --out bai.md` | Toàn văn bài, hộp kiến thức, câu hỏi, danh sách hình + trang |
| Hình SGK | `python scripts/khbd/crop_figures.py scripts/khbd/figures/L7_B09.json` | `KHBD_Tin_học/Lớp_7/_hinh_SGK/Bai_09/*.png` + `figures.json` |
| Năng lực số | `python scripts/khbd/nls_lookup.py --code 3.1 --grade 7` | Mô tả CV 3456 đúng bậc |
| Xuất KHBD | `python scripts/khbd/render_khbd.py scripts/khbd/specs/lop7/L7_B09_T1.json` | File .docx đúng mẫu, đúng đường dẫn tuần |
| Kiểm định | `python scripts/khbd/check_khbd.py "scripts/khbd/specs/lop7/*.json"` | ĐẠT/LỖI: nội dung, trùng lặp giữa các tiết, định dạng |
| Rà soát cả kho | `python scripts/khbd/audit_khbd.py out.json` | Mức lặp năng lực, ảnh, trang SGK, độ giống giữa các bài, font |
| Xem nhanh | `scripts/khbd/dump_docx.py <file>`; `scripts/khbd/preview_docx.ps1` (cần Word) | Nội dung theo thứ tự / ảnh trang |

Spec mẫu: `specs/lop7/L7_B09_T1.json` (THCS), `specs/lop4/L4_B09_T1.json` (Tiểu học).
Quy tắc nội dung chi tiết: `.agents/skills/tao-khbd/SKILL.md`, mục "ƯU TIÊN SỐ 1".
