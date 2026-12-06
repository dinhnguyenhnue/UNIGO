# Bàn giao: cập nhật trò chơi ôn tập Tin học cuối kì 1

**Ngày:** 06-12-2026
**Trang đã cập nhật:** [`on-tap-tin-hoc-hk1.html`](on-tap-tin-hoc-hk1.html)
**Trạng thái:** Đã cập nhật và kiểm tra cục bộ; đề thi không bị chỉnh sửa.

## Mục đích và yêu cầu đã xác nhận

Giáo viên muốn học sinh luyện các dạng câu tự luận ngay trong trò chơi tương tác, nhất là nhập cú pháp Tin học ở THCS. Không tạo một khu riêng mang tên “Tự luận”. Câu hỏi luyện tập có thể cùng dạng và cùng yêu cầu kiến thức với đề thi, nhưng phải đổi số liệu/ngữ cảnh, ưu tiên nội dung trong đề cương. Phạm vi năng lực cần theo SGK; phần tham chiếu hỗn hợp của bảng tính lớp 8 được xem là mở rộng, không đưa vào câu bắt buộc.

## Đã thay đổi gì

- Trang chính bỏ nút/chế độ **Tự luận** riêng; hướng dẫn của **Phiêu lưu qua màn** nêu rõ có câu thực hành nhập đáp án trong trò chơi.
- Thêm ngân hàng `PRACTICE_TASKS` bên ngoài dữ liệu gốc `D`. Câu thực hành được lọc theo chủ đề của màn chơi rồi ghép vào cùng hàng đợi câu hỏi trò chơi. Các trò chơi tiếp tục dùng hộp thoại chung `qDlg` và luồng điểm/tiến độ hiện có.
- Các dạng nhập hiện có: câu trả lời ngắn, nhập thứ tự/lệnh, đường dẫn tệp-thư mục, điền nhiều ô của biểu mẫu mô phỏng, và nhập công thức trên lưới bảng tính mô phỏng.
- Phạm vi câu theo đề cương gồm: phím/lệnh ở tiểu học; tệp và thư mục; tìm kiếm; phần cứng; trình chiếu; bản quyền/đồ họa; mạng, đơn vị dữ liệu và thư điện tử; an toàn trên mạng; SUM/AVERAGE; tham chiếu tương đối/tuyệt đối; sắp xếp-lọc, biểu đồ và danh sách văn bản.
- Ví dụ đã đổi dữ liệu: tổng điểm ở `B2:B5`, trung bình ở `C2:C4`, tiền thuế dùng `$F$1`, dung lượng `3 GB` theo quy ước nêu ngay trong câu là `1 GB = 1024 MB`.
- Câu sai trong màn chơi được đưa lại theo cơ chế trò chơi hiện có. Câu trả lời được chuẩn hóa chữ hoa/thường, dấu tiếng Việt và khoảng trắng; các câu cú pháp được chấm theo đáp án/biến thể được khai báo.

## Cách agent tiếp theo nên đọc và tiếp tục

1. Đọc `.agents/AGENTS.md` và `.agents/skills/website-on-tap-tin-hoc/SKILL.md` trước khi sửa repo.
2. Đọc file trang ở trên. Các điểm triển khai chính là `PRACTICE_TASKS`, `practiceKey`, `advPlay`, `qDlg` và `fbk`.
3. Muốn bổ sung câu mới, thêm dữ liệu vào `PRACTICE_TASKS` theo lớp; đặt `topics` khớp tên chủ đề trong `D[lop].cs`, khai báo `accepted`/`fields` và đáp án giải thích. Giữ câu tương tự về dạng nhưng đổi số liệu/ngữ cảnh so với đề.
4. Không sửa trực tiếp dòng `const D={...}` hoặc `DEFAULT_ROSTERS`, không đổi webhook/schema đồng bộ. Nếu sau này sửa `index.html`, skill yêu cầu đồng bộ bản mirror tương ứng; lần cập nhật này không đụng hai tệp đó.
5. Câu mở rộng tự do hiện được chấm theo danh sách câu trả lời đã chấp nhận, chưa có bộ chấm ngữ nghĩa. Khi thêm câu mới, nên khai báo đủ biến thể đáp án hợp lí để tránh chấm sai câu đúng.

## Căn cứ đối chiếu

Đã dùng đề kiểm tra cuối kì 1 và đề cương ôn tập Tin học các lớp 1–8 để xác định dạng bài, chủ đề và cú pháp cần luyện. Nội dung không sao chép nguyên văn đề thi.

| Khối | Đề kiểm tra | Đề cương ôn tập |
|---|---|---|
| 1 | [Đề lớp 1](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_kiem_tra_Cuoi_ki_1/De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_1.docx) | [Đề cương lớp 1](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_1.docx) |
| 2 | [Đề lớp 2](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_kiem_tra_Cuoi_ki_1/De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_2.docx) | [Đề cương lớp 2](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_2.docx) |
| 3 | [Đề lớp 3](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_kiem_tra_Cuoi_ki_1/De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_3.docx) | [Đề cương lớp 3](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_3.docx) |
| 4 | [Đề lớp 4](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_kiem_tra_Cuoi_ki_1/De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_4.docx) | [Đề cương lớp 4](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_4.docx) |
| 5 | [Đề lớp 5](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_kiem_tra_Cuoi_ki_1/De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_5.docx) | [Đề cương lớp 5](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_5.docx) |
| 6 | [Đề lớp 6](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_kiem_tra_Cuoi_ki_1/De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_6.docx) | [Đề cương lớp 6](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_6.docx) |
| 7 | [Đề lớp 7](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_kiem_tra_Cuoi_ki_1/De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_7.docx) | [Đề cương lớp 7](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_7.docx) |
| 8 | [Đề lớp 8](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_kiem_tra_Cuoi_ki_1/De_kiem_tra_Cuoi_ki_1_Tin_hoc_Lop_8.docx) | [Đề cương lớp 8](../../Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/De_cuong_on_tap_Cuoi_ki_1/De_cuong_on_tap_Cuoi_ki_1_Tin_hoc_Lop_8.docx) |

Tài liệu tổng hợp căn cứ SGK trong repo: [BAO_CAO_DOI_CHIEU_SGK_UNIGO.md](BAO_CAO_DOI_CHIEU_SGK_UNIGO.md). Báo cáo chấm điểm website tham khảo: [BAO_CAO_CAI_TIEN_VA_CHAM_DIEM_WEBSITE.md](BAO_CAO_CAI_TIEN_VA_CHAM_DIEM_WEBSITE.md).

## Kiểm tra đã chạy

- `python .agents/skills/website-on-tap-tin-hoc/scripts/audit_website.py --dir Website_on_tap/GK1`: module HK1 **100/100**, `node --check` đạt; bản mirror `index.html` và `trang_n_t_p_tin_h_c_unigo.html` đồng bộ.
- Chạy thử luồng trò chơi trong Chrome cục bộ, với webhook bị thay bằng stub chỉ trong bản thử tạm: nhập `A → Enter` (lớp 1), điền người nhận/tiêu đề thư (lớp 6), `=SUM(B2:B5)` (lớp 7), và `=D2*$F$1` (lớp 8). Cả bốn trường hợp được chấm đúng và qua màn; không gửi dữ liệu ra Google Sheets.
- Đề thi, đáp án, đề cương và danh sách học sinh không bị thay đổi trong lần cập nhật website này.
