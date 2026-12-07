# Bàn giao rà soát KHBD Tin học

Phạm vi là các bản Word trong KHBD_Tin_học, từ Tiền tiểu học đến lớp 8. Bài đối chiếu là Lớp_7/Tuần_22, Trình bày bảng tính (tiết 1).

## Yêu cầu đã áp dụng

- Mọi cấp học dùng lề trái 3 cm, phải 2 cm, trên 2 cm, dưới 2 cm. Bảng nằm trong vùng giữa hai lề. Thân bài căn đều, tiêu đề và chú thích căn theo chức năng.
- Bỏ khối duyệt và chữ ký ở cuối. Giữ phần rút kinh nghiệm và chân trang nhận diện trường.
- Bỏ mục ma trận kết nối mục tiêu, hoạt động, sản phẩm và phương pháp đánh giá. Giữ các bảng dùng để chấm hoặc thực hiện nhiệm vụ.
- Phần thiết bị dùng nhóm học liệu. Hình SGK sử dụng vùng cắt cụ thể. Tên tệp học sinh cần mở để thực hành có thể xuất hiện trong hướng dẫn.
- Phần rút kinh nghiệm dùng ba dòng viền chấm của Word, khoảng cách 23 pt (khoảng 0,8 cm). Kết quả kiểm tra từng tệp được lưu tại reflection_lines.json. Các đoạn văn bản trong bảng được tách tại vị trí ngắt dòng thủ công để Word căn đều từng đoạn.

## Trạng thái và cách tiếp tục

checkpoint.jsonl lưu đường dẫn và số thao tác của lượt sửa chính cho từng tài liệu. validation.json là kết quả kiểm tra sau lượt sửa ngắt dòng. boxes.json và sources.json ghi khung cắt và nguồn trang. Nếu tệp bị xuất lại, trạng thái cũ trong checkpoint.jsonl không chứng minh phiên bản mới đạt yêu cầu. Cần đối chiếu lại bản mới. Bộ xuất và bộ kiểm định cũ trong scripts/khbd chưa được thay đổi. Quy tắc cũ về chữ ký không còn phù hợp với yêu cầu hiện tại.

Word COM gặp 80070005 khi xuất PDF. Việc kiểm tra cấu trúc DOCX và vùng ảnh không xác nhận phân trang in.

