"""Khung trả lời tự luận cho trang thi CK1 (thi-cuoi-ki.html).

Mỗi câu: "hint" (hướng dẫn cách trả lời) + "fields" (ô trả lời). Trang thi ghép các ô thành
một đoạn văn bản "Nhãn: nội dung" để lưu vào Sheet và cho AI chấm như bài viết tay.
Kiểu ô:
  {"t": "select", "label": ..., "opts": [...]}       chọn 1 trong danh sách (nối, sắp xếp, phân nhóm)
  {"t": "text", "label": ..., "rows": 1|2|3...}       ô gõ chữ (rows 1 = một dòng)
  {"t": "seq", "label": ..., "cmds": [...]}           bấm nút để thêm lệnh theo thứ tự
"fig": True → hiện lại hình đầu tiên của phần trắc nghiệm (vd bảng tính) ngay trên câu tự luận.
Đặt trong đề (Apps Script), không nằm trong thi-ck1-data.js công khai.
"""

def T(label, rows=2):
    return {"t": "text", "label": label, "rows": rows}

def S(label, opts):
    return {"t": "select", "label": label, "opts": opts}

PHIM = ["Tạo khoảng trắng (dấu cách) giữa hai từ", "Xuống dòng mới hoặc xác nhận lệnh",
        "Xóa kí tự bên trái con trỏ", "Giữ kèm phím chữ để gõ chữ in hoa",
        "Tắt máy tính", "Mở trình duyệt web"]
DANH_RANG = ["(1) Súc miệng thật sạch với nước", "(2) Lấy bàn chải và bôi kem đánh răng",
             "(3) Chải đều mặt ngoài, mặt trong và mặt nhai của răng", "(4) Rửa sạch bàn chải và cất gọn lên giá"]
NHOM_MANG = ["Thiết bị đầu cuối", "Thiết bị kết nối", "Phần mềm mạng"]

UI = {
    "1": {
        1: {"hint": "Với mỗi phím, em bấm vào ô và chọn đúng chức năng của phím đó.",
            "fields": [S(k, PHIM) for k in ["Phím Space (phím Cách)", "Phím Enter", "Phím Backspace", "Phím Shift"]]},
        2: {"hint": "Chọn bước làm trước ở ô Bước 1, rồi lần lượt đến Bước 4. Sau đó viết vì sao cần làm đúng thứ tự.",
            "fields": [S(f"Bước {i}", DANH_RANG) for i in range(1, 5)] + [T("Vì sao cần làm đúng thứ tự")]},
        3: {"hint": "Nhìn Hình 2, bấm lần lượt từng nút lệnh để đưa Robot tới ô KHO BÁU. Bấm nhầm thì bấm \"Xóa lệnh cuối\".",
            "fields": [{"t": "seq", "label": "Các lệnh điều khiển Robot",
                        "cmds": ["Đi xuống 1 ô", "Sang phải 1 ô", "Đi lên 1 ô", "Sang trái 1 ô"]}]},
    },
    "2": {
        1: {"hint": "Chọn thư mục cho từng tệp, rồi viết lí do cần phân loại.",
            "fields": [S("Tệp Con_meo_nha_em.png lưu vào thư mục", ["TRANH_VE", "BAI_SOAN"]),
                       S("Tệp Loi_chuc_20_11.docx lưu vào thư mục", ["TRANH_VE", "BAI_SOAN"]),
                       T("Vì sao cần phân loại như vậy")]},
        2: {"hint": "Viết vào từng ô: cái gì là Đầu vào, việc gì là Xử lý, cái gì là Kết quả.",
            "fields": [T("Đầu vào", 1), T("Xử lý", 1), T("Kết quả (Đầu ra)", 1)]},
        3: {"hint": "Nhìn Hình 2, trả lời từng ý a và b vào đúng ô.",
            "fields": [T("a) Số lần đi thẳng 10 bước", 1), T("a) Nhân vật đi tạo thành hình gì", 1),
                       T("b) Cách sửa thứ tự các bước")]},
    },
    "3": {
        1: {"hint": "Viết vào từng ô: Thông tin vào là gì, bộ phận nào Xử lí, Thông tin ra là gì.",
            "fields": [T("Thông tin vào", 1), T("Bộ phận thực hiện Xử lí", 1), T("Thông tin ra", 1)]},
        2: {"hint": "Viết lời khuyên cho bạn Nam ở hai ô: tư thế ngồi và cách đặt tay.",
            "fields": [T("Cách sửa tư thế ngồi"), T("Cách đặt tay trên hàng phím cơ sở")]},
        3: {"hint": "Viết em chia sách thành mấy ngăn, mỗi ngăn để loại sách nào, rồi nêu cách xếp.",
            "fields": [T("Các ngăn và loại sách ở mỗi ngăn", 3), T("Cách sắp xếp để tìm nhanh")]},
    },
    "4": {
        1: {"hint": "Mỗi loại ghi ít nhất 3 ví dụ, rồi giải thích vì sao chúng cần nhau.",
            "fields": [T("Phần cứng là gì, 3 ví dụ"), T("Phần mềm là gì, 3 ví dụ"),
                       T("Vì sao phần cứng và phần mềm phụ thuộc vào nhau")]},
        2: {"hint": "Ghi các bước theo thứ tự, mỗi bước một dòng (Bước 1…, Bước 2…).",
            "fields": [T("Từ khóa em dùng", 1), T("Các bước tìm kiếm và lưu ảnh", 3), T("Cách tạo thư mục mới để lưu")]},
        3: {"hint": "Trả lời lần lượt: nội dung 3 trang, cách chèn ảnh và định dạng, cách lưu và trình chiếu.",
            "fields": [T("Nội dung từng trang (Trang 1, 2, 3)", 3), T("Chèn ảnh, định dạng chữ cho đẹp và dễ đọc"),
                       T("Cách lưu và trình chiếu trước lớp")]},
    },
    "5": {
        1: {"hint": "Nêu từng cách tìm kiếm, rồi ghi từ khóa em chọn.",
            "fields": [T("Tìm theo danh mục"), T("Tìm bằng ô tìm kiếm"), T("Từ khóa em chọn", 1)]},
        2: {"hint": "Viết cây thư mục, mỗi thư mục một dòng, thư mục con lùi vào bằng dấu cách hoặc dấu -.",
            "fields": [T("Sơ đồ cây thư mục trong ổ D:", 6), T("Cách tìm nhanh tệp Bai_ve_truong_em.png bằng Search")]},
        3: {"hint": "Trả lời từng ý a, b, c vào đúng ô.",
            "fields": [T("a) Khắc phục tô màu bị tràn"), T("b) Kiểu căn lề và chế độ Wrap Text"), T("c) Cách ghi chú nguồn bức ảnh")]},
    },
    "6": {
        1: {"hint": "Chọn nhóm cho từng thành phần, rồi viết vai trò của ISP.",
            "fields": [S(k, NHOM_MANG) for k in ["Máy tính học sinh", "Máy in mạng", "Bộ chuyển mạch (Switch)",
                                                 "Bộ định tuyến (Router)", "Dây cáp mạng", "Trình duyệt Google Chrome"]]
                      + [T("Vai trò của nhà cung cấp dịch vụ Internet (ISP)")]},
        2: {"hint": "Ghi cả phép tính và kết quả (ví dụ: 100 × 3 = 300 MB), rồi trả lời từng ý.",
            "fields": [T("Đổi tệp văn bản 4096 KB ra MB", 1), T("Dung lượng 100 bức ảnh (MB)", 1),
                       T("Tổng dung lượng các tư liệu (MB)", 1), T("USB có lưu hết không, vì sao"),
                       T("Vật mang tin là", 1), T("Dữ liệu là", 1)]},
        3: {"hint": "Trả lời từng ý a, b vào đúng ô.",
            "fields": [T("a) Tìm cụm từ chính xác và lưu địa chỉ trang web", 3), T("b) Điền To, Subject, nội dung và đính kèm tệp", 3)]},
    },
    "7": {
        1: {"hint": "Ghi 4 bước Lan cần làm theo đúng thứ tự, rồi ghi 2 thói quen.",
            "fields": [T(f"Bước {i}", 1) for i in range(1, 5)]
                      + [T("Thói quen 1 phòng tránh nghiện Internet", 1), T("Thói quen 2 phòng tránh nghiện Internet", 1)]},
        2: {"fig": True, "hint": "Nhìn bảng tính ở trên. Ý a: gõ công thức bắt đầu bằng dấu = (ví dụ =SUM(…)). Ý b: ghi con số hiện ở ô.",
            "fields": [T("a) Công thức ô B7", 1), T("a) Công thức ô C7", 1), T("a) Công thức ô D7", 1),
                       T("b) Giá trị ô D4", 1), T("b) Giá trị ô B7", 1), T("b) Giá trị ô C7", 1), T("b) Giá trị ô D7", 1)]},
        3: {"hint": "Trả lời từng ý vào đúng ô; công thức bắt đầu bằng dấu =.",
            "fields": [T("a) Vì sao dùng địa chỉ ô thay vì gõ =20+25"),
                       T("a) Giá trị mới ở ô D5", 1), T("a) Giá trị mới ở ô B7", 1), T("a) Giá trị mới ở ô D7", 1),
                       T("b) Công thức tính trung bình", 1), T("b) Kết quả", 1)]},
    },
    "8": {
        1: {"hint": "Phân tích theo các tiêu chí độ tin cậy, rồi viết một trích dẫn mẫu.",
            "fields": [T("Vì sao nên chọn Nguồn A", 3), T("Cách ghi trích dẫn đúng chuẩn")]},
        2: {"fig": True, "hint": "Nhìn bảng tính ở trên. Ý a: ghi giá trị từng ô và công thức ô D6. Ý b: ghi các bước, mỗi bước một dòng.",
            "fields": [T("a) Giá trị ô D3", 1), T("a) Giá trị ô D4", 1), T("a) Giá trị ô D5", 1),
                       T("a) Công thức ô D6", 1), T("a) Giá trị ô D6", 1),
                       T("a) Tổng tiền trích Quỹ", 1), T("b) Các bước sắp xếp giảm dần", 3)]},
        3: {"hint": "Trả lời từng ý vào đúng ô.",
            "fields": [T("a) Công thức sinh ra ở ô F4", 1), T("a) Kết quả sai lệch ra sao"),
                       T("a) Địa chỉ hỗn hợp thay cho $F$2", 1),
                       T("b) Biểu đồ so sánh doanh thu và lí do"), T("b) Biểu đồ tỉ trọng % và lí do")]},
    },
}
