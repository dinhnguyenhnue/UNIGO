# Thi cuối kì 1 Tin học trên web — hướng dẫn cho giáo viên

Trang thi: `GK1/thi-cuoi-ki.html`. Sau khi đẩy lên `main`, trang có ở
https://dinhnguyenhnue.github.io/OntapTinhoc_GK1/thi-cuoi-ki.html

Có đề khối 1–8 (lớp 1–2: 14 câu trắc nghiệm, 0,5 điểm/câu; lớp 3–8: 28 câu, 0,25 điểm/câu; mọi khối 3 câu tự luận). Học sinh chọn khối, lớp, tên rồi làm bài trong 35 phút (lớp 1–5) hoặc 45 phút (lớp 6–8); khối 1–3 hiển thị chữ to hơn. Bấm nộp (hoặc hết giờ) thì bài được gửi về Google Drive của thầy:

- Google Sheet, trang `Bai_lam`: mỗi em một dòng (điểm trắc nghiệm, số câu đúng, bài tự luận, số lần rời trang, link file bài làm). Thầy gõ điểm tự luận vào cột G, cột H tự cộng tổng.
- Trên Drive mọi thứ nằm trong một thư mục, mỗi lớp một thư mục con:
  ```
  Thi CK1 Tin học 2026-2027/
  ├─ Thi CK1 Tin học 2026-2027 (file Sheet điểm, tự chuyển vào đây khi chạy caiDat)
  ├─ Lớp 6A1/   6A1 - Nguyễn Văn A - Bài thi CK1 Tin học 6, …, TỔNG HỢP bài thi CK1 - Lớp 6A1
  ├─ Lớp 7A1/
  └─ Lớp 8A1/
  ```
- Google Docs: mỗi em một file trong thư mục lớp của em, gồm bảng đáp án đã chọn (✓/✗), bài tự luận nguyên văn, hướng dẫn chấm và chỗ ghi điểm.
- Menu **Thi CK1 → Gộp bài cả lớp thành 1 file Docs**: tạo file "TỔNG HỢP bài thi CK1 - Lớp …", mỗi em một trang, để in.

## Bản đang chạy (đã cài 11/12/2026, tài khoản dinhnguyenhnue)

- Sheet: https://docs.google.com/spreadsheets/d/12zhthgWo-2aTF7XyisCaKVv2Gwrkslv_nNLa4Z9rsTY/edit
- Thư mục Drive: https://drive.google.com/drive/folders/1sWaX0BD-kyfQhr6f2iXR1tSCocF6Un0B
- Apps Script: dự án "Thi CK1 Tin học - lưu bài làm" (mở từ Sheet: Tiện ích → Apps Script)
- URL nộp bài (đã gắn vào `DEFAULT_ENDPOINT` trong trang thi): https://script.google.com/macros/s/AKfycbwApi8VQyVtH6Jg6slSJrnwDA7K6DYygaY1KGrFka74PT8bbpmIlEr1pO3COHan-O_sJQ/exec
- Bài nộp thử (xóa trước ngày thi): 4 dòng "Học Sinh Thử…" trong `Bai_lam` (6A1 ×2, 1A1, 8A1), các file Docs cùng tên và file "TỔNG HỢP…" trong `Lớp 6A1`, `Lớp 1A1`, `Lớp 8A1`.
- Mật khẩu giáo viên hiện là mật khẩu thử do Claude đặt — đổi qua **Thi CK1 → Đặt mật khẩu giáo viên**.

## Cài đặt một lần (khi cần cài lại từ đầu)

1. Tạo một Google Sheet mới, đặt tên ví dụ "Thi CK1 Tin học 2026-2027".
2. Trong Sheet: **Tiện ích mở rộng → Apps Script**. Xóa mã có sẵn, dán toàn bộ nội dung tệp `Website_on_tap/Google_Apps_Script_Thi_CK1.gs`, bấm Lưu.
3. Chọn hàm `caiDat` → **Chạy** → cấp quyền cho Sheets, Docs và Drive.
4. **Triển khai → Tùy chọn triển khai mới → Ứng dụng web**. Thực thi với tư cách: *Tôi*; Người có quyền truy cập: *Bất kỳ ai*. Sao chép URL kết thúc bằng `/exec`.
5. Đưa URL đó vào trang thi theo một trong hai cách:
   - Dán vào hằng `DEFAULT_ENDPOINT` trong `GK1/thi-cuoi-ki.html` rồi đẩy lên web. Cách này dùng được cho mọi máy.
   - Hoặc mở `thi-cuoi-ki.html?gv=1` trên từng máy, dán vào ô "Địa chỉ Apps Script", bấm **Lưu trên máy này** rồi **Kiểm tra kết nối**.

## Ngày thi

**Mở/khóa từng khối ngay trên web (khuyên dùng):**
1. Một lần: trong Sheet chọn **Thi CK1 → Đặt mật khẩu giáo viên** (ít nhất 6 kí tự). Apps Script chỉ lưu bản băm của mật khẩu, trang web không chứa mật khẩu. Nhập sai 8 lần trong 15 phút thì bảng tạm khóa.
2. Mở https://dinhnguyenhnue.github.io/OntapTinhoc_GK1/thi-cuoi-ki.html?gv=1 → nhập mật khẩu → **Đăng nhập**.
3. Tick khối đến giờ thi → **Lưu trạng thái mở/khóa**. Thi xong bỏ tick → Lưu (hoặc **Khóa tất cả**). Bảng hiện số bài đã nộp của từng khối.

Khi một khối đang mở, trang ôn tập (`on-tap-tin-hoc-hk1.html`) hiện thêm nút xanh **📝 Bài kiểm tra cuối kì** cho học sinh khối đó. Bấm vào thì sang trang thi, khối, lớp, tên được điền sẵn. Khối đang khóa không thấy nút này và không nhận được đề.

Cách khác: trong Sheet chọn **Thi CK1 → Mở/Khóa bài thi tất cả các khối**.

- Mỗi em chỉ nộp được một lần. Cho một em thi lại: xóa dòng của em đó trong `Bai_lam` (và file Docs nếu muốn).
- Mất mạng lúc nộp: bài vẫn giữ trên máy, học sinh bấm **Thử nộp lại**. Nếu vẫn lỗi thì bấm **Tải bài về máy** để lưu ra tệp .txt.
- Cột "Số lần rời trang" đếm số lần học sinh chuyển tab hoặc thu nhỏ cửa sổ.
- **Khung trả lời tự luận:** mỗi câu có dòng "✍️ Cách trả lời" và ô riêng cho từng ý.
  - Câu nối (lớp 1 câu 1, lớp 6 câu 1) và câu sắp xếp (lớp 1 câu 2) có ô chọn sẵn.
  - Câu điều khiển Robot (lớp 1 câu 3) có nút bấm lệnh.
  - Trang tự ghép các ô thành bài viết dạng "Nhãn: câu trả lời" để lưu vào Sheet, file Docs và cho AI chấm.
  - Muốn sửa khung thì sửa `scripts/thi_ck1_ui.py`, chạy lại lệnh dựng đề (mục "Sửa đề, thêm khối").
- **Nộp xong:** học sinh thấy điểm trắc nghiệm, nút **🔍 Xem lại bài trắc nghiệm** (đánh dấu câu đúng/sai em đã chọn, lọc "Chỉ xem câu sai") và nút **← Về trang ôn tập**. Trang không hiện đáp án đúng, vì lớp khác cùng khối có thể chưa thi; thầy cô chữa sau khi cả khối thi xong.

## Chấm tự luận bằng AI (Gemini)

**Một lần:**
1. Lấy khóa miễn phí ở https://aistudio.google.com/apikey → **Create API key** → sao chép.
2. Trong Sheet (tải lại trang để hiện menu mới) chọn **Thi CK1 → Đặt khóa Gemini API** → bấm **Cho phép** khi Google hỏi quyền → dán khóa → OK.

**Sau mỗi đợt thi:** chọn **Thi CK1 → Chấm tự luận bằng AI (các bài chưa chấm)**.
- AI chấm theo hướng dẫn chấm trong file đáp án, từng câu, bội số 0,25 điểm, không trừ lỗi chính tả.
- Chấm theo ý: ý đúng diễn đạt khác, hoặc ví dụ khác đúng kiến thức SGK Kết nối tri thức, vẫn được điểm; ý thừa không trừ; ý sai kiến thức không cho điểm. AI không đọc SGK, nó dựa vào hướng dẫn chấm và hiểu biết chung. Muốn chặt hơn thì ghi rõ trong file đáp án (ví dụ "chấp nhận: …", "không chấp nhận: …"), rồi dựng lại.
- **Chấm khuyến khích:**
  - AI cho điểm cả ý đúng một phần; phân vân giữa hai mức thì chọn mức cao.
  - Cả 3 câu đều có ý đúng: cộng thêm **0,5** (thuộc tính `THUONG_DU_CAU`).
  - Em có ít nhất một ý đúng mà tổng chưa tới **5**: nâng điểm tự luận cho đủ 5, nhưng không quá 3 điểm tự luận (thuộc tính `DIEM_SAN`; đặt 0 để tắt).
  - Bài bỏ trống hoặc không có ý đúng nào thì không nâng.
  - Các khoản cộng ghi rõ cuối cột R.
  - Đổi cách chấm xong thì dùng **Thi CK1 → Chấm lại tất cả bằng AI**: chấm lại mọi bài chưa có điểm ở cột G.
- Kết quả ghi vào **cột Q "Điểm TL (AI đề xuất)"** và **cột R "Nhận xét AI"** (điểm từng câu + nhận xét).
- Đây chỉ là điểm ĐỀ XUẤT. Thầy cô xem lại, rồi nhập điểm chính thức vào **cột G** (cột Tổng điểm tự cộng).
- Nhanh hơn: **Thi CK1 → Chép điểm AI sang cột G để tính Tổng điểm**. Lệnh này chỉ điền dòng G còn trống, không ghi đè điểm đã sửa. Sau đó sửa thẳng ở cột G bài nào cần, **cột H "Tổng điểm"** (thang 10) tự cập nhật. Cột H là cột dùng để công bố điểm.
- Google cắt mỗi lần chạy ở 6 phút. Script không nhận bài mới sau 200 giây, không gọi Gemini lại sau 270 giây, nên mỗi lần dừng an toàn. Còn bài thì script **tự chấm tiếp sau 1 phút**, lặp đến hết (lần đầu Google hỏi thêm quyền "chạy khi bạn vắng mặt": bấm Cho phép). Có thể đóng Sheet trong lúc chờ. AI chỉ chấm bài có cột Q trống.
- Khi mô hình chính quá tải (lỗi 503) hoặc hết lượt miễn phí (429), script tự đổi sang `gemini-flash-lite-latest`, rồi `gemini-2.5-flash`. Muốn xem script đã gọi mô hình nào: Apps Script → Thực thi.
- Bài lỗi (mạng, hết hạn mức miễn phí) ghi "Lỗi AI: …" ở cột R; chạy lại là thử lại.
- Chỉ gửi nội dung bài làm, không gửi họ tên học sinh. Khóa miễn phí: Google có thể dùng dữ liệu để cải thiện mô hình.
- Đổi mô hình: Apps Script → Cài đặt dự án → Thuộc tính tập lệnh → `GEMINI_MODEL` (mặc định `gemini-flash-latest`).

## Công bố điểm cho học sinh

1. Chấm xong: **Thi CK1 → Chép điểm AI sang cột G…**, sửa cột G bài nào cần. Cột H "Tổng điểm" là điểm học sinh sẽ thấy.
2. Mở `thi-cuoi-ki.html?gv=1` → đăng nhập → mục **Công bố điểm**: mỗi khối ghi "có tổng điểm x/y bài". Tick khối → **Lưu công bố điểm**.
3. Học sinh: trang ôn tập hiện nút **📊 Xem điểm bài kiểm tra**, hoặc mở thẳng `xem-diem.html`. Học sinh chọn lớp và tên để xem:
   - tổng điểm, điểm trắc nghiệm, điểm tự luận;
   - câu trắc nghiệm đúng/sai (không hiện đáp án đúng);
   - nhận xét AI, chỉ khi điểm cột G vẫn bằng điểm AI ở cột Q.
4. Bài chưa có tổng điểm thì trang báo "đang chấm phần tự luận".
5. Bỏ tick là thôi công bố.

Lưu ý: trang xem điểm không có mật khẩu học sinh. Ai biết tên và lớp của một em đều xem được điểm em đó, giống bảng điểm dán ở lớp.

## Sửa đề, thêm khối

Đề và đáp án lấy từ các tệp Word trong `Kiemtra_danhgia/Cuoi_ki_1_Tin_hoc/` (đề và đáp án lớp 6–8). Sau khi sửa tệp Word, hoặc khi có đề lớp 9 (đặt đúng tên `..._Lop_9.docx`), chạy:

```powershell
python scripts/build_thi_ck1_web.py
```

Lệnh này dựng lại `GK1/thi-ck1-data.js` (danh sách lớp và hình trong đề, nhúng sẵn để luôn hiện) và tệp `Google_Apps_Script_Thi_CK1.gs`. Dán lại tệp `.gs` vào Apps Script, rồi vào **Triển khai → Quản lý bản triển khai → ✏️ → Phiên bản: Phiên bản mới → Triển khai** (URL giữ nguyên). Khối 9 tự hiện ra khi có đề và có lớp 9 trong danh sách học sinh của trang ôn tập (`GRADE_CLASSES` trong `on-tap-tin-hoc-hk1.html`).

> Không đặt tệp `.gs` vào thư mục `GK1`: thư mục này được đồng bộ công khai lên GitHub Pages, mà tệp `.gs` chứa đáp án.
