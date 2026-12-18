# Bàn giao — UNIGO: KHBD, slide, website ôn tập Tin học

> Sổ chung giữa Claude, Antigravity, Codex. Đọc hết trước khi làm. Theo skill `ban-giao`. Quy tắc gốc của repo: `D:\UNIGO\.agents\AGENTS.md` (sổ này không chép lại).

## Liên kết
- id: viec/unigo
- dùng: file/D:\UNIGO\.agents\AGENTS.md, file/D:\UNIGO\.agents\skills
- sinh ra: file/D:\UNIGO\KHBD_Tin_học, file/D:\UNIGO\Website_on_tap

## Trạng thái hiện tại
- Cập nhật: 2026-12-08 20:25 bởi Claude (tổng hợp từ git log và các phiên Claude/Codex 01–08/12).
- Mục tiêu: KHBD + slide Tin học cho trường TH&THCS UNIGO; website ôn tập HK1 cho học sinh lớp 3–8.
- Đã xong — KHBD: KHBD Tin học v2 đủ 9 khối (Tiền tiểu học, lớp 1–8) gộp vào `main` ngày 05/12 (commit `34b1e5c1`), kèm specs/QA KHBD, 6 skill tạo KHBD/Slide; Slides HK2 lớp 3–8: 75 bộ (commit `7f3587e0`).
- Đã xong — Website ôn tập: `Website_on_tap/GK1/on-tap-tin-hoc-hk1.html` có màn đăng nhập, ôn giữa kì và cuối kì riêng, menu chính 4 mục (Phiêu lưu qua màn, Thi thử cuối kì, Tự luận, Ôn câu hay sai), trò chơi Kéo bò (thòng lọng), Câu cá, Leo núi, Ghép cột, Thủ thành chống virus; tối đa 10 câu/lượt; câu có hình lớp 4–8; phương án nhiễu viết lại. Commit mới nhất `283b494d` (07/12). Bản trực tuyến: https://dinhnguyenhnue.github.io/OntapTinhoc_GK1/on-tap-tin-hoc-hk1.html
- Đã đẩy `2b2f92f3` (08/12): trò "🥊 Đại chiến robot" trong `on-tap-tin-hoc-hk1.html` (hàm `gFight`, `fHero`, `fBoss`, `FIGHTERS`): canvas, WASD + JKLUIO, 3 nhân vật, robot 20 chấm máu; câu hỏi ở mốc 1/2 máu và 1 chấm, đòn quyết định làm lại câu sai, sai >30% sau làm lại thì K.O. Kèm sửa lỗi nuốt chữ trong `qDlg` (phím a–d, 1–4 bị chặn khi gõ ô nhập). Đã chơi thử đường thắng và K.O, audit 100/100.
- 2026-12-11 (Claude): Trang **thi cuối kì 1 trực tuyến** lớp 6–8 `Website_on_tap/GK1/thi-cuoi-ki.html` + Apps Script `Website_on_tap/Google_Apps_Script_Thi_CK1.gs` (lưu vào Sheet `Bai_lam` + mỗi học sinh 1 file Docs trên Drive, menu gộp bài cả lớp). Đề/đáp án sinh từ docx bằng `scripts/build_thi_ck1_web.py` (mẫu `scripts/thi_ck1_apps_script.template.gs`). Câu hỏi + đáp án chỉ nằm trong Apps Script, phát cho trang khi GV bấm "Mở bài thi". Hướng dẫn: `Website_on_tap/HUONG_DAN_THI_CK1.md`. Đã đẩy lên `main` (`ab375c8d`, `5c6ea5f2` thêm thi-cuoi-ki.html + thi-ck1-data.js vào danh sách phát hành của `publish-gk1.yml`); trực tuyến: https://dinhnguyenhnue.github.io/OntapTinhoc_GK1/thi-cuoi-ki.html (đang khóa, đã kiểm tra). Chưa có đề lớp 9 và trường chưa có lớp 9. 2026-12-11 23:20: mở rộng khối 1–8 (thời gian 35/45 phút đọc từ đề, hình tự luận lớp 1–2 gắn vào câu, chữ to khối 1–3). ĐÃ CÀI THẬT trên Drive dinhnguyenhnue: Sheet `12zhthgWo-2aTF7XyisCaKVv2Gwrkslv_nNLa4Z9rsTY`, URL /exec gắn vào `DEFAULT_ENDPOINT`; đã nộp thử lớp 6 (23/28 → 5,75), lớp 1 (14/14 → 7), chặn nộp trùng, gộp lớp 6A1, cột Tổng dùng `;` (Sheet vi_VN) — đều đạt; bài thi đang KHÓA. Còn 3 dòng + Docs "Học Sinh Thử…" cần xóa trước ngày thi. Cập nhật mã: dán `Google_Apps_Script_Thi_CK1.gs` (trình duyệt lấy từ máy chủ tạm 127.0.0.1 + `monaco.editor.getModels()[0].setValue`) rồi Phiên bản mới. Hình trong đề nhúng data URI vào `thi-ck1-data.js` (bản dùng thư mục `thi-ck1-img/` bị vỡ hình khi mở ngoài thư mục); `caiDat` chuyển file Sheet vào thư mục thi và tạo sẵn thư mục từng lớp.
- 2026-12-11 23:45 (Claude): Mở/khóa bài thi THEO KHỐI: Apps Script (bản triển khai 4) lưu `MO_KHOI`, lệnh `{admin:"setOpen"|"status", pass}` kiểm tra mật khẩu băm `MAT_KHAU_GV` (đặt qua menu Sheet), chặn sau 8 lần sai/15 phút. Trang `thi-cuoi-ki.html?gv=1` có bảng giáo viên; trang ôn tập có nút "📝 Bài kiểm tra cuối kì" chỉ hiện khi khối đang mở (`addExamButton`, truyền khối/lớp/tên qua sessionStorage `UNIGO_THI_CK1_PREFILL`). Đã thử thật: mở khối 6 → 6A1 thấy nút, 7A1 không; đã khóa lại. Mật khẩu hiện là mật khẩu THỬ do Claude đặt — thầy cần đổi qua menu Sheet.
- 2026-12-11 23:48 (Claude): Thử toàn bộ trên link thật GitHub Pages: bảng GV mở khối 8 → trang ôn tập 8A1 hiện nút → trang thi điền sẵn → nộp 26/28 = 6,5 → Sheet dòng 5 + Docs đúng → Khóa tất cả → nút biến mất. Đều đạt; đang khóa hết.
- 2026-12-13 (Claude): Thêm lối vào bảng mở/khóa thi CK1: nút xanh "📝 Mở/Khóa bài thi CK1" trong Trung tâm quản trị GV của `index.html` (cả bản sao `trang_n_t_p_tin_h_c_unigo.html`), và liên kết nhỏ "Giáo viên: mở/khóa bài thi" dưới nút Bắt đầu trên `thi-cuoi-ki.html` (dẫn tới `?gv=1`, mật khẩu vẫn do Apps Script kiểm tra).
- 2026-12-13 (Claude): Bỏ bước chọn lớp/tên lặp lại: khi vào `thi-cuoi-ki.html` từ trang ôn tập (sessionStorage `UNIGO_THI_CK1_PREFILL`), ba ô Khối/Lớp/Tên ẩn đi, chỉ còn dòng "Em là … · Lớp …" + "Không phải em?". Vào thẳng trang thi thì vẫn chọn đủ như cũ. Chuỗi trang chủ → ôn tập → thi giờ chỉ chọn một lần ở trang chủ.
- 2026-12-13 (Claude): Theo yêu cầu thầy: CHỈ chọn lớp/tên ở trang chủ (`index.html`). `on-tap-tin-hoc-hk1.html` khi chưa nhận học sinh từ trang chủ (mở thẳng, tab mới, bấm "Đổi học sinh") thì `location.replace("index.html?grade=…&period=CK1")` ở đầu `home()`; khung `buildIdentityBar` không còn hiện (mã vẫn để nguyên).
- 2026-12-13 (Claude): `thi-cuoi-ki.html?gv=1` ẩn toàn bộ phần học sinh (khối `#stu`: chọn tên, nội quy, nút Bắt đầu), chỉ còn bảng điều khiển GV + liên kết "← Xem trang làm bài của học sinh".
- 2026-12-13 16:24 (Claude): Thử lại trên link thật: GV mở khối 8 → trang chủ chọn 8A1 + "Học Sinh Thử Lớp Tám" → ôn tập (không hỏi lại) → nút 📝 → trang thi chỉ "Em là …" → nộp 25/28 = 6,25 → Sheet `Bai_lam` dòng 2 + Docs đúng (✗ câu 5, 10, 20) → Khóa tất cả, nút biến mất. Còn 1 bài nộp thử 8A1 cần xóa trước ngày thi.
- 2026-12-13 (Claude): Gemini chấm tự luận trong Sheet: menu "Chấm tự luận bằng AI" (`chamTuLuanAI`) + "Đặt khóa Gemini API" (`datKhoaGemini`, thuộc tính `GEMINI_KEY`); ghi cột Q (điểm đề xuất), R (nhận xét); GV duyệt rồi nhập cột G. Đã lưu mã lên Apps Script (chưa cần triển khai lại web app). Thử giả lập 12/12 + 23/23 đạt. CHỜ thầy dán khóa API → rồi chấm thử bài 8A1 (dòng 2) và so với cách thầy chấm.
- 2026-12-13 22:53 (Claude): Thầy đã dán khóa. Chấm thật bài 8A1 3 lần đều 2/3 (câu 1: 1; câu 2: 0,5; câu 3: 0,5), nhận xét bám hướng dẫn chấm. Lần đầu mất 145 giây vì `gemini-flash-latest` trả 503 (quá tải) và mã chờ 15–30 giây mỗi lần thử → sửa `geminiJson_`: 503/429 thì đổi ngay sang `gemini-flash-lite-latest`, rồi `gemini-2.5-flash`, chỉ chờ 2 giây; có `console.log` mã HTTP và thời gian. Bình thường ~20 giây/bài, mỗi lần chạy ~12–13 bài. Giả lập 14/14 + 23/23. Đã lưu lên Apps Script. Thầy đã tự đổi mật khẩu GV (thấy `datMatKhauGV` 22:44).
- 2026-12-13 23:00 (Claude): Theo yêu cầu thầy, đã dọn bài thi thử: xóa dòng 8A1 trong `Bai_lam` (Sheet giờ chỉ còn tiêu đề) và chuyển 6 file Docs vào thùng rác Drive (8A1 ×2, 6A1 ×2, 1A1, "TỔNG HỢP bài thi CK1 - Lớp 6A1"). Thư mục lớp rỗng giữ nguyên.
- 2026-12-13 23:20 (Claude): Trang thi theo góp ý thầy.
  - Tự luận có khung trả lời: hướng dẫn "Cách trả lời", ô chọn cho câu nối, sắp xếp, phân nhóm, nút lệnh cho câu Robot lớp 1, ô riêng từng ý.
  - Khung đặt ở `scripts/thi_ck1_ui.py`, đi kèm đề trong `.gs`, không lộ ra `thi-ck1-data.js`.
  - Trang ghép các ô thành chữ "Nhãn: trả lời", nên Sheet, Docs và AI chấm không đổi. Bài nháp cũ đã gõ tự do thì giữ ô tự do.
  - Nộp xong có nút Xem lại bài trắc nghiệm (đúng/sai, không lộ đáp án; doPost trả `marks`) và Về trang ôn tập.
  - Đã dán `.gs` và triển khai web app **phiên bản 5** (URL giữ nguyên), kiểm tra `?action=exam&grade=1` có `ui`.
  - Thử giả lập: 25/25 + 14/14; bản xem trước dựng đủ 8 khối, thao tác chọn, nút lệnh, lưu nháp, nộp, xem lại đều đúng.
- 2026-12-13 23:25 (Claude): Thử thật lớp 1 trên Pages (trang chủ → ôn tập → thi → nộp 12/14 → xem lại câu 3, 7 sai → về ôn tập): đạt. Sheet và Docs nhận đúng chữ ghép từ khung. Đã xóa bài thử (dòng Sheet + Docs vào thùng rác). Còn dòng "Nguyễn Đỗ Minh Khang" 1A1 23:07 (14/14, 2,1 phút, tự luận trống) — chưa rõ là bài thật hay thầy thử, đã báo thầy. → Thầy bảo xóa: đã xóa dòng và chuyển Docs vào thùng rác; `Bai_lam` chỉ còn tiêu đề.
- 2026-12-13 23:36 (Claude): Đối chiếu khung tự luận khối 6–8 với đề Word và hướng dẫn chấm. Sửa:
  - tách ô theo từng ý chấm điểm: lớp 6 câu 2 (đổi KB, ảnh, tổng); lớp 7 câu 1 (Bước 1–4, 2 thói quen), câu 3 (D5, B7, D7); lớp 8 câu 2 (D3, D4, D5, công thức/giá trị D6);
  - hiện lại hình bảng tính trên câu 2 lớp 7 và lớp 8 (`"fig": True` trong `thi_ck1_ui.py`).
  - Làm thử 3 khối trên máy giả lập với đề thật: mọi ô điền được, chữ ghép đúng từng ý. Không thử trên link thật vì phải mở khối 6–8 bằng mật khẩu GV.
  - Triển khai web app **phiên bản 6**. Giả lập 25/25 + 14/14.
- 2026-12-13 23:55 (Claude): Thầy tải 2 thư mục lên Drive: `De_kiem_tra_Cuoi_ki_1` (id 1EvySy2zjGbr18L18h-7jhdClQygDKnTM) và `Dap_an_De_kiem_tra_Cuoi_ki_1` (id 1XN1wZE0-q6CbQ_7Yp1_DmvMxvv7YGtjm).
  - Đọc 16 file bằng Google Docs read_doc, so chữ với .docx trên máy (bỏ qua khoảng trắng): giống hệt cả 16 file.
  - Đề web 8 khối: mọi câu hỏi và phương án có trong đề Word, số câu khớp (TN 14/28, TL 3).
  - Máy chủ đang mở khối 1, 6, 7, 8: nội dung trả về khớp bản dựng (so mã băm).
  - Script so sánh: scratchpad `cmp_drive.py`.
- 2026-12-13 23:58 (Claude): Thầy mở khối 6, 7, 8. Thử thật trên Pages từ trang chủ, mỗi khối một học sinh thử ("Học Sinh Thử Lớp Sáu/Bảy/Tám", lớp 6A1/7A1/8A1), cố ý sai câu 5 và 20.
  - Cả 3 khối nộp được 26/28 = 6,5; phần xem lại báo sai đúng câu 5, 20.
  - Sheet dòng 2–4 nhận đủ chữ tự luận theo từng ô.
  - 2026-12-14: đã xóa 3 dòng thử trong Sheet, 3 file Docs vào thùng rác (khôi phục được 30 ngày).
- Đang chạy nền: không có. Đang chặn bởi: không có.

## Việc tiếp theo
- [x] Bỏ trò Ghép cột, Đại chiến robot thay vào vị trí số 5 trong `GT` (mặc định Màn 6) → `366207cc`; giảm độ khó robot → `0b89f79c` (đã đẩy, đã chơi thử trên GitHub Pages).
- [ ] `Website_on_tap/tests/verify-review-games.cjs` hỏng từ trước (tìm nút "Câu cá" ở menu chính đã bị bỏ) — cần cập nhật bộ kiểm thử.
- [ ] Phần mã cũ "Ôn theo trạm" trong trang GK1 còn để nguyên (đã ẩn khỏi menu) — chỉ xoá khi người dùng đồng ý.

## Quy ước và quyết định của người dùng
- Ở `D:\UNIGO` chỉ làm khi được bảo; không tự soát xét, không tự sửa.
- Khi thử website: chặn mọi `fetch` tới Google Sheets (trang ghi điểm thật của học sinh).
- Giao việc cho agent khác qua `scripts\delegate.ps1` (xem `D:\UNIGO\CLAUDE.md`), không gọi `codex`/`agy` trực tiếp.
- Đẩy lên `main` của repo UNIGO → workflow tự đồng bộ thư mục GK1 sang repo GitHub Pages `dinhnguyenhnue/OntapTinhoc_GK1` (commit `bba4ca8e`). Không sửa thẳng repo Pages.
- Lớp 4C1 có thêm học sinh Khuất Tuệ Giang (đã thêm).

## Cạm bẫy đã gặp
- Đáp án đúng từng bị lộ vì luôn dài nhất → đã viết lại phương án nhiễu; khi thêm câu mới giữ độ dài các phương án tương đương.
- Giải thích đáp án từng lệch mục kiến thức (47 câu) → đối chiếu với `Website_on_tap\doi_chieu_sgk.md` trước khi sửa câu.
- Học sinh đang mở trang cần tải lại mới thấy bản mới.

## Tệp, công cụ, lệnh chính
- `D:\UNIGO\.agents\AGENTS.md` — quy tắc chung mọi agent; `.agents\skills` — skill KHBD/Slide.
- `D:\UNIGO\KHBD_Tin_học\Lớp_*` — KHBD theo khối.
- `D:\UNIGO\Website_on_tap\GK1\` — trang ôn tập; `TOM_TAT_CAP_NHAT_TRO_CHOI_ON_TAP_CK1.md` — tóm tắt cập nhật trò chơi; `tests\` — kiểm thử.
- `D:\UNIGO\scripts\delegate.ps1` — giao việc cho Codex/Antigravity.

## Lời nhắn cho agent sau
- Đừng chạy kiểm tra giao diện mà để trang gửi điểm lên Google Sheets.
- Trước khi push, chạy bộ kiểm thử trong `Website_on_tap\tests` và mở thử trang bằng trình duyệt.

## Nhật ký
- [2026-12-08] [Claude] Thêm trò Đại chiến robot + sửa nuốt chữ ô nhập; chưa commit.
- [2026-12-08 20:25] [Claude] Lập sổ này từ git log + phiên cũ.
- [2026-12-07 00:01] [Claude] Sửa chấm câu có mũi tên, gắn đúng bài câu thực hành lớp 4, 7 → push `283b494d`.
- [2026-12-07 22:31] [Claude] Hoạt cảnh thòng lọng Kéo bò, gọn menu chính → `65a58bcc`, audit 100/100.
- [2026-12-05] [Claude/Codex] Sửa giải thích lệch 47 câu; gộp nhánh `feature/khbd-v2` (KHBD v2 9 khối, Slides HK2).
- [2026-12-04] [Codex] Hoàn thiện ôn tập cuối kì, thêm Kéo bò/Câu cá theo câu hỏi, workflow đồng bộ Pages → `7ed93065`.
- [2026-12-02] [Claude] Trang chủ thành màn đăng nhập, đối chiếu câu hỏi với SGK, Slides HK2 lớp 3–8.
- 2026-12-14 (Claude): Thầy báo trang thi bắt chọn lại khối/lớp/tên. Nguyên nhân: tên đi từ trang ôn tập sang chỉ dùng được 1 lần (đọc xong xóa), tải lại trang hoặc vào thẳng là mất.
  - Sửa `thi-cuoi-ki.html`: giữ lại tên khi tải lại; nếu không có thì lấy tên đã chọn ở trang chủ trong cùng tab (`UNIGO_CK1_STUDENT_V1`); "Không phải em?" mới xóa.
  - Thêm `?v=20261214` cho thi-ck1-data.js (tránh trình duyệt dùng bản cũ).
  - Thử trên máy và trên trang thật: hiện "Em là …". Commit 880f426b.
- 2026-12-14 (Claude): Thầy chấm AI bị "Vượt quá thời gian thực thi tối đa", nhiều dòng chưa có điểm.
  - Nguyên nhân: hạn 270 s chỉ kiểm tra trước mỗi bài; một bài gọi Gemini chậm hoặc phải thử lại thì vượt 6 phút.
  - Sửa template:
    - không nhận bài mới sau 200 s;
    - geminiJson_ nhận deadline (270 s), hết giờ thì bỏ qua bài mà không ghi lỗi;
    - còn bài thì tự hẹn chạy lại sau 1 phút (ScriptApp trigger, cần quyền mới, thầy bấm Cho phép lần đầu); chỉ hẹn khi lượt này chấm được ≥1 bài.
  - Prompt thêm luật chấm theo ý / ví dụ khác đúng SGK KNTT vẫn cho điểm / ý thừa không trừ.
  - test_ai 23/23, test_gs 25/25. Đã dán và lưu vào Apps Script (menu dùng HEAD, không cần triển khai bản mới).
- 2026-12-14 (Claude): Thầy cần cột tổng điểm để sau này làm trang công bố điểm.
  - Cột H "Tổng điểm" = E + G (đã có sẵn, chỉ hiện khi G có số).
  - Thêm menu "Chép điểm AI sang cột G…" (`chepDiemAISangG`): điền G = Q ở dòng G trống, không ghi đè, đặt lại công thức H nếu thiếu.
  - test_ai 28/28, test_gs 25/25. Đã lưu vào Apps Script.
  - Việc sau: trang công bố điểm (đọc cột H).
- 2026-12-14 (Claude): Trang công bố điểm.
  - Máy chủ:
    - `CONG_BO_DIEM` + admin `setPublish`;
    - `doGet ?action=score&grade&cls&name` trả tổng (H; H trống mà G có số thì E+G), TN, TL, đúng/sai từng câu (không đáp án), nhận xét AI chỉ khi G = Q;
    - status trả `publishedGrades`, admin trả `graded` theo khối.
  - Web:
    - `GK1/xem-diem.html` mới (điền sẵn tên như trang thi);
    - nút "📊 Xem điểm bài kiểm tra" trên trang ôn tập khi khối đã công bố;
    - mục "Công bố điểm" trong bảng giáo viên.
  - Thêm `xem-diem.html` vào allowlist `publish-gk1.yml`.
  - test_gs 40/40, test_ai 28/28, giả lập trên trình duyệt đạt. Triển khai web app **phiên bản 7**.
  - Chưa khối nào được công bố.
- 2026-12-14 (Claude): Dòng 17 (3A1) có Q=0,5 nhưng R trống (có lẽ ô R bị xóa tay); script cũ bỏ qua vì Q có số.
  - Sửa: chamTuLuanAI chấm lại khi thiếu Q hoặc R (hoặc R bắt đầu "Lỗi AI").
  - test_ai 30/30. Đã lưu vào Apps Script.
- 2026-12-15 (Claude): Định dạng file Docs nộp cấp trên.
  - Template: tên trường "TRƯỜNG TH VÀ THCS UNIGO"; tiêu đề khối 1–5 "BÀI KIỂM TRA CUỐI KÌ 1", khối 6–8 giữ "ĐỊNH KÌ LẦN 2"; phông Times New Roman (fontAll_).
  - Menu mới "Cập nhật file Docs bài làm…" (capNhatFileBaiLam): sửa file đã nộp, điền điểm TL (G) và tổng (H) vào bảng đầu bài; 240 s thì tự hẹn chạy tiếp.
  - test_gs đạt. Mã ĐÃ LƯU vào Apps Script (menu dùng được), nhưng web app CHƯA triển khai bản 8: bị chặn chờ thầy đồng ý. Bài nộp mới vẫn theo định dạng cũ cho tới khi triển khai.
- 2026-12-17 (Claude): Thầy yêu cầu chấm tự luận khuyến khích, để HS đạt ít nhất 5 điểm.
  - Prompt: cho điểm ý đúng một phần, phân vân chọn mức cao; chỉ cho 0 khi trống, gõ linh tinh, sai hoàn toàn.
  - khuyenKhich_:
    - +0,5 khi mọi câu có ý đúng (THUONG_DU_CAU);
    - có ≥1 ý đúng mà TN+TL < 5 thì nâng TL tới 5, tối đa 3 (DIEM_SAN);
    - ghi chú vào R.
  - Menu "Chấm lại tất cả bằng AI" (chamLaiTatCa): xóa Q, R ở dòng G trống rồi chấm lại.
  - test_ai 41/41. Đã lưu vào Apps Script; không cần triển khai web app.
  - Ước tính trên 32 bài: đạt ≥ 5 từ 23 lên 28. Còn 4 em dưới 5: 3 em bỏ trống tự luận, 1 em không có ý đúng.
- 2026-12-18 (Claude): Thầy đã tự sửa mã trong Apps Script ở phiên khác. Đã chép ngược về template (bản dựng khớp 100% với Apps Script):
  - menu gọn: lệnh hay dùng ở trên, "Lệnh ít dùng (cẩn thận khi bấm)" là menu con; thêm "Dừng chấm AI tự động" (dungChamTuDong);
  - chấm AI: không nhận bài mới sau 120 s, không gọi Gemini sau 150 s; LockService chặn hai lượt chạy song song; đầu lượt hẹn sẵn lượt dự phòng sau 7 phút; Gemini bận thì thử lại tối đa 4 lượt (AI_LUOT_KHONG_TIEN_TRIEN);
  - bỏ mô hình gemini-2.5-flash khỏi danh sách dự phòng.
  - test_ai cập nhật theo luật mới: 42/42; test_gs 44/44.
- 2026-12-18 (Claude): Thầy bảo 2 bài lớp 1A1 là bài thử: đã xóa 2 dòng khỏi Sheet (còn 78 bài). Hai file Docs của 2 bài này chưa xóa.
