/**
 * THI CUỐI KÌ 1 TIN HỌC — LƯU BÀI LÀM VÀO GOOGLE SHEET + MỖI HỌC SINH MỘT FILE GOOGLE DOCS
 * (Tệp tự sinh bởi scripts/build_thi_ck1_web.py. Đáp án nằm ở đây nên học sinh không xem được.)
 *
 * CÀI ĐẶT (một lần, khoảng 5 phút):
 * 1. Tạo một Google Sheet mới, đặt tên ví dụ "Thi CK1 Tin học 2026-2027".
 * 2. Trong Sheet: Tiện ích mở rộng → Apps Script. Xóa mã có sẵn, dán toàn bộ tệp này, bấm Lưu.
 * 3. Chọn hàm "caiDat" ở thanh công cụ → bấm Chạy → cấp quyền (Sheets, Docs, Drive).
 * 4. Triển khai → Tùy chọn triển khai mới → Loại: Ứng dụng web.
 *      Thực thi với tư cách: Tôi     Người có quyền truy cập: Bất kỳ ai
 *    Bấm Triển khai, sao chép URL kết thúc bằng /exec.
 * 5. Mở thi-cuoi-ki.html?gv=1 trên máy giáo viên, dán URL vào ô "Địa chỉ Apps Script" và Lưu,
 *    hoặc dán vào hằng DEFAULT_ENDPOINT trong thi-cuoi-ki.html rồi đẩy lên web.
 * Sửa mã về sau: Triển khai → Quản lý bản triển khai → ✏️ → Phiên bản mới (giữ nguyên URL).
 *
 * Sau khi cài, bài thi ĐANG KHÓA: học sinh chưa xem được đề. Đến giờ thi, trong Sheet chọn
 * menu "Thi CK1" → "Mở bài thi tất cả các khối", hoặc mở/khóa TỪNG KHỐI trên web ở trang
 * thi-cuoi-ki.html?gv=1 (cần đặt mật khẩu: menu "Thi CK1" → "Đặt mật khẩu giáo viên").
 * Menu "Thi CK1" còn có: gộp bài cả lớp thành 1 file Docs.
 * Cho một em thi lại: xóa dòng của em đó trong trang "Bai_lam".
 */

var ANSWER_KEYS = /*__ANSWER_KEYS__*/{};
var RUBRICS = /*__RUBRICS__*/{};
var EXAMS = /*__EXAMS__*/{}; // câu hỏi gửi cho trang thi khi đã mở bài (không kèm đáp án)
var CLASSES = /*__CLASSES__*/[]; // lớp được tạo sẵn thư mục trên Drive

var SHEET_NAME = "Bai_lam";
var ROOT_FOLDER_NAME = "Thi CK1 Tin học 2026-2027";
var HEADERS = ["Thời gian nộp", "Lớp", "Khối", "Họ và tên", "Điểm trắc nghiệm", "Số câu đúng",
  "Điểm tự luận (GV nhập)", "Tổng điểm", "File bài làm", "Thời gian làm (phút)", "Số lần rời trang",
  "Bài làm trắc nghiệm", "Tự luận câu 1", "Tự luận câu 2", "Tự luận câu 3", "Tự luận câu 4"];

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Thi CK1")
    .addItem("Gộp bài cả lớp thành 1 file Docs", "gopBaiTheoLop")
    .addSeparator()
    .addItem("Mở bài thi tất cả các khối", "moNopBai")
    .addItem("Khóa bài thi tất cả các khối", "khoaNopBai")
    .addSeparator()
    .addItem("Đặt mật khẩu giáo viên (mở/khóa từng khối trên web)", "datMatKhauGV")
    .addToUi();
}

function caiDat() {
  getSheet_();
  var root = getRootFolder_();
  // Đưa luôn file Sheet điểm vào thư mục thi để mọi thứ nằm một chỗ
  try { DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).moveTo(root); } catch (e) {}
  CLASSES.forEach(getClassFolder_); // tạo sẵn thư mục từng lớp; lớp khác tự tạo khi có bài nộp
  setOpenGrades_([]);
  Logger.log("Xong. Thư mục: " + getRootFolder_().getUrl());
}
function moNopBai() { setOpenGrades_(Object.keys(ANSWER_KEYS)); toast_("Đã mở bài thi tất cả các khối"); }
function khoaNopBai() { setOpenGrades_([]); toast_("Đã khóa bài thi tất cả các khối"); }

/** Danh sách khối đang mở bài thi, ví dụ ["6","7"]. */
function openGrades_() {
  var v = PropertiesService.getScriptProperties().getProperty("MO_KHOI");
  try { return v ? JSON.parse(v) : []; } catch (e) { return []; }
}
function setOpenGrades_(list) {
  var ok = list.map(String).filter(function (g) { return ANSWER_KEYS[g]; });
  PropertiesService.getScriptProperties().setProperty("MO_KHOI", JSON.stringify(ok));
  return ok;
}
function moNop_(grade) { return openGrades_().indexOf(String(grade)) >= 0; }

/** Menu: đặt mật khẩu dùng ở bảng giáo viên của trang thi (thi-cuoi-ki.html?gv=1). Chỉ lưu bản băm. */
function datMatKhauGV() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt("Mật khẩu giáo viên", "Nhập mật khẩu mới (ít nhất 6 kí tự) để mở/khóa bài thi trên web:", ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var pw = res.getResponseText().trim();
  if (pw.length < 6) { ui.alert("Mật khẩu cần ít nhất 6 kí tự."); return; }
  PropertiesService.getScriptProperties().setProperty("MAT_KHAU_GV", hash_(pw));
  ui.alert("Đã đặt mật khẩu. Mở trang thi kèm ?gv=1 để mở/khóa từng khối.");
}
function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "unigo-thi-ck1|" + s, Utilities.Charset.UTF_8)
    .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, "0"); }).join("");
}

/** Lệnh của bảng giáo viên. Sai mật khẩu quá 8 lần trong 15 phút thì tạm chặn. */
function adminAction_(d) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get("SAI_MK") || 0);
  if (fails >= 8) return { ok: false, error: "Nhập sai mật khẩu nhiều lần. Thử lại sau 15 phút." };
  var saved = PropertiesService.getScriptProperties().getProperty("MAT_KHAU_GV");
  if (!saved) return { ok: false, error: "Chưa đặt mật khẩu: trong Sheet chọn Thi CK1 → Đặt mật khẩu giáo viên." };
  if (hash_(String(d.pass || "")) !== saved) {
    cache.put("SAI_MK", String(fails + 1), 900);
    return { ok: false, error: "Sai mật khẩu giáo viên." };
  }
  if (d.admin === "setOpen") setOpenGrades_(d.grades || []);
  var sh = getSheet_(), n = Math.max(0, sh.getLastRow() - 1);
  var counts = {};
  if (n) sh.getRange(2, 3, n, 1).getValues().forEach(function (r) { counts[r[0]] = (counts[r[0]] || 0) + 1; });
  return { ok: true, openGrades: openGrades_(), grades: Object.keys(ANSWER_KEYS), submitted: counts };
}
function toast_(m) { try { SpreadsheetApp.getActive().toast(m); } catch (e) {} }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME, 0);
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#1d4ed8").setFontColor("#ffffff");
    sh.setFrozenRows(1);
    sh.setColumnWidth(4, 190); sh.setColumnWidth(9, 220);
  }
  return sh;
}

function getRootFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("ROOT_FOLDER_ID");
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder(ROOT_FOLDER_NAME);
  props.setProperty("ROOT_FOLDER_ID", f.getId());
  return f;
}

function getClassFolder_(cls) {
  var root = getRootFolder_();
  var it = root.getFoldersByName("Lớp " + cls);
  return it.hasNext() ? it.next() : root.createFolder("Lớp " + cls);
}

function norm_(s) { return String(s || "").normalize("NFC").trim().replace(/\s+/g, " ").toLowerCase(); }

function findRow_(sh, cls, name) {
  var n = sh.getLastRow();
  if (n < 2) return null;
  var vals = sh.getRange(2, 1, n - 1, 4).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (norm_(vals[i][1]) === norm_(cls) && norm_(vals[i][3]) === norm_(name)) {
      return { row: i + 2, time: vals[i][0] };
    }
  }
  return null;
}

/** GET ?action=check&grade=6&cls=6A1&name=... → em này đã nộp chưa, khối có đang mở không.
 *  GET ?action=exam&grade=6 → đề khối 6 (chỉ khi đang mở bài thi). */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === "exam") {
    if (!moNop_(p.grade)) return json_({ ok: false, error: "Thầy cô chưa mở bài kiểm tra khối " + p.grade + "." });
    var ex = EXAMS[String(p.grade)];
    return json_(ex ? { ok: true, exam: ex } : { ok: false, error: "Không có đề khối " + p.grade });
  }
  if (p.action === "check") {
    var found = findRow_(getSheet_(), p.cls, p.name);
    return json_({ ok: true, open: moNop_(p.grade), submitted: !!found,
      time: found ? Utilities.formatDate(new Date(found.time), "Asia/Ho_Chi_Minh", "HH:mm dd/MM/yyyy") : "" });
  }
  var og = openGrades_();
  return json_({ ok: true, open: og.length > 0, openGrades: og, grades: Object.keys(ANSWER_KEYS) });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.admin) return json_(adminAction_(d));
    var grade = String(d.grade), key = ANSWER_KEYS[grade];
    if (!key) return json_({ ok: false, error: "Không có đề khối " + grade });
    if (!d.cls || !d.name) return json_({ ok: false, error: "Thiếu lớp hoặc họ tên" });
    if (!moNop_(grade)) return json_({ ok: false, error: "Bài thi đã khóa, không nhận bài nữa. Em báo thầy cô." });
    var sh = getSheet_();
    var found = findRow_(sh, d.cls, d.name);
    if (found) return json_({ ok: false, duplicate: true, error: "Em đã nộp bài rồi. Nếu cần làm lại, báo giáo viên." });

    var answers = d.answers || [], essays = d.essays || [];
    var rub = RUBRICS[grade] || [];
    var essayTotal = rub.reduce(function (s, r) { return s + r.points; }, 0);
    var perMc = (10 - essayTotal) / key.length;
    var correct = 0;
    for (var i = 0; i < key.length; i++) if (answers[i] === key[i]) correct++;
    var mcScore = Math.round(correct * perMc * 100) / 100;
    var minutes = Math.round((Number(d.timeSpent) || 0) / 6) / 10;

    var doc = makeStudentDoc_(d, grade, key, rub, correct, mcScore, minutes);
    var row = [new Date(), d.cls, grade, d.name, mcScore, correct + "/" + key.length, "", "",
      doc.getUrl(), minutes, Number(d.leaves) || 0,
      answers.map(function (a, i) { return (i + 1) + (a || "-"); }).join(" ")];
    for (var k = 0; k < 4; k++) row.push(essays[k] || "");
    sh.appendRow(row);
    var r = sh.getLastRow();
    setTotalFormula_(sh, r);
    return json_({ ok: true, mcScore: mcScore, correct: correct, total: key.length });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** Cột Tổng = TN + TL khi GV đã nhập điểm TL. Sheet tiếng Việt (vi_VN) ngăn đối số bằng ";",
 *  tiếng Anh bằng "," — thử "," trước, lỗi phân tích thì dùng ";". */
function setTotalFormula_(sh, r) {
  var cell = sh.getRange(r, 8);
  var f = "=IF(G" + r + "=\"\",\"\",E" + r + "+G" + r + ")";
  cell.setFormula(f);
  SpreadsheetApp.flush();
  if (String(cell.getDisplayValue()).indexOf("#") === 0) cell.setFormula(f.replace(/,/g, ";"));
}

function makeStudentDoc_(d, grade, key, rub, correct, mcScore, minutes) {
  var title = d.cls + " - " + d.name + " - Bài thi CK1 Tin học " + grade;
  var doc = DocumentApp.create(title);
  var body = doc.getBody();
  body.setMarginTop(40).setMarginBottom(40).setMarginLeft(50).setMarginRight(50);
  writeStudentBody_(body, d, grade, key, rub, correct, mcScore, minutes);
  doc.saveAndClose();
  var file = DriveApp.getFileById(doc.getId());
  file.moveTo(getClassFolder_(d.cls));
  return doc;
}

function writeStudentBody_(body, d, grade, key, rub, correct, mcScore, minutes) {
  var tz = "Asia/Ho_Chi_Minh";
  body.appendParagraph("TRƯỜNG TIỂU HỌC & THCS UNIGO").setAlignment(DocumentApp.HorizontalAlignment.CENTER).setBold(true);
  body.appendParagraph("BÀI KIỂM TRA ĐỊNH KÌ LẦN 2 – MÔN TIN HỌC " + grade)
    .setHeading(DocumentApp.ParagraphHeading.HEADING1).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  var info = body.appendTable([
    ["Họ và tên", d.name, "Lớp", d.cls],
    ["Nộp lúc", Utilities.formatDate(new Date(), tz, "HH:mm dd/MM/yyyy"), "Thời gian làm", vn_(minutes) + " phút"],
    ["Điểm trắc nghiệm", vn_(mcScore) + " (" + correct + "/" + key.length + " câu)", "Số lần rời trang", String(Number(d.leaves) || 0)],
    ["Điểm tự luận", "", "Tổng điểm", ""]
  ]);
  info.setBorderColor("#94a3b8");
  for (var r = 0; r < info.getNumRows(); r++) {
    info.getCell(r, 0).editAsText().setBold(true); info.getCell(r, 2).editAsText().setBold(true);
  }

  body.appendParagraph("PHẦN I. TRẮC NGHIỆM").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  var answers = d.answers || [];
  var perRow = 7, rows = [];
  for (var s = 0; s < key.length; s += perRow) {
    var h = [], a = [], k = [];
    for (var i = s; i < Math.min(s + perRow, key.length); i++) {
      h.push("Câu " + (i + 1));
      a.push((answers[i] || "–") + (answers[i] === key[i] ? " ✓" : " ✗"));
      k.push(key[i]);
    }
    rows.push(h, a, k);
  }
  var t = body.appendTable(rows);
  t.setBorderColor("#94a3b8");
  for (var rr = 0; rr < t.getNumRows(); rr++) {
    for (var c = 0; c < t.getRow(rr).getNumCells(); c++) {
      var cell = t.getCell(rr, c), txt = cell.editAsText();
      if (rr % 3 === 0) { txt.setBold(true); cell.setBackgroundColor("#e2e8f0"); }
      if (rr % 3 === 1) txt.setForegroundColor(txt.getText().indexOf("✓") >= 0 ? "#15803d" : "#b91c1c");
      if (rr % 3 === 2) txt.setForegroundColor("#64748b").setItalic(true);
    }
  }
  para_(body, "Hàng 2: em chọn (✓ đúng, ✗ sai). Hàng 3: đáp án.", { size: 9, italic: true, color: "#64748b" });

  body.appendParagraph("PHẦN II. TỰ LUẬN").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  var essays = d.essays || [];
  rub.forEach(function (r, i) {
    para_(body, "Câu " + r.n + " (" + vn_(r.points) + " điểm): " + r.q, { bold: true });
    para_(body, "Bài làm của em:", { italic: true });
    var ans = body.appendTable([[essays[i] && essays[i].trim() ? essays[i] : "(Bỏ trống)"]]);
    ans.setBorderColor("#94a3b8");
    ans.editAsText().setBold(false).setItalic(false).setFontSize(11).setForegroundColor("#0f172a");
    para_(body, "Hướng dẫn chấm: " + r.rubric, { size: 9, color: "#64748b" });
    para_(body, "Điểm câu " + r.n + ": ......... / " + vn_(r.points) + "     Nhận xét: .................................................", {});
  });
}

/** Thêm đoạn với định dạng đặt rõ (đoạn mới của Docs thừa hưởng định dạng đoạn trước). */
function para_(body, text, o) {
  var p = body.appendParagraph(text).setHeading(DocumentApp.ParagraphHeading.NORMAL);
  p.editAsText().setBold(!!o.bold).setItalic(!!o.italic).setFontSize(o.size || 11).setForegroundColor(o.color || "#0f172a");
  return p;
}
function vn_(n) { return String(n).replace(".", ","); }

/** Menu: gộp tất cả file bài làm trong thư mục một lớp thành 1 file Docs, mỗi em 1 trang. */
function gopBaiTheoLop() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt("Gộp bài theo lớp", "Nhập tên lớp (ví dụ 6A1):", ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var cls = res.getResponseText().trim();
  var url = gopLop_(cls);
  ui.alert(url ? "Đã tạo file gộp:\n" + url : "Không tìm thấy bài làm của lớp " + cls);
}

function gopLop_(cls) {
  var folder = getClassFolder_(cls);
  var files = [], it = folder.getFilesByType(MimeType.GOOGLE_DOCS);
  while (it.hasNext()) {
    var f = it.next();
    if (f.getName().indexOf("TỔNG HỢP") !== 0) files.push(f);
  }
  if (!files.length) return "";
  files.sort(function (a, b) { return a.getName().localeCompare(b.getName(), "vi"); });
  var out = DocumentApp.create("TỔNG HỢP bài thi CK1 - Lớp " + cls);
  var body = out.getBody();
  body.setMarginTop(40).setMarginBottom(40).setMarginLeft(50).setMarginRight(50);
  files.forEach(function (f, idx) {
    var src = DocumentApp.openById(f.getId()).getBody();
    for (var i = 0; i < src.getNumChildren(); i++) {
      var el = src.getChild(i).copy(), type = el.getType();
      if (type === DocumentApp.ElementType.PARAGRAPH) body.appendParagraph(el);
      else if (type === DocumentApp.ElementType.TABLE) body.appendTable(el);
      else if (type === DocumentApp.ElementType.LIST_ITEM) body.appendListItem(el);
    }
    if (idx < files.length - 1) body.appendPageBreak();
  });
  // Bỏ đoạn trống mặc định ở đầu tài liệu mới
  if (body.getNumChildren() > 1 && body.getChild(0).asText().getText() === "") body.getChild(0).removeFromParent();
  out.saveAndClose();
  DriveApp.getFileById(out.getId()).moveTo(folder);
  return out.getUrl();
}
