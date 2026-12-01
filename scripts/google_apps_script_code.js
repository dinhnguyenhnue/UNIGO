/**
 * UNIGO - HỆ THỐNG TỰ ĐỘNG ĐIỀN BÁO BÀI CÁC LỚP
 * Tác giả: Đậu Đình Nguyên - robotics@unigo.edu.vn
 * Thư mục nguồn: UNIGO > Báo bài các lớp (ID: 1qB_FqW-Uwsmv8DWeJEi-UNXl_yrw1YxE)
 */

const FOLDER_ID = "1qB_FqW-Uwsmv8DWeJEi-UNXl_yrw1YxE";

// Dữ liệu bài dạy Tuần 14 cho tất cả các lớp của thầy Nguyên
const DATA_TUAN_14 = {
  "1A1": [
    { thu: 2, tiet: 4, mon: "Tin học", lesson: "Máy tính làm việc theo lệnh", ghichu: "Phòng Tin học" },
    { thu: 5, tiet: 4, mon: "Robotics", lesson: "Bài 11. Chú cua cứng cáp", ghichu: "Bộ Kit Robotics" }
  ],
  "1C1": [
    { thu: 3, tiet: 1, mon: "Tin học", lesson: "Máy tính làm việc theo lệnh", ghichu: "Phòng Tin học" },
    { thu: 5, tiet: 4, mon: "Robotics", lesson: "Bài 11. Chú cua cứng cáp", ghichu: "Bộ Kit Robotics" }
  ],
  "2A1": [
    { thu: 6, tiet: 1, mon: "Tin học", lesson: "Thông tin và dữ liệu & Thông tin dạng chữ, hình, âm thanh, video", ghichu: "Phòng Tin học" },
    { thu: 4, tiet: 4, mon: "Robotics", lesson: "Bài 11. Thế giới khủng long", ghichu: "Bộ Kit Robotics" }
  ],
  "2C1": [
    { thu: 2, tiet: 3, mon: "Tin học", lesson: "Thông tin dạng chữ, hình, âm thanh, video", ghichu: "Phòng Tin học" },
    { thu: 5, tiet: 3, mon: "Robotics", lesson: "Bài 11. Thế giới khủng long", ghichu: "Bộ Kit Robotics" }
  ],
  "3A1": [
    { thu: 2, tiet: 4, mon: "Tin học", lesson: "Bài 6: Khám phá thông tin trên Internet (Tiết 1)", ghichu: "Phòng Tin học" },
    { thu: 4, tiet: 2, mon: "Robotics", lesson: "Bài 11. Thế giới khủng long", ghichu: "Bộ Kit Robotics" }
  ],
  "3C1": [
    { thu: 6, tiet: 2, mon: "Tin học", lesson: "Bài 6: Khám phá thông tin trên Internet (Tiết 1)", ghichu: "Phòng Tin học" },
    { thu: 4, tiet: 4, mon: "Robotics", lesson: "Bài 10. Cùng câu cá nào! & Bài 11. Thế giới khủng long", ghichu: "Bộ Kit Robotics" }
  ],
  "4C1": [
    { thu: 2, tiet: 3, mon: "Tin học", lesson: "Bài 6: Sử dụng phần mềm khi được phép", ghichu: "Phòng Tin học" },
    { thu: 4, tiet: 3, mon: "Robotics", lesson: "Bài 11. Thế giới khủng long", ghichu: "Bộ Kit Robotics" }
  ],
  "5C1": [
    { thu: 5, tiet: 2, mon: "Tin học", lesson: "Bài 6: Định dạng kí tự và bố trí hình ảnh trong văn bản (Tiết 1)", ghichu: "Phòng Tin học" },
    { thu: 6, tiet: 3, mon: "Robotics", lesson: "Bài 11. Lực hấp dẫn", ghichu: "Bộ Kit Robotics" }
  ],
  "6A1": [
    { thu: 6, tiet: 4, mon: "Tin - Robotics", lesson: "Bài 5. Internet (Tiết 1, 2)", ghichu: "Phòng Tin học" },
    { thu: 6, tiet: 5, mon: "Tin - Robotics", lesson: "Bài 6. Mạng thông tin toàn cầu (Tiết 1)", ghichu: "Phòng Tin học" }
  ],
  "7A1": [
    { thu: 3, tiet: 3, mon: "Tin - Robotics", lesson: "Bài 6. Làm quen với phần mềm bảng tính (Tiết 1)", ghichu: "Phòng Tin học" },
    { thu: 3, tiet: 4, mon: "Tin - Robotics", lesson: "Bài 6. Làm quen với phần mềm bảng tính (Tiết 2)", ghichu: "Phòng Tin học" }
  ],
  "8A1": [
    { thu: 6, tiet: 1, mon: "Tin", lesson: "Bài 5. Sử dụng bảng tính giải quyết bài toán thực tế (Tiết 2)", ghichu: "Phòng Tin học" },
    { thu: 6, tiet: 2, mon: "Robotics", lesson: "Bài 6. Sắp xếp và lọc dữ liệu (Tiết 1, 2)", ghichu: "Phòng Tin học" }
  ]
};

/**
 * Tự động tạo menu trên Google Sheets khi mở file
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("UNIGO Báo Bài")
    .addItem("🚀 1. Tự động điền Báo bài Tuần 14", "chayDienBaoBaiTuan14")
    .addSeparator()
    .addItem("🔍 2. Khảo sát thư mục & danh sách file", "khaoSatThuMuc")
    .addToUi();
}

/**
 * Khảo sát thư mục và hiển thị danh sách các lớp ra Sheet
 */
function khaoSatThuMuc() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.clear();
  sheet.appendRow(["STT", "Tên mục", "Loại", "Tên file Tuần 14 tìm thấy", "MimeType", "File ID"]);
  sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#4285F4").setFontColor("white");

  var folder = DriveApp.getFolderById(FOLDER_ID);
  var subFolders = folder.getFolders();
  var count = 1;

  while (subFolders.hasNext()) {
    var sf = subFolders.next();
    var sfName = sf.getName();
    var files = sf.getFiles();
    var foundFile = "Chưa tìm thấy";
    var foundType = "";
    var foundId = "";

    while (files.hasNext()) {
      var f = files.next();
      var fn = f.getName().toLowerCase();
      if (fn.indexOf("14") !== -1 || fn.indexOf("tuần 14") !== -1 || fn.indexOf("tuan 14") !== -1) {
        foundFile = f.getName();
        foundType = f.getMimeType();
        foundId = f.getId();
        break;
      }
    }
    sheet.appendRow([count++, sfName, "Thư mục lớp", foundFile, foundType, foundId]);
  }

  // Quét các file ở thư mục gốc (như lớp 8A1)
  var rootFiles = folder.getFiles();
  while (rootFiles.hasNext()) {
    var rf = rootFiles.next();
    if (rf.getId() !== SpreadsheetApp.getActiveSpreadsheet().getId()) {
      sheet.appendRow([count++, rf.getName(), "File gốc", rf.getName(), rf.getMimeType(), rf.getId()]);
    }
  }

  sheet.autoResizeColumns(1, 6);
  SpreadsheetApp.getUi().alert("Đã khảo sát xong toàn bộ thư mục! Kết quả hiển thị trên bảng tính.");
}

/**
 * Chạy điền báo bài Tuần 14
 */
function chayDienBaoBaiTuan14() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert("Xác nhận", "Thầy có muốn tự động điền Báo bài Tuần 14 vào tất cả các lớp không?", ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) return;

  var logs = [];
  var folder = DriveApp.getFolderById(FOLDER_ID);

  // 1. Điền các lớp trong các thư mục con
  var subFolders = folder.getFolders();
  while (subFolders.hasNext()) {
    var sf = subFolders.next();
    var sfName = sf.getName().toUpperCase();

    // Nhận diện mã lớp (1A1, 1C1, 2A1...)
    var matchedClass = null;
    for (var cls in DATA_TUAN_14) {
      if (sfName.indexOf(cls) !== -1) {
        matchedClass = cls;
        break;
      }
    }

    if (matchedClass) {
      var files = sf.getFiles();
      var targetFile = null;
      while (files.hasNext()) {
        var f = files.next();
        var fn = f.getName().toLowerCase();
        if (fn.indexOf("14") !== -1 || fn.indexOf("tuần 14") !== -1) {
          targetFile = f;
          break;
        }
      }

      if (targetFile) {
        try {
          var res = dienFileGoogleDoc(targetFile, DATA_TUAN_14[matchedClass]);
          logs.push("✅ " + matchedClass + ": " + res);
        } catch (e) {
          logs.push("⚠️ " + matchedClass + " (" + targetFile.getName() + "): " + e.message);
        }
      } else {
        logs.push("❌ " + matchedClass + ": Chưa tìm thấy file báo bài tuần 14 trong thư mục");
      }
    }
  }

  // 2. Điền file Google Sheets 8A1 ở thư mục gốc
  var rootFiles = folder.getFiles();
  while (rootFiles.hasNext()) {
    var rf = rootFiles.next();
    var rfn = rf.getName().toUpperCase();
    if (rfn.indexOf("8A1") !== -1) {
      try {
        var res8 = dienFileGoogleSheet8A1(rf, DATA_TUAN_14["8A1"]);
        logs.push("✅ 8A1: " + res8);
      } catch (e8) {
        logs.push("⚠️ 8A1: " + e8.message);
      }
    }
  }

  ui.alert("Kết quả điền Báo bài Tuần 14:\n\n" + logs.join("\n"));
}

/**
 * Xử lý điền vào Google Doc
 */
function dienFileGoogleDoc(file, lessons) {
  var doc = DocumentApp.openById(file.getId());
  var body = doc.getBody();
  var tables = body.getTables();
  if (tables.length === 0) return "Không tìm thấy bảng trong file";

  var table = tables[0];
  var numRows = table.getNumRows();
  var updatedCount = 0;

  for (var r = 1; r < numRows; r++) {
    var row = table.getRow(r);
    var numCells = row.getNumCells();
    if (numCells < 4) continue;

    var monCellText = row.getCell(2).getText().trim().toLowerCase(); // Cột 3 (index 2): Môn học

    for (var i = 0; i < lessons.length; i++) {
      var item = lessons[i];
      var monTarget = item.mon.toLowerCase();

      // Kiểm tra khớp môn (Tin học, Robotics, Tin)
      if (monCellText.indexOf(monTarget) !== -1 || (monTarget.indexOf("tin") !== -1 && monCellText === "tin")) {
        // Điền Tên bài dạy vào Cột 4 (index 3)
        var cellTenBai = row.getCell(3);
        var currentText = cellTenBai.getText().trim();
        if (!currentText || currentText === "") {
          cellTenBai.setText(item.lesson);
          updatedCount++;
        }

        // Điền Ghi chú vào Cột 5 (index 4) nếu có cột và đang trống
        if (numCells >= 5) {
          var cellGhiChu = row.getCell(4);
          if (!cellGhiChu.getText().trim() && item.ghichu) {
            cellGhiChu.setText(item.ghichu);
          }
        }
      }
    }
  }

  doc.saveAndClose();
  return "Đã điền thành công " + updatedCount + " tiết";
}

/**
 * Xử lý điền vào Google Sheets Lớp 8A1
 */
function dienFileGoogleSheet8A1(file, lessons) {
  var ss = SpreadsheetApp.openById(file.getId());
  var sheets = ss.getSheets();
  var targetSheet = null;

  // Tìm tab Tuần 14
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName().toLowerCase();
    if (name.indexOf("14") !== -1 || name.indexOf("tuần 14") !== -1) {
      targetSheet = sheets[i];
      break;
    }
  }

  if (!targetSheet) targetSheet = ss.getActiveSheet();

  var lastRow = targetSheet.getLastRow();
  if (lastRow < 5) return "Sheet không có dữ liệu";

  // Lấy dữ liệu cột D (Môn) và E (Tên bài dạy)
  var rangeMon = targetSheet.getRange(1, 4, lastRow, 1).getValues(); // Cột D (Môn)
  var updatedCount = 0;

  for (var r = 0; r < rangeMon.length; r++) {
    var monVal = (rangeMon[r][0] || "").toString().trim().toLowerCase();

    for (var j = 0; j < lessons.length; j++) {
      var targetMon = lessons[j].mon.toLowerCase();
      if (monVal === targetMon || (targetMon.indexOf("tin") !== -1 && monVal === "tin") || (targetMon.indexOf("rob") !== -1 && monVal === "robotics")) {
        // Điền vào cột E (Cột 5)
        var cellTenBai = targetSheet.getRange(r + 1, 5);
        if (!cellTenBai.getValue()) {
          cellTenBai.setValue(lessons[j].lesson);
          updatedCount++;
        }
      }
    }
  }

  return "Đã điền tab " + targetSheet.getName() + " (" + updatedCount + " tiết)";
}

