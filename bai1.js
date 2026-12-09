function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];

    // Tự động tạo dòng tiêu đề nếu trang tính đang trống
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Thời gian", "Họ và tên", "Lớp", "Bài học", "Mục", "Điểm", "Chi tiết"]);
    }

    var data = {};
    if (e && e.postData && e.postData.contents) {
      try {
        data = JSON.parse(e.postData.contents);
      } catch (err) {
        data = e.parameter || {};
      }
    } else if (e && e.parameter) {
      data = e.parameter;
    }

    var thoiGian = Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    var hoTen = data.hoTen || data.name || data.studentName || "";
    var lop = data.lop || data.className || data.class || "";
    var baiHoc = data.baiHoc || data.lesson || data.lessonTitle || data.bai || "";
    var muc = data.muc || data.section || data.part || "";
    var diem = (data.diem !== undefined) ? data.diem : (data.score !== undefined ? data.score : "");
    var chiTiet = data.chiTiet || data.details || data.note || "";

    sheet.appendRow([thoiGian, hoTen, lop, baiHoc, muc, diem, chiTiet]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success", message: "Đã lưu điểm thành công" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput("Hệ thống nhận điểm Toán 12 đang hoạt động!")
    .setMimeType(ContentService.MimeType.TEXT);
}