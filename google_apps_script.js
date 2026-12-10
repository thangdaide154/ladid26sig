/**
 * ===================================================================
 * GOOGLE APPS SCRIPT - ĐỔ ĐƠN ROWANTO D26 SIGNATURE VỀ TAB "Thangnq-d26sig"
 * Ghi trực tiếp vào Spreadsheet ID: 18jrRLYGmE1sjCf634iYyrXo8EUnX0H4eNHaIqzUd6hg
 * 7 cột chuẩn:
 * Thời Gian Đặt | Họ Và Tên | Số Điện Thoại | Địa Chỉ Nhận Hàng | Sản Phẩm & Giá | Ghi Chú | IP đơn hàng
 * ===================================================================
 */

var SPREADSHEET_ID = "18jrRLYGmE1sjCf634iYyrXo8EUnX0H4eNHaIqzUd6hg";
var TARGET_SHEET_NAME = "Thangnq-d26sig";

function doPost(e) {
  return processOrder(e);
}

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  if (!p.name && !p.phone) {
    return ContentService.createTextOutput(
      "Rowanto D26 Signature Web App (Tab: " + TARGET_SHEET_NAME + ") đang hoạt động!"
    );
  }
  return processOrder(e);
}

function processOrder(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(15000);

  try {
    var p = (e && e.parameter) ? e.parameter : {};
    if ((!p.name || !p.phone) && e && e.postData && e.postData.contents) {
      try {
        p = JSON.parse(e.postData.contents);
      } catch (err) {
        var parts = e.postData.contents.split("&");
        for (var i = 0; i < parts.length; i++) {
          var pair = parts[i].split("=");
          if (pair.length === 2) {
            p[decodeURIComponent(pair[0])] = decodeURIComponent(pair[1].replace(/\+/g, " "));
          }
        }
      }
    }

    var sheetName = p.sheet || TARGET_SHEET_NAME;
    var ss = SPREADSHEET_ID
      ? SpreadsheetApp.openById(SPREADSHEET_ID)
      : SpreadsheetApp.getActiveSpreadsheet();

    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }

    // Tự tạo tiêu đề đúng 7 cột nếu tab "Thangnq-d26sig" đang trống
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Thời Gian Đặt",
        "Họ Và Tên",
        "Số Điện Thoại",
        "Địa Chỉ Nhận Hàng",
        "Sản Phẩm & Giá",
        "Ghi Chú",
        "IP đơn hàng"
      ]);
      sheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#ccfbf1");
      sheet.setFrozenRows(1);
    }

    var time = p.time || Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
    var name = p.name || "Khách đặt hàng";
    var phone = p.phone ? ("'" + p.phone) : "Chưa có SĐT";
    var address = p.address || "";
    var product = p.product || "";
    var note = p.note || "";
    var ip = p.ip || "Không xác định";

    sheet.appendRow([time, name, phone, address, product, note, ip]);

    return ContentService.createTextOutput(JSON.stringify({
      status: "success",
      sheet: sheetName,
      message: "Đã lưu đơn vào tab " + sheetName + " thành công!"
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: err.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
