/**
 * Nhận phiếu đăng ký từ website phòng trọ 18 Hồ Bá Kiện
 * và ghi thêm 1 dòng vào trang tính "Khách đăng ký".
 *
 * Cách dùng: mở Google Sheets > Tiện ích mở rộng > Apps Script,
 * dán toàn bộ file này vào, rồi Triển khai > Tùy chọn triển khai mới > Ứng dụng web
 * (Thực thi với tư cách: Tôi; Người có quyền truy cập: Bất kỳ ai).
 */

const SHEET_NAME = 'Khách đăng ký';
const HEADERS = [
  'Thời gian gửi', 'Họ tên', 'Số điện thoại / Zalo', 'Email',
  'Số người ở', 'Ngân sách tối đa (triệu/phòng/tháng)', 'Nội thất',
  'Thú cưng', 'Ban công', 'Ngày dọn vào', 'Số xe máy',
  'Sinh viên / Đi làm', 'Trường / Nơi làm việc',
  'Gần 18 Hồ Bá Kiện?', 'Khoảng cách (km)', 'Ghi chú'
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // Ô bẫy chống spam: người thật không bao giờ điền ô này
    if (d.website) return json_({ ok: true });
    if (!d.name || !d.phone) return json_({ ok: false, error: 'Thiếu họ tên hoặc số điện thoại' });

    const ss = getSpreadsheet_();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#E4C93C');
    }

    sh.appendRow([
      new Date(),
      clean_(d.name),
      "'" + String(d.phone || '').slice(0, 30),   // giữ số 0 ở đầu
      clean_(d.email),
      clean_(d.people),
      typeof d.budget === 'number' ? d.budget : clean_(d.budget),
      clean_(d.furniture),
      clean_(d.pet),
      clean_(d.balcony),
      clean_(d.moveIn),
      clean_(d.bikes),
      clean_(d.job),
      clean_(d.place),
      clean_(d.near),
      typeof d.km === 'number' ? d.km : clean_(d.km),
      clean_(d.note)
    ]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Mở link Web App trên trình duyệt để kiểm tra script đang chạy
function doGet() {
  return json_({ ok: true, message: 'Script nhận phiếu đang hoạt động' });
}

/**
 * Dùng trang tính gắn với script (nếu tạo từ Google Sheets),
 * nếu không có thì tự tạo 1 trang tính mới trong Google Drive và nhớ lại ID.
 */
function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* đã bị xoá: tạo lại */ }
  }
  const ss = SpreadsheetApp.create('Khách đăng ký phòng 18 Hồ Bá Kiện');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

/**
 * Chạy hàm này 1 lần trong trình soạn Apps Script (nút ▶ Chạy)
 * để cấp quyền và tạo sẵn trang tính. Link trang tính hiện ở "Nhật ký thực thi".
 */
function setup() {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#E4C93C');
  }
  const first = ss.getSheets()[0];
  if (first.getName() !== SHEET_NAME && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  Logger.log('Trang tính lưu phiếu: ' + ss.getUrl());
}

// Cắt độ dài và chặn nội dung bị hiểu nhầm thành công thức (=, +, -, @)
function clean_(v) {
  v = String(v == null ? '' : v).slice(0, 1000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
