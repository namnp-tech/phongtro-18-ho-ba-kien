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

    const ss = SpreadsheetApp.getActiveSpreadsheet();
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

// Cắt độ dài và chặn nội dung bị hiểu nhầm thành công thức (=, +, -, @)
function clean_(v) {
  v = String(v == null ? '' : v).slice(0, 1000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
