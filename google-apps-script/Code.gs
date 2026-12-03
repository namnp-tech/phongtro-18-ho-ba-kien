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
    if (d.type === 'review') return saveReview_(d);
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

/**
 * Ghi đánh giá của khách vào tab "Đánh giá".
 * Cột "Đã đăng lên web" để chủ nhà tự đánh dấu sau khi duyệt.
 */
const REVIEW_SHEET = 'Đánh giá';
const REVIEW_HEADERS = [
  'Thời gian gửi', 'Tên hiển thị', 'Số điện thoại (không công khai)', 'Quan hệ với phòng',
  'Số sao', 'Nhận xét', 'Đồng ý đăng', 'Đã đăng lên web'
];

function saveReview_(d) {
  const stars = Math.round(Number(d.stars));
  if (!d.name || !d.text || !(stars >= 1 && stars <= 5)) {
    return json_({ ok: false, error: 'Thiếu tên, số sao hoặc nhận xét' });
  }
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(REVIEW_SHEET) || ss.insertSheet(REVIEW_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(REVIEW_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, REVIEW_HEADERS.length).setFontWeight('bold').setBackground('#E4C93C');
    addPublishDropdown_(sh);
  }
  sh.appendRow([
    new Date(),
    clean_(d.name).slice(0, 60),
    d.phone ? "'" + String(d.phone).slice(0, 30) : '',
    clean_(d.relation),
    stars,
    clean_(d.text).slice(0, 800),
    d.consent === 'Có' ? 'Có' : 'Không',
    ''
  ]);
  return json_({ ok: true });
}

// Mở link Web App trên trình duyệt để kiểm tra script đang chạy
// Website gọi link này để lấy các đánh giá đã duyệt.
function doGet() {
  let reviews = [];
  try { reviews = publishedReviews_(); } catch (e) { /* chưa có tab Đánh giá */ }
  return json_({ ok: true, version: 3, message: 'Script nhận phiếu và đánh giá đang hoạt động', reviews: reviews });
}

/**
 * Chỉ trả về đánh giá có "Đồng ý đăng" = Có VÀ "Đã đăng lên web" = Có.
 * Không bao giờ trả về số điện thoại. Mới nhất lên trước, tối đa 30 đánh giá.
 */
function publishedReviews_() {
  const sh = getSpreadsheet_().getSheetByName(REVIEW_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, REVIEW_HEADERS.length).getValues();
  const yes = v => v === true || /^(có|co|x|yes|ok)$/i.test(String(v).trim());
  const tz = Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';
  return rows
    .filter(r => yes(r[6]) && yes(r[7]) && r[1] && r[5])
    .map(r => ({
      name: String(r[1]).replace(/^'/, '').slice(0, 60),
      relation: String(r[3]).replace(/^'/, ''),
      stars: Math.max(1, Math.min(5, Math.round(Number(r[4])) || 5)),
      text: String(r[5]).replace(/^'/, '').slice(0, 800),
      time: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'MM/yyyy') : ''
    }))
    .reverse()
    .slice(0, 30);
}

// Ô chọn Có / Không cho cột "Đã đăng lên web"
function addPublishDropdown_(sh) {
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['Có', 'Không'], true).setAllowInvalid(true).build();
  sh.getRange(2, 8, sh.getMaxRows() - 1, 1).setDataValidation(rule);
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
  const rv = ss.getSheetByName(REVIEW_SHEET);
  if (rv) addPublishDropdown_(rv);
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
