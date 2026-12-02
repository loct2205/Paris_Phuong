/**
 * PARIS PHƯƠNG - Google Apps Script (Calendly Free)
 * 1. Nhận form từ landing page → ghi Sheet
 * 2. Nhận xác nhận đặt lịch từ book.html → gọi Calendly API lấy giờ hẹn
 * 3. syncCalendly() chạy định kỳ → cập nhật đổi giờ / hủy lịch / lịch đặt thẳng trên Calendly
 *
 * Calendly Free không có webhook, nhưng vẫn dùng được API token.
 * Không có token: vẫn ghi lead + trạng thái "Đã đặt lịch", chỉ thiếu giờ hẹn.
 *
 * Hướng dẫn triển khai: xem DEPLOY ở cuối file.
 */

const SHEET_NAME = 'Leads';
const HEADERS = [
  'timestamp', 'ho_ten', 'sdt', 'email', 'thu_nhap', 'nhu_cau',
  'form', 'utm_source', 'lang', 'lich_hen', 'trang_thai', 'event_uri'
];
const COL = { HO_TEN: 2, SDT: 3, EMAIL: 4, LICH_HEN: 10, TRANG_THAI: 11, EVENT_URI: 12 };
const TIMEZONE = 'America/New_York'; // múi giờ hiển thị giờ hẹn cho Paris
const CALENDLY_API = 'https://api.calendly.com';
const STATUS = { WAITING: 'Chờ đặt lịch', BOOKED: 'Đã đặt lịch', CANCELED: 'Đã hủy' };
const NO_TIME = 'Đã đặt (xem Calendly)';

function doGet() {
  return json({ ok: true, service: 'paris-phuong-leads' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = e.postData && e.postData.contents;
    if (!raw) return json({ ok: false, error: 'Empty body' });

    const data = JSON.parse(raw);
    lock.waitLock(10000);

    if (data.form === 'calendly_booked') return handleBookingConfirm(data);
    return handleFormLead(data);
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function handleFormLead(data) {
  getSheet().appendRow([
    new Date(),
    clean(data.ho_ten),
    phoneCell(data.sdt),
    clean(data.email),
    clean(data.thu_nhap),
    clean(data.nhu_cau),
    clean(data.form || 'hero'),
    clean(data.utm_source),
    clean(data.lang || 'vi'),
    '',
    STATUS.WAITING,
    ''
  ]);
  return json({ ok: true });
}

function handleBookingConfirm(data) {
  const eventUri = isCalendlyUri(data.event_uri, 'scheduled_events') ? data.event_uri : '';
  const info = eventUri ? fetchBookingInfo(eventUri, data.invitee_uri) : null;
  const lichHen = info && info.start ? formatTime(info.start) : NO_TIME;
  const email = data.email || (info && info.email) || '';

  const sheet = getSheet();
  let row = eventUri ? findRowByEventUri(sheet, eventUri) : 0;
  if (!row) {
    row = findRow(sheet, email, data.sdt);
    if (row && eventUri && sheet.getRange(row, COL.EVENT_URI).getValue()) row = 0;
  }

  if (row > 0) {
    const timeCell = sheet.getRange(row, COL.LICH_HEN);
    if (info && info.start) timeCell.setValue(lichHen);
    else if (!timeCell.getValue()) timeCell.setValue(NO_TIME);
    sheet.getRange(row, COL.TRANG_THAI).setValue(STATUS.BOOKED);
    if (eventUri) sheet.getRange(row, COL.EVENT_URI).setValue(eventUri);
  } else {
    sheet.appendRow([
      new Date(),
      clean(data.ho_ten || (info && info.name)),
      phoneCell(data.sdt),
      clean(email),
      clean(data.thu_nhap),
      clean(data.nhu_cau),
      'calendly_booked',
      '',
      clean(data.lang || 'vi'),
      lichHen,
      STATUS.BOOKED,
      eventUri
    ]);
  }
  return json({ ok: true });
}

/** Lấy giờ hẹn + email khách từ Calendly API. Trả null nếu chưa cấu hình token hoặc lỗi. */
function fetchBookingInfo(eventUri, inviteeUri) {
  try {
    const ev = calendlyGet(eventUri);
    if (!ev) return null;
    const info = { start: ev.resource.start_time, status: ev.resource.status };
    if (isCalendlyUri(inviteeUri, 'scheduled_events')) {
      const inv = calendlyGet(inviteeUri);
      if (inv) { info.email = inv.resource.email; info.name = inv.resource.name; }
    }
    return info;
  } catch (_) {
    return null;
  }
}

/**
 * Đồng bộ lịch từ Calendly → Sheet: đổi giờ, hủy lịch, và lịch khách đặt thẳng
 * trên Calendly (không qua form). Chạy bằng trigger - xem installSyncTrigger().
 */
function syncCalendly() {
  const token = getToken();
  if (!token) throw new Error('Chưa có CALENDLY_TOKEN trong Script Properties');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const me = calendlyGet(CALENDLY_API + '/users/me').resource;
    const since = new Date(Date.now() - 24 * 3600 * 1000).toISOString();
    let url = CALENDLY_API + '/scheduled_events?count=100&sort=start_time:asc'
      + '&user=' + encodeURIComponent(me.uri)
      + '&min_start_time=' + encodeURIComponent(since);

    const sheet = getSheet();
    let updated = 0;
    while (url) {
      const page = calendlyGet(url);
      page.collection.forEach(ev => { if (syncEvent(sheet, ev)) updated++; });
      url = page.pagination && page.pagination.next_page;
    }
    Logger.log('syncCalendly: cập nhật ' + updated + ' dòng');
  } finally {
    lock.releaseLock();
  }
}

function syncEvent(sheet, ev) {
  const canceled = ev.status === 'canceled';
  let row = findRowByEventUri(sheet, ev.uri);
  let invitee = null;

  if (!row) {
    const list = calendlyGet(ev.uri + '/invitees?count=1');
    invitee = list && list.collection[0];
    if (!invitee) return false;
    row = findRow(sheet, invitee.email, invitee.text_reminder_number);
    // Row already tied to a different booking → this is a second booking, give it its own row.
    if (row && sheet.getRange(row, COL.EVENT_URI).getValue()) row = 0;
  }

  if (!row) {
    if (canceled) return false;
    sheet.appendRow([
      new Date(),
      clean(invitee.name),
      phoneCell(invitee.text_reminder_number),
      clean(invitee.email),
      '', '',
      'calendly_direct',
      '',
      'vi',
      formatTime(ev.start_time),
      STATUS.BOOKED,
      ev.uri
    ]);
    return true;
  }

  const statusCell = sheet.getRange(row, COL.TRANG_THAI);
  const current = String(statusCell.getValue());
  const autoStatus = !current || Object.values(STATUS).indexOf(current) >= 0;
  const newTime = formatTime(ev.start_time);
  let changed = false;

  if (sheet.getRange(row, COL.EVENT_URI).getValue() !== ev.uri) {
    sheet.getRange(row, COL.EVENT_URI).setValue(ev.uri);
    changed = true;
  }
  if (sheet.getRange(row, COL.LICH_HEN).getValue() !== newTime) {
    sheet.getRange(row, COL.LICH_HEN).setValue(newTime);
    changed = true;
  }
  // Không đè trạng thái Paris tự gõ tay (vd. "Đã tư vấn", "Đã ký").
  const wanted = canceled ? STATUS.CANCELED : STATUS.BOOKED;
  if (autoStatus && current !== wanted) {
    statusCell.setValue(wanted);
    changed = true;
  }
  return changed;
}

/* ═══════════════ HELPERS ═══════════════ */

function calendlyGet(url) {
  const token = getToken();
  if (!token) return null;
  const res = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('Calendly ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  }
  return JSON.parse(res.getContentText());
}

function getToken() {
  return PropertiesService.getScriptProperties().getProperty('CALENDLY_TOKEN');
}

// event_uri comes from the browser - only ever fetch Calendly's own API.
function isCalendlyUri(v, type) {
  return typeof v === 'string' && v.indexOf(CALENDLY_API + '/' + type + '/') === 0;
}

function findRowByEventUri(sheet, uri) {
  if (!uri) return 0;
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][COL.EVENT_URI - 1] === uri) return i + 1;
  }
  return 0;
}

function findRow(sheet, email, phone) {
  const rows = sheet.getDataRange().getValues();
  const emailNorm = String(email || '').trim().toLowerCase();
  const phoneNorm = normalizePhone(phone);
  for (let i = rows.length - 1; i >= 1; i--) {
    const rowEmail = String(rows[i][COL.EMAIL - 1] || '').trim().toLowerCase();
    if (emailNorm && rowEmail === emailNorm) return i + 1;
    if (phoneNorm && normalizePhone(rows[i][COL.SDT - 1]) === phoneNorm) return i + 1;
  }
  return 0;
}

function normalizePhone(v) {
  const d = String(v || '').replace(/\D/g, '');
  if (d.length === 11 && d.startsWith('1')) return d.slice(1);
  return d;
}

// Leading = + - @ would make Sheets evaluate user input as a formula.
function clean(v) {
  const s = String(v == null ? '' : v).trim().slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// Keeps phone as text so Sheets doesn't strip it into a number.
function phoneCell(v) {
  const s = String(v || '').trim();
  return s ? "'" + s : '';
}

function formatTime(iso) {
  return Utilities.formatDate(new Date(iso), TIMEZONE, 'EEE, MMM d yyyy · h:mm a z');
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ═══════════════ CHẠY TAY TRONG EDITOR ═══════════════ */

/** Tạo tab Leads + cấp quyền. Chạy 1 lần. */
function setup() {
  getSheet();
  Logger.log('OK - tab "' + SHEET_NAME + '" đã sẵn sàng');
}

/** Kiểm tra token Calendly có hoạt động không. */
function testCalendlyToken() {
  const me = calendlyGet(CALENDLY_API + '/users/me');
  if (!me) throw new Error('Chưa có CALENDLY_TOKEN trong Script Properties');
  Logger.log('Token OK - tài khoản: ' + me.resource.name + ' <' + me.resource.email + '>');
}

/** Cài trigger chạy syncCalendly() mỗi 30 phút. Chạy 1 lần. */
function installSyncTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncCalendly')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncCalendly').timeBased().everyMinutes(30).create();
  Logger.log('Đã cài trigger syncCalendly mỗi 30 phút');
}

/* DEPLOY
 * 1. Mở Google Sheet → Extensions → Apps Script → dán file này → Save.
 * 2. Chạy setup() → cấp quyền.
 * 3. Deploy → New deployment → Web app; Execute as: Me; Who has access: Anyone.
 * 4. Dán URL .../exec vào SCRIPT_URL trong index.html và book.html.
 * 5. (Giờ hẹn) Calendly → Integrations → API & Webhooks → tạo Personal access token
 *    → Project Settings → Script Properties: CALENDLY_TOKEN
 *    → chạy testCalendlyToken() → chạy installSyncTrigger().
 * Sửa code sau này: Deploy → Manage deployments → Edit → Version: New version
 * (giữ nguyên URL; "New deployment" sẽ ra URL mới).
 */
