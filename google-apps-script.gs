/**
 * PARIS PHƯƠNG — Google Apps Script
 * 1. Nhận form từ landing page → ghi Sheet
 * 2. Nhận xác nhận đặt lịch từ book.html (URI Calendly)
 * 3. Nhận Calendly Webhook → cập nhật cột lich_hen với giờ hẹn chính xác
 *
 * SETUP:
 * 1. Tạo Google Sheet, hàng 1 (header):
 *    timestamp | ho_ten | sdt | email | thu_nhap | nhu_cau | form | utm_source | lang | lich_hen | trang_thai | event_uri
 * 2. Extensions → Apps Script → paste file này → Deploy → Web app
 *    - Execute as: Me | Who has access: Anyone
 * 3. Dán Web app URL vào SCRIPT_URL (index.html + book.html)
 * 4. Calendly → Integrations → Webhooks → Add webhook
 *    - URL: cùng Web app URL
 *    - Event: invitee.created
 */

const SHEET_NAME = 'Leads';

function doPost(e) {
  try {
    const raw = e.postData && e.postData.contents;
    if (!raw) return json({ ok: false, error: 'Empty body' });

    const data = JSON.parse(raw);

    // Calendly webhook (có giờ hẹn chính xác)
    if (data.event === 'invitee.created' && data.payload) {
      return handleCalendlyWebhook(data.payload);
    }

    // Form landing hoặc xác nhận từ book.html
    if (data.form === 'calendly_booked') {
      return handleBookingConfirm(data);
    }

    return handleFormLead(data);
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function handleFormLead(data) {
  const sheet = getSheet();
  sheet.appendRow([
    new Date(),
    data.ho_ten || '',
    data.sdt || '',
    data.email || '',
    data.thu_nhap || '',
    data.nhu_cau || '',
    data.form || 'hero',
    data.utm_source || '',
    data.lang || 'vi',
    '', // lich_hen — cập nhật sau khi đặt Calendly
    'Chờ đặt lịch',
    ''
  ]);
  return json({ ok: true });
}

function handleBookingConfirm(data) {
  const sheet = getSheet();
  const row = findRow(sheet, data.email, data.sdt);
  if (row > 0) {
    sheet.getRange(row, 10).setValue('Đã đặt — chờ webhook giờ');
    sheet.getRange(row, 11).setValue('Đã đặt lịch');
    if (data.event_uri) sheet.getRange(row, 12).setValue(data.event_uri);
  } else {
    sheet.appendRow([
      new Date(),
      data.ho_ten || '',
      data.sdt || '',
      data.email || '',
      data.thu_nhap || '',
      data.nhu_cau || '',
      'calendly_booked',
      '',
      data.lang || 'vi',
      'Đã đặt — chờ webhook giờ',
      'Đã đặt lịch',
      data.event_uri || ''
    ]);
  }
  return json({ ok: true });
}

function handleCalendlyWebhook(payload) {
  const email = payload.email || '';
  const start = (payload.scheduled_event && payload.scheduled_event.start_time)
    || (payload.event && payload.event.start_time)
    || '';
  const lichHen = start ? formatCalendlyTime(start, payload.timezone) : 'Đã đặt (xem Calendly)';

  const sheet = getSheet();
  const row = findRow(sheet, email, payload.text_reminder_number || '');
  if (row > 0) {
    sheet.getRange(row, 10).setValue(lichHen);
    sheet.getRange(row, 11).setValue('Đã đặt lịch');
    if (payload.event && payload.event.uri) {
      sheet.getRange(row, 12).setValue(payload.event.uri);
    }
  } else {
    sheet.appendRow([
      new Date(),
      payload.name || '',
      payload.text_reminder_number || '',
      email,
      '',
      '',
      'calendly_webhook',
      '',
      'vi',
      lichHen,
      'Đã đặt lịch',
      (payload.event && payload.event.uri) || ''
    ]);
  }
  return json({ ok: true });
}

function findRow(sheet, email, phone) {
  const data = sheet.getDataRange().getValues();
  const emailNorm = String(email || '').trim().toLowerCase();
  const phoneNorm = normalizePhone(phone);
  for (let i = data.length - 1; i >= 1; i--) {
    const rowEmail = String(data[i][3] || '').trim().toLowerCase();
    const rowPhone = normalizePhone(data[i][2]);
    if (emailNorm && rowEmail === emailNorm) return i + 1;
    if (phoneNorm && rowPhone === phoneNorm) return i + 1;
  }
  return 0;
}

function normalizePhone(v) {
  const d = String(v || '').replace(/\D/g, '');
  if (d.length === 11 && d.startsWith('1')) return d.slice(1);
  return d;
}

function formatCalendlyTime(iso, tz) {
  const date = new Date(iso);
  const opts = {
    weekday: 'short', year: 'numeric', month: 'short', day: 'numeric',
    hour: '2-digit', minute: '2-digit', timeZone: tz || 'America/New_York'
  };
  return Utilities.formatDate(date, tz || 'America/New_York', 'EEE, MMM d yyyy · h:mm a z');
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'timestamp', 'ho_ten', 'sdt', 'email', 'thu_nhap', 'nhu_cau',
      'form', 'utm_source', 'lang', 'lich_hen', 'trang_thai', 'event_uri'
    ]);
  }
  return sheet;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
