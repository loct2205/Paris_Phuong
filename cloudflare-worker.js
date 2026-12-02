/**
 * PARIS PHƯƠNG - Cloudflare Worker
 * Proxy bảo mật giữa landing page và Google Sheets
 *
 * SECRET nằm hoàn toàn server-side - không ai đọc được từ browser
 *
 * SETUP (5 phút):
 * 1. Vào https://dash.cloudflare.com → Workers & Pages → Create Worker
 * 2. Paste toàn bộ file này vào editor → Deploy
 * 3. Vào Settings → Variables → thêm 2 biến môi trường:
 *      SHEET_URL   = URL deployment Apps Script của bạn
 *      ALLOWED_ORIGIN = https://your-domain.web.app  (domain landing page)
 * 4. Copy URL Worker (dạng: https://xxx.workers.dev)
 *    → dán vào WORKER_URL trong index.html
 */

export default {
  async fetch(request, env) {

    // ── CORS preflight ──
    if (request.method === 'OPTIONS') {
      return corsResponse(null, 204, env);
    }

    // ── Chỉ chấp nhận POST ──
    if (request.method !== 'POST') {
      return corsResponse(JSON.stringify({ ok: false, error: 'Method not allowed' }), 405, env);
    }

    // ── Kiểm tra Origin - chỉ cho phép domain landing page ──
    const origin = request.headers.get('Origin') || '';
    const allowed = env.ALLOWED_ORIGIN || '';
    if (allowed && !origin.includes(allowed.replace('https://', '').replace('http://', ''))) {
      return corsResponse(JSON.stringify({ ok: false, error: 'Forbidden' }), 403, env);
    }

    // ── Parse body ──
    let body;
    try {
      body = await request.json();
    } catch {
      return corsResponse(JSON.stringify({ ok: false, error: 'Invalid JSON' }), 400, env);
    }

    // ── Validate dữ liệu đầu vào ──
    const { ho_ten, sdt, thu_nhap, email, form } = body;
    const isBooking = form === 'calendly_booked';
    if (!isBooking) {
      if (!sdt || !/^[0-9+\s\-()]{8,20}$/.test(String(sdt).replace(/\s/g, ''))) {
        return corsResponse(JSON.stringify({ ok: false, error: 'Invalid phone' }), 422, env);
      }
      if (ho_ten && ho_ten.length > 100) {
        return corsResponse(JSON.stringify({ ok: false, error: 'Name too long' }), 422, env);
      }
    } else if (!email && !sdt) {
      return corsResponse(JSON.stringify({ ok: false, error: 'Missing identifier' }), 422, env);
    }

    // ── Rate limiting đơn giản bằng Cloudflare KV (nếu có) ──
    if (env.RATE_KV) {
      const key = `lead:${sdt.replace(/\s/g, '')}`;
      const exists = await env.RATE_KV.get(key);
      if (exists) {
        // SĐT này đã submit trong 10 phút qua - bỏ qua nhưng vẫn trả success
        return corsResponse(JSON.stringify({ ok: true, note: 'duplicate' }), 200, env);
      }
      await env.RATE_KV.put(key, '1', { expirationTtl: 600 }); // 10 phút
    }

    // ── Forward đến Google Apps Script (URL bí mật, nằm trong env) ──
    const sheetUrl = env.SHEET_URL;
    if (!sheetUrl) {
      return corsResponse(JSON.stringify({ ok: false, error: 'Server config error' }), 500, env);
    }

    // Sanitize - chỉ lấy những field cần thiết, bỏ qua mọi thứ khác
    const payload = {
      ho_ten:       sanitize(body.ho_ten, 100),
      sdt:          sanitize(body.sdt, 20),
      email:        sanitize(body.email, 120),
      thu_nhap:     sanitize(body.thu_nhap, 50),
      nhu_cau:      sanitize(body.nhu_cau, 100),
      lich_hen:     sanitize(body.lich_hen, 80),
      event_uri:    sanitize(body.event_uri, 200),
      invitee_uri:  sanitize(body.invitee_uri, 200),
      form:         sanitize(body.form, 30),
      utm_source:   sanitize(body.utm_source, 50),
      utm_medium:   sanitize(body.utm_medium, 50),
      utm_campaign: sanitize(body.utm_campaign, 100),
      lang:         body.lang === 'en' ? 'en' : 'vi',
    };

    try {
      const resp = await fetch(sheetUrl, {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify(payload),
      });

      // Apps Script dùng no-cors nên có thể không trả về body - coi là thành công
      return corsResponse(JSON.stringify({ ok: true }), 200, env);

    } catch (err) {
      return corsResponse(JSON.stringify({ ok: false, error: 'Upstream error' }), 502, env);
    }
  }
};

/* ── HELPERS ── */

function sanitize(val, maxLen = 200) {
  if (!val) return '';
  return String(val).trim().slice(0, maxLen);
}

function corsResponse(body, status, env) {
  const origin = env.ALLOWED_ORIGIN || '*';
  const headers = {
    'Content-Type':                'application/json',
    'Access-Control-Allow-Origin': origin,
    'Access-Control-Allow-Methods':'POST, OPTIONS',
    'Access-Control-Allow-Headers':'Content-Type',
    'X-Content-Type-Options':      'nosniff',
  };
  return new Response(body, { status, headers });
}
