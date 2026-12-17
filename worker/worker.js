/**
 * Cổng trung gian cho app Khảo Sát Thực Địa GPS.
 *
 * Mục đích: giữ KHÓA API THẬT (ShopAIKey / Google) ở phía máy chủ, để người dùng
 * app chỉ cần biết một MẬT KHẨU CHUNG, không ai phải tự mua khóa, và khóa thật
 * không bao giờ nằm trong mã nguồn công khai trên GitHub.
 *
 * App gọi y hệt như gọi Gemini:
 *   POST https://<worker>.workers.dev/v1beta/models/<model>:generateContent?key=<MẬT KHẨU CHUNG>
 *
 * Biến môi trường cần đặt (Settings > Variables and Secrets):
 *   APP_PASS       (Secret)  mật khẩu chung phát cho anh em dùng app
 *   UPSTREAM_KEY   (Secret)  khóa API thật, ví dụ sk-... của ShopAIKey
 *   UPSTREAM_BASE  (Text)    mặc định https://api.shopaikey.com
 *   ALLOWED_MODELS (Text)    danh sách model cho phép, cách nhau dấu phẩy
 *   ALLOWED_ORIGIN (Text)    để trống là cho mọi nơi gọi; điền để siết lại
 */

const DEFAULT_UPSTREAM = 'https://api.shopaikey.com';
const DEFAULT_MODELS = 'gemini-2.5-flash,gemini-3-flash-preview';
const MAX_BODY_BYTES = 8 * 1024 * 1024; // ~8 MB, đủ cho 20 giây ghi âm WAV 16kHz

function corsHeaders(env, request) {
  const allow = (env.ALLOWED_ORIGIN || '').trim();
  const origin = request.headers.get('Origin') || '';
  let value = '*';
  if (allow) {
    const list = allow.split(',').map((s) => s.trim()).filter(Boolean);
    value = list.includes(origin) ? origin : list[0];
  }
  return {
    'Access-Control-Allow-Origin': value,
    'Access-Control-Allow-Methods': 'POST,OPTIONS',
    'Access-Control-Allow-Headers': 'content-type',
    'Access-Control-Max-Age': '86400',
    'Vary': 'Origin'
  };
}

function jsonError(message, status, headers) {
  return new Response(JSON.stringify({ error: { code: status, message } }), {
    status,
    headers: { ...headers, 'Content-Type': 'application/json; charset=utf-8' }
  });
}

export default {
  async fetch(request, env) {
    const cors = corsHeaders(env, request);

    if (request.method === 'OPTIONS') {
      return new Response(null, { status: 204, headers: cors });
    }

    const url = new URL(request.url);

    if (url.pathname === '/' || url.pathname === '/health') {
      return new Response(JSON.stringify({ ok: true, ready: !!(env.APP_PASS && env.UPSTREAM_KEY) }), {
        headers: { ...cors, 'Content-Type': 'application/json; charset=utf-8' }
      });
    }

    const m = url.pathname.match(/^\/v1beta\/models\/([^:/]+):generateContent$/);
    if (!m) return jsonError('Đường dẫn không đúng. Dùng /v1beta/models/<model>:generateContent', 404, cors);
    if (request.method !== 'POST') return jsonError('Chỉ nhận POST', 405, cors);

    if (!env.APP_PASS || !env.UPSTREAM_KEY) {
      return jsonError('Worker chưa đặt APP_PASS hoặc UPSTREAM_KEY', 500, cors);
    }

    const pass = url.searchParams.get('key') || '';
    if (pass !== env.APP_PASS) {
      return jsonError('Mật khẩu chung không đúng', 401, cors);
    }

    const model = m[1];
    const allowed = (env.ALLOWED_MODELS || DEFAULT_MODELS).split(',').map((s) => s.trim()).filter(Boolean);
    if (!allowed.includes(model)) {
      return jsonError(`Model "${model}" không nằm trong danh sách cho phép: ${allowed.join(', ')}`, 403, cors);
    }

    const body = await request.text();
    if (body.length > MAX_BODY_BYTES) {
      return jsonError('Đoạn ghi âm quá lớn, hãy nói ngắn lại', 413, cors);
    }

    const base = (env.UPSTREAM_BASE || DEFAULT_UPSTREAM).replace(/\/+$/, '');
    const target = `${base}/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(env.UPSTREAM_KEY)}`;

    let upstream;
    try {
      upstream = await fetch(target, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body
      });
    } catch (e) {
      return jsonError(`Không gọi được máy chủ AI: ${e.message}`, 502, cors);
    }

    const text = await upstream.text();
    return new Response(text, {
      status: upstream.status,
      headers: { ...cors, 'Content-Type': 'application/json; charset=utf-8' }
    });
  }
};
