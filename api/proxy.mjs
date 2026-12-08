/**
 * Vercel Serverless Function: Proxy ke Google Apps Script Web App
 * Menangani CORS, preflight OPTIONS, redirect 302 Google, dan validasi JSON.
 */

const CORS_HEADERS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type, Authorization',
};

function sendJson(res, statusCode, payload) {
  Object.entries(CORS_HEADERS).forEach(([key, value]) => {
    res.setHeader(key, value);
  });
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  return res.status(statusCode).json(payload);
}

export default async function handler(req, res) {
  if (req.method === 'OPTIONS') {
    Object.entries(CORS_HEADERS).forEach(([key, value]) => {
      res.setHeader(key, value);
    });
    return res.status(204).end();
  }

  const gasUrl = process.env.GAS_WEBAPP_URL;
  if (!gasUrl || !gasUrl.trim()) {
    return sendJson(res, 500, {
      status: 'error',
      message: 'Environment variable GAS_WEBAPP_URL belum dikonfigurasi di Vercel.',
    });
  }

  if (req.method !== 'GET' && req.method !== 'POST') {
    return sendJson(res, 405, {
      status: 'error',
      message: `Method ${req.method} tidak didukung. Gunakan GET atau POST.`,
    });
  }

  try {
    let targetUrl = gasUrl.trim();
    const fetchOptions = {
      method: req.method,
      redirect: 'follow',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8',
      },
    };

    if (req.method === 'GET') {
      const urlObj = new URL(targetUrl);
      const queryParams = req.query || {};
      Object.entries(queryParams).forEach(([key, value]) => {
        if (Array.isArray(value)) {
          value.forEach((v) => urlObj.searchParams.append(key, String(v)));
        } else if (value !== undefined && value !== null) {
          urlObj.searchParams.set(key, String(value));
        }
      });
      targetUrl = urlObj.toString();
    } else {
      const bodyPayload =
        typeof req.body === 'string'
          ? req.body
          : JSON.stringify(req.body || {});
      fetchOptions.body = bodyPayload;
    }

    const gasResponse = await fetch(targetUrl, fetchOptions);
    const rawText = await gasResponse.text();

    if (!gasResponse.ok) {
      return sendJson(res, gasResponse.status, {
        status: 'error',
        message: `Google Apps Script mengembalikan HTTP ${gasResponse.status}.`,
        raw: rawText.slice(0, 300),
      });
    }

    let parsedJson;
    try {
      parsedJson = JSON.parse(rawText);
    } catch {
      return sendJson(res, 502, {
        status: 'error',
        message:
          'Response dari Google Apps Script bukan JSON valid. Pastikan Web App dideploy dengan akses "Anyone".',
      });
    }

    return sendJson(res, 200, parsedJson);
  } catch (error) {
    return sendJson(res, 500, {
      status: 'error',
      message: error?.message || 'Gagal menghubungi Google Apps Script proxy.',
    });
  }
}
