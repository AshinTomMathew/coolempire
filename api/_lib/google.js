'use strict';

const GOOGLE_FORM_URL =
  'https://docs.google.com/forms/d/e/1FAIpQLSccfe6HqyvrXSZYlU5ZNhS5NfFNozWQbxAoHAufcoFmBKaofQ/formResponse';

const GOOGLE_FORM_FIELDS = {
  email: 'entry.254392567',
  name: 'entry.2005620554',
  phone: 'entry.1166974658',
  subject: 'entry.839337160',
  message: 'entry.1877787984',
};

const VALID_STATUSES = ['New', 'In Progress', 'Completed'];

function getSheetWebhookUrl() {
  return String(process.env.GOOGLE_SHEET_WEBHOOK_URL || '').trim();
}

function getSheetSecret() {
  return String(process.env.GOOGLE_SHEET_SECRET || '').trim();
}

function formatIST(date = new Date()) {
  const formatter = new Intl.DateTimeFormat('en-IN', {
    timeZone: 'Asia/Kolkata',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hour12: false,
  });
  const parts = Object.fromEntries(
    formatter.formatToParts(date).map((p) => [p.type, p.value])
  );
  return `${parts.year}-${parts.month}-${parts.day} ${parts.hour}:${parts.minute}:${parts.second}`;
}

function sanitizeText(val, maxLen) {
  return String(val || '').replace(/\r\n/g, '\n').trim().slice(0, maxLen);
}

async function readJsonBody(req) {
  if (req.body && typeof req.body === 'object' && !Buffer.isBuffer(req.body)) {
    return req.body;
  }
  if (typeof req.body === 'string') {
    return req.body ? JSON.parse(req.body) : {};
  }
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > 100 * 1024) {
        reject(new Error('Request payload too large'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        const raw = Buffer.concat(chunks).toString('utf8');
        resolve(raw ? JSON.parse(raw) : {});
      } catch (_) {
        reject(new Error('Invalid JSON payload'));
      }
    });
    req.on('error', reject);
  });
}

function sendJson(res, statusCode, payload) {
  res.statusCode = statusCode;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  res.end(JSON.stringify(payload));
}

async function forwardToGoogleForm({ name, phone, email, subject, message }) {
  try {
    const params = new URLSearchParams();
    params.append(GOOGLE_FORM_FIELDS.email, email);
    params.append(GOOGLE_FORM_FIELDS.name, name);
    params.append(GOOGLE_FORM_FIELDS.phone, phone);
    params.append(GOOGLE_FORM_FIELDS.subject, subject);
    params.append(GOOGLE_FORM_FIELDS.message, message);
    params.append('fvv', '1');
    params.append('pageHistory', '0');

    const resp = await fetch(GOOGLE_FORM_URL, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        'User-Agent': 'Mozilla/5.0 (compatible; CoolEmpireVercel/1.0)',
      },
      body: params.toString(),
      redirect: 'follow',
      signal: AbortSignal.timeout(9000),
    });
    return resp.status >= 200 && resp.status < 400 ? 'Synced' : 'Failed';
  } catch (_) {
    return 'Failed';
  }
}

async function sheetGetRows() {
  const webhookUrl = getSheetWebhookUrl();
  if (!webhookUrl) return null;

  const url = new URL(webhookUrl);
  const secret = getSheetSecret();
  if (secret) url.searchParams.set('secret', secret);

  const resp = await fetch(url.toString(), {
    method: 'GET',
    redirect: 'follow',
    signal: AbortSignal.timeout(9000),
  });
  if (!resp.ok) {
    throw new Error(`Google Sheet endpoint returned HTTP ${resp.status}`);
  }
  const data = await resp.json();
  if (!data || !data.ok) {
    throw new Error((data && data.error) || 'Could not read rows from Google Sheet');
  }
  return Array.isArray(data.rows) ? data.rows : [];
}

async function sheetPost(payload) {
  const webhookUrl = getSheetWebhookUrl();
  if (!webhookUrl) return null;

  const secret = getSheetSecret();
  const body = secret ? { ...payload, secret } : payload;

  const resp = await fetch(webhookUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body),
    redirect: 'follow',
    signal: AbortSignal.timeout(9000),
  });
  if (!resp.ok) {
    throw new Error(`Google Sheet endpoint returned HTTP ${resp.status}`);
  }
  const data = await resp.json();
  if (!data || !data.ok) {
    throw new Error((data && data.error) || 'Google Sheet action failed');
  }
  return data;
}

module.exports = {
  VALID_STATUSES,
  getSheetWebhookUrl,
  formatIST,
  sanitizeText,
  readJsonBody,
  sendJson,
  forwardToGoogleForm,
  sheetGetRows,
  sheetPost,
};
