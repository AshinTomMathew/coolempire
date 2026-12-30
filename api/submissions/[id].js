'use strict';

const {
  VALID_STATUSES,
  getSheetWebhookUrl,
  sanitizeText,
  readJsonBody,
  sendJson,
  sheetPost,
} = require('../_lib/google');

function extractId(req) {
  if (req.query && req.query.id) {
    return String(Array.isArray(req.query.id) ? req.query.id[0] : req.query.id).trim();
  }
  const cleanPath = String(req.url || '').split('?')[0];
  return decodeURIComponent(cleanPath.replace(/^\/api\/submissions\//, '')).trim();
}

module.exports = async (req, res) => {
  if (req.method === 'OPTIONS') {
    res.statusCode = 204;
    return res.end();
  }

  if (!getSheetWebhookUrl()) {
    return sendJson(res, 501, {
      ok: false,
      error: 'Connect GOOGLE_SHEET_WEBHOOK_URL in Vercel Environment Variables to edit or delete rows online.',
    });
  }

  const targetId = extractId(req);
  if (!targetId) {
    return sendJson(res, 400, { ok: false, error: 'Missing request ID.' });
  }

  if (req.method === 'PATCH') {
    try {
      const body = await readJsonBody(req);
      const status = sanitizeText(body.status, 30);
      if (!VALID_STATUSES.includes(status)) {
        return sendJson(res, 400, { ok: false, error: 'Invalid status value.' });
      }
      await sheetPost({ action: 'updateStatus', id: targetId, status });
      return sendJson(res, 200, { ok: true, id: targetId, status });
    } catch (err) {
      return sendJson(res, 502, {
        ok: false,
        error: err.message || 'Could not update status in Google Sheets.',
      });
    }
  }

  if (req.method === 'DELETE') {
    try {
      await sheetPost({ action: 'delete', id: targetId });
      return sendJson(res, 200, { ok: true, deletedId: targetId });
    } catch (err) {
      return sendJson(res, 502, {
        ok: false,
        error: err.message || 'Could not delete row from Google Sheets.',
      });
    }
  }

  return sendJson(res, 405, { ok: false, error: 'Method not allowed' });
};
