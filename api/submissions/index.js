'use strict';

const {
  getSheetWebhookUrl,
  formatIST,
  sanitizeText,
  readJsonBody,
  sendJson,
  forwardToGoogleForm,
  sheetGetRows,
  sheetPost,
} = require('../_lib/google');

module.exports = async (req, res) => {
  if (req.method === 'OPTIONS') {
    res.statusCode = 204;
    return res.end();
  }

  // ─── GET /api/submissions ────────────────────────────────────
  if (req.method === 'GET') {
    if (!getSheetWebhookUrl()) {
      return sendJson(res, 200, {
        ok: true,
        mode: 'google-forms-only',
        file: 'Google Sheets (setup optional)',
        updatedAt: new Date().toISOString(),
        rows: [],
      });
    }

    try {
      const rows = await sheetGetRows();
      return sendJson(res, 200, {
        ok: true,
        mode: 'google-sheets',
        file: 'Google Sheets (responses.xlsx)',
        updatedAt: new Date().toISOString(),
        rows: rows.slice().reverse(),
      });
    } catch (err) {
      return sendJson(res, 502, {
        ok: false,
        error: err.message || 'Could not read submissions from Google Sheets.',
      });
    }
  }

  // ─── POST /api/submissions ───────────────────────────────────
  if (req.method === 'POST') {
    try {
      const body = await readJsonBody(req);
      const name = sanitizeText(body.name, 120);
      const phone = sanitizeText(body.phone, 40);
      const email = sanitizeText(body.email, 160);
      const subject = sanitizeText(body.subject, 160) || 'General AC Inquiry';
      const message = sanitizeText(body.message, 2500);

      if (!name || !phone || !email || !message) {
        return sendJson(res, 400, {
          ok: false,
          error: 'Please fill in Name, Phone Number, Email, and Message.',
        });
      }
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
        return sendJson(res, 400, {
          ok: false,
          error: 'Please enter a valid email address.',
        });
      }

      const submittedAt = formatIST(new Date());
      const hasSheet = Boolean(getSheetWebhookUrl());
      const refId = `CE-${Date.now().toString(36).toUpperCase().slice(-5)}`;

      const googleSync = await forwardToGoogleForm({ name, phone, email, subject, message });

      const row = {
        id: refId,
        submittedAt,
        name,
        phone,
        email,
        subject,
        message,
        status: 'New',
        googleSync,
      };

      if (hasSheet) {
        const sheetResult = await sheetPost({ action: 'add', row }).catch((err) => ({
          ok: false,
          error: err.message,
        }));
        if (sheetResult && sheetResult.ok && sheetResult.row && sheetResult.row.id) {
          row.id = sheetResult.row.id;
        }
      }

      return sendJson(res, 201, {
        ok: true,
        mode: hasSheet ? 'google-sheets' : 'google-forms-only',
        row,
      });
    } catch (err) {
      return sendJson(res, 400, {
        ok: false,
        error: err.message || 'Could not process your request.',
      });
    }
  }

  return sendJson(res, 405, { ok: false, error: 'Method not allowed' });
};
