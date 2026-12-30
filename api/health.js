'use strict';

const { getSheetWebhookUrl, sheetGetRows, sendJson } = require('./_lib/google');

module.exports = async (req, res) => {
  if (req.method !== 'GET') {
    return sendJson(res, 405, { ok: false, error: 'Method not allowed' });
  }

  const sheetConfigured = Boolean(getSheetWebhookUrl());
  if (!sheetConfigured) {
    return sendJson(res, 200, {
      ok: true,
      mode: 'google-forms-only',
      excelFile: 'responses.xlsx',
      count: 0,
      updatedAt: new Date().toISOString(),
    });
  }

  try {
    const rows = await sheetGetRows();
    return sendJson(res, 200, {
      ok: true,
      mode: 'google-sheets',
      excelFile: 'responses.xlsx',
      count: rows.length,
      updatedAt: new Date().toISOString(),
    });
  } catch (err) {
    return sendJson(res, 502, {
      ok: false,
      mode: 'google-sheets',
      error: err.message || 'Could not reach Google Sheet webhook.',
    });
  }
};
