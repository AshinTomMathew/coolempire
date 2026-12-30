'use strict';

const { getSheetWebhookUrl, sheetGetRows, sendJson } = require('../_lib/google');
const { buildExcelBuffer } = require('../_lib/excel');

module.exports = async (req, res) => {
  if (req.method !== 'GET') {
    return sendJson(res, 405, { ok: false, error: 'Method not allowed' });
  }

  try {
    const rows = getSheetWebhookUrl() ? await sheetGetRows() : [];
    const buffer = Buffer.from(await buildExcelBuffer(rows));

    res.statusCode = 200;
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader('Content-Disposition', 'attachment; filename="responses.xlsx"');
    res.setHeader('Content-Length', buffer.length);
    res.setHeader('Cache-Control', 'no-store');
    res.end(buffer);
  } catch (err) {
    return sendJson(res, 502, {
      ok: false,
      error: err.message || 'Could not generate Excel file.',
    });
  }
};
