'use strict';

const http = require('http');
const https = require('https');
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const PORT = Number(process.env.PORT) || 3000;
const ROOT_DIR = __dirname;
const EXCEL_PATH = path.join(ROOT_DIR, 'responses.xlsx');
const SHEET_NAME = 'Service Requests';

// Real Google Form endpoint & entry IDs extracted from the embedded form in form.html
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

const COLUMNS = [
  { header: 'ID', key: 'id', width: 12 },
  { header: 'Submitted At (IST)', key: 'submittedAt', width: 22 },
  { header: 'Name', key: 'name', width: 24 },
  { header: 'Phone', key: 'phone', width: 18 },
  { header: 'Email', key: 'email', width: 28 },
  { header: 'Subject', key: 'subject', width: 24 },
  { header: 'Message', key: 'message', width: 48 },
  { header: 'Status', key: 'status', width: 15 },
  { header: 'Google Form Sync', key: 'googleSync', width: 18 },
];

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.png': 'image/png',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2',
};

// Block direct HTTP access to backend/config/excel source files
const BLOCKED_FILES = new Set([
  'server.js',
  'package.json',
  'package-lock.json',
  'start.bat',
  'responses.xlsx',
]);

// Serialize all Excel write operations to prevent race conditions
let writeQueue = Promise.resolve();
function enqueueWrite(fn) {
  const next = writeQueue.then(fn, fn);
  writeQueue = next.catch(() => {});
  return next;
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

function styleWorkbook(workbook, worksheet) {
  worksheet.columns = COLUMNS;
  worksheet.views = [{ state: 'frozen', ySplit: 1 }];
  worksheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: Math.max(worksheet.rowCount, 1), column: COLUMNS.length },
  };

  const headerRow = worksheet.getRow(1);
  headerRow.height = 30;
  headerRow.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF0F172A' } },
      bottom: { style: 'medium', color: { argb: 'FF0067A5' } },
      left: { style: 'thin', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF334155' } },
    };
  });

  // Style data rows cleanly
  for (let r = 2; r <= worksheet.rowCount; r++) {
    const row = worksheet.getRow(r);
    const isEven = r % 2 === 0;
    const baseBg = isEven ? 'FFFFFFFF' : 'FFF8FAFC';

    row.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10.5, color: { argb: 'FF1E293B' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
      cell.alignment = {
        vertical: 'top',
        horizontal: colNum === 1 || colNum === 8 || colNum === 9 ? 'center' : 'left',
        wrapText: colNum === 7 || colNum === 6,
        indent: colNum === 1 || colNum === 8 || colNum === 9 ? 0 : 1,
      };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };

      // Status cell badge colors
      if (colNum === 8) {
        const val = String(cell.value || '').trim();
        if (val === 'New') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE0F2FE' } };
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0369A1' } };
        } else if (val === 'In Progress') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB45309' } };
        } else if (val === 'Completed') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF15803D' } };
        }
      }

      // Google Form sync colors
      if (colNum === 9) {
        const val = String(cell.value || '').trim();
        if (val === 'Synced') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF15803D' } };
        } else if (val === 'Pending') {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE0F2FE' } };
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0369A1' } };
        } else {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
        }
      }
    });
  }

  workbook.creator = 'Cool Empire Service Center';
  workbook.lastModifiedBy = 'Cool Empire Service Center';
  workbook.modified = new Date();
}

async function saveWorkbookSafely(workbook) {
  const tmpPath = EXCEL_PATH + '.tmp';
  await workbook.xlsx.writeFile(tmpPath);
  try {
    fs.renameSync(tmpPath, EXCEL_PATH);
  } catch (err) {
    // Fallback if Windows holds a brief handle on rename
    try {
      fs.copyFileSync(tmpPath, EXCEL_PATH);
      fs.unlinkSync(tmpPath);
    } catch (copyErr) {
      try { fs.unlinkSync(tmpPath); } catch (_) {}
      throw copyErr;
    }
  }
}

async function loadOrCreateWorkbook() {
  const workbook = new ExcelJS.Workbook();
  if (fs.existsSync(EXCEL_PATH)) {
    await workbook.xlsx.readFile(EXCEL_PATH);
    let worksheet = workbook.getWorksheet(SHEET_NAME) || workbook.worksheets[0];
    if (!worksheet) {
      worksheet = workbook.addWorksheet(SHEET_NAME);
      styleWorkbook(workbook, worksheet);
    }
    return { workbook, worksheet };
  }
  const worksheet = workbook.addWorksheet(SHEET_NAME);
  styleWorkbook(workbook, worksheet);
  await saveWorkbookSafely(workbook);
  return { workbook, worksheet };
}

function cellText(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if (val.text) return String(val.text);
    if (Array.isArray(val.richText)) return val.richText.map((r) => r.text).join('');
    if (val.result !== undefined) return String(val.result);
    if (val instanceof Date) return formatIST(val);
  }
  return String(val);
}

async function readRowsFromExcel() {
  const { worksheet } = await loadOrCreateWorkbook();
  const rows = [];
  for (let r = 2; r <= worksheet.rowCount; r++) {
    const row = worksheet.getRow(r);
    const id = cellText(row.getCell(1).value).trim();
    const name = cellText(row.getCell(3).value).trim();
    const email = cellText(row.getCell(5).value).trim();
    if (!id && !name && !email) continue; // skip blank rows
    rows.push({
      id: id || `CE-${String(r - 1).padStart(4, '0')}`,
      submittedAt: cellText(row.getCell(2).value).trim(),
      name,
      phone: cellText(row.getCell(4).value).trim(),
      email,
      subject: cellText(row.getCell(6).value).trim(),
      message: cellText(row.getCell(7).value).trim(),
      status: VALID_STATUSES.includes(cellText(row.getCell(8).value).trim())
        ? cellText(row.getCell(8).value).trim()
        : 'New',
      googleSync: cellText(row.getCell(9).value).trim() || 'Synced',
    });
  }
  return rows;
}

function getNextId(rows) {
  let maxNum = 0;
  for (const row of rows) {
    const match = String(row.id || '').match(/(\d+)/);
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  return `CE-${String(maxNum + 1).padStart(4, '0')}`;
}

function forwardToGoogleForm({ name, phone, email, subject, message }) {
  return new Promise((resolve) => {
    const params = new URLSearchParams();
    params.append(GOOGLE_FORM_FIELDS.email, email);
    params.append(GOOGLE_FORM_FIELDS.name, name);
    params.append(GOOGLE_FORM_FIELDS.phone, phone);
    params.append(GOOGLE_FORM_FIELDS.subject, subject);
    params.append(GOOGLE_FORM_FIELDS.message, message);
    params.append('fvv', '1');
    params.append('pageHistory', '0');

    const body = params.toString();
    const parsedUrl = new URL(GOOGLE_FORM_URL);

    const req = https.request(
      {
        hostname: parsedUrl.hostname,
        path: parsedUrl.pathname + parsedUrl.search,
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded',
          'Content-Length': Buffer.byteLength(body),
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) CoolEmpire/1.0',
        },
        timeout: 12000,
      },
      (res) => {
        res.resume();
        const ok = res.statusCode >= 200 && res.statusCode < 400;
        resolve(ok ? 'Synced' : 'Failed');
      }
    );

    req.on('error', () => resolve('Failed'));
    req.on('timeout', () => {
      req.destroy();
      resolve('Failed');
    });

    req.write(body);
    req.end();
  });
}

function setCorsHeaders(req, res) {
  const origin = req.headers.origin;
  if (
    !origin ||
    origin === 'null' ||
    /^https?:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/i.test(origin)
  ) {
    res.setHeader('Access-Control-Allow-Origin', origin || '*');
    res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PATCH, DELETE, OPTIONS');
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  }
}

function sendJson(req, res, statusCode, payload) {
  setCorsHeaders(req, res);
  res.writeHead(statusCode, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(JSON.stringify(payload));
}

function readJsonBody(req, maxBytes = 100 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > maxBytes) {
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
      } catch (e) {
        reject(new Error('Invalid JSON payload'));
      }
    });
    req.on('error', reject);
  });
}

function sanitizeText(val, maxLen) {
  return String(val || '').replace(/\r\n/g, '\n').trim().slice(0, maxLen);
}

const server = http.createServer(async (req, res) => {
  try {
    const reqUrl = new URL(req.url, `http://${req.headers.host || 'localhost'}`);
    const pathname = decodeURIComponent(reqUrl.pathname);

    if (req.method === 'OPTIONS') {
      setCorsHeaders(req, res);
      res.writeHead(204);
      return res.end();
    }

    // ─── API: Health check ─────────────────────────────────────────────
    if (pathname === '/api/health' && req.method === 'GET') {
      const rows = await readRowsFromExcel();
      return sendJson(req, res, 200, {
        ok: true,
        excelFile: 'responses.xlsx',
        count: rows.length,
        updatedAt: fs.existsSync(EXCEL_PATH)
          ? fs.statSync(EXCEL_PATH).mtime.toISOString()
          : null,
      });
    }

    // ─── API: Get all rows directly from responses.xlsx ────────────────
    if (pathname === '/api/submissions' && req.method === 'GET') {
      const rows = await readRowsFromExcel();
      const updatedAt = fs.existsSync(EXCEL_PATH)
        ? fs.statSync(EXCEL_PATH).mtime.toISOString()
        : null;
      return sendJson(req, res, 200, {
        ok: true,
        file: 'responses.xlsx',
        updatedAt,
        rows: rows.reverse(), // newest first for Admin View
      });
    }

    // ─── API: Download responses.xlsx directly ─────────────────────────
    if (pathname === '/api/submissions/excel' && req.method === 'GET') {
      await loadOrCreateWorkbook();
      const stat = fs.statSync(EXCEL_PATH);
      setCorsHeaders(req, res);
      res.writeHead(200, {
        'Content-Type':
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': 'attachment; filename="responses.xlsx"',
        'Content-Length': stat.size,
        'Cache-Control': 'no-store',
      });
      fs.createReadStream(EXCEL_PATH).pipe(res);
      return;
    }

    // ─── API: Submit form → Google Form + permanent Excel append ───────
    if (pathname === '/api/submissions' && req.method === 'POST') {
      const body = await readJsonBody(req);
      const name = sanitizeText(body.name, 120);
      const phone = sanitizeText(body.phone, 40);
      const email = sanitizeText(body.email, 160);
      const subject = sanitizeText(body.subject, 160) || 'General AC Inquiry';
      const message = sanitizeText(body.message, 2500);

      if (!name || !phone || !email || !message) {
        return sendJson(req, res, 400, {
          ok: false,
          error: 'Please fill in Name, Phone Number, Email, and Message.',
        });
      }
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
        return sendJson(req, res, 400, {
          ok: false,
          error: 'Please enter a valid email address.',
        });
      }

      // 1. Save permanently to responses.xlsx immediately for instant response
      const savedRow = await enqueueWrite(async () => {
        const { workbook, worksheet } = await loadOrCreateWorkbook();
        const existingRows = [];
        for (let r = 2; r <= worksheet.rowCount; r++) {
          const idVal = cellText(worksheet.getRow(r).getCell(1).value).trim();
          if (idVal) existingRows.push({ id: idVal });
        }
        const id = getNextId(existingRows);
        const submittedAt = formatIST(new Date());

        const newRow = {
          id,
          submittedAt,
          name,
          phone,
          email,
          subject,
          message,
          status: 'New',
          googleSync: 'Pending',
        };

        worksheet.columns = COLUMNS;
        const added = worksheet.addRow([
          newRow.id,
          newRow.submittedAt,
          newRow.name,
          newRow.phone,
          newRow.email,
          newRow.subject,
          newRow.message,
          newRow.status,
          newRow.googleSync,
        ]);
        // Comfortable row height for wrapped messages
        const lineCount = Math.max(
          1,
          Math.ceil(message.length / 44),
          message.split('\n').length
        );
        added.height = Math.min(120, Math.max(24, lineCount * 15 + 8));

        styleWorkbook(workbook, worksheet);
        await saveWorkbookSafely(workbook);
        return newRow;
      });

      // 2. Reply instantaneously to the customer (no waiting on Google's HTTPS latency)
      sendJson(req, res, 201, { ok: true, row: savedRow });

      // 3. Forward to Google Form in the background and update sync status in responses.xlsx
      forwardToGoogleForm({ name, phone, email, subject, message })
        .then((syncResult) =>
          enqueueWrite(async () => {
            const { workbook, worksheet } = await loadOrCreateWorkbook();
            for (let r = 2; r <= worksheet.rowCount; r++) {
              const row = worksheet.getRow(r);
              if (cellText(row.getCell(1).value).trim() === savedRow.id) {
                row.getCell(9).value = syncResult;
                styleWorkbook(workbook, worksheet);
                await saveWorkbookSafely(workbook);
                break;
              }
            }
          })
        )
        .catch((err) => {
          console.error('[Google Sync Update Error]', err);
        });
      return;
    }

    // ─── API: Update status directly inside responses.xlsx ─────────────
    if (pathname.startsWith('/api/submissions/') && req.method === 'PATCH') {
      const targetId = decodeURIComponent(pathname.replace('/api/submissions/', '')).trim();
      const body = await readJsonBody(req);
      const status = sanitizeText(body.status, 30);

      if (!VALID_STATUSES.includes(status)) {
        return sendJson(req, res, 400, { ok: false, error: 'Invalid status value.' });
      }

      const updated = await enqueueWrite(async () => {
        const { workbook, worksheet } = await loadOrCreateWorkbook();
        let found = false;
        for (let r = 2; r <= worksheet.rowCount; r++) {
          const row = worksheet.getRow(r);
          if (cellText(row.getCell(1).value).trim() === targetId) {
            row.getCell(8).value = status;
            found = true;
            break;
          }
        }
        if (!found) return false;
        styleWorkbook(workbook, worksheet);
        await saveWorkbookSafely(workbook);
        return true;
      });

      if (!updated) {
        return sendJson(req, res, 404, { ok: false, error: 'Record not found.' });
      }
      return sendJson(req, res, 200, { ok: true, id: targetId, status });
    }

    // ─── API: Delete row directly from responses.xlsx ──────────────────
    if (pathname.startsWith('/api/submissions/') && req.method === 'DELETE') {
      const targetId = decodeURIComponent(pathname.replace('/api/submissions/', '')).trim();

      const deleted = await enqueueWrite(async () => {
        const { workbook, worksheet } = await loadOrCreateWorkbook();
        let rowIndexToDelete = -1;
        for (let r = 2; r <= worksheet.rowCount; r++) {
          const row = worksheet.getRow(r);
          if (cellText(row.getCell(1).value).trim() === targetId) {
            rowIndexToDelete = r;
            break;
          }
        }
        if (rowIndexToDelete === -1) return false;
        worksheet.spliceRows(rowIndexToDelete, 1);
        styleWorkbook(workbook, worksheet);
        await saveWorkbookSafely(workbook);
        return true;
      });

      if (!deleted) {
        return sendJson(req, res, 404, { ok: false, error: 'Record not found.' });
      }
      return sendJson(req, res, 200, { ok: true, deletedId: targetId });
    }

    // ─── Static file serving ───────────────────────────────────────────
    let relPath = pathname === '/' ? 'index.html' : pathname.replace(/^\/+/, '');
    const resolved = path.resolve(ROOT_DIR, relPath);

    if (
      !resolved.startsWith(ROOT_DIR + path.sep) ||
      relPath.startsWith('node_modules') ||
      BLOCKED_FILES.has(path.basename(resolved).toLowerCase()) ||
      path.basename(resolved).startsWith('.')
    ) {
      res.writeHead(403, { 'Content-Type': 'text/plain; charset=utf-8' });
      return res.end('Forbidden');
    }

    if (!fs.existsSync(resolved) || fs.statSync(resolved).isDirectory()) {
      res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
      return res.end('Not Found');
    }

    const ext = path.extname(resolved).toLowerCase();
    res.writeHead(200, {
      'Content-Type': MIME_TYPES[ext] || 'application/octet-stream',
      'Cache-Control': ext === '.html' ? 'no-cache' : 'public, max-age=3600',
    });
    fs.createReadStream(resolved).pipe(res);
  } catch (err) {
    console.error('[Server Error]', err);
    if (err && (err.code === 'EBUSY' || err.code === 'EPERM')) {
      return sendJson(req, res, 423, {
        ok: false,
        error:
          'responses.xlsx is currently open in Microsoft Excel. Please close the Excel file and try again.',
      });
    }
    return sendJson(req, res, 500, {
      ok: false,
      error: 'Unexpected server error. Please try again.',
    });
  }
});

const { exec } = require('child_process');

function openBrowser(url) {
  if (process.platform === 'win32') {
    exec(`start "" "${url}"`);
  } else if (process.platform === 'darwin') {
    exec(`open "${url}"`);
  } else {
    exec(`xdg-open "${url}"`);
  }
}

server.on('error', (err) => {
  if (err && err.code === 'EADDRINUSE') {
    const url = `http://localhost:${PORT}`;
    console.log('');
    console.log(`  Cool Empire server is already running at ${url}`);
    console.log('  Opening browser...');
    console.log('');
    if (process.env.OPEN_BROWSER === '1') {
      openBrowser(url);
    }
    return;
  }
  console.error('Server error:', err);
  process.exit(1);
});

// Ensure responses.xlsx exists immediately on startup
loadOrCreateWorkbook()
  .then(() => {
    server.listen(PORT, () => {
      const url = `http://localhost:${PORT}`;
      console.log('');
      console.log('  Cool Empire AC Service Center');
      console.log(`  Website : ${url}`);
      console.log(`  Form    : ${url}/form.html`);
      console.log(`  Excel   : ${EXCEL_PATH}`);
      console.log('  Admin   : Press Ctrl+A anywhere on the homepage');
      console.log('');
      if (process.env.OPEN_BROWSER === '1') {
        openBrowser(url);
      }
    });
  })
  .catch((err) => {
    console.error('Failed to initialize responses.xlsx:', err);
    process.exit(1);
  });

