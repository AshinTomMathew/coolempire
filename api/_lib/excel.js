'use strict';

const ExcelJS = require('exceljs');

const SHEET_NAME = 'Service Requests';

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

async function buildExcelBuffer(rows) {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Cool Empire Service Center';
  workbook.lastModifiedBy = 'Cool Empire Service Center';
  workbook.modified = new Date();

  const worksheet = workbook.addWorksheet(SHEET_NAME);
  worksheet.columns = COLUMNS;
  worksheet.views = [{ state: 'frozen', ySplit: 1 }];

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

  rows.forEach((item, idx) => {
    const added = worksheet.addRow([
      item.id || '',
      item.submittedAt || '',
      item.name || '',
      item.phone || '',
      item.email || '',
      item.subject || '',
      item.message || '',
      item.status || 'New',
      item.googleSync || 'Synced',
    ]);

    const message = String(item.message || '');
    const lineCount = Math.max(1, Math.ceil(message.length / 44), message.split('\n').length);
    added.height = Math.min(120, Math.max(24, lineCount * 15 + 8));

    const baseBg = idx % 2 === 0 ? 'FFFFFFFF' : 'FFF8FAFC';
    added.eachCell({ includeEmpty: true }, (cell, colNum) => {
      cell.font = { name: 'Calibri', size: 10.5, color: { argb: 'FF1E293B' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: baseBg } };
      cell.alignment = {
        vertical: 'top',
        horizontal: colNum === 1 || colNum === 8 || colNum === 9 ? 'center' : 'left',
        wrapText: colNum === 6 || colNum === 7,
        indent: colNum === 1 || colNum === 8 || colNum === 9 ? 0 : 1,
      };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
      };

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
  });

  worksheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: Math.max(worksheet.rowCount, 1), column: COLUMNS.length },
  };

  return workbook.xlsx.writeBuffer();
}

module.exports = { buildExcelBuffer };
