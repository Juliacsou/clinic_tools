'use strict';

const fs = require('fs');
const fsp = fs.promises;
const path = require('path');
const crypto = require('crypto');
const ExcelJS = require('exceljs');
const ClinicDates = require('../us-dates');
const { findLastUsedColumn } = require('./audit-user');

function normalizeHeader(v) {
  return String(v ?? '').toLowerCase().replace(/\s+/g, ' ').replace(/[“”]/g, '"').trim();
}

function hasValue(v) {
  return v !== null && v !== undefined && String(v).trim() !== '';
}

function excelCellValue(v) {
  if (v === undefined || v === null || v === '') return null;
  return String(v).trim();
}

async function analyzeWorkbookByFieldAliases(filePath, fields) {
  if (!filePath || !fs.existsSync(filePath)) throw new Error('Excel workbook was not found.');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  let best = null;
  wb.eachSheet(ws => {
    const maxRows = Math.min(Math.max(ws.rowCount, 1), 80);
    const maxCol = findLastUsedColumn(ws, { minLastCol: 1 });
    for (let r = 1; r <= maxRows; r++) {
      const row = ws.getRow(r);
      const headers = [];
      const mapping = {};
      for (let c = 1; c <= maxCol; c++) {
        let raw = row.getCell(c).value;
        if (raw && typeof raw === 'object' && raw.text) raw = raw.text;
        const text = String(raw ?? '').trim();
        headers.push({ col: c, text });
        const norm = normalizeHeader(text);
        for (const f of fields) {
          if (!mapping[f.key] && f.aliases.some(a => norm === normalizeHeader(a))) mapping[f.key] = c;
        }
      }
      const score = Object.keys(mapping).length;
      if (!best || score > best.score) best = { worksheet: ws.name, headerRow: r, mapping, headers: headers.filter(h => h.text), score };
    }
  });
  if (!best) throw new Error('No worksheets were found in the selected workbook.');
  return best;
}

function serializeDate(value, withTime = false) {
  if (!value) return '';
  const d = value instanceof Date ? value : new Date(value);
  if (Number.isNaN(d.getTime())) return String(value);
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  if (!withTime) return `${yyyy}-${mm}-${dd}`;
  return `${yyyy}-${mm}-${dd}T${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

function toExcelDate(value, withTime = false) {
  if (!value) return null;
  if (value instanceof Date) return Number.isNaN(value.getTime()) ? null : value;
  if (!withTime) {
    const iso = ClinicDates.toISODate(value);
    if (!iso) return null;
    const [y, m, d] = iso.split('-').map(Number);
    return new Date(y, m - 1, d); // Create a local calendar date; the Excel number format controls its display.
  }
  const d = new Date(value);
  return Number.isNaN(d.getTime()) ? null : d;
}

function initialPlainValue(v, isDate = false) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return serializeDate(v, false);
  if (typeof v === 'object') {
    if (v.text !== undefined) v = v.text;
    else if (v.result !== undefined) v = v.result;
    else if (Array.isArray(v.richText)) v = v.richText.map(x => x.text || '').join('');
  }
  if (isDate && typeof v === 'number') {
    const epoch = new Date(Date.UTC(1899, 11, 30));
    const d = new Date(epoch.getTime() + v * 86400000);
    return serializeDate(d, false);
  }
  return String(v ?? '').trim();
}

function sanitizeName(name) {
  return String(name || 'patient').replace(/[^a-zA-Z0-9._-]+/g, '_').replace(/^[_\.]+|[_\.]+$/g, '') || 'patient';
}

function localTodayISO() {
  const d = new Date();
  return [d.getFullYear(), String(d.getMonth() + 1).padStart(2, '0'), String(d.getDate()).padStart(2, '0')].join('-');
}

function isAmblyopiaStrabismus(formData) {
  if (!formData) return 'No';
  if (String(formData.amblyopiaStrabismus || '').toLowerCase() === 'yes' || formData.amblyopiaStrabismus === true) return 'Yes';
  if (formData.doctorAmblyopia || formData.doctorStrabismus || formData.sym_amblyopia) return 'Yes';
  return 'No';
}

async function createWorkbookBackup(filePath, targetDir, prefix = null) {
  if (!filePath || !fs.existsSync(filePath)) return null;
  await fsp.mkdir(targetDir, { recursive: true });
  const now = new Date();
  const stamp = [
    now.getFullYear(),
    String(now.getMonth() + 1).padStart(2, '0'),
    String(now.getDate()).padStart(2, '0'),
    '_',
    String(now.getHours()).padStart(2, '0'),
    String(now.getMinutes()).padStart(2, '0'),
    String(now.getSeconds()).padStart(2, '0'),
    '_',
    String(now.getMilliseconds()).padStart(3, '0')
  ].join('');
  const ext = path.extname(filePath) || '.xlsx';
  const base = prefix || path.basename(filePath, ext);
  const rand = crypto.randomBytes(2).toString('hex');
  const dest = path.join(targetDir, `${base}_${stamp}_${rand}${ext}`);
  await fsp.copyFile(filePath, dest);
  return dest;
}

module.exports = {
  normalizeHeader,
  hasValue,
  excelCellValue,
  analyzeWorkbookByFieldAliases,
  serializeDate,
  toExcelDate,
  initialPlainValue,
  sanitizeName,
  localTodayISO,
  isAmblyopiaStrabismus,
  createWorkbookBackup
};
