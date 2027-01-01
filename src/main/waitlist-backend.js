'use strict';

const fs = require('fs');
const ExcelJS = require('exceljs');
const ClinicDates = require('../us-dates');
const WorkbookSettings = require('../workbook-settings');
const WorkbookIO = require('../workbook-io');
const { resolveAuditActor, findLastUsedColumn, peekCellValue, ensureColumnsOnRow } = require('./audit-user');
const {
  hasValue,
  serializeDate,
  toExcelDate,
  createWorkbookBackup
} = require('./excel-helpers');

const WAITLIST_AUDIT_COLUMNS = [
  { key: 'addedBy', label: 'Added By', aliases: ['added by'], width: 16 },
  { key: 'addedAt', label: 'Added At', aliases: ['added at'], width: 20 }
];

const WAITLIST_SHEETS = {
  testings: {
    worksheet: 'Testings',
    fields: [
      { key: 'date', label: 'Date', aliases: ['date'], fallbackCol: 1, type: 'date' },
      { key: 'patientName', label: 'Patient Name', aliases: ['patient name', "patient's name", 'patients name'], fallbackCol: 2 },
      { key: 'type', label: 'Type', aliases: ['type'], fallbackCol: 3 },
      { key: 'doctor', label: 'Doctor', aliases: ['doctor', 'dr'], fallbackCol: 4 },
      { key: 'dayTimePref', label: 'Day/Time Pref', aliases: ['day/time pref', 'day/time pref.', 'day time pref'], fallbackCol: 5 },
      { key: 'dateScheduled', label: 'Date Sched.', aliases: ['date sched.', 'date sched', 'date scheduled'], fallbackCol: 6, type: 'dateOrText' },
      { key: 'notes', label: 'Notes', aliases: ['notes', 'note'], fallbackCol: 7 }
    ]
  },
  pcs: {
    worksheet: "PC's",
    fields: [
      { key: 'date', label: 'Date', aliases: ['date'], fallbackCol: 1, type: 'date' },
      { key: 'patientName', label: "Patient's Name", aliases: ["patient's name", 'patient name', 'patients name'], fallbackCol: 2 },
      { key: 'doctor', label: 'Doctor', aliases: ['doctor', 'dr'], fallbackCol: 3 },
      { key: 'testingDate', label: 'Testing Date', aliases: ['testing date', 'testing date '], fallbackCol: 4, type: 'dateOrText' },
      { key: 'pcDate', label: 'PC Date', aliases: ['pc date'], fallbackCol: 5, type: 'dateOrText' },
      { key: 'note', label: 'Note', aliases: ['note', 'notes'], fallbackCol: 6 },
      { key: 'contacted', label: 'Contacted', aliases: ['contacted'], fallbackCol: 7 }
    ]
  },
  followup: {
    worksheet: 'Follow-up',
    fields: [
      { key: 'date', label: 'Date', aliases: ['date'], fallbackCol: 1, type: 'date' },
      { key: 'patientName', label: "Patient's Name", aliases: ["patient's name", 'patient name', 'patients name'], fallbackCol: 2 },
      { key: 'type', label: 'Type', aliases: ['type'], fallbackCol: 3 },
      { key: 'doctor', label: 'Doctor', aliases: ['doctor', 'dr'], fallbackCol: 4 },
      { key: 'dayTimePref', label: 'Day/Time Pref.', aliases: ['day/time pref.', 'day/time pref', 'day time pref'], fallbackCol: 5 },
      { key: 'dateScheduled', label: 'Date scheduled', aliases: ['date scheduled', 'date sched.', 'date sched'], fallbackCol: 6, type: 'dateOrText' },
      { key: 'request', label: 'Request', aliases: ['request'], fallbackCol: 7 },
      { key: 'notes', label: 'Notes', aliases: ['notes', 'note'], fallbackCol: 8 }
    ]
  },
  annuals: {
    worksheet: 'Annuals',
    optional: true,
    fields: [
      { key: 'date', label: 'Date', aliases: ['date'], fallbackCol: 1, type: 'dateOrText' },
      { key: 'patientName', label: 'Patient Name', aliases: ['patient name', "patient's name", 'patients name'], fallbackCol: 2 },
      { key: 'doctor', label: 'Doctor', aliases: ['doctor', 'dr'], fallbackCol: 3 },
      { key: 'due', label: 'Due', aliases: ['due'], fallbackCol: 4 },
      { key: 'dateScheduled', label: 'Date Sched.', aliases: ['date sched.', 'date sched', 'date scheduled'], fallbackCol: 5, type: 'dateOrText' },
      { key: 'notes', label: 'Notes', aliases: ['notes', 'note'], fallbackCol: 6 },
      { key: 'offered', label: 'Offered', aliases: ['offered'], fallbackCol: 7 }
    ]
  }
};

function getWaitlistSheet(wb, baseCfg) {
  const ws = wb.getWorksheet(baseCfg.worksheet);
  if (!ws) throw new Error(`The waitlist workbook has no "${baseCfg.worksheet}" worksheet.`);
  return ws;
}

function normalizeWaitlistSection(section) {
  return typeof section === 'string' && WAITLIST_SHEETS[section] ? section : 'testings';
}

function waitlistPlain(v, isDate = false) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return isDate ? serializeDate(v, false) : String(v);
  if (isDate && typeof v === 'string') return ClinicDates.toISODate(v) || v;
  if (v && typeof v === 'object') {
    if (typeof v.text === 'string') return v.text;
    if (Array.isArray(v.richText)) return v.richText.map(x => x.text || '').join('');
    if (v.result !== undefined && v.result !== null) return waitlistPlain(v.result, isDate);
  }
  return String(v);
}

function normalizeWaitlistType(v) {
  const x = String(v || '').trim().toUpperCase().replace(/\s+/g, ' ');
  if (['FVDE', 'FDEV', 'VDE/FVDE', 'FVDE/VDE'].includes(x)) return 'VDE';
  if (['FVIP', 'VIP/FVIP', 'FVIP/VIP'].includes(x)) return 'VIP';
  return String(v || '').trim();
}

function normalizeWaitlistHeader(v) {
  return waitlistPlain(v).trim().replace(/\s+/g, ' ').replace(/[’‘]/g, "'").toLowerCase();
}

function waitlistHeaderMatches(value, aliases = []) {
  const h = normalizeWaitlistHeader(value);
  return !!h && aliases.some(a => h === normalizeWaitlistHeader(a));
}

function resolveWaitlistLayout(ws, cfg) {
  // The real clinic workbook is formatted for people, not as a database. Find the
  // header row/columns by text when possible and fall back to the known column
  // positions. Testings intentionally has a blank A1, so Date falls back to col 1.
  let headerRow = 1;
  const patientField = cfg.fields.find(f => f.key === 'patientName');
  const lastUsed = findLastUsedColumn(ws);
  outer: for (let r = 1; r <= Math.min(Math.max(ws.rowCount, 1), 8); r++) {
    for (let c = 1; c <= Math.min(Math.max(lastUsed, 8), 20); c++) {
      if (waitlistHeaderMatches(peekCellValue(ws, r, c), patientField.aliases)) { headerRow = r; break outer; }
    }
  }
  const maxScan = Math.max(lastUsed, 1);
  const fields = cfg.fields.map(f => {
    let col = null;
    for (let c = 1; c <= maxScan; c++) {
      if (waitlistHeaderMatches(peekCellValue(ws, headerRow, c), f.aliases)) { col = c; break; }
    }
    if (!col) col = f.fallbackCol;
    return { ...f, col };
  });
  const auditCols = {};
  for (const af of WAITLIST_AUDIT_COLUMNS) {
    let col = null;
    for (let c = 1; c <= maxScan; c++) {
      if (waitlistHeaderMatches(peekCellValue(ws, headerRow, c), af.aliases)) { col = c; break; }
    }
    auditCols[af.key] = col;
  }
  const patientCol = (fields.find(f => f.key === 'patientName') || {}).col || 2;
  return { ...cfg, headerRow, patientCol, fields, auditCols };
}

function waitlistRecord(ws, r, cfg, section = '', fileHash = '') {
  const out = { _row: r };
  for (const f of cfg.fields) {
    const raw = ws.getCell(r, f.col).value;
    out[f.key] = waitlistPlain(raw, f.type === 'date' || f.type === 'dateOrText');
    if (f.key === 'type') out[f.key] = normalizeWaitlistType(out[f.key]);
  }
  for (const af of WAITLIST_AUDIT_COLUMNS) {
    const col = cfg.auditCols && cfg.auditCols[af.key];
    out[af.key] = col ? waitlistPlain(ws.getCell(r, col).value).trim() : '';
  }
  out._fileHash = fileHash;
  out._recordHash = WorkbookIO.computeRecordHash(out);
  out._identity = {
    patientName: out.patientName || '',
    date: out.date || '',
    section: section || cfg.worksheet || ''
  };
  return out;
}

function waitlistRowHasData(ws, r, cfg) {
  return cfg.fields.some(f => hasValue(ws.getCell(r, f.col).value));
}

function waitlistLastDataRow(ws, cfg) {
  let last = cfg.headerRow;
  for (let r = cfg.headerRow + 1; r <= ws.rowCount; r++) {
    if (waitlistRowHasData(ws, r, cfg)) last = r;
  }
  return last;
}

function copyWaitlistRowStyle(ws, targetRow, cfg) {
  let sourceRow = cfg.headerRow + 1;
  for (let r = cfg.headerRow + 1; r <= ws.rowCount; r++) {
    if (hasValue(ws.getCell(r, cfg.patientCol).value)) { sourceRow = r; break; }
  }
  for (const f of cfg.fields) {
    const src = ws.getCell(sourceRow, f.col);
    const dst = ws.getCell(targetRow, f.col);
    if (src.style) dst.style = JSON.parse(JSON.stringify(src.style));
    dst.numFmt = src.numFmt;
    if (src.alignment) dst.alignment = JSON.parse(JSON.stringify(src.alignment));
  }
  if (ws.getRow(sourceRow).height) ws.getRow(targetRow).height = ws.getRow(sourceRow).height;
}

function waitlistValue(f, value) {
  const raw = String(value ?? '').trim();
  if (!raw) return null;
  if (f.key === 'type') return normalizeWaitlistType(raw);
  if (f.type === 'date') return toExcelDate(raw, false);
  if (f.type === 'dateOrText') {
    if (['NONE', 'NA', 'N/A'].includes(raw.toUpperCase())) return raw.toUpperCase();
    const d = toExcelDate(raw, false);
    return d || raw;
  }
  return raw;
}

function writeWaitlistRow(ws, r, data, cfg) {
  copyWaitlistRowStyle(ws, r, cfg);
  for (const f of cfg.fields) {
    const cell = ws.getCell(r, f.col);
    cell.value = waitlistValue(f, data[f.key]);
    if (cell.value instanceof Date) cell.numFmt = 'mm/dd/yyyy';
  }
}

function registerWaitlistBackend({ ipcMain, dialog, shell, getMainWindow, paths, queueWrite, userSession }) {
  function readWaitlistSettings() { return WorkbookSettings.readWorkbookSetting(paths.waitlistSettingsPath()); }
  async function writeWaitlistSettings(settings) { await WorkbookSettings.writeWorkbookSetting(paths.waitlistSettingsPath(), settings); }

  async function analyzeWaitlistWorkbook(filePath) {
    if (!filePath || !fs.existsSync(filePath)) throw new Error('Select the existing Current Waitlist Excel workbook first.');
    const wb = new ExcelJS.Workbook();
    try { await wb.xlsx.readFile(filePath); }
    catch (err) { throw new Error(`The selected waitlist workbook could not be read: ${err.message || err}`); }
    const missing = Object.values(WAITLIST_SHEETS).filter(cfg => !cfg.optional && !wb.getWorksheet(cfg.worksheet)).map(cfg => cfg.worksheet);
    if (missing.length) throw new Error(`The selected workbook is missing the required worksheet(s): ${missing.join(', ')}.`);
    return wb;
  }

  async function getWaitlistInfo() {
    const st = readWaitlistSettings();
    const filePath = st?.workbookPath || '';
    if (!filePath || !fs.existsSync(filePath)) return { connected: false, workbookPath: filePath || '' };
    try {
      const wb = await analyzeWaitlistWorkbook(filePath);
      const layouts = {};
      for (const [key, cfg] of Object.entries(WAITLIST_SHEETS)) {
        if (!wb.getWorksheet(cfg.worksheet)) continue;
        layouts[key] = resolveWaitlistLayout(wb.getWorksheet(cfg.worksheet), cfg).fields.map(f => ({ key: f.key, label: f.label, type: f.type || 'text', col: f.col }));
      }
      return { connected: true, workbookPath: filePath, worksheets: Object.values(WAITLIST_SHEETS).map(x => x.worksheet), layouts };
    } catch (err) {
      return { connected: false, workbookPath: filePath, error: err.message || String(err), needsReconnect: true };
    }
  }

  async function backupWaitlist(filePath) {
    return createWorkbookBackup(filePath, paths.waitlistBackupsDir(), 'Current_Waitlist');
  }

  async function listWaitlist(section = 'testings') {
    section = normalizeWaitlistSection(section);
    const baseCfg = WAITLIST_SHEETS[section];
    const st = readWaitlistSettings();
    if (!st?.workbookPath || !fs.existsSync(st.workbookPath)) {
      return { connected: false, records: [], workbookPath: st?.workbookPath || '', section };
    }
    const fileHash = WorkbookIO.fileSha256(st.workbookPath);
    const wb = await analyzeWaitlistWorkbook(st.workbookPath);
    const ws = getWaitlistSheet(wb, baseCfg);
    const cfg = resolveWaitlistLayout(ws, baseCfg);
    const records = [];
    for (let r = cfg.headerRow + 1; r <= ws.rowCount; r++) {
      if (!hasValue(ws.getCell(r, cfg.patientCol).value)) continue;
      records.push(waitlistRecord(ws, r, cfg, section, fileHash));
    }
    return {
      connected: true,
      records,
      workbookPath: st.workbookPath,
      section,
      worksheet: cfg.worksheet,
      headerRow: cfg.headerRow,
      fileHash,
      fields: cfg.fields.map(f => ({ key: f.key, label: f.label, type: f.type || 'text', col: f.col }))
    };
  }

  async function saveWaitlistWorkbook(wb, filePath, opts = {}) {
    await WorkbookIO.safeWriteWorkbook(filePath, wb, {
      backupFn: () => backupWaitlist(filePath),
      beforeHash: opts.beforeHash,
      expectedFileHash: opts.expectedFileHash,
      label: 'waitlist workbook',
      verify: (checkWb) => {
        const missing = Object.values(WAITLIST_SHEETS).filter(cfg => !cfg.optional && !checkWb.getWorksheet(cfg.worksheet));
        if (missing.length) throw new Error('Waitlist workbook verification failed.');
      }
    });
  }

  async function addWaitlistRecord(section, data, actorArg) {
    const actor = resolveAuditActor(userSession, actorArg);
    section = normalizeWaitlistSection(section);
    const baseCfg = WAITLIST_SHEETS[section];
    const st = readWaitlistSettings();
    if (!st?.workbookPath) throw new Error('Connect the existing Current Waitlist Excel workbook before adding a patient.');
    return WorkbookIO.withFileLock(st.workbookPath, async () => {
      const name = String(data.patientName || '').trim();
      if (!name) throw new Error('Patient Name is required.');
      const beforeHash = WorkbookIO.fileSha256(st.workbookPath);
      const wb = await analyzeWaitlistWorkbook(st.workbookPath);
      const ws = getWaitlistSheet(wb, baseCfg);
      const cfg = resolveWaitlistLayout(ws, baseCfg);
      const minLastCol = Math.max(...cfg.fields.map((f) => f.col), 0);
      const mig = ensureColumnsOnRow(ws, cfg.headerRow, {}, WAITLIST_AUDIT_COLUMNS, {
        minLastCol,
        styleCol: cfg.patientCol
      });
      const row = waitlistLastDataRow(ws, cfg) + 1;
      writeWaitlistRow(ws, row, data, cfg);
      if (actor.user) {
        const sampleCell = ws.getCell(row, cfg.patientCol);
        for (const [label, val] of [['Added By', actor.user], ['Added At', actor.at]]) {
          const col = mig.headerMap[label];
          if (!col) continue;
          const cell = ws.getCell(row, col);
          if (sampleCell && sampleCell.style) {
            cell.style = JSON.parse(JSON.stringify(sampleCell.style));
            cell.numFmt = 'General';
          }
          cell.value = val;
        }
      }
      await saveWaitlistWorkbook(wb, st.workbookPath, { beforeHash });
      return { rowNumber: row, workbookPath: st.workbookPath };
    });
  }

  async function updateWaitlistRecord(section, rowNumber, data, guardArg) {
    section = normalizeWaitlistSection(section);
    const baseCfg = WAITLIST_SHEETS[section];
    const st = readWaitlistSettings();
    if (!st?.workbookPath) throw new Error('Connect the existing Current Waitlist Excel workbook first.');
    return WorkbookIO.withFileLock(st.workbookPath, async () => {
      const beforeHash = WorkbookIO.fileSha256(st.workbookPath);
      const wb = await analyzeWaitlistWorkbook(st.workbookPath);
      const ws = getWaitlistSheet(wb, baseCfg);
      const cfg = resolveWaitlistLayout(ws, baseCfg);
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r <= cfg.headerRow || r > ws.rowCount || !hasValue(ws.getCell(r, cfg.patientCol).value)) {
        throw new Error('Waitlist patient was not found.');
      }
      const guard = WorkbookIO.normalizeGuard(guardArg, data);
      const currentRec = waitlistRecord(ws, r, cfg, section, beforeHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: currentRec, currentFileHash: beforeHash, guard, entityLabel: 'waitlist patient' });
      writeWaitlistRow(ws, r, data, cfg);
      await saveWaitlistWorkbook(wb, st.workbookPath, { beforeHash, expectedFileHash: guard?.expectedFileHash });
      return { rowNumber: r };
    });
  }

  async function deleteWaitlistRecord(section, rowNumber, guardArg) {
    section = normalizeWaitlistSection(section);
    const baseCfg = WAITLIST_SHEETS[section];
    const st = readWaitlistSettings();
    if (!st?.workbookPath) throw new Error('Connect the existing Current Waitlist Excel workbook first.');
    return WorkbookIO.withFileLock(st.workbookPath, async () => {
      const beforeHash = WorkbookIO.fileSha256(st.workbookPath);
      const wb = await analyzeWaitlistWorkbook(st.workbookPath);
      const ws = getWaitlistSheet(wb, baseCfg);
      const cfg = resolveWaitlistLayout(ws, baseCfg);
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r <= cfg.headerRow || r > ws.rowCount || !hasValue(ws.getCell(r, cfg.patientCol).value)) {
        throw new Error('Waitlist patient was not found.');
      }
      const guard = WorkbookIO.normalizeGuard(guardArg);
      const currentRec = waitlistRecord(ws, r, cfg, section, beforeHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: currentRec, currentFileHash: beforeHash, guard, entityLabel: 'waitlist patient' });
      ws.spliceRows(r, 1);
      await saveWaitlistWorkbook(wb, st.workbookPath, { beforeHash, expectedFileHash: guard?.expectedFileHash });
      return true;
    });
  }

  async function analyzeOpeningsWorkbook(filePath) {
    if (!filePath || !fs.existsSync(filePath)) throw new Error('Waitlist Openings Excel workbook was not found.');
    const wb = new ExcelJS.Workbook();
    try { await wb.xlsx.readFile(filePath); }
    catch (err) { throw new Error(`The selected Waitlist Openings workbook could not be read: ${err.message || err}`); }
    const ws = wb.getWorksheet('Openings');
    if (!ws) throw new Error('The selected workbook has no "Openings" worksheet.');
    const headers = [1, 2, 3, 4].map(c => ws.getCell(1, c).value);
    const check = WorkbookSettings.validateOpeningsHeaders(headers);
    if (!check.ok) throw new Error(`Waitlist Openings workbook is missing required columns: ${check.missing.join(', ')}.`);
    return { worksheet: ws.name, matched: check.matched, total: check.total, required: check.required };
  }

  async function openingsWorkbookInfo() {
    const st = paths.openingsWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureOpeningsWorkbook();
    const refreshed = paths.openingsWorkbookState();
    if (refreshed.missingWorkbook) {
      return {
        connected: false,
        workbookPath: refreshed.workbookPath,
        configured: refreshed.configured,
        usingDefault: refreshed.usingDefault,
        missingWorkbook: true,
        error: 'The selected Waitlist Openings Excel workbook could not be found.'
      };
    }
    try {
      const analysis = await analyzeOpeningsWorkbook(refreshed.workbookPath);
      return { connected: true, workbookPath: refreshed.workbookPath, configured: refreshed.configured, usingDefault: refreshed.usingDefault, analysis };
    } catch (err) {
      return { connected: false, workbookPath: refreshed.workbookPath, configured: refreshed.configured, usingDefault: refreshed.usingDefault, error: err.message || String(err) };
    }
  }

  async function loadOpenings() {
    const st = paths.openingsWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureOpeningsWorkbook();
    if (st.configured && st.missingWorkbook) {
      throw new Error(`The selected Waitlist Openings Excel workbook could not be found: ${st.workbookPath}. Choose another file or switch back to the built-in workbook in Settings.`);
    }
    const filePath = st.workbookPath;
    const fileHash = WorkbookIO.fileSha256(filePath);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    const ws = wb.getWorksheet('Openings');
    if (!ws) throw new Error('The Openings workbook has no "Openings" worksheet.');
    return { wb, ws, filePath, fileHash };
  }

  function openingRecord(ws, r, fileHash = '') {
    const rec = {
      _row: r,
      doctor: waitlistPlain(ws.getCell(r, 1).value),
      appointmentType: waitlistPlain(ws.getCell(r, 2).value),
      date: waitlistPlain(ws.getCell(r, 3).value, true),
      time: waitlistPlain(ws.getCell(r, 4).value)
    };
    rec._fileHash = fileHash;
    rec._recordHash = WorkbookIO.computeRecordHash(rec);
    rec._identity = { doctor: rec.doctor || '', appointmentType: rec.appointmentType || '', date: rec.date || '', time: rec.time || '' };
    return rec;
  }

  async function listOpenings() {
    const { ws, filePath, fileHash } = await loadOpenings();
    const records = [];
    for (let r = 2; r <= ws.rowCount; r++) {
      if (!hasValue(ws.getCell(r, 1).value) && !hasValue(ws.getCell(r, 2).value)) continue;
      records.push(openingRecord(ws, r, fileHash));
    }
    records.sort((a, b) => ClinicDates.sortKey(a.date).localeCompare(ClinicDates.sortKey(b.date)) || String(a.time || '').localeCompare(String(b.time || '')));
    return { records, workbookPath: filePath, fileHash };
  }

  async function backupOpenings(filePath) {
    return createWorkbookBackup(filePath, paths.waitlistBackupsDir(), 'Openings');
  }

  async function saveOpenings(wb, opts = {}) {
    const filePath = opts.filePath || paths.waitlistOpeningsPath();
    await WorkbookIO.safeWriteWorkbook(filePath, wb, {
      backupFn: () => backupOpenings(filePath),
      beforeHash: opts.beforeHash,
      expectedFileHash: opts.expectedFileHash,
      label: 'Openings workbook',
      verify: (checkWb) => { if (!checkWb.getWorksheet('Openings')) throw new Error('Openings workbook verification failed.'); }
    });
  }

  async function addOpening(data) {
    const targetPath = paths.waitlistOpeningsPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { wb, ws, filePath, fileHash } = await loadOpenings();
      let r = ws.rowCount + 1;
      for (let i = 2; i <= ws.rowCount; i++) {
        if (!hasValue(ws.getCell(i, 1).value) && !hasValue(ws.getCell(i, 2).value)) { r = i; break; }
      }
      ws.getCell(r, 1).value = String(data.doctor || '').trim();
      ws.getCell(r, 2).value = String(data.appointmentType || '').trim();
      ws.getCell(r, 3).value = toExcelDate(data.date, false);
      ws.getCell(r, 3).numFmt = 'mm/dd/yyyy';
      ws.getCell(r, 4).value = String(data.time || '').trim();
      await saveOpenings(wb, { filePath, beforeHash: fileHash });
      return { rowNumber: r };
    });
  }

  async function updateOpening(rowNumber, data, guardArg) {
    const targetPath = paths.waitlistOpeningsPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { wb, ws, filePath, fileHash } = await loadOpenings();
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || (!hasValue(ws.getCell(r, 1).value) && !hasValue(ws.getCell(r, 2).value))) {
        throw new Error('Opening not found.');
      }
      const guard = WorkbookIO.normalizeGuard(guardArg, data);
      const currentRec = openingRecord(ws, r, fileHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: currentRec, currentFileHash: fileHash, guard, entityLabel: 'opening' });
      ws.getCell(r, 1).value = String(data.doctor || '').trim();
      ws.getCell(r, 2).value = String(data.appointmentType || '').trim();
      ws.getCell(r, 3).value = toExcelDate(data.date, false);
      ws.getCell(r, 3).numFmt = 'mm/dd/yyyy';
      ws.getCell(r, 4).value = String(data.time || '').trim();
      await saveOpenings(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
      return true;
    });
  }

  async function deleteOpening(rowNumber, guardArg) {
    const targetPath = paths.waitlistOpeningsPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { wb, ws, filePath, fileHash } = await loadOpenings();
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || (!hasValue(ws.getCell(r, 1).value) && !hasValue(ws.getCell(r, 2).value))) {
        throw new Error('Opening not found.');
      }
      const guard = WorkbookIO.normalizeGuard(guardArg);
      const currentRec = openingRecord(ws, r, fileHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: currentRec, currentFileHash: fileHash, guard, entityLabel: 'opening' });
      ws.spliceRows(r, 1);
      await saveOpenings(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
      return true;
    });
  }

  ipcMain.handle('waitlist:info', async () => getWaitlistInfo());
  ipcMain.handle('waitlist:choose-workbook', async () => {
    const result = await dialog.showOpenDialog(getMainWindow(), { properties: ['openFile'], filters: [{ name: 'Excel Workbooks', extensions: ['xlsx'] }] });
    if (result.canceled) return null;
    const filePath = result.filePaths[0];
    await analyzeWaitlistWorkbook(filePath);
    await writeWaitlistSettings({ workbookPath: filePath, connectedAt: new Date().toISOString() });
    return { connected: true, workbookPath: filePath, worksheets: Object.values(WAITLIST_SHEETS).map(x => x.worksheet) };
  });
  ipcMain.handle('waitlist:list', async (_, section = 'testings') => listWaitlist(section));
  ipcMain.handle('waitlist:add', async (_, section, data) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => addWaitlistRecord(section, data, actor));
  });
  ipcMain.handle('waitlist:update', (_, section, rowNumber, data, guardArg) => queueWrite(() => updateWaitlistRecord(section, rowNumber, data, guardArg)));
  ipcMain.handle('waitlist:delete', (_, section, rowNumber, guardArg) => queueWrite(() => deleteWaitlistRecord(section, rowNumber, guardArg)));
  ipcMain.handle('waitlist:open-workbook', async () => {
    const st = readWaitlistSettings();
    if (!st?.workbookPath || !fs.existsSync(st.workbookPath)) throw new Error('Connect the existing Current Waitlist Excel workbook first.');
    const result = await shell.openPath(st.workbookPath);
    if (result) throw new Error(result);
    return true;
  });
  ipcMain.handle('openings:info', async () => openingsWorkbookInfo());
  ipcMain.handle('openings:choose-workbook', () => queueWrite(async () => {
    const result = await dialog.showOpenDialog(getMainWindow(), { title: 'Select Waitlist Openings workbook', properties: ['openFile'], filters: [{ name: 'Excel Workbooks', extensions: ['xlsx'] }] });
    if (result.canceled || !result.filePaths[0]) return null;
    const filePath = result.filePaths[0];
    await analyzeOpeningsWorkbook(filePath);
    await WorkbookSettings.writeWorkbookSetting(paths.openingsSettingsPath(), { workbookPath: filePath, connectedAt: new Date().toISOString() });
    return openingsWorkbookInfo();
  }));
  ipcMain.handle('openings:use-default', () => queueWrite(async () => {
    await WorkbookSettings.clearWorkbookSetting(paths.openingsSettingsPath());
    await paths.ensureOpeningsWorkbook();
    return openingsWorkbookInfo();
  }));
  ipcMain.handle('openings:list', async () => listOpenings());
  ipcMain.handle('openings:add', (_, data) => queueWrite(() => addOpening(data)));
  ipcMain.handle('openings:update', (_, row, data, guardArg) => queueWrite(() => updateOpening(row, data, guardArg)));
  ipcMain.handle('openings:delete', (_, row, guardArg) => queueWrite(() => deleteOpening(row, guardArg)));
  ipcMain.handle('openings:open-workbook', async () => {
    const st = paths.openingsWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureOpeningsWorkbook();
    const filePath = paths.waitlistOpeningsPath();
    if (!fs.existsSync(filePath)) throw new Error('Waitlist Openings Excel workbook was not found.');
    const result = await shell.openPath(filePath);
    if (result) throw new Error(result);
    return true;
  });
}

module.exports = { registerWaitlistBackend, WAITLIST_SHEETS };
