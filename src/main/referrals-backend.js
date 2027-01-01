'use strict';

const fs = require('fs');
const fsp = fs.promises;
const path = require('path');
const ExcelJS = require('exceljs');
const WorkbookSettings = require('../workbook-settings');
const WorkbookIO = require('../workbook-io');
const {
  resolveAuditActor,
  cleanHeaderLabel,
  ensureColumnsOnRow
} = require('./audit-user');
const {
  hasValue,
  serializeDate,
  toExcelDate,
  sanitizeName,
  createWorkbookBackup
} = require('./excel-helpers');

const DATA_HEADERS = [
  'Date',
  'Patient Name',
  'Age',
  'DOB',
  'Patient/Parent Concerns or Symptoms',
  'Recommended Evaluation',
  '1st Contact - Date/Time',
  '1st Contact - Comment',
  '2nd Contact - Date/Time',
  '2nd Contact - Comment',
  '3rd Contact - Date/Time',
  '3rd Contact - Comment',
  'Call Referring Dr.',
  'Letter to Patient',
  'Thank You Letter',
  'Reason for Not Booking',
  'Referral PDF',
  'Booking Status',
  'Parent Name',
  'Phone',
  'Email',
  'Grade',
  'Referring Doctor',
  'Office Name',
  'Referring Doctor Phone',
  'Amblyopia/Strabismus'
];
const REFERRAL_AUDIT_COLUMNS = [
  { label: 'Created By', width: 16 },
  { label: 'Created At', width: 20 },
  { label: '1st Contact By', width: 16 },
  { label: '1st Contact Recorded At', width: 22 },
  { label: '2nd Contact By', width: 16 },
  { label: '2nd Contact Recorded At', width: 22 },
  { label: '3rd Contact By', width: 16 },
  { label: '3rd Contact Recorded At', width: 22 },
  { label: 'Call Referring Dr. By', width: 20 },
  { label: 'Call Referring Dr. At', width: 20 },
  { label: 'Thank You Letter By', width: 20 },
  { label: 'Thank You Letter At', width: 20 },
  { label: 'Not Booked By', width: 16 },
  { label: 'Not Booked At', width: 20 }
];
const SYSTEM_REFERRAL_HEADERS = new Set(['Referral PDF', 'Booking Status']);
const DATE_FIELDS = new Set(['Date', 'DOB', 'Call Referring Dr.', 'Letter to Patient', 'Thank You Letter']);
const DATETIME_FIELDS = new Set(['1st Contact - Date/Time', '2nd Contact - Date/Time', '3rd Contact - Date/Time']);

function contactCount(rec) {
  return ['1st', '2nd', '3rd'].reduce((n, p) => n + (hasValue(rec[`${p} Contact - Date/Time`]) ? 1 : 0), 0);
}

function nextAttempt(rec) {
  for (let i = 0; i < 3; i++) {
    const p = ['1st', '2nd', '3rd'][i];
    if (!hasValue(rec[`${p} Contact - Date/Time`])) return i + 1;
  }
  return null;
}

function deriveStatus(rec) {
  if (String(rec['Booking Status'] || '').toLowerCase() === 'scheduled') return 'Scheduled';
  if (hasValue(rec['Reason for Not Booking'])) return 'Not booked';
  const count = contactCount(rec);
  if (count === 0) return 'Awaiting 1st contact';
  if (count === 1) return 'Awaiting 2nd contact';
  if (count === 2) return 'Awaiting 3rd contact';
  if (count >= 3 && !hasValue(rec['Call Referring Dr.'])) return 'Call referring doctor';
  if (hasValue(rec['Call Referring Dr.']) && !hasValue(rec['Letter to Patient'])) return 'Referring doctor contacted';
  if (hasValue(rec['Letter to Patient'])) return 'Letter sent';
  return 'In progress';
}

function parseReferralFiles(value) {
  if (!value) return [];
  return String(value).split('||').map(x => x.trim()).filter(Boolean).slice(0, 3);
}

function buildReferralHeaderMap(ws) {
  const headerMap = {};
  const maxCol = Math.max(ws.columnCount || 0, DATA_HEADERS.length);
  for (let c = 1; c <= maxCol; c++) {
    const label = cleanHeaderLabel(ws.getCell(1, c).value);
    if (label && !headerMap[label]) headerMap[label] = c;
  }
  return headerMap;
}

function setReferralAuditPair(ws, headerMap, r, byLabel, atLabel, actor) {
  if (!actor || !actor.user) return;
  if (headerMap[byLabel]) ws.getCell(r, headerMap[byLabel]).value = actor.user;
  if (headerMap[atLabel]) ws.getCell(r, headerMap[atLabel]).value = actor.at;
}

function clearReferralAuditPair(ws, headerMap, r, byLabel, atLabel) {
  if (headerMap[byLabel]) ws.getCell(r, headerMap[byLabel]).value = null;
  if (headerMap[atLabel]) ws.getCell(r, headerMap[atLabel]).value = null;
}

function applyReferralAuditTransitions(ws, headerMap, r, prevRec, nextRec, actor) {
  for (const prefix of ['1st', '2nd', '3rd']) {
    const prevDt = String(prevRec[`${prefix} Contact - Date/Time`] || '').trim();
    const nextDt = String(nextRec[`${prefix} Contact - Date/Time`] || '').trim();
    const prevComment = String(prevRec[`${prefix} Contact - Comment`] || '').trim();
    const nextComment = String(nextRec[`${prefix} Contact - Comment`] || '').trim();
    const byLabel = `${prefix} Contact By`;
    const atLabel = `${prefix} Contact Recorded At`;
    if (!nextDt && !nextComment) {
      if (prevDt || prevComment) clearReferralAuditPair(ws, headerMap, r, byLabel, atLabel);
    } else if (nextDt !== prevDt || nextComment !== prevComment) {
      setReferralAuditPair(ws, headerMap, r, byLabel, atLabel, actor);
    }
  }
  const simpleFields = [
    ['Call Referring Dr.', 'Call Referring Dr. By', 'Call Referring Dr. At'],
    ['Thank You Letter', 'Thank You Letter By', 'Thank You Letter At'],
    ['Reason for Not Booking', 'Not Booked By', 'Not Booked At']
  ];
  for (const [field, byLabel, atLabel] of simpleFields) {
    const prevVal = String(prevRec[field] || '').trim();
    const nextVal = String(nextRec[field] || '').trim();
    if (!nextVal) {
      if (prevVal) clearReferralAuditPair(ws, headerMap, r, byLabel, atLabel);
    } else if (nextVal !== prevVal) {
      setReferralAuditPair(ws, headerMap, r, byLabel, atLabel, actor);
    }
  }
}

function registerReferralsBackend({ ipcMain, dialog, shell, getMainWindow, paths, queueWrite, userSession }) {
  async function backupWorkbook() {
    return createWorkbookBackup(paths.workbookPath(), paths.backupsDir(), 'Referral_Follow_Up');
  }

  async function analyzeReferralWorkbook(filePath) {
    if (!filePath || !fs.existsSync(filePath)) throw new Error('Referral Follow-Up Excel workbook was not found.');
    const wb = new ExcelJS.Workbook();
    try {
      await wb.xlsx.readFile(filePath);
    } catch (err) {
      throw new Error(`The selected Referral Follow-Up workbook could not be read: ${err.message || err}`);
    }
    const ws = wb.getWorksheet('Referrals');
    if (!ws) throw new Error("The selected workbook does not contain a 'Referrals' worksheet.");
    const headers = DATA_HEADERS.map((_, i) => ws.getCell(1, i + 1).value);
    const check = WorkbookSettings.validateReferralHeaders(headers, DATA_HEADERS);
    if (!check.ok) {
      const details = [...check.missing, ...check.mismatched].slice(0, 6).join(', ');
      throw new Error(`Workbook columns do not match the required Referral Follow-Up format: ${details}.`);
    }
    return { worksheet: ws.name, matched: check.matched, total: check.total, required: check.required };
  }

  async function referralWorkbookInfo() {
    await paths.ensureDataFiles();
    const st = paths.referralWorkbookState();
    if (st.missingWorkbook) {
      return {
        connected: false,
        workbookPath: st.workbookPath,
        configured: st.configured,
        usingDefault: st.usingDefault,
        missingWorkbook: true,
        error: 'The selected Referral Follow-Up Excel workbook could not be found.'
      };
    }
    try {
      const analysis = await analyzeReferralWorkbook(st.workbookPath);
      return {
        connected: true,
        workbookPath: st.workbookPath,
        configured: st.configured,
        usingDefault: st.usingDefault,
        analysis
      };
    } catch (err) {
      return {
        connected: false,
        workbookPath: st.workbookPath,
        configured: st.configured,
        usingDefault: st.usingDefault,
        error: err.message || String(err)
      };
    }
  }

  function ensureSchema(ws, headerMap) {
    let changed = false;
    DATA_HEADERS.forEach((header, idx) => {
      const cell = ws.getCell(1, idx + 1);
      const existing = cell.value == null ? '' : String(cell.value).trim();
      // The original 18 columns are never moved or renamed. New demographic
      // fields are appended so existing client data remains in place.
      if (idx < 18 && existing !== header) {
        throw new Error('Workbook columns do not match the required Referral Follow-Up template.');
      }
      if (idx >= 18 && !existing) {
        cell.value = header;
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17345C' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        const widths = { 'Parent Name': 24, 'Phone': 18, 'Email': 30, 'Grade': 14, 'Referring Doctor': 24, 'Office Name': 28, 'Referring Doctor Phone': 20, 'Amblyopia/Strabismus': 22 };
        ws.getColumn(idx + 1).width = widths[header] || 20;
        headerMap[header] = idx + 1;
        changed = true;
      } else if (idx >= 18 && existing !== header) {
        throw new Error('Workbook columns do not match the required Referral Follow-Up template.');
      } else {
        headerMap[header] = idx + 1;
      }
    });
    const auditMig = ensureColumnsOnRow(ws, 1, headerMap, REFERRAL_AUDIT_COLUMNS, {
      minLastCol: DATA_HEADERS.length,
      styleCol: 1,
      fallbackStyle: {
        font: { bold: true, color: { argb: 'FFFFFFFF' } },
        fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17345C' } },
        alignment: { vertical: 'middle', horizontal: 'center', wrapText: true }
      }
    });
    if (auditMig.changed) changed = true;
    if (changed) ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: Math.max(ws.rowCount, 2), column: Math.max(DATA_HEADERS.length, auditMig.lastCol) } };
    return changed;
  }

  async function loadWorkbook({ forWrite = false } = {}) {
    const st = paths.referralWorkbookState();
    if (!st.configured && st.missingWorkbook) {
      await paths.ensureDataFiles();
    }
    if (st.configured && st.missingWorkbook) {
      throw new Error(`The selected Referral Follow-Up Excel workbook could not be found: ${st.workbookPath}. Choose another file or switch back to the built-in workbook in Settings.`);
    }
    const filePath = st.workbookPath;
    const fileHash = WorkbookIO.fileSha256(filePath);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    const ws = wb.getWorksheet('Referrals');
    if (!ws) throw new Error("The workbook does not contain a 'Referrals' worksheet.");
    const headers = DATA_HEADERS.map((_, i) => ws.getCell(1, i + 1).value);
    const check = WorkbookSettings.validateReferralHeaders(headers, DATA_HEADERS);
    if (!check.ok) {
      throw new Error('Workbook columns do not match the required Referral Follow-Up template.');
    }
    const headerMap = buildReferralHeaderMap(ws);
    if (forWrite) {
      const migrated = ensureSchema(ws, headerMap);
      if (migrated) {
        const guide = wb.getWorksheet('Field Guide');
        if (guide) {
          const existing = new Set();
          for (let r = 2; r <= guide.rowCount; r++) existing.add(String(guide.getCell(r, 1).value || '').trim());
          const guideRows = [
            ['Parent Name', 'Text'], ['Phone', 'Text'], ['Email', 'Text'], ['Grade', 'Text'],
            ['Referring Doctor', 'Text'], ['Office Name', 'Text'], ['Referring Doctor Phone', 'Text / phone number'],
            ['Amblyopia/Strabismus', 'Text (Yes/No)'],
            ...REFERRAL_AUDIT_COLUMNS.map((c) => [c.label, c.label.endsWith('At') ? 'Audit Timestamp' : 'Audit User'])
          ];
          for (const [field, type] of guideRows) {
            if (!existing.has(field)) guide.addRow([field, type]);
          }
        }
      }
    }
    return { wb, ws, headerMap, filePath, fileHash };
  }

  function rowToRecord(row, fileHash = '', headerMap = null) {
    const rec = {};
    DATA_HEADERS.forEach((h, i) => {
      let v = row.getCell(i + 1).value;
      if (v && typeof v === 'object' && v.text) v = v.text;
      if (DATE_FIELDS.has(h)) v = serializeDate(v, false);
      if (DATETIME_FIELDS.has(h)) v = serializeDate(v, true);
      rec[h] = v ?? '';
    });
    for (const colDef of REFERRAL_AUDIT_COLUMNS) {
      const c = headerMap && headerMap[colDef.label];
      rec[colDef.label] = c ? cleanHeaderLabel(row.getCell(c).value) : '';
    }
    rec._row = row.number;
    rec._status = deriveStatus(rec);
    rec._next_attempt = nextAttempt(rec);
    const referralFiles = parseReferralFiles(rec['Referral PDF']);
    rec._pdf_files = referralFiles.map((name, index) => ({ name, index, exists: fs.existsSync(path.join(paths.referralsDir(), path.basename(name))) }));
    rec._pdf_exists = rec._pdf_files.some(x => x.exists);
    rec._fileHash = fileHash;
    rec._recordHash = WorkbookIO.computeRecordHash(rec);
    rec._identity = {
      patientName: rec['Patient Name'] || '',
      dob: rec['DOB'] || '',
      date: rec['Date'] || ''
    };
    return rec;
  }

  function allRecords(ws, fileHash = '', headerMap = null) {
    const map = headerMap || buildReferralHeaderMap(ws);
    const out = [];
    for (let r = 2; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      if (!hasValue(row.getCell(2).value)) continue;
      out.push(rowToRecord(row, fileHash, map));
    }
    return out;
  }

  function firstAvailableRow(ws) {
    for (let r = 2; r <= Math.max(ws.rowCount, 2); r++) {
      if (!hasValue(ws.getCell(r, 2).value)) return r;
    }
    return ws.rowCount + 1;
  }

  function writeRecord(ws, rowNumber, data) {
    const row = ws.getRow(rowNumber);
    DATA_HEADERS.forEach((header, idx) => {
      if (SYSTEM_REFERRAL_HEADERS.has(header)) return;
      let value = data[header];
      if (DATE_FIELDS.has(header)) value = toExcelDate(value, false);
      else if (DATETIME_FIELDS.has(header)) value = toExcelDate(value, true);
      else if (header === 'Age') value = hasValue(value) ? Number(value) : null;
      else value = hasValue(value) ? String(value).trim() : null;
      const cell = row.getCell(idx + 1);
      cell.value = value;
      cell.alignment = { vertical: 'top', wrapText: true };
      cell.font = { name: 'Aptos', size: 10, color: { argb: 'FF0000FF' } };
      if (DATE_FIELDS.has(header)) cell.numFmt = 'mm/dd/yyyy';
      if (DATETIME_FIELDS.has(header)) cell.numFmt = 'mm/dd/yyyy h:mm AM/PM';
    });
    row.commit?.();
  }

  async function saveWorkbook(wb, opts = {}) {
    const target = opts.filePath || paths.workbookPath();
    await WorkbookIO.safeWriteWorkbook(target, wb, {
      backupFn: backupWorkbook,
      beforeHash: opts.beforeHash,
      expectedFileHash: opts.expectedFileHash,
      label: 'Referral Follow-Up workbook',
      verify: (checkWb) => {
        const checkWs = checkWb.getWorksheet('Referrals');
        if (!checkWs) throw new Error('Referral Follow-Up verification failed (missing Referrals sheet).');
      }
    });
  }

  const allowedReferralPdfSources = new Set();

  async function copyPdfForReferral(sourcePath, rowNumber, patientName, ordinal = 1) {
    if (!sourcePath) return '';
    if (typeof sourcePath !== 'string' || !sourcePath.trim()) throw new Error('Invalid referral PDF path.');
    const resolved = path.resolve(sourcePath);
    if (path.extname(resolved).toLowerCase() !== '.pdf') throw new Error('Referral document must be a PDF file.');
    if (!allowedReferralPdfSources.has(resolved)) throw new Error('Only PDF files chosen through the file picker can be attached.');
    const fd = await fsp.open(resolved, 'r');
    const buf = Buffer.alloc(5);
    await fd.read(buf, 0, 5, 0);
    await fd.close();
    if (buf.toString() !== '%PDF-') throw new Error('Referral document must be a valid PDF file.');
    await fsp.mkdir(paths.referralsDir(), { recursive: true });
    const stamp = new Date().toISOString().replace(/[-:T.Z]/g, '').slice(0, 17);
    const filename = `REF${String(rowNumber - 1).padStart(5, '0')}_${sanitizeName(patientName)}_${stamp}_${ordinal}.pdf`;
    const destPath = path.join(paths.referralsDir(), filename);
    await fsp.copyFile(resolved, destPath);
    const stat = await fsp.stat(destPath);
    if (!stat || stat.size < 5) throw new Error('Referral PDF copy verification failed.');
    return filename;
  }

  async function copyReferralPdfList(sourcePaths, rowNumber, patientName, existing = []) {
    const sources = Array.isArray(sourcePaths) ? sourcePaths.filter(Boolean) : [];
    if (existing.length + sources.length > 3) throw new Error('A referral can have a maximum of 3 PDF files.');
    const files = [...existing];
    for (let i = 0; i < sources.length; i++) {
      files.push(await copyPdfForReferral(sources[i], rowNumber, patientName, files.length + 1));
    }
    return files;
  }

  async function recycleReferralSources(sourcePaths) {
    const warnings = [];
    const sources = Array.isArray(sourcePaths) ? sourcePaths.filter(Boolean) : [];
    const destDir = path.resolve(paths.referralsDir());
    for (const sourcePath of sources) {
      try {
        if (typeof sourcePath !== 'string' || !sourcePath.trim()) continue;
        const resolved = path.resolve(sourcePath);
        if (path.extname(resolved).toLowerCase() !== '.pdf') continue;
        if (!allowedReferralPdfSources.has(resolved)) continue;
        allowedReferralPdfSources.delete(resolved);
        if (path.dirname(resolved) === destDir) continue;
        if (!fs.existsSync(resolved)) continue;
        try {
          await shell.trashItem(resolved);
        } catch {
          // Fallback to direct deletion below if Recycle Bin is unavailable for this path.
        }
        if (fs.existsSync(resolved)) {
          try {
            await fsp.unlink(resolved);
          } catch {
            await fsp.chmod(resolved, 0o666).catch(() => {});
            await fsp.unlink(resolved);
          }
        }
      } catch (err) {
        warnings.push(`Could not remove ${path.basename(sourcePath)} from its original location: ${err.message || err}`);
      }
    }
    return warnings;
  }

  async function markMatchingReferralScheduled(formData = {}) {
    return WorkbookIO.withFileLock(paths.workbookPath(), async () => {
      const { wb, ws, filePath, fileHash } = await loadWorkbook({ forWrite: false });
      const statusCol = DATA_HEADERS.indexOf('Booking Status') + 1;
      const records = allRecords(ws, fileHash);
      const match = WorkbookIO.findMatchingReferral(records, formData);

      if (!match.matched) {
        return {
          updated: false,
          rowNumber: null,
          conflict: !!match.conflict,
          ambiguous: !!match.ambiguous,
          reason: match.reason || 'no-match'
        };
      }

      const matchedRow = match.matched._row;
      const currentVal = String(ws.getCell(matchedRow, statusCol).value || '').trim();
      if (currentVal.toLowerCase() !== 'scheduled') {
        ws.getCell(matchedRow, statusCol).value = 'Scheduled';
        await saveWorkbook(wb, { filePath, beforeHash: fileHash });
      }
      return { updated: true, rowNumber: matchedRow, conflict: false, ambiguous: false };
    });
  }

  function assertReferralRow(ws, rowNumber, fileHash, guard, headerMap = null) {
    const r = Number(rowNumber);
    if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || !hasValue(ws.getCell(r, 2).value)) {
      throw new Error('Referral not found.');
    }
    const current = rowToRecord(ws.getRow(r), fileHash, headerMap || buildReferralHeaderMap(ws));
    WorkbookIO.assertExpectedRow({
      rowNumber: r,
      currentRecord: current,
      currentFileHash: fileHash,
      guard,
      entityLabel: 'referral'
    });
    return { r, current };
  }

  ipcMain.handle('referrals:info', async () => referralWorkbookInfo());
  ipcMain.handle('referrals:choose-workbook', () => queueWrite(async () => {
    const result = await dialog.showOpenDialog(getMainWindow(), { title: 'Select Referral Follow-Up workbook', properties: ['openFile'], filters: [{ name: 'Excel Workbooks', extensions: ['xlsx'] }] });
    if (result.canceled || !result.filePaths[0]) return null;
    const filePath = result.filePaths[0];
    await analyzeReferralWorkbook(filePath);
    await WorkbookSettings.writeWorkbookSetting(paths.referralSettingsPath(), { workbookPath: filePath, connectedAt: new Date().toISOString() });
    return referralWorkbookInfo();
  }));
  ipcMain.handle('referrals:use-default', () => queueWrite(async () => {
    await WorkbookSettings.clearWorkbookSetting(paths.referralSettingsPath());
    await paths.ensureDataFiles();
    return referralWorkbookInfo();
  }));
  ipcMain.handle('referrals:open-workbook', async () => {
    const st = paths.referralWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureDataFiles();
    const filePath = paths.workbookPath();
    if (!fs.existsSync(filePath)) throw new Error('Referral Follow-Up Excel workbook was not found.');
    const result = await shell.openPath(filePath);
    if (result) throw new Error(result);
    return true;
  });

  ipcMain.handle('referrals:list', async () => {
    const { ws, headerMap, fileHash } = await loadWorkbook({ forWrite: false });
    return allRecords(ws, fileHash, headerMap);
  });

  ipcMain.handle('referrals:export-contacted-report', async () => {
    const { ws, headerMap, fileHash } = await loadWorkbook({ forWrite: false });
    const records = allRecords(ws, fileHash, headerMap).filter(r => hasValue(r['Call Referring Dr.']));
    if (!records.length) throw new Error('No patients have a Referring Doctor contact date yet.');
    const result = await dialog.showSaveDialog(getMainWindow(), {
      title: 'Save Referring Doctor Contact Report',
      defaultPath: path.join(paths.reportsDir(), `Referring_Doctor_Contact_Report_${new Date().toISOString().slice(0, 10)}.xlsx`),
      filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
    });
    if (result.canceled || !result.filePath) return null;
    const out = new ExcelJS.Workbook();
    const outWs = out.addWorksheet('Referring Dr Contacted');
    const headers = ['Referral Date', 'Patient Name', 'Age', 'DOB', 'Parent Name', 'Patient Phone', 'Patient Email', 'Grade', 'Concerns / Symptoms', 'Recommended Evaluation', 'Referring Doctor', 'Referring Doctor Phone', 'Office Name', '1st Contact', '1st Comment', '2nd Contact', '2nd Comment', '3rd Contact', '3rd Comment', 'Referring Dr Contacted Date', 'Current Status'];
    outWs.addRow(headers);
    outWs.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    outWs.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17345C' } };
    for (const r of records) {
      outWs.addRow([
        r['Date'] ? toExcelDate(r['Date'], false) : null,
        r['Patient Name'], r['Age'] || '', r['DOB'] ? toExcelDate(r['DOB'], false) : null,
        r['Parent Name'], r['Phone'], r['Email'], r['Grade'], r['Patient/Parent Concerns or Symptoms'], r['Recommended Evaluation'],
        r['Referring Doctor'], r['Referring Doctor Phone'], r['Office Name'],
        r['1st Contact - Date/Time'] ? toExcelDate(r['1st Contact - Date/Time'], true) : null, r['1st Contact - Comment'],
        r['2nd Contact - Date/Time'] ? toExcelDate(r['2nd Contact - Date/Time'], true) : null, r['2nd Contact - Comment'],
        r['3rd Contact - Date/Time'] ? toExcelDate(r['3rd Contact - Date/Time'], true) : null, r['3rd Contact - Comment'],
        r['Call Referring Dr.'] ? toExcelDate(r['Call Referring Dr.'], false) : null, r._status
      ]);
    }
    [1, 4, 20].forEach(c => { for (let r = 2; r <= outWs.rowCount; r++) if (outWs.getCell(r, c).value instanceof Date) outWs.getCell(r, c).numFmt = 'mm/dd/yyyy'; });
    [14, 16, 18].forEach(c => { for (let r = 2; r <= outWs.rowCount; r++) if (outWs.getCell(r, c).value instanceof Date) outWs.getCell(r, c).numFmt = 'mm/dd/yyyy h:mm AM/PM'; });
    const widths = [14, 24, 8, 14, 24, 18, 30, 12, 42, 22, 24, 20, 28, 22, 32, 22, 32, 22, 32, 20, 24];
    widths.forEach((w, i) => { outWs.getColumn(i + 1).width = w; });
    outWs.views = [{ state: 'frozen', ySplit: 1 }];
    outWs.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: headers.length } };
    await WorkbookIO.safeWriteWorkbook(result.filePath, out, { label: 'Referring Doctor Contact Report' });
    return result.filePath;
  });

  ipcMain.handle('referrals:get', async (_, rowNumber) => {
    const { ws, headerMap, fileHash } = await loadWorkbook({ forWrite: false });
    if (!Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > ws.rowCount) return null;
    const row = ws.getRow(rowNumber);
    if (!hasValue(row.getCell(2).value)) return null;
    return rowToRecord(row, fileHash, headerMap);
  });

  ipcMain.handle('referrals:create', async (_, data) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => WorkbookIO.withFileLock(paths.workbookPath(), async () => {
      if (!String(data['Patient Name'] || '').trim()) throw new Error('Patient Name is required.');
      const { wb, ws, headerMap, filePath, fileHash } = await loadWorkbook({ forWrite: true });
      const rowNumber = firstAvailableRow(ws);
      writeRecord(ws, rowNumber, data);
      if (Array.isArray(data._pdfSourcePaths) && data._pdfSourcePaths.length) {
        const files = await copyReferralPdfList(data._pdfSourcePaths, rowNumber, data['Patient Name']);
        ws.getCell(rowNumber, DATA_HEADERS.indexOf('Referral PDF') + 1).value = files.join('||');
        ws.getCell(rowNumber, DATA_HEADERS.indexOf('Referral PDF') + 1).font = { name: 'Aptos', size: 10, color: { argb: 'FF008000' } };
      }
      ws.getCell(rowNumber, DATA_HEADERS.indexOf('Booking Status') + 1).value = '';
      setReferralAuditPair(ws, headerMap, rowNumber, 'Created By', 'Created At', actor);
      const createdRec = rowToRecord(ws.getRow(rowNumber), fileHash, headerMap);
      applyReferralAuditTransitions(ws, headerMap, rowNumber, {}, createdRec, actor);
      await saveWorkbook(wb, { filePath, beforeHash: fileHash });
      const moveWarnings = await recycleReferralSources(data._pdfSourcePaths);
      return { rowNumber, moveWarnings };
    }));
  });

  ipcMain.handle('referrals:update', async (_, rowNumber, data, guardArg) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => WorkbookIO.withFileLock(paths.workbookPath(), async () => {
      const { wb, ws, headerMap, filePath, fileHash } = await loadWorkbook({ forWrite: true });
      const guard = WorkbookIO.normalizeGuard(guardArg, data);
      const { r, current } = assertReferralRow(ws, rowNumber, fileHash, guard, headerMap);
      writeRecord(ws, r, data);
      if (Array.isArray(data._pdfSourcePaths) && data._pdfSourcePaths.length) {
        const pdfCol = DATA_HEADERS.indexOf('Referral PDF') + 1;
        const existing = parseReferralFiles(ws.getCell(r, pdfCol).value);
        const files = await copyReferralPdfList(data._pdfSourcePaths, r, data['Patient Name'], existing);
        ws.getCell(r, pdfCol).value = files.join('||');
        ws.getCell(r, pdfCol).font = { name: 'Aptos', size: 10, color: { argb: 'FF008000' } };
      }
      const updatedRec = rowToRecord(ws.getRow(r), fileHash, headerMap);
      applyReferralAuditTransitions(ws, headerMap, r, current, updatedRec, actor);
      await saveWorkbook(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
      const moveWarnings = await recycleReferralSources(data._pdfSourcePaths);
      return { rowNumber: r, moveWarnings };
    }));
  });

  ipcMain.handle('referrals:attach-pdf', (_, rowNumber, pdfSourcePaths, guardArg) => queueWrite(() => WorkbookIO.withFileLock(paths.workbookPath(), async () => {
    const { wb, ws, headerMap, filePath, fileHash } = await loadWorkbook({ forWrite: true });
    const { r } = assertReferralRow(ws, rowNumber, fileHash, WorkbookIO.normalizeGuard(guardArg), headerMap);
    const sources = Array.isArray(pdfSourcePaths) ? pdfSourcePaths.filter(Boolean) : [];
    if (!sources.length) return { rowNumber: r, moveWarnings: [] };
    const patientName = String(ws.getCell(r, DATA_HEADERS.indexOf('Patient Name') + 1).value || 'patient').trim();
    const pdfCol = DATA_HEADERS.indexOf('Referral PDF') + 1;
    const existing = parseReferralFiles(ws.getCell(r, pdfCol).value);
    const files = await copyReferralPdfList(sources, r, patientName, existing);
    ws.getCell(r, pdfCol).value = files.join('||');
    ws.getCell(r, pdfCol).font = { name: 'Aptos', size: 10, color: { argb: 'FF008000' } };
    await saveWorkbook(wb, { filePath, beforeHash: fileHash, expectedFileHash: guardArg?.expectedFileHash });
    const moveWarnings = await recycleReferralSources(sources);
    return { rowNumber: r, files, moveWarnings };
  })));

  ipcMain.handle('referrals:add-contact', async (_, rowNumber, payload, guardArg) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => WorkbookIO.withFileLock(paths.workbookPath(), async () => {
      const attempt = Number(payload.attempt);
      if (![1, 2, 3].includes(attempt)) throw new Error('Invalid contact attempt.');
      if (!payload.contact_datetime) throw new Error('Contact date/time is required.');
      const { wb, ws, headerMap, filePath, fileHash } = await loadWorkbook({ forWrite: true });
      const guard = WorkbookIO.normalizeGuard(guardArg, payload);
      const { r, current } = assertReferralRow(ws, rowNumber, fileHash, guard, headerMap);
      const prefixes = { 1: '1st', 2: '2nd', 3: '3rd' };
      const prefix = prefixes[attempt];
      const dtCol = DATA_HEADERS.indexOf(`${prefix} Contact - Date/Time`) + 1;
      const commentCol = DATA_HEADERS.indexOf(`${prefix} Contact - Comment`) + 1;
      ws.getCell(r, dtCol).value = toExcelDate(payload.contact_datetime, true);
      ws.getCell(r, dtCol).numFmt = 'mm/dd/yyyy h:mm AM/PM';
      ws.getCell(r, commentCol).value = String(payload.comment || '').trim() || null;
      const updatedRec = rowToRecord(ws.getRow(r), fileHash, headerMap);
      applyReferralAuditTransitions(ws, headerMap, r, current, updatedRec, actor);
      await saveWorkbook(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
      return true;
    }));
  });

  ipcMain.handle('referrals:update-next-steps', async (_, rowNumber, payload, guardArg) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => WorkbookIO.withFileLock(paths.workbookPath(), async () => {
      const { wb, ws, headerMap, filePath, fileHash } = await loadWorkbook({ forWrite: true });
      const guard = WorkbookIO.normalizeGuard(guardArg, payload);
      const { r, current } = assertReferralRow(ws, rowNumber, fileHash, guard, headerMap);
      for (const h of ['Call Referring Dr.', 'Letter to Patient', 'Thank You Letter']) {
        const col = DATA_HEADERS.indexOf(h) + 1;
        ws.getCell(r, col).value = toExcelDate(payload[h], false);
        ws.getCell(r, col).numFmt = 'mm/dd/yyyy';
      }
      const reasonCol = DATA_HEADERS.indexOf('Reason for Not Booking') + 1;
      ws.getCell(r, reasonCol).value = String(payload['Reason for Not Booking'] || '').trim() || null;
      const updatedRec = rowToRecord(ws.getRow(r), fileHash, headerMap);
      applyReferralAuditTransitions(ws, headerMap, r, current, updatedRec, actor);
      await saveWorkbook(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
      return true;
    }));
  });

  ipcMain.handle('referrals:set-booking-status', (_, rowNumber, status, guardArg) => queueWrite(() => WorkbookIO.withFileLock(paths.workbookPath(), async () => {
    const { wb, ws, headerMap, filePath, fileHash } = await loadWorkbook({ forWrite: true });
    const guard = WorkbookIO.normalizeGuard(guardArg);
    const { r } = assertReferralRow(ws, rowNumber, fileHash, guard, headerMap);
    ws.getCell(r, DATA_HEADERS.indexOf('Booking Status') + 1).value = status === 'Scheduled' ? 'Scheduled' : '';
    await saveWorkbook(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
    return true;
  })));

  ipcMain.handle('referrals:delete', (_, rowNumber, guardArg) => queueWrite(() => WorkbookIO.withFileLock(paths.workbookPath(), async () => {
    const { wb, ws, headerMap, filePath, fileHash } = await loadWorkbook({ forWrite: true });
    const guard = WorkbookIO.normalizeGuard(guardArg);
    const { r } = assertReferralRow(ws, rowNumber, fileHash, guard, headerMap);
    ws.spliceRows(r, 1);
    await saveWorkbook(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
    return true;
  })));

  ipcMain.handle('pdf:choose', async () => {
    const result = await dialog.showOpenDialog(getMainWindow(), { properties: ['openFile', 'multiSelections'], filters: [{ name: 'PDF Documents', extensions: ['pdf'] }] });
    if (result.canceled) return [];
    const chosen = result.filePaths.slice(0, 3).map(p => path.resolve(p));
    for (const p of chosen) allowedReferralPdfSources.add(p);
    return chosen;
  });

  ipcMain.handle('pdf:open', async (_, rowNumber, fileIndex = 0) => {
    const { ws, headerMap, fileHash } = await loadWorkbook({ forWrite: false });
    const r = Number(rowNumber);
    if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || !hasValue(ws.getCell(r, 2).value)) {
      throw new Error('Referral not found.');
    }
    const rec = rowToRecord(ws.getRow(r), fileHash, headerMap);
    const files = parseReferralFiles(rec['Referral PDF']);
    const idx = Number(fileIndex);
    if (!Number.isInteger(idx) || idx < 0 || !files.length || !files[idx]) throw new Error('Referral PDF file was not found for this patient.');
    const referralsRoot = path.resolve(paths.referralsDir());
    const file = path.resolve(referralsRoot, path.basename(files[idx]));
    if (!file.startsWith(referralsRoot + path.sep) || path.extname(file).toLowerCase() !== '.pdf') {
      throw new Error('Referral PDF path is invalid.');
    }
    if (!fs.existsSync(file)) throw new Error('Referral PDF file was not found.');
    const result = await shell.openPath(file);
    if (result) throw new Error(result);
    return true;
  });

  return { markMatchingReferralScheduled };
}

module.exports = { registerReferralsBackend, DATA_HEADERS, REFERRAL_AUDIT_COLUMNS };
