'use strict';

const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const WorkbookSettings = require('../workbook-settings');
const WorkbookIO = require('../workbook-io');
const CancellationFlow = require('../v224-workflows');
const { resolveAuditActor } = require('./audit-user');
const {
  normalizeHeader,
  hasValue,
  excelCellValue,
  analyzeWorkbookByFieldAliases,
  toExcelDate,
  initialPlainValue,
  sanitizeName,
  createWorkbookBackup
} = require('./excel-helpers');

const CANCELLATION_FIELDS = [
  { key: 'patientName', label: 'Patient Name', aliases: ['patient name', 'patient'] },
  { key: 'age', label: 'Age', aliases: ['age'] },
  { key: 'referralSource', label: 'Referral Source', aliases: ['referral source', 'referred by', 'referrer'] },
  { key: 'examType', label: 'Exam Type', aliases: ['exam type', 'appointment type'] },
  { key: 'originalAppointmentDate', label: 'Original Appointment Date', aliases: ['original appointment date', 'appointment date', 'original exam date'] },
  { key: 'cancellationDate', label: 'Cancellation / No-Show Date', aliases: ['cancellation / no-show date', 'cancellation date', 'no-show date', 'cancel date'] },
  { key: 'eventType', label: 'Event Type', aliases: ['event type', 'cancellation type', 'cancel / no-show', 'cancel/no-show'] },
  { key: 'cancellationReason', label: 'Cancellation Reason', aliases: ['cancellation reason', 'reason for cancellation', 'reason'] },
  { key: 'secondOccurrence', label: 'Second Cancellation / No-Show?', aliases: ['second cancellation / no-show?', 'second cancellation / no-show', 'second occurrence?', 'second occurrence'] },
  { key: 'rescheduled', label: 'Rescheduled?', aliases: ['rescheduled?', 'rescheduled'] },
  { key: 'newAppointmentDate', label: 'New Appointment Date', aliases: ['new appointment date', 'rescheduled date', 'new exam date'] },
  { key: 'followUpStatus', label: 'Follow-Up Status', aliases: ['follow-up status', 'follow up status', 'status'] },
  { key: 'lastFollowUpDate', label: 'Last Follow-Up Date', aliases: ['last follow-up date', 'last follow up date', 'follow-up date', 'follow up date'] },
  { key: 'followUpNotes', label: 'Follow-Up Notes', aliases: ['follow-up notes', 'follow up notes', 'notes'] },
  { key: 'attempt1At', label: '1st Contact - Date/Time', aliases: ['1st contact - date/time'] },
  { key: 'attempt1Comment', label: '1st Contact - Comment', aliases: ['1st contact - comment'] },
  { key: 'attempt2At', label: '2nd Contact - Date/Time', aliases: ['2nd contact - date/time'] },
  { key: 'attempt2Comment', label: '2nd Contact - Comment', aliases: ['2nd contact - comment'] },
  { key: 'attempt3At', label: '3rd Contact - Date/Time', aliases: ['3rd contact - date/time'] },
  { key: 'attempt3Comment', label: '3rd Contact - Comment', aliases: ['3rd contact - comment'] },
  { key: 'closureReason', label: 'Closure Reason', aliases: ['closure reason'] },
  { key: 'closedAt', label: 'Closed At', aliases: ['closed at'] },
  { key: 'createdBy', label: 'Created By', aliases: ['created by'], audit: true },
  { key: 'createdAt', label: 'Created At', aliases: ['created at'], audit: true },
  { key: 'attempt1By', label: '1st Contact By', aliases: ['1st contact by'], audit: true },
  { key: 'attempt1RecordedAt', label: '1st Contact Recorded At', aliases: ['1st contact recorded at'], audit: true },
  { key: 'attempt2By', label: '2nd Contact By', aliases: ['2nd contact by'], audit: true },
  { key: 'attempt2RecordedAt', label: '2nd Contact Recorded At', aliases: ['2nd contact recorded at'], audit: true },
  { key: 'attempt3By', label: '3rd Contact By', aliases: ['3rd contact by'], audit: true },
  { key: 'attempt3RecordedAt', label: '3rd Contact Recorded At', aliases: ['3rd contact recorded at'], audit: true },
  { key: 'willNotRescheduleBy', label: 'Will Not Reschedule By', aliases: ['will not reschedule by'], audit: true },
  { key: 'willNotRescheduleAt', label: 'Will Not Reschedule At', aliases: ['will not reschedule at'], audit: true }
];
const CANCELLATION_DATE_KEYS = new Set(['originalAppointmentDate', 'cancellationDate', 'newAppointmentDate', 'lastFollowUpDate']);
const CANCELLATION_NEW_FIELDS = CANCELLATION_FIELDS.slice(14);
const CANCELLATION_AUDIT_KEYS = new Set(CANCELLATION_FIELDS.filter(f => f.audit).map(f => f.key));

function registerCancellationsBackend({ ipcMain, dialog, shell, getMainWindow, paths, queueWrite, userSession }) {
  function getCancellationSettings() { return WorkbookSettings.readWorkbookSetting(paths.cancellationSettingsPath()); }
  async function saveCancellationSettings(settings) { await WorkbookSettings.writeWorkbookSetting(paths.cancellationSettingsPath(), settings); }
  async function analyzeCancellationWorkbook(filePath) { return analyzeWorkbookByFieldAliases(filePath, CANCELLATION_FIELDS); }

  function currentCancellationWorkbookPath() {
    const settings = getCancellationSettings();
    if (settings?.workbookPath && fs.existsSync(settings.workbookPath)) return settings.workbookPath;
    return paths.cancellationSimulationPath();
  }
  async function cancellationWorkbookInfo() {
    const settings = getCancellationSettings();
    const workbook = currentCancellationWorkbookPath();
    const analysis = await analyzeCancellationWorkbook(workbook);
    return {
      workbookPath: workbook,
      usingSimulation: path.resolve(workbook) === path.resolve(paths.cancellationSimulationPath()),
      analysis,
      configured: !!settings?.workbookPath
    };
  }
  async function backupCancellationWorkbook(filePath) {
    const base = sanitizeName(path.basename(filePath, path.extname(filePath)));
    return createWorkbookBackup(filePath, paths.cancellationBackupsDir(), base);
  }
  function cancellationState(rec) {
    return CancellationFlow.cancellationState(rec);
  }
  function cancellationRowToRecord(ws, analysis, r, fileHash = '') {
    const rec = { _row: r };
    for (const f of CANCELLATION_FIELDS) {
      const col = analysis.mapping[f.key];
      rec[f.key] = col ? initialPlainValue(ws.getRow(r).getCell(col).value, CANCELLATION_DATE_KEYS.has(f.key)) : '';
    }
    rec._state = cancellationState(rec);
    rec._fileHash = fileHash;
    rec._recordHash = WorkbookIO.computeRecordHash(rec);
    rec._identity = {
      patientName: rec.patientName || '',
      cancellationDate: rec.cancellationDate || '',
      originalAppointmentDate: rec.originalAppointmentDate || ''
    };
    return rec;
  }

  // Append-only schema migration. Never reorder, remove, or populate historical records.
  // Always back up the original file and validate the completed Excel before replacing it.
  async function migrateCancellationWorkbook(filePath) {
    return WorkbookIO.withFileLock(filePath, async () => {
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const analysis = await analyzeCancellationWorkbook(filePath);
      if (!analysis.mapping.patientName || analysis.score < 14) {
        throw new Error('The selected cancellation workbook does not match the existing 14-column format. No migration was performed.');
      }
      const missing = CANCELLATION_NEW_FIELDS.filter(f => !analysis.mapping[f.key]);
      if (!missing.length) return { changed: false, added: [] };
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet(analysis.worksheet);
      let c = Math.max(ws.columnCount, ...analysis.headers.map(h => h.col), 0);
      for (const field of missing) {
        c += 1;
        const cell = ws.getRow(analysis.headerRow).getCell(c);
        cell.value = field.label;
        const sample = ws.getRow(analysis.headerRow).getCell(analysis.mapping.followUpNotes || 1);
        if (sample.style) cell.style = JSON.parse(JSON.stringify(sample.style));
        ws.getColumn(c).width = field.key.endsWith('Comment') ? 45 : 24;
      }
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupCancellationWorkbook(filePath),
        beforeHash,
        label: 'cancellations workbook',
        verify: async (checkWb) => {
          const checkWs = checkWb.getWorksheet(analysis.worksheet);
          if (!checkWs) throw new Error('Migration verification failed: missing worksheet.');
          const present = new Set();
          for (let col = 1; col <= checkWs.columnCount; col++) {
            let raw = checkWs.getRow(analysis.headerRow).getCell(col).value;
            if (raw && typeof raw === 'object' && raw.text) raw = raw.text;
            present.add(normalizeHeader(raw));
          }
          const absent = CANCELLATION_FIELDS.filter(f => !f.aliases.some(a => present.has(normalizeHeader(a))));
          if (absent.length) throw new Error('Migration verification failed: ' + absent.map(f => f.label).join(', '));
        }
      });
      return { changed: true, added: missing.map(f => f.label) };
    });
  }

  async function ensureCancellationWorkbookSchema(filePath) {
    return migrateCancellationWorkbook(filePath);
  }

  async function listCancellationTracking() {
    const filePath = currentCancellationWorkbookPath();
    const fileHash = WorkbookIO.fileSha256(filePath);
    const analysis = await analyzeCancellationWorkbook(filePath);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    const ws = wb.getWorksheet(analysis.worksheet);
    const out = [];
    for (let r = analysis.headerRow + 1; r <= ws.rowCount; r++) {
      const patientCol = analysis.mapping.patientName;
      if (!patientCol) break;
      if (!hasValue(ws.getRow(r).getCell(patientCol).value)) continue;
      out.push(cancellationRowToRecord(ws, analysis, r, fileHash));
    }
    return { records: out, workbookPath: filePath, worksheet: analysis.worksheet, headerRow: analysis.headerRow, fileHash };
  }

  async function getCancellationRecord(rowNumber) {
    const result = await listCancellationTracking();
    return result.records.find(r => r._row === Number(rowNumber)) || null;
  }

  function ensureCancellationSchema(analysis) {
    const missing = CANCELLATION_FIELDS.filter(f => !analysis.mapping[f.key]).map(f => f.label);
    if (missing.length) throw new Error(`The selected spreadsheet is missing required columns: ${missing.join(', ')}.`);
  }

  function writeCancellationFields(row, analysis, data) {
    for (const f of CANCELLATION_FIELDS) {
      const cell = row.getCell(analysis.mapping[f.key]);
      let value = data[f.key];
      if (CANCELLATION_DATE_KEYS.has(f.key) && value) {
        value = toExcelDate(value, false);
        cell.numFmt = 'mm/dd/yyyy';
      } else if (f.key === 'age' && hasValue(value)) {
        value = Number(value);
      } else {
        value = excelCellValue(value);
      }
      cell.value = value;
    }
  }

  async function appendCancellation(data, actorArg) {
    const actor = resolveAuditActor(userSession, actorArg);
    const filePath = currentCancellationWorkbookPath();
    return WorkbookIO.withFileLock(filePath, async () => {
      await ensureCancellationWorkbookSchema(filePath);
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const analysis = await analyzeCancellationWorkbook(filePath);
      ensureCancellationSchema(analysis);
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet(analysis.worksheet);
      const patientCol = analysis.mapping.patientName;
      let lastUsed = analysis.headerRow;
      for (let r = analysis.headerRow + 1; r <= Math.max(ws.rowCount, analysis.headerRow + 1); r++) {
        if (hasValue(ws.getRow(r).getCell(patientCol).value)) lastUsed = r;
      }
      const target = lastUsed + 1;
      const sourceRow = target > analysis.headerRow + 1 ? ws.getRow(target - 1) : null;
      const row = ws.getRow(target);
      if (sourceRow) {
        for (let c = 1; c <= ws.columnCount; c++) {
          try {
            row.getCell(c).style = JSON.parse(JSON.stringify(sourceRow.getCell(c).style || {}));
            row.getCell(c).numFmt = sourceRow.getCell(c).numFmt;
          } catch {}
        }
        row.height = sourceRow.height;
      }
      const cleanData = { ...(data || {}) };
      for (const k of CANCELLATION_AUDIT_KEYS) delete cleanData[k];
      if (actor.user) {
        cleanData.createdBy = actor.user;
        cleanData.createdAt = actor.at;
        for (const n of [1, 2, 3]) {
          if (hasValue(cleanData[`attempt${n}At`]) || hasValue(cleanData[`attempt${n}Comment`])) {
            cleanData[`attempt${n}By`] = actor.user;
            cleanData[`attempt${n}RecordedAt`] = actor.at;
          }
        }
        const statusNorm = normalizeHeader(cleanData.followUpStatus || cleanData.status || '');
        const reasonNorm = normalizeHeader(cleanData.closureReason || '');
        if (['will not reschedule', 'closed / not interested', 'not interested'].includes(statusNorm) || reasonNorm === 'will not reschedule') {
          cleanData.willNotRescheduleBy = actor.user;
          cleanData.willNotRescheduleAt = actor.at;
        }
      }
      writeCancellationFields(row, analysis, cleanData);
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupCancellationWorkbook(filePath),
        beforeHash,
        label: 'cancellations workbook',
        verify: (checkWb) => { if (!checkWb.getWorksheet(analysis.worksheet)) throw new Error('Cancellations verification failed.'); }
      });
      return { rowNumber: target, workbookPath: filePath, worksheet: analysis.worksheet };
    });
  }

  async function updateCancellation(rowNumber, data, guardArg, actorArg) {
    const actor = resolveAuditActor(userSession, actorArg);
    const filePath = currentCancellationWorkbookPath();
    return WorkbookIO.withFileLock(filePath, async () => {
      const guard = WorkbookIO.normalizeGuard(guardArg, data);
      const preMigrationHash = WorkbookIO.fileSha256(filePath);
      if (guard?.expectedFileHash && preMigrationHash && preMigrationHash !== guard.expectedFileHash) {
        throw Object.assign(new Error('The cancellations workbook was modified externally or in another session since it was loaded. Refresh and review before saving.'), { code: 'WORKBOOK_CONFLICT' });
      }
      const migration = await ensureCancellationWorkbookSchema(filePath);
      const effectiveExpectedHash = migration.changed ? '' : (guard?.expectedFileHash || '');
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const analysis = await analyzeCancellationWorkbook(filePath);
      ensureCancellationSchema(analysis);
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet(analysis.worksheet);
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r <= analysis.headerRow || r > ws.rowCount || !hasValue(ws.getRow(r).getCell(analysis.mapping.patientName).value)) {
        throw new Error('Cancellation row was not found.');
      }
      const original = cancellationRowToRecord(ws, analysis, r, beforeHash);
      WorkbookIO.assertExpectedRow({
        rowNumber: r,
        currentRecord: original,
        currentFileHash: beforeHash,
        guard: guard ? { ...guard, expectedFileHash: effectiveExpectedHash } : null,
        entityLabel: 'cancellation record'
      });
      const cleanPatch = { ...(data || {}) };
      for (const k of CANCELLATION_AUDIT_KEYS) delete cleanPatch[k];
      const merged = { ...original, ...cleanPatch };

      const explicitStatus = normalizeHeader(cleanPatch.followUpStatus || cleanPatch.status || '');
      const explicitReason = normalizeHeader(cleanPatch.closureReason || '');
      const explicitResched = normalizeHeader(cleanPatch.rescheduled || '');

      if (explicitStatus === 'rescheduled' || explicitReason === 'rescheduled' || explicitResched === 'yes') {
        merged.followUpStatus = 'Rescheduled';
        merged.rescheduled = 'YES';
        merged.closureReason = 'Rescheduled';
        merged.closedAt = cleanPatch.closedAt || original.closedAt || new Date().toISOString();
        if (cleanPatch.newAppointmentDate !== undefined) merged.newAppointmentDate = cleanPatch.newAppointmentDate;
      } else if (['will not reschedule', 'closed / not interested', 'not interested'].includes(explicitStatus) || explicitReason === 'will not reschedule') {
        merged.followUpStatus = 'Will Not Reschedule';
        merged.rescheduled = 'NO';
        merged.closureReason = 'Will Not Reschedule';
        merged.closedAt = cleanPatch.closedAt || original.closedAt || new Date().toISOString();
      } else if (explicitStatus === 'no answer after 3 attempts' || explicitReason === 'no answer after 3 attempts') {
        merged.followUpStatus = 'No Answer After 3 Attempts';
        merged.rescheduled = 'NO';
        merged.closureReason = 'No Answer After 3 Attempts';
        merged.closedAt = cleanPatch.closedAt || original.closedAt || new Date().toISOString();
      } else if (['follow-up', 'follow up', 'needs follow-up', 'needs follow up', 'reopen', 'reopened'].includes(explicitStatus) || explicitReason === 'follow-up') {
        merged.followUpStatus = 'Follow-up';
        merged.rescheduled = 'NO';
        merged.closureReason = '';
        merged.closedAt = '';
      } else {
        if (normalizeHeader(merged.rescheduled) === 'yes' || normalizeHeader(merged.followUpStatus) === 'rescheduled') {
          merged.followUpStatus = 'Rescheduled';
          merged.rescheduled = 'YES';
          merged.closureReason = 'Rescheduled';
          merged.closedAt = merged.closedAt || new Date().toISOString();
        } else if (['will not reschedule', 'closed / not interested'].includes(normalizeHeader(merged.followUpStatus))) {
          merged.followUpStatus = 'Will Not Reschedule';
          merged.rescheduled = 'NO';
          merged.closureReason = 'Will Not Reschedule';
          merged.closedAt = merged.closedAt || new Date().toISOString();
        } else if (normalizeHeader(merged.followUpStatus) === 'no answer after 3 attempts') {
          merged.followUpStatus = 'No Answer After 3 Attempts';
          merged.rescheduled = 'NO';
          merged.closureReason = 'No Answer After 3 Attempts';
          merged.closedAt = merged.closedAt || new Date().toISOString();
        }
      }

      if (cleanPatch.attempt1At !== undefined || cleanPatch.attempt2At !== undefined || cleanPatch.attempt3At !== undefined) {
        const latest = String(merged.attempt3At || merged.attempt2At || merged.attempt1At || '').trim();
        if (latest) {
          merged.lastFollowUpDate = latest.slice(0, 10);
        }
      }

      // Track contact attempt changes and Will Not Reschedule transition only when actually changed.
      for (const n of [1, 2, 3]) {
        const prevAt = String(original[`attempt${n}At`] || '').trim();
        const nextAt = String(merged[`attempt${n}At`] || '').trim();
        const prevCm = String(original[`attempt${n}Comment`] || '').trim();
        const nextCm = String(merged[`attempt${n}Comment`] || '').trim();
        if (!nextAt && !nextCm) {
          if (prevAt || prevCm) {
            merged[`attempt${n}By`] = '';
            merged[`attempt${n}RecordedAt`] = '';
          }
        } else if (nextAt !== prevAt || nextCm !== prevCm) {
          if (actor.user) {
            merged[`attempt${n}By`] = actor.user;
            merged[`attempt${n}RecordedAt`] = actor.at;
          }
        }
      }
      const wasWillNot = ['will not reschedule', 'closed / not interested'].includes(normalizeHeader(original.followUpStatus))
        || normalizeHeader(original.closureReason) === 'will not reschedule';
      const nowWillNot = normalizeHeader(merged.followUpStatus) === 'will not reschedule'
        || normalizeHeader(merged.closureReason) === 'will not reschedule';
      if (!wasWillNot && nowWillNot && actor.user) {
        merged.willNotRescheduleBy = actor.user;
        merged.willNotRescheduleAt = actor.at;
      }

      writeCancellationFields(ws.getRow(r), analysis, merged);
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupCancellationWorkbook(filePath),
        beforeHash,
        expectedFileHash: effectiveExpectedHash,
        label: 'cancellations workbook',
        verify: (checkWb) => { if (!checkWb.getWorksheet(analysis.worksheet)) throw new Error('Cancellations verification failed.'); }
      });
      return { rowNumber: r, workbookPath: filePath, worksheet: analysis.worksheet };
    });
  }

  async function addCancellationAttempt(rowNumber, payload, guardArg, actorArg) {
    const actor = resolveAuditActor(userSession, actorArg);
    const filePath = currentCancellationWorkbookPath();
    return WorkbookIO.withFileLock(filePath, async () => {
      const guard = WorkbookIO.normalizeGuard(guardArg, payload);
      const record = await getCancellationRecord(rowNumber);
      if (!record) throw new Error('Cancellation record not found.');
      WorkbookIO.assertExpectedRow({ rowNumber: Number(rowNumber), currentRecord: record, currentFileHash: record._fileHash, guard, entityLabel: 'cancellation record' });
      if (CancellationFlow.isCancellationClosed(record)) throw new Error('This follow-up is already closed.');
      const attempt = CancellationFlow.nextCancellationAttempt(record);
      if (!attempt) throw new Error('All three attempts have been recorded.');
      const datetime = String(payload.contact_datetime || '').trim();
      if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(datetime) || Number.isNaN(Date.parse(datetime))) {
        throw new Error('Please enter a valid contact date and time.');
      }
      const patch = {
        ['attempt' + attempt + 'At']: datetime,
        ['attempt' + attempt + 'Comment']: String(payload.comment || '').trim(),
        lastFollowUpDate: datetime.slice(0, 10)
      };
      if (attempt === 3) {
        patch.followUpStatus = 'No Answer After 3 Attempts';
        patch.closureReason = 'No Answer After 3 Attempts';
        patch.closedAt = new Date().toISOString();
      } else {
        patch.followUpStatus = 'Awaiting ' + (attempt + 1) + (attempt === 1 ? 'nd' : 'rd') + ' Contact';
      }
      return updateCancellation(rowNumber, patch, guard, actor);
    });
  }

  async function deleteCancellation(rowNumber, guardArg) {
    const filePath = currentCancellationWorkbookPath();
    return WorkbookIO.withFileLock(filePath, async () => {
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const analysis = await analyzeCancellationWorkbook(filePath);
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet(analysis.worksheet);
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r <= analysis.headerRow || r > ws.rowCount) throw new Error('Cancellation row was not found.');
      const patientName = initialPlainValue(ws.getRow(r).getCell(analysis.mapping.patientName).value);
      if (!patientName) throw new Error('Cancellation row was not found.');
      const guard = WorkbookIO.normalizeGuard(guardArg);
      const currentRec = cancellationRowToRecord(ws, analysis, r, beforeHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: currentRec, currentFileHash: beforeHash, guard, entityLabel: 'cancellation record' });
      ws.spliceRows(r, 1);
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupCancellationWorkbook(filePath),
        beforeHash,
        expectedFileHash: guard?.expectedFileHash,
        label: 'cancellations workbook',
        verify: (checkWb) => { if (!checkWb.getWorksheet(analysis.worksheet)) throw new Error('Cancellations verification failed.'); }
      });
      return { deleted: true, patientName };
    });
  }

  const allowedCancellationWorkbooks = new Set();

  ipcMain.handle('cancellations:info', async () => cancellationWorkbookInfo());
  ipcMain.handle('cancellations:choose-workbook', async () => {
    const result = await dialog.showOpenDialog(getMainWindow(), { properties: ['openFile'], filters: [{ name: 'Excel Workbooks', extensions: ['xlsx'] }] });
    if (result.canceled || !result.filePaths[0]) return null;
    const filePath = path.resolve(result.filePaths[0]);
    allowedCancellationWorkbooks.add(filePath);
    return { filePath, analysis: await analyzeCancellationWorkbook(filePath) };
  });
  ipcMain.handle('cancellations:connect-workbook', async (_, filePath) => {
    if (!filePath || typeof filePath !== 'string' || !filePath.trim()) throw new Error('Invalid workbook path.');
    const resolved = path.resolve(filePath);
    if (path.extname(resolved).toLowerCase() !== '.xlsx') throw new Error('Only .xlsx Excel workbooks can be connected.');
    if (!allowedCancellationWorkbooks.has(resolved)) throw new Error('Select the workbook through the file picker before connecting it.');
    if (!fs.existsSync(resolved) || !fs.statSync(resolved).isFile()) throw new Error('Selected Excel workbook was not found.');
    const analysis = await analyzeCancellationWorkbook(resolved);
    if (!analysis.mapping.patientName || analysis.score < 14) {
      throw new Error('The selected cancellation workbook does not match the required 14-column format.');
    }
    await saveCancellationSettings({ workbookPath: resolved, worksheet: analysis.worksheet, headerRow: analysis.headerRow, connectedAt: new Date().toISOString() });
    return cancellationWorkbookInfo();
  });
  ipcMain.handle('cancellations:use-simulation', async () => {
    await WorkbookSettings.clearWorkbookSetting(paths.cancellationSettingsPath());
    return cancellationWorkbookInfo();
  });
  ipcMain.handle('cancellations:open-workbook', async () => {
    const filePath = currentCancellationWorkbookPath();
    if (!fs.existsSync(filePath)) throw new Error('Exam Cancelations Excel workbook was not found.');
    const result = await shell.openPath(filePath);
    if (result) throw new Error(result);
    return true;
  });
  ipcMain.handle('cancellations:list', async () => listCancellationTracking());
  ipcMain.handle('cancellations:get', async (_, rowNumber) => getCancellationRecord(rowNumber));
  ipcMain.handle('cancellations:create', async (_, data) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => appendCancellation(data, actor));
  });
  ipcMain.handle('cancellations:update', async (_, rowNumber, data, guardArg) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => updateCancellation(rowNumber, data, guardArg, actor));
  });
  ipcMain.handle('cancellations:add-contact', async (_, rowNumber, payload, guardArg) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => addCancellationAttempt(rowNumber, payload, guardArg, actor));
  });
  ipcMain.handle('cancellations:delete', (_, rowNumber, guardArg) => queueWrite(() => deleteCancellation(rowNumber, guardArg)));
}

module.exports = { registerCancellationsBackend, CANCELLATION_FIELDS };
