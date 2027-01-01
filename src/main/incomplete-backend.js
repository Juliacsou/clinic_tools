'use strict';

const fs = require('fs');
const ExcelJS = require('exceljs');
const WorkbookSettings = require('../workbook-settings');
const WorkbookIO = require('../workbook-io');
const { resolveAuditActor, ensureColumnsOnRow } = require('./audit-user');
const {
  normalizeHeader,
  hasValue,
  toExcelDate,
  initialPlainValue,
  isAmblyopiaStrabismus,
  createWorkbookBackup
} = require('./excel-helpers');

const INCOMPLETE_FOLLOWUP_HEADER = 'Follow-Up Notes';
const INCOMPLETE_AMBLYOPIA_HEADER = 'Amblyopia/Strabismus';
const INCOMPLETE_HEADERS = [
  'Date', 'Patient Name', 'Age', 'DOB', 'Parent Name', 'Phone', 'Email', 'Grade',
  'Referral Source', 'Amblyopia/Strabismus', 'Status', 'Comments', 'Last Updated', 'Form Data JSON'
];
const INCOMPLETE_AUDIT_COLUMNS = [
  { key: 'createdBy', label: 'Created By', width: 16 },
  { key: 'createdAt', label: 'Created At', width: 20 },
  { key: 'willNotScheduleBy', label: 'Will Not Schedule By', width: 20 },
  { key: 'willNotScheduleAt', label: 'Will Not Schedule At', width: 20 },
  { key: 'scheduledBy', label: 'Scheduled By', width: 16 },
  { key: 'scheduledAt', label: 'Scheduled At', width: 20 },
  { key: 'noAnswerBy', label: 'No Answer By', width: 16 },
  { key: 'noAnswerAt', label: 'No Answer At', width: 20 }
];

function registerIncompleteBackend({ ipcMain, dialog, shell, getMainWindow, paths, queueWrite, markMatchingReferralScheduled, userSession }) {
  async function backupIncompleteWorkbook() {
    return createWorkbookBackup(paths.incompleteWorkbookPath(), paths.incompleteBackupsDir(), 'Schedule_Incomplete');
  }

  async function ensureIncompleteAmblyopiaColumn(wb, ws, headerMap) {
    if (headerMap[INCOMPLETE_AMBLYOPIA_HEADER]) return false;
    let last = 0;
    for (const k of Object.keys(headerMap)) { if (k) last = Math.max(last, headerMap[k]); }
    const col = last + 1;
    const src = ws.getCell(1, headerMap['Form Data JSON'] || headerMap['Comments'] || last);
    const cell = ws.getCell(1, col);
    cell.value = INCOMPLETE_AMBLYOPIA_HEADER;
    if (src && src.style) cell.style = JSON.parse(JSON.stringify(src.style));
    ws.getColumn(col).width = 22;
    const jsonCol = headerMap['Form Data JSON'];
    if (jsonCol) {
      for (let r = 2; r <= ws.rowCount; r++) {
        const rowCell = ws.getCell(r, col);
        if (!hasValue(rowCell.value)) {
          try {
            const fData = JSON.parse(initialPlainValue(ws.getCell(r, jsonCol).value) || '{}');
            rowCell.value = isAmblyopiaStrabismus(fData);
          } catch {
            rowCell.value = 'No';
          }
        }
      }
    }
    headerMap[INCOMPLETE_AMBLYOPIA_HEADER] = col;
    return true;
  }

  function ensureIncompleteFollowUpColumnInMemory(ws, headerMap) {
    if (headerMap[INCOMPLETE_FOLLOWUP_HEADER]) return false;
    let last = 0;
    for (const k of Object.keys(headerMap)) { if (k) last = Math.max(last, headerMap[k]); }
    const col = last + 1;
    const src = ws.getCell(1, headerMap['Form Data JSON'] || last);
    const cell = ws.getCell(1, col);
    cell.value = INCOMPLETE_FOLLOWUP_HEADER;
    if (src && src.style) cell.style = JSON.parse(JSON.stringify(src.style));
    ws.getColumn(col).width = 42;
    headerMap[INCOMPLETE_FOLLOWUP_HEADER] = col;
    return true;
  }

  async function analyzeIncompleteWorkbook(filePath) {
    if (!filePath || !fs.existsSync(filePath)) throw new Error('Schedule Incomplete Excel workbook was not found.');
    const wb = new ExcelJS.Workbook();
    try {
      await wb.xlsx.readFile(filePath);
    } catch (err) {
      throw new Error(`The selected Schedule Incomplete workbook could not be read: ${err.message || err}`);
    }
    const ws = wb.getWorksheet('Schedule Incomplete') || wb.worksheets[0];
    if (!ws) throw new Error('Schedule Incomplete workbook is missing its worksheet.');
    const headers = [];
    for (let c = 1; c <= ws.columnCount; c++) headers.push(ws.getCell(1, c).value);
    const check = WorkbookSettings.validateIncompleteHeaders(headers, INCOMPLETE_HEADERS);
    if (!check.ok) throw new Error(`Schedule Incomplete workbook is missing required columns: ${check.missing.join(', ')}.`);
    return { worksheet: ws.name, matched: check.matched, total: check.total, required: check.required };
  }

  async function incompleteWorkbookInfo() {
    const st = paths.incompleteWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureDataFiles();
    const refreshed = paths.incompleteWorkbookState();
    if (refreshed.missingWorkbook) {
      return {
        connected: false,
        workbookPath: refreshed.workbookPath,
        configured: refreshed.configured,
        usingDefault: refreshed.usingDefault,
        missingWorkbook: true,
        error: 'The selected Schedule Incomplete Excel workbook could not be found.'
      };
    }
    try {
      const analysis = await analyzeIncompleteWorkbook(refreshed.workbookPath);
      return { connected: true, workbookPath: refreshed.workbookPath, configured: refreshed.configured, usingDefault: refreshed.usingDefault, analysis };
    } catch (err) {
      return { connected: false, workbookPath: refreshed.workbookPath, configured: refreshed.configured, usingDefault: refreshed.usingDefault, error: err.message || String(err) };
    }
  }

  async function loadIncompleteWorkbook({ forWrite = false, needFollowUp = false } = {}) {
    const st = paths.incompleteWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureDataFiles();
    if (st.configured && st.missingWorkbook) {
      throw new Error(`The selected Schedule Incomplete Excel workbook could not be found: ${st.workbookPath}. Choose another file or switch back to the built-in workbook in Settings.`);
    }
    const filePath = st.workbookPath;
    const fileHash = WorkbookIO.fileSha256(filePath);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    const ws = wb.getWorksheet('Schedule Incomplete') || wb.worksheets[0];
    if (!ws) throw new Error('Schedule Incomplete workbook is missing its worksheet.');
    const headerMap = {};
    const headers = [];
    for (let c = 1; c <= ws.columnCount; c++) {
      const label = String(ws.getCell(1, c).value || '').trim();
      headers.push(label);
      if (label) headerMap[label] = c;
    }
    const check = WorkbookSettings.validateIncompleteHeaders(headers, INCOMPLETE_HEADERS);
    if (!check.ok) throw new Error(`Schedule Incomplete workbook is missing columns: ${check.missing.join(', ')}.`);
    if (forWrite) {
      await ensureIncompleteAmblyopiaColumn(wb, ws, headerMap);
      if (needFollowUp) ensureIncompleteFollowUpColumnInMemory(ws, headerMap);
      ensureColumnsOnRow(ws, 1, headerMap, INCOMPLETE_AUDIT_COLUMNS, {
        styleCol: headerMap['Form Data JSON'] || headerMap['Comments'] || 1
      });
    }
    return { wb, ws, headerMap, filePath, fileHash };
  }

  function incompleteRowToRecord(ws, headerMap, r, fileHash = '') {
    const val = (label, isDate = false) => headerMap[label] ? initialPlainValue(ws.getCell(r, headerMap[label]).value, isDate) : '';
    let formData = {};
    try { formData = JSON.parse(val('Form Data JSON') || '{}'); } catch {}
    const ambVal = headerMap[INCOMPLETE_AMBLYOPIA_HEADER] ? val(INCOMPLETE_AMBLYOPIA_HEADER) : '';
    const isAmb = ambVal || isAmblyopiaStrabismus(formData);
    const rec = {
      _row: r,
      date: val('Date', true),
      patientName: val('Patient Name'),
      age: val('Age'),
      dob: val('DOB', true),
      parentName: val('Parent Name'),
      phone: val('Phone'),
      email: val('Email'),
      grade: val('Grade'),
      referralSource: val('Referral Source'),
      amblyopiaStrabismus: isAmb,
      status: val('Status') || 'Incomplete',
      comments: val('Comments'),
      lastUpdated: val('Last Updated'),
      followUpAvailable: true,
      followUpNotes: headerMap[INCOMPLETE_FOLLOWUP_HEADER] ? val(INCOMPLETE_FOLLOWUP_HEADER) : '',
      formData
    };
    for (const col of INCOMPLETE_AUDIT_COLUMNS) {
      rec[col.key] = val(col.label);
    }
    rec._fileHash = fileHash;
    rec._recordHash = WorkbookIO.computeRecordHash(rec);
    rec._identity = {
      patientName: rec.patientName || '',
      dob: rec.dob || '',
      date: rec.date || ''
    };
    return rec;
  }

  async function listIncompleteRecords() {
    const { ws, headerMap, filePath, fileHash } = await loadIncompleteWorkbook({ forWrite: false });
    const out = [];
    for (let r = 2; r <= ws.rowCount; r++) {
      if (!hasValue(ws.getCell(r, headerMap['Patient Name']).value)) continue;
      out.push(incompleteRowToRecord(ws, headerMap, r, fileHash));
    }
    return { records: out, workbookPath: filePath, worksheet: ws.name, fileHash };
  }

  async function getIncompleteRecord(rowNumber) {
    const x = await listIncompleteRecords();
    return x.records.find(r => r._row === Number(rowNumber)) || null;
  }

  async function writeIncompleteWorkbook(wb, opts = {}) {
    const target = opts.filePath || paths.incompleteWorkbookPath();
    await WorkbookIO.safeWriteWorkbook(target, wb, {
      backupFn: () => backupIncompleteWorkbook(),
      beforeHash: opts.beforeHash,
      expectedFileHash: opts.expectedFileHash,
      label: 'Schedule Incomplete workbook',
      verify: (checkWb) => { if (!(checkWb.getWorksheet('Schedule Incomplete') || checkWb.worksheets[0])) throw new Error('Schedule Incomplete verification failed.'); }
    });
  }

  async function appendIncompleteRecord(formData, comments = '', actorArg) {
    const actor = resolveAuditActor(userSession, actorArg);
    const targetPath = paths.incompleteWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { wb, ws, headerMap, filePath, fileHash } = await loadIncompleteWorkbook({ forWrite: true });
      const name = String(formData.patientName || '').trim();
      if (!name) throw new Error('Patient Name is required.');
      // Reuse an existing active record for the same patient only when identity match is safe and unambiguous.
      const matches = [];
      for (let r = 2; r <= ws.rowCount; r++) {
        if (!hasValue(ws.getCell(r, headerMap['Patient Name']).value)) continue;
        const rec = incompleteRowToRecord(ws, headerMap, r, fileHash);
        if (!['incomplete', 'follow-up', 'no answer'].includes(normalizeHeader(rec.status))) continue;
        if (WorkbookIO.isSafeDuplicatePatient(rec, { ...formData, patientName: name })) {
          matches.push({ row: r, rec });
        }
      }
      if (matches.length === 1) {
        return updateIncompleteRecord(matches[0].row, { formData, comments: comments || matches[0].rec.comments, status: matches[0].rec.status }, undefined, actor);
      }
      const safeFormData = WorkbookIO.stripSensitivePaymentData(formData);
      const r = ws.rowCount + 1;
      const now = new Date();
      const values = {
        'Date': safeFormData.date ? toExcelDate(safeFormData.date, false) : now,
        'Patient Name': name,
        'Age': hasValue(safeFormData.age) ? Number(safeFormData.age) : null,
        'DOB': safeFormData.dob ? toExcelDate(safeFormData.dob, false) : null,
        'Parent Name': safeFormData.parentName || '',
        'Phone': safeFormData.phone || '',
        'Email': safeFormData.email || '',
        'Grade': safeFormData.grade || '',
        'Referral Source': safeFormData.referralSource || '',
        'Amblyopia/Strabismus': isAmblyopiaStrabismus(safeFormData),
        'Status': 'Follow-up',
        'Comments': comments || '',
        'Last Updated': now.toISOString(),
        'Form Data JSON': JSON.stringify(safeFormData)
      };
      for (const h of INCOMPLETE_HEADERS) {
        const cell = ws.getCell(r, headerMap[h]);
        cell.value = values[h] ?? null;
        if (['Date', 'DOB'].includes(h) && cell.value instanceof Date) cell.numFmt = 'mm/dd/yyyy';
      }
      if (actor.user) {
        if (headerMap['Created By']) ws.getCell(r, headerMap['Created By']).value = actor.user;
        if (headerMap['Created At']) ws.getCell(r, headerMap['Created At']).value = actor.at;
      }
      await writeIncompleteWorkbook(wb, { filePath, beforeHash: fileHash });
      return { rowNumber: r, workbookPath: filePath, worksheet: ws.name };
    });
  }

  async function updateIncompleteRecord(rowNumber, patch = {}, guardArg, actorArg) {
    const actor = resolveAuditActor(userSession, actorArg);
    const targetPath = paths.incompleteWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { wb, ws, headerMap, filePath, fileHash } = await loadIncompleteWorkbook({ forWrite: true, needFollowUp: patch.followUpNotes !== undefined });
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || !hasValue(ws.getCell(r, headerMap['Patient Name']).value)) {
        throw new Error('Schedule Incomplete row was not found.');
      }
      const guard = WorkbookIO.normalizeGuard(guardArg, patch);
      const current = incompleteRowToRecord(ws, headerMap, r, fileHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: current, currentFileHash: fileHash, guard, entityLabel: 'Schedule Incomplete record' });
      const fallback = {
        date: current.date, patientName: current.patientName, age: current.age, dob: current.dob,
        parentName: current.parentName, phone: current.phone, email: current.email, grade: current.grade, referralSource: current.referralSource
      };
      const formData = patch.formData
        ? WorkbookIO.stripSensitivePaymentData({ ...fallback, ...current.formData, ...patch.formData })
        : WorkbookIO.stripSensitivePaymentData(current.formData);
      const set = (h, v) => { ws.getCell(r, headerMap[h]).value = v === undefined ? null : v; };
      const prevStatusNorm = normalizeHeader(current.status);
      if (patch.status !== undefined) {
        if (!['Follow-up', 'No Answer', 'Scheduled', 'Will Not Schedule', 'Incomplete'].includes(patch.status)) {
          throw new Error('Invalid Schedule Incomplete status.');
        }
        set('Status', patch.status);
        const nextStatusNorm = normalizeHeader(patch.status);
        if (actor.user && nextStatusNorm !== prevStatusNorm) {
          if (nextStatusNorm === 'will not schedule') {
            set('Will Not Schedule By', actor.user);
            set('Will Not Schedule At', actor.at);
          } else if (nextStatusNorm === 'scheduled') {
            set('Scheduled By', actor.user);
            set('Scheduled At', actor.at);
          } else if (nextStatusNorm === 'no answer') {
            set('No Answer By', actor.user);
            set('No Answer At', actor.at);
          }
        }
      }
      if (patch.comments !== undefined) set('Comments', patch.comments);
      if (patch.followUpNotes !== undefined) set(INCOMPLETE_FOLLOWUP_HEADER, patch.followUpNotes);
      if (patch.formData) {
        set('Date', formData.date ? toExcelDate(formData.date, false) : null);
        set('Patient Name', formData.patientName || '');
        set('Age', hasValue(formData.age) ? Number(formData.age) : null);
        set('DOB', formData.dob ? toExcelDate(formData.dob, false) : null);
        set('Parent Name', formData.parentName || '');
        set('Phone', formData.phone || '');
        set('Email', formData.email || '');
        set('Grade', formData.grade || '');
        set('Referral Source', formData.referralSource || '');
        if (headerMap[INCOMPLETE_AMBLYOPIA_HEADER]) set(INCOMPLETE_AMBLYOPIA_HEADER, isAmblyopiaStrabismus(formData));
        set('Form Data JSON', JSON.stringify(formData));
        ws.getCell(r, headerMap['Date']).numFmt = 'mm/dd/yyyy';
        ws.getCell(r, headerMap['DOB']).numFmt = 'mm/dd/yyyy';
      } else if (patch.amblyopiaStrabismus !== undefined && headerMap[INCOMPLETE_AMBLYOPIA_HEADER]) {
        set(INCOMPLETE_AMBLYOPIA_HEADER, patch.amblyopiaStrabismus);
      }
      set('Last Updated', new Date().toISOString());
      await writeIncompleteWorkbook(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
      if (patch.status === 'Scheduled' && typeof markMatchingReferralScheduled === 'function') {
        try {
          await markMatchingReferralScheduled({ ...formData, patientName: formData?.patientName || current.patientName, dob: formData?.dob || current.dob });
        } catch (err) {
          console.error('Could not mark referral scheduled from incomplete:', err);
        }
      }
      return { rowNumber: r };
    });
  }

  async function deleteIncompleteRecord(rowNumber, guardArg) {
    const targetPath = paths.incompleteWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { wb, ws, headerMap, filePath, fileHash } = await loadIncompleteWorkbook({ forWrite: false });
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || !hasValue(ws.getCell(r, headerMap['Patient Name']).value)) {
        throw new Error('Schedule Incomplete row was not found.');
      }
      const guard = WorkbookIO.normalizeGuard(guardArg);
      const current = incompleteRowToRecord(ws, headerMap, r, fileHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: current, currentFileHash: fileHash, guard, entityLabel: 'Schedule Incomplete record' });
      ws.spliceRows(r, 1);
      await writeIncompleteWorkbook(wb, { filePath, beforeHash: fileHash, expectedFileHash: guard?.expectedFileHash });
      return { deleted: true };
    });
  }

  ipcMain.handle('incomplete:info', async () => incompleteWorkbookInfo());
  ipcMain.handle('incomplete:choose-workbook', () => queueWrite(async () => {
    const result = await dialog.showOpenDialog(getMainWindow(), { title: 'Select Schedule Incomplete workbook', properties: ['openFile'], filters: [{ name: 'Excel Workbooks', extensions: ['xlsx'] }] });
    if (result.canceled || !result.filePaths[0]) return null;
    const filePath = result.filePaths[0];
    await analyzeIncompleteWorkbook(filePath);
    await WorkbookSettings.writeWorkbookSetting(paths.incompleteSettingsPath(), { workbookPath: filePath, connectedAt: new Date().toISOString() });
    return incompleteWorkbookInfo();
  }));
  ipcMain.handle('incomplete:use-default', () => queueWrite(async () => {
    await WorkbookSettings.clearWorkbookSetting(paths.incompleteSettingsPath());
    await paths.ensureDataFiles();
    return incompleteWorkbookInfo();
  }));
  ipcMain.handle('incomplete:list', async () => listIncompleteRecords());
  ipcMain.handle('incomplete:get', async (_, rowNumber) => getIncompleteRecord(rowNumber));
  ipcMain.handle('incomplete:add', async (_, formData, comments) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => appendIncompleteRecord(formData, comments, actor));
  });
  ipcMain.handle('incomplete:update', async (_, rowNumber, patch, guardArg) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => updateIncompleteRecord(rowNumber, patch, guardArg, actor));
  });
  ipcMain.handle('incomplete:delete', (_, rowNumber, guardArg) => queueWrite(() => deleteIncompleteRecord(rowNumber, guardArg)));
  ipcMain.handle('incomplete:open-workbook', async () => {
    const st = paths.incompleteWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureDataFiles();
    const filePath = paths.incompleteWorkbookPath();
    if (!fs.existsSync(filePath)) throw new Error('Schedule Incomplete Excel workbook was not found.');
    const result = await shell.openPath(filePath);
    if (result) throw new Error(result);
    return true;
  });
}

module.exports = { registerIncompleteBackend, INCOMPLETE_HEADERS, INCOMPLETE_AMBLYOPIA_HEADER, INCOMPLETE_AUDIT_COLUMNS };
