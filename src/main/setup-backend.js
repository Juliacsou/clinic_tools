'use strict';

const fs = require('fs');
const ExcelJS = require('exceljs');
const WorkbookSettings = require('../workbook-settings');
const WorkbookIO = require('../workbook-io');
const SetupFormStore = require('../setup-form-store');
const {
  normalizeHeader,
  hasValue,
  excelCellValue,
  toExcelDate,
  initialPlainValue,
  localTodayISO,
  isAmblyopiaStrabismus,
  createWorkbookBackup
} = require('./excel-helpers');

const SETUP_FIELDS = [
  { key: 'initialContactDate', label: 'Initial Contact Date' },
  { key: 'patientName', label: 'Patient Name' },
  { key: 'age', label: 'Age' },
  { key: 'dob', label: 'DOB' },
  { key: 'parentName', label: 'Parent Name' },
  { key: 'phone', label: 'Phone' },
  { key: 'email', label: 'Email' },
  { key: 'grade', label: 'Grade' },
  { key: 'referralSource', label: 'Referral Source' },
  { key: 'examType', label: 'Exam Type' },
  { key: 'examDate', label: 'Exam Date' },
  { key: 'examTime', label: 'Exam Time' },
  { key: 'parentMeetingDate', label: 'Parent Meeting Date' },
  { key: 'parentMeetingTime', label: 'Parent Meeting Time' },
  { key: 'addPatientCrystal', label: 'Add Patient to Crystal' },
  { key: 'schedulePatientCrystal', label: 'Schedule Patient on Crystal' },
  { key: 'sendInitialEmail', label: 'Send Initial Email' },
  { key: 'notes', label: 'Notes' },
  { key: 'scheduledOn', label: 'Scheduled On' },
  { key: 'amblyopiaStrabismus', label: 'Amblyopia/Strabismus' }
];
const SETUP_DATE_KEYS = new Set(['initialContactDate', 'dob', 'examDate', 'parentMeetingDate', 'scheduledOn']);

function setupState(rec) {
  const done = ['addPatientCrystal', 'schedulePatientCrystal', 'sendInitialEmail'].every(k => normalizeHeader(rec[k]) === 'yes');
  return done ? 'Completed' : 'Needs Setup';
}

function setupPayloadFromInitial(formData) {
  const examDate = formData.devExamDate || formData.youngExamDate || '';
  const examTime = formData.devExamTime || formData.youngExamTime || '';
  const examType = formData.devExamType || formData.youngExamType || '';
  return {
    initialContactDate: formData.date || '',
    patientName: formData.patientName || '',
    age: formData.age || '',
    dob: formData.dob || '',
    parentName: formData.parentName || '',
    phone: formData.phone || '',
    email: formData.email || '',
    grade: formData.grade || '',
    referralSource: formData.referralSource || '',
    examType,
    examDate,
    examTime,
    parentMeetingDate: formData.parentMeetingDate || '',
    parentMeetingTime: formData.parentMeetingTime || '',
    addPatientCrystal: '',
    schedulePatientCrystal: '',
    sendInitialEmail: '',
    notes: '',
    scheduledOn: localTodayISO(),
    amblyopiaStrabismus: isAmblyopiaStrabismus(formData)
  };
}

function registerSetupBackend({ ipcMain, dialog, shell, getMainWindow, paths, queueWrite }) {
  async function backupSetupWorkbook() {
    return createWorkbookBackup(paths.setupWorkbookPath(), paths.setupBackupsDir(), 'New_Patient_Setup');
  }

  async function migrateSetupWorkbook() {
    const filePath = paths.setupWorkbookPath();
    if (!fs.existsSync(filePath)) return false;
    return WorkbookIO.withFileLock(filePath, async () => {
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet('New Patient Setup') || wb.worksheets[0];
      if (!ws) throw new Error('Missing New Patient Setup worksheet.');
      const existingHeaders = new Set();
      for (let c = 1; c <= ws.columnCount; c++) {
        const val = String(ws.getCell(1, c).value || '').trim();
        if (val) existingHeaders.add(val);
      }
      let changed = false;
      if (!existingHeaders.has('Scheduled On')) {
        let last = 0;
        for (let c = 1; c <= ws.columnCount; c++) { if (ws.getCell(1, c).value) last = c; }
        const c = last + 1;
        ws.getCell(1, c).value = 'Scheduled On';
        const prevStyle = ws.getCell(1, last).style;
        if (prevStyle) ws.getCell(1, c).style = JSON.parse(JSON.stringify(prevStyle));
        ws.getColumn(c).width = 18;
        existingHeaders.add('Scheduled On');
        changed = true;
      }
      if (!existingHeaders.has('Amblyopia/Strabismus')) {
        let last = 0;
        for (let c = 1; c <= ws.columnCount; c++) { if (ws.getCell(1, c).value) last = c; }
        const c = last + 1;
        ws.getCell(1, c).value = 'Amblyopia/Strabismus';
        const prevStyle = ws.getCell(1, last).style;
        if (prevStyle) ws.getCell(1, c).style = JSON.parse(JSON.stringify(prevStyle));
        ws.getColumn(c).width = 22;
        existingHeaders.add('Amblyopia/Strabismus');
        changed = true;
      }
      if (!changed) return false;
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupSetupWorkbook(),
        beforeHash,
        label: 'New Patient Setup workbook',
        verify: (check) => {
          const checkWs = check.getWorksheet('New Patient Setup') || check.worksheets[0];
          const checkHeaders = new Set();
          for (let c = 1; c <= checkWs.columnCount; c++) checkHeaders.add(String(checkWs.getCell(1, c).value || '').trim());
          if (!checkHeaders.has('Amblyopia/Strabismus')) throw new Error('Amblyopia/Strabismus migration verification failed');
        }
      });
      return true;
    });
  }

  async function analyzeSetupWorkbook(filePath) {
    if (!filePath || !fs.existsSync(filePath)) throw new Error('New Patient Setup Excel workbook was not found.');
    const wb = new ExcelJS.Workbook();
    try {
      await wb.xlsx.readFile(filePath);
    } catch (err) {
      throw new Error(`The selected New Patient Setup workbook could not be read: ${err.message || err}`);
    }
    const ws = wb.getWorksheet('New Patient Setup') || wb.worksheets[0];
    if (!ws) throw new Error('New Patient Setup workbook is missing its worksheet.');
    const headers = [];
    for (let c = 1; c <= ws.columnCount; c++) headers.push(ws.getCell(1, c).value);
    const check = WorkbookSettings.validateSetupHeaders(headers, SETUP_FIELDS.map(f => f.label));
    if (!check.ok) throw new Error(`New Patient Setup workbook is missing required columns: ${check.missing.join(', ')}.`);
    return { worksheet: ws.name, matched: check.matched, total: check.total, required: check.required };
  }

  async function setupWorkbookInfo() {
    const st = paths.setupWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureDataFiles();
    const refreshed = paths.setupWorkbookState();
    if (refreshed.missingWorkbook) {
      return {
        connected: false,
        workbookPath: refreshed.workbookPath,
        configured: refreshed.configured,
        usingDefault: refreshed.usingDefault,
        missingWorkbook: true,
        error: 'The selected New Patient Setup Excel workbook could not be found.'
      };
    }
    try {
      const analysis = await analyzeSetupWorkbook(refreshed.workbookPath);
      return { connected: true, workbookPath: refreshed.workbookPath, configured: refreshed.configured, usingDefault: refreshed.usingDefault, analysis };
    } catch (err) {
      return { connected: false, workbookPath: refreshed.workbookPath, configured: refreshed.configured, usingDefault: refreshed.usingDefault, error: err.message || String(err) };
    }
  }

  async function loadSetupWorkbook({ forWrite = false } = {}) {
    const st = paths.setupWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureDataFiles();
    if (st.configured && st.missingWorkbook) {
      throw new Error(`The selected New Patient Setup Excel workbook could not be found: ${st.workbookPath}. Choose another file or switch back to the built-in workbook in Settings.`);
    }
    let migrated = false;
    if (forWrite) {
      migrated = await migrateSetupWorkbook();
    }
    const filePath = st.workbookPath;
    const fileHash = WorkbookIO.fileSha256(filePath);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    const ws = wb.getWorksheet('New Patient Setup') || wb.worksheets[0];
    if (!ws) throw new Error('New Patient Setup workbook is missing its worksheet.');
    const headerMap = {};
    const headers = [];
    for (let c = 1; c <= ws.columnCount; c++) {
      const label = String(ws.getCell(1, c).value || '').trim();
      headers.push(label);
      if (label) headerMap[label] = c;
    }
    const check = WorkbookSettings.validateSetupHeaders(headers, SETUP_FIELDS.map(f => f.label));
    if (!check.ok) throw new Error(`New Patient Setup workbook is missing columns: ${check.missing.join(', ')}.`);
    if (forWrite) {
      const missing = SETUP_FIELDS.filter(f => !headerMap[f.label]).map(f => f.label);
      if (missing.length) throw new Error(`New Patient Setup workbook is missing columns: ${missing.join(', ')}.`);
    }
    return { wb, ws, headerMap, filePath, fileHash, migrated };
  }

  function setupRowToRecord(ws, headerMap, r, fileHash = '') {
    const rec = { _row: r };
    for (const f of SETUP_FIELDS) {
      const col = headerMap[f.label];
      rec[f.key] = col ? initialPlainValue(ws.getCell(r, col).value, SETUP_DATE_KEYS.has(f.key)) : '';
    }
    rec._state = setupState(rec);
    rec._fileHash = fileHash;
    rec._recordHash = WorkbookIO.computeRecordHash(rec);
    rec._identity = {
      patientName: rec.patientName || '',
      dob: rec.dob || '',
      initialContactDate: rec.initialContactDate || ''
    };
    return rec;
  }

  async function listSetupRecords() {
    const { ws, headerMap, filePath, fileHash } = await loadSetupWorkbook({ forWrite: false });
    const out = [];
    for (let r = 2; r <= ws.rowCount; r++) {
      if (!hasValue(ws.getCell(r, headerMap['Patient Name']).value)) continue;
      out.push(setupRowToRecord(ws, headerMap, r, fileHash));
    }
    return { records: out, workbookPath: filePath, worksheet: ws.name, fileHash };
  }

  async function getSetupRecord(rowNumber) {
    const x = await listSetupRecords();
    return x.records.find(r => r._row === Number(rowNumber)) || null;
  }

  async function appendSetupRecord(data) {
    const targetPath = paths.setupWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { wb, ws, headerMap, filePath, fileHash } = await loadSetupWorkbook({ forWrite: true });
      // Prevent accidental duplicates when a save is retried, without falsely merging
      // patients who share a name or have missing dates of birth.
      const matches = [];
      for (let r = 2; r <= ws.rowCount; r++) {
        if (!hasValue(ws.getCell(r, headerMap['Patient Name']).value)) continue;
        const existingRec = setupRowToRecord(ws, headerMap, r, fileHash);
        if (WorkbookIO.isSafeDuplicatePatient(existingRec, data)) {
          matches.push({ row: r, rec: existingRec });
        }
      }
      if (matches.length === 1) {
        const r = matches[0].row;
        // An older setup record may have been created before the scheduling date was captured.
        // When it is saved again from a newly completed Initial Contact, capture today's confirmation.
        let updated = false;
        const onCell = ws.getCell(r, headerMap['Scheduled On']);
        if (onCell && !hasValue(onCell.value)) {
          onCell.value = toExcelDate(localTodayISO(), false);
          onCell.numFmt = 'mm/dd/yyyy';
          updated = true;
        }
        if (headerMap['Amblyopia/Strabismus'] && data.amblyopiaStrabismus) {
          const ambCell = ws.getCell(r, headerMap['Amblyopia/Strabismus']);
          if (!hasValue(ambCell.value) || data.amblyopiaStrabismus === 'Yes') {
            ambCell.value = data.amblyopiaStrabismus;
            updated = true;
          }
        }
        if (updated) {
          await WorkbookIO.safeWriteWorkbook(filePath, wb, {
            backupFn: () => backupSetupWorkbook(),
            beforeHash: fileHash,
            label: 'New Patient Setup workbook',
            verify: (checkWb) => { if (!(checkWb.getWorksheet('New Patient Setup') || checkWb.worksheets[0])) throw new Error('New Patient Setup verification failed.'); }
          });
        }
        return { rowNumber: r, workbookPath: filePath, worksheet: ws.name, existing: true };
      }
      if (!data.scheduledOn) data = { ...data, scheduledOn: localTodayISO() };
      if (!data.amblyopiaStrabismus) data = { ...data, amblyopiaStrabismus: isAmblyopiaStrabismus(data) };
      let target = ws.rowCount + 1;
      while (target > 2 && !hasValue(ws.getCell(target - 1, headerMap['Patient Name']).value)) target--;
      if (target < 2) target = 2;
      const row = ws.getRow(target);
      for (const f of SETUP_FIELDS) {
        const cell = row.getCell(headerMap[f.label]);
        let value = data[f.key];
        if (SETUP_DATE_KEYS.has(f.key) && value) { value = toExcelDate(value, false); cell.numFmt = 'mm/dd/yyyy'; }
        else if (f.key === 'age' && hasValue(value)) value = Number(value);
        else value = excelCellValue(value);
        cell.value = value;
      }
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupSetupWorkbook(),
        beforeHash: fileHash,
        label: 'New Patient Setup workbook',
        verify: (checkWb) => { if (!(checkWb.getWorksheet('New Patient Setup') || checkWb.worksheets[0])) throw new Error('New Patient Setup verification failed.'); }
      });
      return { rowNumber: target, workbookPath: filePath, worksheet: ws.name, existing: false };
    });
  }

  async function updateSetupRecord(rowNumber, data, guardArg) {
    const targetPath = paths.setupWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const guard = WorkbookIO.normalizeGuard(guardArg, data);
      const preMigrationHash = WorkbookIO.fileSha256(targetPath);
      const { wb, ws, headerMap, filePath, fileHash, migrated } = await loadSetupWorkbook({ forWrite: true });
      if (migrated && guard?.expectedFileHash && preMigrationHash !== guard.expectedFileHash) {
        throw Object.assign(new Error('The New Patient Setup workbook was modified externally or in another session since it was loaded. Refresh and review before saving.'), { code: 'WORKBOOK_CONFLICT' });
      }
      const effectiveExpectedHash = migrated ? '' : (guard?.expectedFileHash || '');
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || !hasValue(ws.getCell(r, headerMap['Patient Name']).value)) {
        throw new Error('New Patient Setup row was not found.');
      }
      const oldRec = setupRowToRecord(ws, headerMap, r, fileHash);
      WorkbookIO.assertExpectedRow({
        rowNumber: r,
        currentRecord: oldRec,
        currentFileHash: fileHash,
        guard: guard ? { ...guard, expectedFileHash: effectiveExpectedHash } : null,
        entityLabel: 'New Patient Setup record'
      });
      for (const f of SETUP_FIELDS) {
        if (!(f.key in data)) continue;
        const cell = ws.getCell(r, headerMap[f.label]);
        let value = data[f.key];
        if (SETUP_DATE_KEYS.has(f.key) && value) { value = toExcelDate(value, false); cell.numFmt = 'mm/dd/yyyy'; }
        else if (f.key === 'age' && hasValue(value)) value = Number(value);
        else value = excelCellValue(value);
        cell.value = value;
      }
      const newRec = setupRowToRecord(ws, headerMap, r, fileHash);
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupSetupWorkbook(),
        beforeHash: fileHash,
        expectedFileHash: effectiveExpectedHash,
        label: 'New Patient Setup workbook',
        verify: (checkWb) => { if (!(checkWb.getWorksheet('New Patient Setup') || checkWb.worksheets[0])) throw new Error('New Patient Setup verification failed.'); }
      });
      if (SetupFormStore.setupFormSignature(oldRec) !== SetupFormStore.setupFormSignature(newRec)) {
        await SetupFormStore.relinkSetupFormEntry(paths.setupFormDataPath(), oldRec, newRec, { backupDir: paths.setupBackupsDir() });
      }
      return { rowNumber: r, previousSignature: SetupFormStore.setupFormSignature(oldRec) };
    });
  }

  async function deleteSetupRecord(rowNumber, guardArg) {
    const targetPath = paths.setupWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const guard = WorkbookIO.normalizeGuard(guardArg);
      const { wb, ws, headerMap, filePath, fileHash } = await loadSetupWorkbook({ forWrite: false });
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || !hasValue(ws.getCell(r, headerMap['Patient Name']).value)) {
        throw new Error('New Patient Setup row was not found.');
      }
      const currentRec = setupRowToRecord(ws, headerMap, r, fileHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: currentRec, currentFileHash: fileHash, guard, entityLabel: 'New Patient Setup record' });
      ws.spliceRows(r, 1);
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupSetupWorkbook(),
        beforeHash: fileHash,
        expectedFileHash: guard?.expectedFileHash,
        label: 'New Patient Setup workbook',
        verify: (checkWb) => { if (!(checkWb.getWorksheet('New Patient Setup') || checkWb.worksheets[0])) throw new Error('New Patient Setup verification failed.'); }
      });
      // Historical sidecar Initial Contact forms are never deleted automatically.
      return { deleted: true };
    });
  }

  async function getSetupFormData(rowNumber) {
    const rec = await getSetupRecord(rowNumber);
    if (!rec) return null;
    return SetupFormStore.getSetupFormEntry(paths.setupFormDataPath(), rec);
  }

  async function saveSetupFormData(rowNumber, formData, options = {}) {
    const rec = await getSetupRecord(rowNumber);
    if (!rec) throw new Error('New Patient Setup row was not found.');
    return SetupFormStore.saveSetupFormEntry(paths.setupFormDataPath(), rec, formData, {
      backupDir: paths.setupBackupsDir(),
      previousSignature: options?.previousSignature || ''
    });
  }

  ipcMain.handle('setup:info', async () => setupWorkbookInfo());
  ipcMain.handle('setup:choose-workbook', () => queueWrite(async () => {
    const result = await dialog.showOpenDialog(getMainWindow(), { title: 'Select New Patient Setup workbook', properties: ['openFile'], filters: [{ name: 'Excel Workbooks', extensions: ['xlsx'] }] });
    if (result.canceled || !result.filePaths[0]) return null;
    const filePath = result.filePaths[0];
    await analyzeSetupWorkbook(filePath);
    await WorkbookSettings.writeWorkbookSetting(paths.setupSettingsPath(), { workbookPath: filePath, connectedAt: new Date().toISOString() });
    return setupWorkbookInfo();
  }));
  ipcMain.handle('setup:use-default', () => queueWrite(async () => {
    await WorkbookSettings.clearWorkbookSetting(paths.setupSettingsPath());
    await paths.ensureDataFiles();
    return setupWorkbookInfo();
  }));
  ipcMain.handle('setup:list', async () => listSetupRecords());
  ipcMain.handle('setup:get', async (_, rowNumber) => getSetupRecord(rowNumber));
  ipcMain.handle('setup:add-from-initial', (_, formData) => queueWrite(() => appendSetupRecord(setupPayloadFromInitial(formData))));
  ipcMain.handle('setup:add', (_, data) => queueWrite(() => appendSetupRecord(data)));
  ipcMain.handle('setup:update', (_, rowNumber, data, guardArg) => queueWrite(() => updateSetupRecord(rowNumber, data, guardArg)));
  ipcMain.handle('setup:delete', (_, rowNumber, guardArg) => queueWrite(() => deleteSetupRecord(rowNumber, guardArg)));
  ipcMain.handle('setup:open-workbook', async () => {
    const st = paths.setupWorkbookState();
    if (!st.configured && st.missingWorkbook) await paths.ensureDataFiles();
    const filePath = paths.setupWorkbookPath();
    if (!fs.existsSync(filePath)) throw new Error('New Patient Setup Excel workbook was not found.');
    const result = await shell.openPath(filePath);
    if (result) throw new Error(result);
    return true;
  });
  ipcMain.handle('setup:get-form-data', (_, rowNumber) => getSetupFormData(rowNumber));
  ipcMain.handle('setup:save-form-data', (_, rowNumber, formData, options) => queueWrite(() => saveSetupFormData(rowNumber, formData, options)));
}

module.exports = { registerSetupBackend, SETUP_FIELDS };
