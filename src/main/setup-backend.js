'use strict';

const fs = require('fs');
const ExcelJS = require('exceljs');
const WorkbookSettings = require('../workbook-settings');
const WorkbookIO = require('../workbook-io');
const SetupFormStore = require('../setup-form-store');
const { resolveAuditActor } = require('./audit-user');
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
  { key: 'amblyopiaStrabismus', label: 'Amblyopia/Strabismus' },
  { key: 'firstName', label: 'First Name' },
  { key: 'lastName', label: 'Last Name' },
  { key: 'birthSex', label: 'Birth Sex' },
  { key: 'examDoctor', label: 'Exam Doctor' },
  { key: 'visionTherapist', label: 'Vision Therapist' },
  { key: 'pcTypeRequest', label: 'PC Type / Request' },
  { key: 'schedulingNotes', label: 'Scheduling Notes' },
  { key: 'createdBy', label: 'Created By' },
  { key: 'createdAt', label: 'Created At' },
  { key: 'addPatientCrystalBy', label: 'Add Patient Crystal By' },
  { key: 'addPatientCrystalAt', label: 'Add Patient Crystal At' },
  { key: 'schedulePatientCrystalBy', label: 'Schedule Patient Crystal By' },
  { key: 'schedulePatientCrystalAt', label: 'Schedule Patient Crystal At' },
  { key: 'sendInitialEmailBy', label: 'Send Initial Email By' },
  { key: 'sendInitialEmailAt', label: 'Send Initial Email At' }
];
const SETUP_DATE_KEYS = new Set(['initialContactDate', 'dob', 'examDate', 'parentMeetingDate', 'scheduledOn']);
const SETUP_MIGRATABLE_COLUMNS = [
  { label: 'Scheduled On', width: 18 },
  { label: 'Amblyopia/Strabismus', width: 22 },
  { label: 'First Name', width: 18 },
  { label: 'Last Name', width: 18 },
  { label: 'Birth Sex', width: 14 },
  { label: 'Exam Doctor', width: 18 },
  { label: 'Vision Therapist', width: 22 },
  { label: 'PC Type / Request', width: 22 },
  { label: 'Scheduling Notes', width: 36 },
  { label: 'Created By', width: 16 },
  { label: 'Created At', width: 20 },
  { label: 'Add Patient Crystal By', width: 20 },
  { label: 'Add Patient Crystal At', width: 20 },
  { label: 'Schedule Patient Crystal By', width: 24 },
  { label: 'Schedule Patient Crystal At', width: 24 },
  { label: 'Send Initial Email By', width: 20 },
  { label: 'Send Initial Email At', width: 20 }
];
const SETUP_ADMIN_KEYS = ['firstName', 'lastName', 'birthSex', 'examDoctor', 'visionTherapist', 'pcTypeRequest', 'schedulingNotes'];
const SETUP_AUDIT_KEYS = new Set([
  'createdBy', 'createdAt',
  'addPatientCrystalBy', 'addPatientCrystalAt',
  'schedulePatientCrystalBy', 'schedulePatientCrystalAt',
  'sendInitialEmailBy', 'sendInitialEmailAt'
]);
const SETUP_CHECKLIST_AUDIT = [
  { field: 'addPatientCrystal', byKey: 'addPatientCrystalBy', atKey: 'addPatientCrystalAt', byLabel: 'Add Patient Crystal By', atLabel: 'Add Patient Crystal At' },
  { field: 'schedulePatientCrystal', byKey: 'schedulePatientCrystalBy', atKey: 'schedulePatientCrystalAt', byLabel: 'Schedule Patient Crystal By', atLabel: 'Schedule Patient Crystal At' },
  { field: 'sendInitialEmail', byKey: 'sendInitialEmailBy', atKey: 'sendInitialEmailAt', byLabel: 'Send Initial Email By', atLabel: 'Send Initial Email At' }
];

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
    amblyopiaStrabismus: isAmblyopiaStrabismus(formData),
    firstName: formData.firstName || '',
    lastName: formData.lastName || '',
    birthSex: formData.birthSex || '',
    examDoctor: formData.examDoctor || formData.doctor || '',
    visionTherapist: formData.visionTherapist || '',
    pcTypeRequest: formData.pcTypeRequest || '',
    schedulingNotes: formData.schedulingNotes || ''
  };
}

function registerSetupBackend({ ipcMain, dialog, shell, getMainWindow, paths, queueWrite, userSession }) {
  async function backupSetupWorkbook() {
    return createWorkbookBackup(paths.setupWorkbookPath(), paths.setupBackupsDir(), 'New_Patient_Setup');
  }

  async function migrateSetupWorkbook() {
    const filePath = paths.setupWorkbookPath();
    if (!fs.existsSync(filePath)) return { migrated: false, addedColumns: [] };
    return WorkbookIO.withFileLock(filePath, async () => {
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet('New Patient Setup') || wb.worksheets[0];
      if (!ws) throw new Error('Missing New Patient Setup worksheet.');
      const existingHeaders = new Set();
      const headerMap = {};
      let last = 0;
      for (let c = 1; c <= ws.columnCount; c++) {
        const val = String(ws.getCell(1, c).value || '').trim();
        if (val) {
          existingHeaders.add(val);
          headerMap[val] = c;
          last = c;
        }
      }
      const styleSourceCol = last;
      const addedColumns = [];
      for (const colDef of SETUP_MIGRATABLE_COLUMNS) {
        if (existingHeaders.has(colDef.label)) continue;
        last += 1;
        ws.getCell(1, last).value = colDef.label;
        const prevStyle = styleSourceCol ? ws.getCell(1, styleSourceCol).style : null;
        if (prevStyle) ws.getCell(1, last).style = JSON.parse(JSON.stringify(prevStyle));
        ws.getColumn(last).width = colDef.width;
        existingHeaders.add(colDef.label);
        headerMap[colDef.label] = last;
        addedColumns.push(colDef.label);
      }
      if (!addedColumns.length) return { migrated: false, addedColumns: [] };
      const addedSet = new Set(addedColumns);
      const addedAdminFields = SETUP_FIELDS.filter((f) => SETUP_ADMIN_KEYS.includes(f.key) && addedSet.has(f.label));
      if (addedAdminFields.length > 0 && headerMap['Patient Name'] && fs.existsSync(paths.setupFormDataPath())) {
        const store = await WorkbookIO.withFileLock(
          paths.setupFormDataPath(),
          () => SetupFormStore.readSetupFormStore(paths.setupFormDataPath())
        );
        for (let r = 2; r <= ws.rowCount; r++) {
          if (!hasValue(ws.getCell(r, headerMap['Patient Name']).value)) continue;
          const rowRec = {
            patientName: initialPlainValue(ws.getCell(r, headerMap['Patient Name']).value, false),
            dob: headerMap['DOB'] ? initialPlainValue(ws.getCell(r, headerMap['DOB']).value, true) : '',
            initialContactDate: headerMap['Initial Contact Date'] ? initialPlainValue(ws.getCell(r, headerMap['Initial Contact Date']).value, true) : ''
          };
          const formData = SetupFormStore.lookupSetupFormInStore(store, rowRec);
          if (!formData || typeof formData !== 'object') continue;
          for (const f of addedAdminFields) {
            const col = headerMap[f.label];
            if (!col || hasValue(ws.getCell(r, col).value)) continue;
            const rawVal = f.key === 'examDoctor'
              ? (formData.examDoctor || formData.doctor || '')
              : (formData[f.key] || '');
            const val = String(rawVal || '').trim();
            if (val) ws.getCell(r, col).value = excelCellValue(val);
          }
        }
      }
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupSetupWorkbook(),
        beforeHash,
        label: 'New Patient Setup workbook',
        verify: (check) => {
          const checkWs = check.getWorksheet('New Patient Setup') || check.worksheets[0];
          const checkHeaders = new Set();
          for (let c = 1; c <= checkWs.columnCount; c++) checkHeaders.add(String(checkWs.getCell(1, c).value || '').trim());
          for (const colDef of SETUP_MIGRATABLE_COLUMNS) {
            if (!checkHeaders.has(colDef.label)) throw new Error(`${colDef.label} migration verification failed`);
          }
        }
      });
      return { migrated: true, addedColumns };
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
    let migratedColumns = new Set();
    if (forWrite) {
      const migRes = await migrateSetupWorkbook();
      migrated = !!migRes.migrated;
      migratedColumns = new Set(migRes.addedColumns || []);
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
    return { wb, ws, headerMap, filePath, fileHash, migrated, migratedColumns };
  }

  function setupRowToRecord(ws, headerMap, r, fileHash = '') {
    const rec = { _row: r };
    const presentColumns = {};
    for (const f of SETUP_FIELDS) {
      const col = headerMap[f.label];
      presentColumns[f.key] = Boolean(col);
      rec[f.key] = col ? initialPlainValue(ws.getCell(r, col).value, SETUP_DATE_KEYS.has(f.key)) : '';
    }
    rec._presentColumns = presentColumns;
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

  async function appendSetupRecord(data, actorArg) {
    const actor = resolveAuditActor(userSession, actorArg);
    const targetPath = paths.setupWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { wb, ws, headerMap, filePath, fileHash, migratedColumns } = await loadSetupWorkbook({ forWrite: true });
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
        // Never overwrite Created By / Created At or checklist audit columns on deduplicated retries.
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
        // Only backfill administrative columns when the column did not exist before this save (legacy migration).
        // If the column already existed and is blank, treat it as intentionally empty/cleared and never resurrect it on retry.
        for (const f of SETUP_FIELDS) {
          if (!SETUP_ADMIN_KEYS.includes(f.key)) continue;
          if (!migratedColumns.has(f.label)) continue;
          if (!headerMap[f.label] || !hasValue(data[f.key])) continue;
          const cell = ws.getCell(r, headerMap[f.label]);
          if (!hasValue(cell.value)) {
            cell.value = excelCellValue(data[f.key]);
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
        const finalHash = WorkbookIO.fileSha256(filePath);
        const savedRec = setupRowToRecord(ws, headerMap, r, finalHash);
        return {
          rowNumber: r,
          workbookPath: filePath,
          worksheet: ws.name,
          existing: true,
          fileHash: finalHash,
          recordHash: savedRec._recordHash,
          identity: savedRec._identity,
          signature: SetupFormStore.setupFormSignature(savedRec)
        };
      }
      const cleanData = { ...(data || {}) };
      for (const k of SETUP_AUDIT_KEYS) delete cleanData[k];
      if (!cleanData.scheduledOn) cleanData.scheduledOn = localTodayISO();
      if (!cleanData.amblyopiaStrabismus) cleanData.amblyopiaStrabismus = isAmblyopiaStrabismus(cleanData);
      if (actor.user) {
        cleanData.createdBy = actor.user;
        cleanData.createdAt = actor.at;
        for (const step of SETUP_CHECKLIST_AUDIT) {
          if (normalizeHeader(cleanData[step.field]) === 'yes') {
            cleanData[step.byKey] = actor.user;
            cleanData[step.atKey] = actor.at;
          }
        }
      }
      let target = ws.rowCount + 1;
      while (target > 2 && !hasValue(ws.getCell(target - 1, headerMap['Patient Name']).value)) target--;
      if (target < 2) target = 2;
      const row = ws.getRow(target);
      for (const f of SETUP_FIELDS) {
        const cell = row.getCell(headerMap[f.label]);
        let value = cleanData[f.key];
        if (SETUP_DATE_KEYS.has(f.key) && value) { value = toExcelDate(value, false); cell.numFmt = 'mm/dd/yyyy'; }
        else if (f.key === 'age' && hasValue(value)) value = Number(value);
        else value = excelCellValue(value);
        cell.value = value;
      }
      const writeRes = await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupSetupWorkbook(),
        beforeHash: fileHash,
        label: 'New Patient Setup workbook',
        verify: (checkWb) => { if (!(checkWb.getWorksheet('New Patient Setup') || checkWb.worksheets[0])) throw new Error('New Patient Setup verification failed.'); }
      });
      const savedRec = setupRowToRecord(ws, headerMap, target, writeRes.fileHash);
      return {
        rowNumber: target,
        workbookPath: filePath,
        worksheet: ws.name,
        existing: false,
        fileHash: writeRes.fileHash,
        recordHash: savedRec._recordHash,
        identity: savedRec._identity,
        signature: SetupFormStore.setupFormSignature(savedRec)
      };
    });
  }

  async function updateSetupRecord(rowNumber, data, guardArg, actorArg) {
    const actor = resolveAuditActor(userSession, actorArg);
    const targetPath = paths.setupWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const guard = WorkbookIO.normalizeGuard(guardArg, data);
      const preMigrationHash = WorkbookIO.fileSha256(targetPath);
      if (guard?.expectedFileHash && preMigrationHash && preMigrationHash !== guard.expectedFileHash) {
        throw Object.assign(new Error('The New Patient Setup workbook was modified externally or in another session since it was loaded. Refresh and review before saving.'), { code: 'WORKBOOK_CONFLICT' });
      }
      const { wb, ws, headerMap, filePath, fileHash, migrated, migratedColumns } = await loadSetupWorkbook({ forWrite: true });
      const effectiveExpectedHash = migrated ? '' : (guard?.expectedFileHash || '');
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r < 2 || r > ws.rowCount || !hasValue(ws.getCell(r, headerMap['Patient Name']).value)) {
        throw new Error('New Patient Setup row was not found.');
      }
      const oldRec = setupRowToRecord(ws, headerMap, r, fileHash);
      let guardCurrentRec = oldRec;
      if (migrated && migratedColumns && migratedColumns.size > 0) {
        const preMigRec = { ...oldRec };
        for (const f of SETUP_FIELDS) {
          if (migratedColumns.has(f.label)) preMigRec[f.key] = '';
        }
        preMigRec._recordHash = WorkbookIO.computeRecordHash(preMigRec);
        guardCurrentRec = preMigRec;
      }
      WorkbookIO.assertExpectedRow({
        rowNumber: r,
        currentRecord: guardCurrentRec,
        currentFileHash: fileHash,
        guard: guard ? { ...guard, expectedFileHash: effectiveExpectedHash } : null,
        entityLabel: 'New Patient Setup record'
      });
      for (const f of SETUP_FIELDS) {
        if (SETUP_AUDIT_KEYS.has(f.key) || !(f.key in data)) continue;
        const cell = ws.getCell(r, headerMap[f.label]);
        let value = data[f.key];
        if (SETUP_DATE_KEYS.has(f.key) && value) { value = toExcelDate(value, false); cell.numFmt = 'mm/dd/yyyy'; }
        else if (f.key === 'age' && hasValue(value)) value = Number(value);
        else value = excelCellValue(value);
        cell.value = value;
      }
      // Track Crystal / Initial Email checklist transitions only when actually changed.
      for (const step of SETUP_CHECKLIST_AUDIT) {
        if (!(step.field in data)) continue;
        const wasYes = normalizeHeader(oldRec[step.field]) === 'yes';
        const nowYes = normalizeHeader(data[step.field]) === 'yes';
        if (!wasYes && nowYes) {
          if (actor.user) {
            ws.getCell(r, headerMap[step.byLabel]).value = excelCellValue(actor.user);
            ws.getCell(r, headerMap[step.atLabel]).value = excelCellValue(actor.at);
          }
        } else if (wasYes && !nowYes) {
          ws.getCell(r, headerMap[step.byLabel]).value = null;
          ws.getCell(r, headerMap[step.atLabel]).value = null;
        }
      }
      const newRec = setupRowToRecord(ws, headerMap, r, fileHash);
      const oldSig = SetupFormStore.setupFormSignature(oldRec);
      const newSig = SetupFormStore.setupFormSignature(newRec);
      const needsRelink = oldSig !== newSig;
      const updatedAdminKeys = SETUP_ADMIN_KEYS.filter((k) => k in data);
      const nameChangedInExcel = ('patientName' in data) && String(oldRec.patientName || '') !== String(newRec.patientName || '');
      const needsPostRelinkPatch = (updatedAdminKeys.length > 0 || (nameChangedInExcel && !needsRelink)) && fs.existsSync(paths.setupFormDataPath());
      const needsSidecarLock = needsRelink || needsPostRelinkPatch;

      const doWriteAndRelink = async () => {
        if (needsRelink) {
          // Validate sidecar store (corruption, collisions, ambiguity) BEFORE modifying Excel
          await SetupFormStore.assertRelinkSafe(paths.setupFormDataPath(), oldRec, newRec);
        } else if (needsPostRelinkPatch) {
          // Validate sidecar store integrity before mutating Excel
          await SetupFormStore.readSetupFormStore(paths.setupFormDataPath());
        }
        const writeRes = await WorkbookIO.safeWriteWorkbook(filePath, wb, {
          backupFn: () => backupSetupWorkbook(),
          beforeHash: fileHash,
          expectedFileHash: effectiveExpectedHash,
          label: 'New Patient Setup workbook',
          verify: (checkWb) => { if (!(checkWb.getWorksheet('New Patient Setup') || checkWb.worksheets[0])) throw new Error('New Patient Setup verification failed.'); }
        });
        if (needsRelink) {
          await SetupFormStore.relinkSetupFormEntry(paths.setupFormDataPath(), oldRec, newRec, { backupDir: paths.setupBackupsDir() });
        }
        // Keep any existing sidecar formData in sync when administrative fields or patientName (e.g. casing) are updated via Setup edit.
        if (needsPostRelinkPatch) {
          const existingSidecar = await SetupFormStore.getSetupFormEntry(paths.setupFormDataPath(), newRec);
          if (existingSidecar && typeof existingSidecar === 'object') {
            const patchedForm = { ...existingSidecar };
            if (nameChangedInExcel && newRec.patientName) {
              patchedForm.patientName = newRec.patientName;
            }
            for (const k of updatedAdminKeys) {
              patchedForm[k] = data[k] === null || data[k] === undefined ? '' : String(data[k]);
            }
            if ('examDoctor' in data) {
              const nextDoc = String(data.examDoctor || '').trim();
              const nextExamType = String(newRec.examType || '').trim().toLowerCase();
              const isYoung = nextExamType === 'young child' || nextExamType === 'low functioning';
              if (!nextDoc || isYoung) patchedForm.doctor = '';
              else if (patchedForm.devExamType || patchedForm.devExamDate || patchedForm.devExamTime || patchedForm.parentMeetingDate || patchedForm.parentMeetingTime || patchedForm.doctor) {
                patchedForm.doctor = nextDoc;
              }
            }
            await SetupFormStore.saveSetupFormEntry(paths.setupFormDataPath(), newRec, patchedForm, {
              backupDir: paths.setupBackupsDir(),
              previousSignature: oldSig
            });
          }
        }
        const savedRec = setupRowToRecord(ws, headerMap, r, writeRes.fileHash);
        return {
          rowNumber: r,
          previousSignature: oldSig,
          signature: newSig,
          fileHash: writeRes.fileHash,
          recordHash: savedRec._recordHash,
          identity: savedRec._identity
        };
      };

      if (needsSidecarLock) {
        return WorkbookIO.withFileLock(paths.setupFormDataPath(), doWriteAndRelink);
      }
      return doWriteAndRelink();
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

  function identityMatchesRecord(rec, expectedIdentity) {
    if (!rec || !expectedIdentity || typeof expectedIdentity !== 'object') return false;
    const keys = Object.keys(expectedIdentity);
    if (!keys.length) return false;
    for (const key of keys) {
      const exp = WorkbookIO.normalizeText(expectedIdentity[key]);
      const cur = WorkbookIO.normalizeText(rec._identity ? rec._identity[key] : rec[key]);
      if (exp !== cur) return false;
    }
    return true;
  }

  function resolveValidatedSetupRecord(records, fileHash, rowNumber, formData, options = {}) {
    const guard = WorkbookIO.normalizeGuard(options.guard, options) || {};
    const expectedFileHash = guard.expectedFileHash || options.expectedFileHash || '';
    const expectedRecordHash = guard.expectedRecordHash || options.expectedRecordHash || '';
    const expectedIdentity = guard.expectedIdentity || options.expectedIdentity || null;
    const expectedSignature = options.expectedSignature ? String(options.expectedSignature) : '';
    const hasExplicitExpectation = !!(expectedRecordHash || expectedIdentity || expectedSignature);

    const r = Number(rowNumber);
    const recAtRow = Number.isInteger(r) ? (records.find(x => x._row === r) || null) : null;

    if (hasExplicitExpectation) {
      const rowMatchesRecord = !!(recAtRow &&
        (!expectedRecordHash || recAtRow._recordHash === expectedRecordHash) &&
        (!expectedIdentity || identityMatchesRecord(recAtRow, expectedIdentity)) &&
        (!expectedSignature || SetupFormStore.setupFormSignature(recAtRow) === expectedSignature)
      );
      if (rowMatchesRecord && (!expectedFileHash || expectedFileHash === fileHash)) {
        return recAtRow;
      }

      // If workbook changed or rows were reordered between Excel update and sidecar save,
      // locate the intended patient strictly by validated identity without guessing on homonyms.
      let candidates = [];
      if (expectedRecordHash) {
        candidates = records.filter(x => x._recordHash === expectedRecordHash);
      }
      if (!candidates.length && (expectedSignature || expectedIdentity)) {
        candidates = records.filter(x => {
          if (expectedSignature && SetupFormStore.setupFormSignature(x) !== expectedSignature) return false;
          if (expectedIdentity && !identityMatchesRecord(x, expectedIdentity)) return false;
          return !!WorkbookIO.normalizeText(x.patientName);
        });
      }
      if (candidates.length === 1) {
        return candidates[0];
      }
      if (candidates.length > 1) {
        const err = new Error('Multiple New Patient Setup records match this patient after workbook changes. Refresh and try again; no form data was overwritten.');
        err.code = 'ROW_CONFLICT';
        throw err;
      }
      const err = new Error('The New Patient Setup row moved or changed before saving its Initial Contact form. Refresh and try again; no form data was overwritten.');
      err.code = 'ROW_CONFLICT';
      throw err;
    }

    if (!recAtRow) throw new Error('New Patient Setup row was not found.');
    // Even without an explicit guard, refuse to associate mismatched patient formData with another patient's row.
    const formName = WorkbookIO.normalizeText(formData && formData.patientName);
    const rowName = WorkbookIO.normalizeText(recAtRow.patientName);
    if (formName && rowName && formName !== rowName) {
      const err = new Error('The selected New Patient Setup row belongs to a different patient. Refresh and try again; no form data was overwritten.');
      err.code = 'ROW_CONFLICT';
      throw err;
    }
    const formDob = WorkbookIO.normalizeDateKey(formData && formData.dob);
    const rowDob = WorkbookIO.normalizeDateKey(recAtRow.dob);
    if (formDob && rowDob && formDob !== rowDob) {
      const err = new Error('The selected New Patient Setup row has a different date of birth. Refresh and try again; no form data was overwritten.');
      err.code = 'ROW_CONFLICT';
      throw err;
    }
    return recAtRow;
  }

  async function getSetupFormData(rowNumber) {
    const rec = await getSetupRecord(rowNumber);
    if (!rec) return null;
    return SetupFormStore.getSetupFormEntry(paths.setupFormDataPath(), rec);
  }

  async function saveSetupFormData(rowNumber, formData, options = {}) {
    const targetPath = paths.setupWorkbookPath();
    return WorkbookIO.withFileLock(targetPath, async () => {
      const { records, fileHash } = await listSetupRecords();
      const rec = resolveValidatedSetupRecord(records, fileHash, rowNumber, formData, options);
      return SetupFormStore.saveSetupFormEntry(paths.setupFormDataPath(), rec, formData, {
        backupDir: paths.setupBackupsDir(),
        previousSignature: options?.previousSignature || ''
      });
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
  ipcMain.handle('setup:add-from-initial', async (_, formData) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => appendSetupRecord(setupPayloadFromInitial(formData), actor));
  });
  ipcMain.handle('setup:add', async (_, data) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => appendSetupRecord(data, actor));
  });
  ipcMain.handle('setup:update', async (_, rowNumber, data, guardArg) => {
    const actor = resolveAuditActor(userSession);
    return queueWrite(() => updateSetupRecord(rowNumber, data, guardArg, actor));
  });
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
