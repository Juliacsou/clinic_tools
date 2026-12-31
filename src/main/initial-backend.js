'use strict';

const fs = require('fs');
const fsp = fs.promises;
const path = require('path');
const ExcelJS = require('exceljs');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');
const WorkbookSettings = require('../workbook-settings');
const WorkbookIO = require('../workbook-io');
const Family = require('../initial-family');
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

const INITIAL_FIELDS = [
  { key: 'patientName', label: 'Patient Name', aliases: ['patient name'] },
  { key: 'age', label: 'Age', aliases: ['age'] },
  { key: 'initialContactDate', label: 'Date of Initial Contact', aliases: ['date of initial contact', 'initial contact date'] },
  { key: 'depositNeeded', label: 'Deposit needed?', aliases: ['deposit needed?', 'deposit needed'] },
  { key: 'depositTaken', label: 'Deposit taken?', aliases: ['deposit taken?', 'deposit taken'] },
  { key: 'referralSource', label: 'Referral Source', aliases: ['referral source'] },
  { key: 'examScheduled', label: 'Exam Scheduled (date)', aliases: ['exam scheduled (date)', 'exam scheduled', 'exam scheduled date'] },
  { key: 'examType', label: 'Exam Type', aliases: ['exam type'] },
  { key: 'parentMeeting', label: 'Parent Meeting (date)', aliases: ['parent meeting (date)', 'parent meeting', 'parent meeting date'] }
];

function deriveDepositState(rec) {
  const needed = normalizeHeader(rec.depositNeeded);
  const taken = normalizeHeader(rec.depositTaken);
  if (taken === 'yes' || taken.startsWith('yes ')) return 'Paid';
  if (needed === 'no') return 'No deposit required';
  if (taken === 'no/fes' || taken === 'no fes' || taken === 'fes') return 'No payment required';
  if (needed === 'yes') return 'Pending';
  return 'Needs review';
}

function cleanPdfText(v) { return String(v ?? '').replace(/[\r\n]+/g, ' ').trim(); }
function drawTextFit(page, text, x, y, maxWidth, opts = {}) {
  if (!text) return;
  const font = opts.font;
  let size = opts.size || 9;
  const t = cleanPdfText(text);
  while (size > 6 && font.widthOfTextAtSize(t, size) > maxWidth) size -= 0.4;
  page.drawText(t, { x, y, size, font, color: rgb(0, 0, 0) });
}
function drawMultiline(page, text, x, yTop, width, height, opts = {}) {
  if (!text) return;
  const font = opts.font;
  const size = opts.size || 8.5;
  const lineHeight = opts.lineHeight || 10.5;
  const words = String(text).replace(/\r/g, '').split(/\s+/);
  const lines = [];
  let cur = '';
  for (const w of words) {
    const test = cur ? `${cur} ${w}` : w;
    if (font.widthOfTextAtSize(test, size) <= width) cur = test;
    else { if (cur) lines.push(cur); cur = w; }
  }
  if (cur) lines.push(cur);
  const maxLines = Math.floor(height / lineHeight);
  lines.slice(0, maxLines).forEach((line, i) => page.drawText(line, { x, y: yTop - i * lineHeight, size, font, color: rgb(0, 0, 0) }));
}
function drawCheck(page, checked, x, y, font) { if (checked) page.drawText('X', { x, y, size: 9, font, color: rgb(0, 0, 0) }); }
function formatPdfDate(v) { if (!v) return ''; const [y, m, d] = String(v).slice(0, 10).split('-'); return y && m && d ? `${m}/${d}/${y}` : String(v); }
function formatPdfTime(v) {
  if (!v) return '';
  const x = String(v).trim();
  let m = x.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (m) {
    const h = Number(m[1]), min = Number(m[2]);
    if (h < 1 || h > 12 || min < 0 || min > 59) return x;
    return `${h}:${String(min).padStart(2, '0')} ${m[3].toUpperCase()}`;
  }
  m = x.match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return x;
  const hh = Number(m[1]), min = Number(m[2]);
  if (hh < 0 || hh > 23 || min < 0 || min > 59) return x;
  const ap = hh >= 12 ? 'PM' : 'AM';
  const h = hh % 12 || 12;
  return `${h}:${String(min).padStart(2, '0')} ${ap}`;
}

function registerInitialBackend({ ipcMain, dialog, shell, getMainWindow, paths, queueWrite }) {
  const allowedGeneratedPdfs = new Set();

  function getInitialSettings() {
    return WorkbookSettings.readWorkbookSetting(paths.initialSettingsPath());
  }
  async function saveInitialSettings(settings) {
    await WorkbookSettings.writeWorkbookSetting(paths.initialSettingsPath(), settings);
  }
  async function analyzeInitialWorkbook(filePath) {
    return analyzeWorkbookByFieldAliases(filePath, INITIAL_FIELDS);
  }
  function currentInitialWorkbookPath() {
    const settings = getInitialSettings();
    if (settings?.workbookPath && fs.existsSync(settings.workbookPath)) return settings.workbookPath;
    return paths.initialSimulationPath();
  }
  async function initialWorkbookInfo() {
    const settings = getInitialSettings();
    const workbook = currentInitialWorkbookPath();
    const analysis = await analyzeInitialWorkbook(workbook);
    const usingSimulation = path.resolve(workbook) === path.resolve(paths.initialSimulationPath());
    return { workbookPath: workbook, usingSimulation, analysis, configured: !!settings?.workbookPath };
  }
  async function backupInitialWorkbook(filePath) {
    const base = sanitizeName(path.basename(filePath, path.extname(filePath)));
    return createWorkbookBackup(filePath, paths.initialBackupsDir(), base);
  }

  function initialRowToRecord(ws, analysis, r, fileHash = '') {
    const dateKeys = new Set(['initialContactDate', 'examScheduled', 'parentMeeting']);
    const rec = { _row: r };
    for (const f of INITIAL_FIELDS) {
      const col = analysis.mapping[f.key];
      rec[f.key] = col ? initialPlainValue(ws.getRow(r).getCell(col).value, dateKeys.has(f.key)) : '';
    }
    rec._depositState = deriveDepositState(rec);
    rec._fileHash = fileHash;
    rec._recordHash = WorkbookIO.computeRecordHash(rec);
    rec._identity = {
      patientName: rec.patientName || '',
      initialContactDate: rec.initialContactDate || ''
    };
    return rec;
  }

  function writeInitialRowFields(row, analysis, data) {
    const dateKeys = new Set(['initialContactDate', 'examScheduled', 'parentMeeting']);
    for (const f of INITIAL_FIELDS) {
      const cell = row.getCell(analysis.mapping[f.key]);
      let value = data[f.key];
      if (dateKeys.has(f.key) && value) {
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

  async function appendInitialTracking(data) {
    const filePath = currentInitialWorkbookPath();
    return WorkbookIO.withFileLock(filePath, async () => {
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const analysis = await analyzeInitialWorkbook(filePath);
      if (analysis.score < INITIAL_FIELDS.length) {
        const missing = INITIAL_FIELDS.filter(f => !analysis.mapping[f.key]).map(f => f.label);
        throw new Error(`The selected spreadsheet is missing required columns: ${missing.join(', ')}.`);
      }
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
      writeInitialRowFields(row, analysis, data);
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupInitialWorkbook(filePath),
        beforeHash,
        label: 'tracking workbook',
        verify: (checkWb) => {
          if (!checkWb.getWorksheet(analysis.worksheet)) throw new Error('Payment Tracking verification failed.');
        }
      });
      return { rowNumber: target, workbookPath: filePath, worksheet: analysis.worksheet };
    });
  }

  // One workbook transaction for all siblings. Never overwrite existing patient rows.
  async function appendInitialFamilyTracking(records) {
    if (!Array.isArray(records) || records.length < 2 || records.length > 8) throw new Error('Select 2 to 8 patients.');
    Family.collectNames(records);
    const filePath = currentInitialWorkbookPath();
    return WorkbookIO.withFileLock(filePath, async () => {
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const analysis = await analyzeInitialWorkbook(filePath);
      if (analysis.score < INITIAL_FIELDS.length) throw new Error('The connected tracking Excel has missing fields.');
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet(analysis.worksheet);
      const patientCol = analysis.mapping.patientName;
      let lastUsed = analysis.headerRow;
      const existingRecords = [];
      for (let r = analysis.headerRow + 1; r <= ws.rowCount; r++) {
        if (!hasValue(ws.getRow(r).getCell(patientCol).value)) continue;
        lastUsed = r;
        existingRecords.push(initialRowToRecord(ws, analysis, r, beforeHash));
      }
      const results = [];
      let added = 0;
      for (const data of records) {
        const matching = existingRecords.filter((rec) => WorkbookIO.isSafePaymentDuplicate(rec, data));
        if (matching.length === 1) {
          results.push({ patientName: data.patientName, rowNumber: matching[0]._row, worksheet: ws.name, existing: true });
          continue;
        }
        const target = ++lastUsed;
        const prev = target > analysis.headerRow + 1 ? ws.getRow(target - 1) : null;
        const row = ws.getRow(target);
        if (prev) {
          for (let c = 1; c <= ws.columnCount; c++) {
            try { row.getCell(c).style = JSON.parse(JSON.stringify(prev.getCell(c).style || {})); } catch {}
          }
          row.height = prev.height;
        }
        writeInitialRowFields(row, analysis, data);
        existingRecords.push({ _row: target, ...data });
        results.push({ patientName: data.patientName, rowNumber: target, worksheet: ws.name, existing: false });
        added++;
      }
      if (added) {
        await WorkbookIO.safeWriteWorkbook(filePath, wb, {
          backupFn: () => backupInitialWorkbook(filePath),
          beforeHash,
          label: 'tracking workbook',
          verify: (checkWb) => {
            if (!checkWb.getWorksheet(analysis.worksheet)) throw new Error('Payment Tracking family verification failed.');
          }
        });
      }
      return { results, workbookPath: filePath, worksheet: ws.name, added };
    });
  }

  async function listInitialTracking() {
    const filePath = currentInitialWorkbookPath();
    const fileHash = WorkbookIO.fileSha256(filePath);
    const analysis = await analyzeInitialWorkbook(filePath);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(filePath);
    const ws = wb.getWorksheet(analysis.worksheet);
    const out = [];
    for (let r = analysis.headerRow + 1; r <= ws.rowCount; r++) {
      const patientCell = ws.getRow(r).getCell(analysis.mapping.patientName);
      if (!hasValue(patientCell.value)) continue;
      out.push(initialRowToRecord(ws, analysis, r, fileHash));
    }
    return { records: out, workbookPath: filePath, worksheet: analysis.worksheet, headerRow: analysis.headerRow, fileHash };
  }

  async function getInitialTrackingRecord(rowNumber) {
    const result = await listInitialTracking();
    return result.records.find(r => r._row === Number(rowNumber)) || null;
  }

  async function updateInitialTracking(rowNumber, data, guardArg) {
    const filePath = currentInitialWorkbookPath();
    return WorkbookIO.withFileLock(filePath, async () => {
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const analysis = await analyzeInitialWorkbook(filePath);
      if (analysis.score < INITIAL_FIELDS.length) {
        const missing = INITIAL_FIELDS.filter(f => !analysis.mapping[f.key]).map(f => f.label);
        throw new Error(`The selected spreadsheet is missing required columns: ${missing.join(', ')}.`);
      }
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet(analysis.worksheet);
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r <= analysis.headerRow || r > ws.rowCount || !hasValue(ws.getRow(r).getCell(analysis.mapping.patientName).value)) {
        throw new Error('Tracking row was not found.');
      }
      const guard = WorkbookIO.normalizeGuard(guardArg, data);
      const currentRec = initialRowToRecord(ws, analysis, r, beforeHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: currentRec, currentFileHash: beforeHash, guard, entityLabel: 'Payment Tracking record' });
      writeInitialRowFields(ws.getRow(r), analysis, data);
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupInitialWorkbook(filePath),
        beforeHash,
        expectedFileHash: guard?.expectedFileHash,
        label: 'tracking workbook',
        verify: (checkWb) => {
          if (!checkWb.getWorksheet(analysis.worksheet)) throw new Error('Payment Tracking verification failed.');
        }
      });
      return { rowNumber: r, workbookPath: filePath, worksheet: analysis.worksheet };
    });
  }

  async function deleteInitialTracking(rowNumber, guardArg) {
    const filePath = currentInitialWorkbookPath();
    return WorkbookIO.withFileLock(filePath, async () => {
      const beforeHash = WorkbookIO.fileSha256(filePath);
      const analysis = await analyzeInitialWorkbook(filePath);
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = wb.getWorksheet(analysis.worksheet);
      const r = Number(rowNumber);
      if (!Number.isInteger(r) || r <= analysis.headerRow || r > ws.rowCount) throw new Error('Tracking row was not found.');
      const patientName = initialPlainValue(ws.getRow(r).getCell(analysis.mapping.patientName).value);
      if (!patientName) throw new Error('Tracking row was not found.');
      const guard = WorkbookIO.normalizeGuard(guardArg);
      const currentRec = initialRowToRecord(ws, analysis, r, beforeHash);
      WorkbookIO.assertExpectedRow({ rowNumber: r, currentRecord: currentRec, currentFileHash: beforeHash, guard, entityLabel: 'Payment Tracking record' });
      // Remove the actual Excel row so the patient disappears from the monthly tracking sheet.
      ws.spliceRows(r, 1);
      await WorkbookIO.safeWriteWorkbook(filePath, wb, {
        backupFn: () => backupInitialWorkbook(filePath),
        beforeHash,
        expectedFileHash: guard?.expectedFileHash,
        label: 'tracking workbook',
        verify: (checkWb) => {
          if (!checkWb.getWorksheet(analysis.worksheet)) throw new Error('Payment Tracking verification failed.');
        }
      });
      return { deleted: true, patientName, workbookPath: filePath, worksheet: analysis.worksheet };
    });
  }

  async function generateInitialPdf(formData, outputPath) {
    const template = paths.templatePath('Initial_Contact_Form_2026.pdf');
    const bytes = await fsp.readFile(template);
    const pdf = await PDFDocument.load(bytes, { ignoreEncryption: true });
    // The clinic template contains default values in a few interactive fields
    // (for example Grade, Exam Type and Credit Card Type). Clear those defaults
    // before flattening so our generated values never overlap the template values.
    try {
      const form = pdf.getForm();
      for (const field of form.getFields()) {
        try {
          if (typeof field.setText === 'function') field.setText('');
          else if (typeof field.uncheck === 'function') field.uncheck();
          else if (typeof field.clear === 'function') field.clear();
        } catch {}
      }
      form.flatten();
    } catch {}
    const font = await pdf.embedFont(StandardFonts.Helvetica);
    const pages = pdf.getPages();
    const p1 = pages[0], p2 = pages[1], p3 = pages[2];
    // Page 1 demographics
    drawTextFit(p1, formatPdfDate(formData.date), 70, 635, 70, { font, size: 10.5 });
    drawTextFit(p1, formData.patientName, 213, 635, 242, { font, size: 10.5 });
    drawTextFit(p1, formData.age, 497, 651, 55, { font, size: 11 });
    drawTextFit(p1, formatPdfDate(formData.dob), 497, 629, 95, { font, size: 10.5 });
    drawTextFit(p1, formData.parentName, 113, 610, 232, { font, size: 10.5 });
    drawTextFit(p1, formData.phone, 401, 607, 145, { font, size: 10.5 });
    drawTextFit(p1, formData.email, 116, 582, 247, { font, size: 10 });
    drawTextFit(p1, formData.grade, 483, 582, 68, { font, size: 11 });
    drawTextFit(p1, formData.referralSource, 274, 552, 292, { font, size: 10 });
    // Doctor referral checkboxes
    drawCheck(p1, formData.doctorAmblyopia, 238, 483, font);
    drawCheck(p1, formData.doctorStrabismus, 296, 483, font);
    drawCheck(p1, formData.doctorConvergence, 410, 484, font);
    drawCheck(p1, formData.glassesContacts === 'Yes', 302, 469, font);
    drawCheck(p1, formData.glassesContacts === 'No', 334, 469, font);
    drawCheck(p1, formData.newRx === 'Yes', 190, 454, font);
    drawCheck(p1, formData.newRx === 'No', 223, 454, font);
    drawMultiline(p1, formData.doctorNotes, 76, 438, 485, 58, { font, size: 9.5, lineHeight: 11 });
    const symptomPos = {
      school: [36, 305], blurry: [35, 290], close: [35, 276], academic: [35, 263], trauma: [35, 246],
      losing: [201, 304], amblyopia: [201, 290], blinking: [202, 274], reversals: [202, 260], special: [203, 245],
      tired: [362, 303], headaches: [362, 290], adhd: [362, 277], bumping: [363, 262], comprehension: [361, 244], covers: [467, 303]
    };
    for (const [k, pos] of Object.entries(symptomPos)) drawCheck(p1, !!formData[`sym_${k}`], pos[0], pos[1], font);
    drawMultiline(p1, formData.nonDoctorNotes, 76, 214, 462, 62, { font, size: 9.5, lineHeight: 11 });
    // Page 2 appointment fields
    if (formData.youngExamType) drawTextFit(p2, formData.youngExamType, 104, 635, 95, { font, size: 10.5 });
    drawTextFit(p2, formatPdfDate(formData.youngExamDate), 239, 634, 104, { font, size: 10.5 });
    drawTextFit(p2, formatPdfTime(formData.youngExamTime), 370, 634, 196, { font, size: 10.5 });
    drawCheck(p2, !!formData.youngWaitingList, 461, 614, font);
    if (formData.doctor === 'Dr. McDermed') drawCheck(p2, true, 188, 452, font);
    if (formData.doctor === 'Dr. Chi') drawCheck(p2, true, 319, 453, font);
    drawTextFit(p2, formData.devExamType, 108, 439, 90, { font, size: 10.5 });
    drawTextFit(p2, formatPdfDate(formData.devExamDate), 239, 438, 96, { font, size: 10.5 });
    drawTextFit(p2, formatPdfTime(formData.devExamTime), 370, 438, 196, { font, size: 10.5 });
    drawTextFit(p2, formatPdfDate(formData.parentMeetingDate), 239, 422, 96, { font, size: 10.5 });
    drawTextFit(p2, formatPdfTime(formData.parentMeetingTime), 370, 422, 196, { font, size: 10.5 });
    drawCheck(p2, !!formData.devWaitingList, 465, 403, font);
    drawTextFit(p2, formData.email, 259, 343, 100, { font, size: 9.5 });
    drawTextFit(p2, formData.cardType, 52, 243, 68, { font, size: 10 });
    drawTextFit(p2, formData.cardNumber, 179, 243, 212, { font, size: 10 });
    drawTextFit(p2, formData.cardExpiration, 468, 243, 75, { font, size: 10 });
    drawTextFit(p2, formData.cardholderName, 48, 191, 145, { font, size: 10 });
    drawTextFit(p2, formData.cardZip, 238, 191, 143, { font, size: 10 });
    drawTextFit(p2, formData.cardCode, 455, 191, 78, { font, size: 10 });
    drawTextFit(p3, formData.vtCostPerSession, 460, 488, 32, { font, size: 10 });
    const outBytes = await pdf.save();
    await fsp.writeFile(outputPath, outBytes);
  }

  const allowedInitialWorkbooks = new Set();

  ipcMain.handle('initial:info', async () => initialWorkbookInfo());
  ipcMain.handle('initial:choose-workbook', async () => {
    const result = await dialog.showOpenDialog(getMainWindow(), { properties: ['openFile'], filters: [{ name: 'Excel Workbooks', extensions: ['xlsx'] }] });
    if (result.canceled || !result.filePaths[0]) return null;
    const filePath = path.resolve(result.filePaths[0]);
    allowedInitialWorkbooks.add(filePath);
    const analysis = await analyzeInitialWorkbook(filePath);
    return { filePath, analysis };
  });
  ipcMain.handle('initial:connect-workbook', async (_, filePath) => {
    if (!filePath || typeof filePath !== 'string' || !filePath.trim()) throw new Error('Invalid workbook path.');
    const resolved = path.resolve(filePath);
    if (path.extname(resolved).toLowerCase() !== '.xlsx') throw new Error('Only .xlsx Excel workbooks can be connected.');
    if (!allowedInitialWorkbooks.has(resolved)) throw new Error('Select the workbook through the file picker before connecting it.');
    if (!fs.existsSync(resolved) || !fs.statSync(resolved).isFile()) throw new Error('Selected Excel workbook was not found.');
    const analysis = await analyzeInitialWorkbook(resolved);
    const missing = INITIAL_FIELDS.filter(f => !analysis.mapping[f.key]).map(f => f.label);
    if (missing.length) throw new Error(`This workbook cannot be connected yet. Missing columns: ${missing.join(', ')}.`);
    await saveInitialSettings({ workbookPath: resolved, worksheet: analysis.worksheet, headerRow: analysis.headerRow, connectedAt: new Date().toISOString() });
    return initialWorkbookInfo();
  });
  ipcMain.handle('initial:use-simulation', async () => {
    await WorkbookSettings.clearWorkbookSetting(paths.initialSettingsPath());
    return initialWorkbookInfo();
  });
  ipcMain.handle('initial:open-workbook', async () => {
    const filePath = currentInitialWorkbookPath();
    if (!fs.existsSync(filePath)) throw new Error('Payment Tracking Excel workbook was not found.');
    const result = await shell.openPath(filePath);
    if (result) throw new Error(result);
    return true;
  });
  ipcMain.handle('initial:list-tracking', async () => listInitialTracking());
  ipcMain.handle('initial:get-tracking', async (_, rowNumber) => getInitialTrackingRecord(rowNumber));
  ipcMain.handle('initial:update-tracking', (_, rowNumber, data, guardArg) => queueWrite(() => updateInitialTracking(rowNumber, data, guardArg)));
  ipcMain.handle('initial:delete-tracking', (_, rowNumber, guardArg) => queueWrite(() => deleteInitialTracking(rowNumber, guardArg)));
  ipcMain.handle('initial:generate-pdf', async (_, formData) => {
    if (!String(formData.patientName || '').trim()) throw new Error('Patient Name is required.');
    const baseName = `${sanitizeName(formData.patientName)}_${formData.date || new Date().toISOString().slice(0, 10)}_Initial_Contact.pdf`;
    const localPath = path.join(paths.initialFormsDir(), baseName);
    const save = await dialog.showSaveDialog(getMainWindow(), { title: 'Save Initial Contact PDF', defaultPath: baseName, filters: [{ name: 'PDF Document', extensions: ['pdf'] }] });
    if (save.canceled || !save.filePath) return null;
    await generateInitialPdf(formData, localPath);
    if (path.resolve(save.filePath) !== path.resolve(localPath)) await fsp.copyFile(localPath, save.filePath);
    allowedGeneratedPdfs.add(path.resolve(localPath));
    allowedGeneratedPdfs.add(path.resolve(save.filePath));
    return { localPath, exportedPath: save.filePath, filename: baseName };
  });
  // Generate a PDF for every child, in one chosen directory, without replacing existing files.
  ipcMain.handle('initial:generate-family-pdfs', async (_, patients) => {
    Family.collectNames(patients);
    if (patients.length < 2) throw new Error('Add a sibling before using the family export.');
    const picked = await dialog.showOpenDialog(getMainWindow(), {
      title: 'Choose folder for sibling Initial Contact PDFs',
      properties: ['openDirectory', 'createDirectory']
    });
    if (picked.canceled || !picked.filePaths?.[0]) return null;
    const directory = picked.filePaths[0];
    const files = [];
    const created = [];
    try {
      for (const patient of patients) {
        const stem = `${sanitizeName(patient.patientName)}_${String(patient.date || new Date().toISOString().slice(0, 10)).replace(/[^0-9-]/g, '')}_Initial_Contact`;
        let filename = `${stem}.pdf`, n = 2;
        while (fs.existsSync(path.join(directory, filename))) filename = `${stem}_${n++}.pdf`;
        const exportedPath = path.join(directory, filename);
        // This path is never reused or overwritten; if export fails no partial files remain.
        await generateInitialPdf(patient, exportedPath);
        created.push(exportedPath);
        allowedGeneratedPdfs.add(path.resolve(exportedPath));
        files.push({ patientName: patient.patientName, localPath: exportedPath, exportedPath, filename });
      }
      return { files, directory };
    } catch (err) {
      await Promise.all(created.map(f => fsp.unlink(f).catch(() => {})));
      throw err;
    }
  });
  ipcMain.handle('initial:save-family-tracking', (_, records) => queueWrite(() => appendInitialFamilyTracking(records)));
  ipcMain.handle('initial:open-pdf', async (_, filePath) => {
    if (!filePath || typeof filePath !== 'string') throw new Error('Generated PDF was not found.');
    const resolved = path.resolve(filePath);
    if (path.extname(resolved).toLowerCase() !== '.pdf') throw new Error('Only PDF files can be opened here.');
    const formsRoot = path.resolve(paths.initialFormsDir());
    const insideForms = resolved.startsWith(formsRoot + path.sep);
    if (!insideForms && !allowedGeneratedPdfs.has(resolved)) {
      throw new Error('Only Initial Contact PDFs generated by Clinic Tools can be opened here.');
    }
    if (!fs.existsSync(resolved)) throw new Error('Generated PDF was not found.');
    const result = await shell.openPath(resolved);
    if (result) throw new Error(result);
    return true;
  });
  ipcMain.handle('initial:save-tracking', (_, data) => queueWrite(() => appendInitialTracking(data)));
}

module.exports = { registerInitialBackend, INITIAL_FIELDS };
