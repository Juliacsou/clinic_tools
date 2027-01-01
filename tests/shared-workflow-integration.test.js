'use strict';

const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const vm = require('node:vm');
const zlib = require('node:zlib');
const ExcelJS = require('exceljs');
const { PDFDocument } = require('pdf-lib');

const Family = require('../src/initial-family');
const WorkbookIO = require('../src/workbook-io');
const WorkbookSettings = require('../src/workbook-settings');
const SetupFormStore = require('../src/setup-form-store');
const {
  createSessionUserStore,
  formatAuditTimestamp,
  findLastUsedColumn,
  peekCellValue
} = require('../src/main/audit-user');
const { createClinicPaths } = require('../src/main/paths');
const { registerInitialBackend } = require('../src/main/initial-backend');
const { registerSetupBackend, SETUP_FIELDS } = require('../src/main/setup-backend');
const { registerReferralsBackend, DATA_HEADERS } = require('../src/main/referrals-backend');
const { registerWaitlistBackend } = require('../src/main/waitlist-backend');
const { registerIncompleteBackend, INCOMPLETE_HEADERS } = require('../src/main/incomplete-backend');
const { registerCancellationsBackend, CANCELLATION_FIELDS } = require('../src/main/cancellations-backend');
const registerWeeklyBackend = require('../src/weekly-backend');
const registerMonthlyBackend = require('../src/monthly-backend');

const ROOT = path.resolve(__dirname, '..');
const OFFICIAL_PDF_SHA256 = 'df7d1e0805eb1c37b9ccc636a5b7fc955b8ffcd61c3d1835a1f631212c08864e';
const OFFICIAL_SCRIPT_SHA256 = 'fceebed841c92e1aa8b72e7bb32293b084a4e97bf8932c40d7cb36d2999c3378';

function makeMockIpc() {
  const handlers = new Map();
  return {
    ipcMain: { handle(channel, fn) { handlers.set(channel, fn); } },
    async invoke(channel, ...args) {
      const fn = handlers.get(channel);
      if (!fn) throw new Error(`Missing IPC handler: ${channel}`);
      return fn({}, ...args);
    }
  };
}

function getRowHeaders(ws, headerRow = 1) {
  const out = [];
  const lastCol = findLastUsedColumn(ws);
  for (let c = 1; c <= lastCol; c++) {
    const v = String(peekCellValue(ws, headerRow, c) ?? '').trim();
    if (v) out.push(v);
  }
  return out;
}

function decodePdfHexStrings(streamText) {
  return streamText.replace(/<([0-9A-Fa-f]{4,})>/g, (match, hex) => {
    if (hex.length % 2 !== 0) return match;
    try { return Buffer.from(hex, 'hex').toString('latin1'); } catch { return match; }
  });
}

function extractDecompressedPdfText(pdfBuffer) {
  // Collect both uncompressed PDF text and inflated FlateDecode streams (including hex-encoded
  // text drawn by pdf-lib) so we can verify drawn text accurately without external tools.
  const raw = pdfBuffer.toString('latin1');
  const chunks = [raw, decodePdfHexStrings(raw)];
  const streamRe = /stream\r?\n([\s\S]*?)\r?\nendstream/g;
  let m;
  while ((m = streamRe.exec(raw)) !== null) {
    try {
      const inflated = zlib.inflateSync(Buffer.from(m[1], 'latin1')).toString('latin1');
      chunks.push(inflated, decodePdfHexStrings(inflated));
    } catch {
      // Non-Flate stream (images/fonts) — ignore
    }
  }
  return chunks.join('\n');
}

function evaluateOfficialScripts() {
  const src = fs.readFileSync(path.join(ROOT, 'src', 'renderer', 'initial-contact.js'), 'utf8');
  const sandbox = { window: {}, document: {}, console, Date, Math, JSON, Object, Array, String, Number, Boolean, RegExp, Set, Map };
  vm.createContext(sandbox);
  vm.runInContext(src, sandbox, { filename: 'initial-contact.js' });
  return {
    standard: sandbox.initialScriptSections('standard'),
    concussion: sandbox.initialScriptSections('concussion'),
    amblyopia: sandbox.initialScriptSections('amblyopia')
  };
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'clinic-stage4-e2e-'));
  try {
    // =========================================================================
    // 1. Isolated workspace with legacy pre-Stage-1/3 workbooks + formulas/styles/untitled cols
    // =========================================================================
    const dataDir = path.join(tmp, 'data');
    const userData = path.join(tmp, 'userData');
    const externalDir = path.join(tmp, 'external');
    const pdfExportDir = path.join(tmp, 'exported-pdfs');
    fs.mkdirSync(dataDir, { recursive: true });
    fs.mkdirSync(userData, { recursive: true });
    fs.mkdirSync(externalDir, { recursive: true });
    fs.mkdirSync(pdfExportDir, { recursive: true });

    const paths = createClinicPaths({
      app: { isPackaged: false, getPath: () => userData },
      appRoot: () => ROOT,
      dataDir: () => dataDir
    });

    let clockMs = new Date(2026, 5, 15, 9, 30, 0).getTime(); // 2026-06-15 09:30:00
    const advanceClock = (seconds = 60) => { clockMs += seconds * 1000; };
    const expectedNow = () => formatAuditTimestamp(new Date(clockMs));
    const userSession = createSessionUserStore({ nowFn: () => new Date(clockMs) });

    const ipc = makeMockIpc();
    let writeChain = Promise.resolve();
    const queueWrite = (fn) => {
      const next = writeChain.then(fn, fn);
      writeChain = next.catch(() => {});
      return next;
    };

    const dialog = {
      showOpenDialog: async () => ({ canceled: false, filePaths: [pdfExportDir] }),
      showSaveDialog: async (_, opts) => ({ canceled: false, filePath: path.join(pdfExportDir, opts?.defaultPath || 'out.pdf') })
    };
    const shell = { openPath: async () => '' };
    const backendCtx = { ipcMain: ipc.ipcMain, dialog, shell, getMainWindow: () => ({}), paths, queueWrite, userSession };

    const { markMatchingReferralScheduled } = registerReferralsBackend(backendCtx);
    registerInitialBackend(backendCtx);
    registerSetupBackend(backendCtx);
    registerIncompleteBackend({ ...backendCtx, markMatchingReferralScheduled });
    registerWaitlistBackend(backendCtx);
    registerCancellationsBackend(backendCtx);
    registerWeeklyBackend({ ipcMain: ipc.ipcMain, dialog, shell, mainWindow: () => ({}), dataDir: () => dataDir, queueWrite });
    registerMonthlyBackend({ ipcMain: ipc.ipcMain, dialog, shell, mainWindow: () => ({}), dataDir: () => dataDir, queueWrite });

    // Seed Payment Tracking simulation file from template
    fs.mkdirSync(path.dirname(paths.initialSimulationPath()), { recursive: true });
    fs.copyFileSync(
      path.join(ROOT, 'assets', 'Initial_Contact_Tracking_SIMULATION.xlsx'),
      paths.initialSimulationPath()
    );

    const yellowFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };

    // 1a) Legacy 18-col Setup workbook + legacy sidecar + untitled formula col 19 + extra named col 20
    fs.mkdirSync(path.dirname(paths.setupWorkbookPath()), { recursive: true });
    const setupWb = new ExcelJS.Workbook();
    const setupWs = setupWb.addWorksheet('New Patient Setup');
    setupWs.addRow(SETUP_FIELDS.slice(0, 18).map((f) => f.label));
    setupWs.getCell(1, 20).value = 'Clinic Extra';
    setupWs.addRow([
      '2026-01-15', 'Legacy E2E Child', { formula: '4+5', result: 9 }, '2017-01-15', 'Legacy Guardian',
      '555-000-1000', 'legacy.e2e@example.invalid', '3rd', 'School', 'VDE', '2026-02-10', '10:00 AM',
      '2026-02-17', '2:00 PM', 'YES', '', '', 'Legacy setup note'
    ]);
    setupWs.getCell(2, 19).value = { formula: '20+22', result: 42 };
    setupWs.getCell(2, 20).value = 'Legacy Custom Setup';
    await setupWb.xlsx.writeFile(paths.setupWorkbookPath());

    // Legacy sidecar storing official doctor for Legacy E2E Child (pre-Stage 1)
    await SetupFormStore.writeSetupFormStore(paths.setupFormDataPath(), {
      entries: [{
        signature: SetupFormStore.setupFormSignature({ patientName: 'Legacy E2E Child', dob: '2017-01-15', initialContactDate: '2026-01-15' }),
        aliases: [],
        updatedAt: '2026-01-15T12:00:00.000Z',
        formData: {
          date: '2026-01-15',
          patientName: 'Legacy E2E Child',
          dob: '2017-01-15',
          devExamType: 'VDE',
          doctor: 'Dr. McDermed'
        }
      }]
    });

    // 1b) Legacy 18-col Referrals workbook + untitled formula col 19
    const refWb = new ExcelJS.Workbook();
    const refWs = refWb.addWorksheet('Referrals');
    refWs.addRow(DATA_HEADERS.slice(0, 18));
    refWs.addRow([
      '2026-01-16', 'Legacy E2E Referral', 8, '2018-01-16', 'Eye strain', 'VDE',
      '2026-01-17T09:00', 'Legacy voicemail', '', '', '', '', '', '', '', '', '', ''
    ]);
    refWs.getCell(2, 19).value = { formula: '5*5', result: 25 };
    await refWb.xlsx.writeFile(paths.defaultReferralWorkbookPath());

    // 1c) Legacy external Waitlist workbook (4 tabs) + formula + styled untitled col
    const waitlistPath = path.join(externalDir, 'Current_Waitlist_Fictional.xlsx');
    const wlWb = new ExcelJS.Workbook();
    const wlTest = wlWb.addWorksheet('Testings');
    wlTest.addRow(['', 'Patient Name', 'Type', 'Doctor', 'Day/Time Pref', 'Date Sched.', 'Notes']);
    wlTest.addRow(['2026-01-18', 'Legacy WL Child', 'VDE', 'Dr Jenna', 'Mornings', '2026-03-01', { formula: '"W"&2', result: 'W2' }]);
    wlTest.getCell(2, 8).fill = yellowFill;
    wlWb.addWorksheet("PC's").addRow(['Date', "Patient's Name", 'Doctor', 'Testing Date', 'PC Date', 'Note', 'Contacted']);
    wlWb.addWorksheet('Follow-up').addRow(['Date', "Patient's Name", 'Type', 'Doctor', 'Day/Time Pref.', 'Date scheduled', 'Request', 'Notes']);
    wlWb.addWorksheet('Annuals').addRow(['Date', 'Patient Name', 'Doctor', 'Due', 'Date Sched.', 'Notes', 'Offered']);
    await wlWb.xlsx.writeFile(waitlistPath);
    await WorkbookSettings.writeWorkbookSetting(paths.waitlistSettingsPath(), { workbookPath: waitlistPath });

    // 1d) Legacy 13-col Schedule Incomplete workbook + untitled formula col 14
    const incWb = new ExcelJS.Workbook();
    const incWs = incWb.addWorksheet('Schedule Incomplete');
    incWs.addRow(INCOMPLETE_HEADERS.filter((h) => h !== 'Amblyopia/Strabismus'));
    incWs.addRow([
      '2026-01-19', 'Legacy Inc Child', 7, '2019-01-19', 'Legacy Mom', '555-000-2000', 'inc.legacy@example.invalid',
      '2nd', 'Website', 'Follow-up', 'Legacy incomplete note', '2026-01-19T12:00:00Z',
      JSON.stringify({ patientName: 'Legacy Inc Child', dob: '2019-01-19', doctorAmblyopia: true })
    ]);
    incWs.getCell(2, 14).value = { formula: '7+8', result: 15 };
    await incWb.xlsx.writeFile(paths.incompleteWorkbookPath());

    // 1e) Legacy 14-col Exam Cancellations workbook + untitled formula col 15
    fs.mkdirSync(path.dirname(paths.cancellationSimulationPath()), { recursive: true });
    const cancWb = new ExcelJS.Workbook();
    const cancWs = cancWb.addWorksheet('Exam Cancellations');
    cancWs.addRow(CANCELLATION_FIELDS.slice(0, 14).map((f) => f.label));
    cancWs.addRow([
      'Legacy Canc Child', 6, 'Pediatrician', 'VDE', '2026-02-01', '2026-01-30',
      'Cancelled', 'Sick', 'NO', 'NO', '', 'Follow-up', '', 'Legacy cancel note'
    ]);
    cancWs.getCell(2, 15).value = { formula: '9+9', result: 18 };
    await cancWb.xlsx.writeFile(paths.cancellationSimulationPath());

    // =========================================================================
    // 2. Pre-write read-only verification + Session Gate blocks writes with no user
    // =========================================================================
    const hashesBefore = {
      setup: WorkbookIO.fileSha256(paths.setupWorkbookPath()),
      ref: WorkbookIO.fileSha256(paths.defaultReferralWorkbookPath()),
      wl: WorkbookIO.fileSha256(waitlistPath),
      inc: WorkbookIO.fileSha256(paths.incompleteWorkbookPath()),
      canc: WorkbookIO.fileSha256(paths.cancellationSimulationPath())
    };
    assert.equal(userSession.getCurrentUser(), null);
    assert.equal((await ipc.invoke('setup:list')).records.length, 1);
    assert.equal((await ipc.invoke('referrals:list')).length, 1);
    assert.equal((await ipc.invoke('waitlist:list', 'testings')).records.length, 1);
    assert.equal((await ipc.invoke('incomplete:list')).records.length, 1);
    assert.equal((await ipc.invoke('cancellations:list')).records.length, 1);

    await assert.rejects(() => ipc.invoke('setup:add', { patientName: 'Blocked' }), (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => ipc.invoke('referrals:create', { 'Patient Name': 'Blocked' }), (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => ipc.invoke('waitlist:add', 'testings', { patientName: 'Blocked' }), (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => ipc.invoke('incomplete:add', { patientName: 'Blocked' }, ''), (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => ipc.invoke('cancellations:create', { patientName: 'Blocked' }), (e) => e.code === 'USER_REQUIRED');

    assert.equal(WorkbookIO.fileSha256(paths.setupWorkbookPath()), hashesBefore.setup);
    assert.equal(WorkbookIO.fileSha256(paths.defaultReferralWorkbookPath()), hashesBefore.ref);
    assert.equal(WorkbookIO.fileSha256(waitlistPath), hashesBefore.wl);
    assert.equal(WorkbookIO.fileSha256(paths.incompleteWorkbookPath()), hashesBefore.inc);
    assert.equal(WorkbookIO.fileSha256(paths.cancellationSimulationPath()), hashesBefore.canc);

    // =========================================================================
    // 3. Stage 1 + Stage 2 + Stage 3 Integrated Family Initial Contact (Jessica)
    // =========================================================================
    userSession.setCurrentUser('Jessica');
    const tJessicaInitial = expectedNow();

    let patients = [{
      date: '2026-06-15',
      referralSource: 'Pediatrician',
      scriptVariant: 'dev',
      parentName: 'Clara Vance',
      phone: '555-310-0001',
      email: 'clara.vance@example.invalid',
      firstName: 'Lucas',
      lastName: 'Vance',
      patientName: 'Lucas Vance',
      age: '10',
      dob: '2016-04-12',
      grade: '4th',
      birthSex: 'Male',
      devExamType: 'VDE',
      doctor: 'Dr. McDermed',
      examDoctor: 'Dr. McDermed',
      visionTherapist: 'Sarah VT',
      devExamDate: '2026-07-02',
      devExamTime: '9:00 AM',
      parentMeetingDate: '2026-07-09',
      parentMeetingTime: '2:00 PM',
      pcTypeRequest: 'Virtual Requested',
      schedulingNotes: 'Mom requested virtual PC; verify approval before confirming.',
      depositNeeded: 'Yes',
      depositTaken: 'Yes'
    }];

    // Add Member 2 (Young Child, NO PC) -> initially copies Member 1 contacts + shared Date/Referral + active scriptVariant
    let m2 = Family.makeSibling(patients[0], patients[0]);
    assert.equal(m2.parentName, 'Clara Vance');
    assert.equal(m2.phone, '555-310-0001');
    assert.equal(m2.email, 'clara.vance@example.invalid');
    assert.equal(m2.scriptVariant, 'dev');

    // Independently customize Member 2 (different parent/phone, intentionally blank email, Young Child)
    m2 = {
      ...m2,
      scriptVariant: 'young',
      parentName: 'David Vance',
      phone: '555-310-0002',
      email: '',
      firstName: 'Maya',
      lastName: 'Vance',
      patientName: 'Maya Vance',
      age: '4',
      dob: '2021-09-03',
      grade: 'Pre-K',
      birthSex: 'Female',
      youngExamType: 'Young Child',
      doctor: '',
      examDoctor: 'Dr. Chi',
      visionTherapist: '',
      youngExamDate: '2026-07-03',
      youngExamTime: '10:30 AM',
      pcTypeRequest: '',
      schedulingNotes: 'Morning slot preferred.',
      depositNeeded: 'No',
      depositTaken: 'No'
    };
    patients.push(m2);
    patients = Family.syncShared(patients, patients[1]);

    // Add Member 3 WHILE Member 2 is active -> contacts from Member 1, scriptVariant from active Member 2!
    let m3 = Family.makeSibling(patients[0], patients[1]);
    assert.equal(m3.parentName, 'Clara Vance', 'Member 3 must copy Parent Name from Member 1');
    assert.equal(m3.phone, '555-310-0001', 'Member 3 must copy Phone from Member 1');
    assert.equal(m3.email, 'clara.vance@example.invalid', 'Member 3 must copy Email from Member 1');
    assert.equal(m3.scriptVariant, 'young', 'Member 3 must inherit scriptVariant from active patient (Member 2)');

    m3 = {
      ...m3,
      scriptVariant: 'dev',
      phone: '555-310-0003',
      email: 'owen.guardian@example.invalid',
      firstName: 'Owen',
      lastName: 'Vance',
      patientName: 'Owen Vance',
      age: '13',
      dob: '2012-11-20',
      grade: '8th',
      birthSex: '',
      devExamType: 'VIP',
      doctor: 'Dr. Jenna',
      examDoctor: 'Dr. Jenna',
      visionTherapist: 'Alex VT',
      devExamDate: '2026-07-10',
      devExamTime: '3:30 PM',
      parentMeetingDate: '2026-07-17',
      parentMeetingTime: '4:00 PM',
      pcTypeRequest: 'In-Person',
      schedulingNotes: 'Schedule after 3pm.',
      depositNeeded: 'Yes',
      depositTaken: 'No'
    };
    patients.push(m3);
    patients = Family.syncShared(patients, patients[2]);

    // Edit Member 1's phone & shared referralSource after Member 2 and Member 3 already exist ->
    // phone stays independent, referralSource syncs across all members!
    patients[0] = { ...patients[0], phone: '555-310-9999', referralSource: 'Dr. Referral Clinic' };
    patients = Family.syncShared(patients, patients[0]);

    Family.collectNames(patients);
    const allMembers = patients;
    assert.equal(allMembers.length, 3);
    assert.equal(allMembers[0].phone, '555-310-9999');
    assert.equal(allMembers[1].parentName, 'David Vance');
    assert.equal(allMembers[1].phone, '555-310-0002');
    assert.equal(allMembers[1].email, '', 'Member 2 intentionally blank email must remain blank');
    assert.equal(allMembers[1].referralSource, 'Dr. Referral Clinic');
    assert.equal(allMembers[2].parentName, 'Clara Vance');
    assert.equal(allMembers[2].phone, '555-310-0003');
    assert.equal(allMembers[2].email, 'owen.guardian@example.invalid');
    assert.equal(allMembers[2].referralSource, 'Dr. Referral Clinic');

    // Generate real family PDFs via initial:generate-family-pdfs & verify PDF integrity + no admin/card leakage
    const officialTemplatePdf = await PDFDocument.load(fs.readFileSync(path.join(ROOT, 'assets', 'Initial_Contact_Form_2026.pdf')));
    const pdfRes = await ipc.invoke('initial:generate-family-pdfs', allMembers);
    assert.equal(pdfRes.files.length, 3);
    for (let i = 0; i < 3; i++) {
      const fPath = pdfRes.files[i].exportedPath;
      assert.ok(fs.existsSync(fPath), `Generated PDF #${i + 1} must exist`);
      const buf = fs.readFileSync(fPath);
      const parsedPdf = await PDFDocument.load(buf);
      assert.equal(parsedPdf.getPageCount(), officialTemplatePdf.getPageCount(), 'Generated Initial Contact PDF must preserve official page count');
      const text = extractDecompressedPdfText(buf);
      assert.ok(text.includes(allMembers[i].patientName), `PDF #${i + 1} must contain patient name ${allMembers[i].patientName}`);
      assert.ok(text.includes(allMembers[i].phone), `PDF #${i + 1} must contain its own phone ${allMembers[i].phone}`);
      assert.ok(!text.includes('Virtual Requested'), 'Admin PC Type Request must NEVER appear in official PDF');
      assert.ok(!text.includes('Sarah VT'), 'Admin Vision Therapist must NEVER appear in official PDF');
      assert.ok(!text.includes('Mom requested virtual PC'), 'Admin Scheduling Notes must NEVER appear in official PDF');
      assert.ok(!text.includes('Morning slot preferred.'), 'Admin Scheduling Notes must NEVER appear in official PDF');
    }

    // Payment Tracking remains unaffected by Stage 3 (no audit columns added)
    await ipc.invoke('initial:save-family-tracking', allMembers);
    const trackingList = await ipc.invoke('initial:list-tracking');
    assert.ok(trackingList.records.some((r) => r.patientName === 'Lucas Vance'));
    assert.ok(trackingList.records.some((r) => r.patientName === 'Maya Vance'));
    assert.ok(trackingList.records.some((r) => r.patientName === 'Owen Vance'));
    const trackWbCheck = new ExcelJS.Workbook();
    await trackWbCheck.xlsx.readFile(paths.initialSimulationPath());
    const trackHeaders = getRowHeaders(trackWbCheck.worksheets[0], 1);
    assert.ok(!trackHeaders.includes('Created By'), 'Payment Tracking must NOT gain audit columns');

    // Send Member 1 & Member 2 to New Patient Setup, and Member 3 to Schedule Incomplete
    const setupAdd1 = await ipc.invoke('setup:add-from-initial', allMembers[0]);
    await ipc.invoke('setup:save-form-data', setupAdd1.rowNumber, allMembers[0]);
    const setupAdd2 = await ipc.invoke('setup:add-from-initial', allMembers[1]);
    await ipc.invoke('setup:save-form-data', setupAdd2.rowNumber, allMembers[1]);
    const incAdd3 = await ipc.invoke('incomplete:add', allMembers[2], 'Waiting on parent work calendar');

    const form1 = await ipc.invoke('setup:get-form-data', setupAdd1.rowNumber);
    const form2 = await ipc.invoke('setup:get-form-data', setupAdd2.rowNumber);
    assert.equal(form1.phone, '555-310-9999');
    assert.equal(form1.visionTherapist, 'Sarah VT');
    assert.equal(form2.parentName, 'David Vance');
    assert.equal(form2.phone, '555-310-0002');
    assert.equal(form2.email, '');

    // Verify legacy Setup row preserved + sidecar doctor backfilled + NO retroactive author
    const legacySetup = await ipc.invoke('setup:get', 2);
    assert.equal(legacySetup.examDoctor, 'Dr. McDermed', 'Legacy Setup VDE doctor from sidecar must be preserved after migration');
    assert.equal(legacySetup.createdBy, '', 'Legacy Setup row must have empty Created By');
    assert.equal(legacySetup.addPatientCrystalBy, '', 'Legacy checked Crystal step must NOT be retroactively attributed');

    let setupRec1 = await ipc.invoke('setup:get', setupAdd1.rowNumber);
    let setupRec2 = await ipc.invoke('setup:get', setupAdd2.rowNumber);
    assert.equal(setupRec1.createdBy, 'Jessica');
    assert.equal(setupRec1.createdAt, tJessicaInitial);
    assert.equal(setupRec1.firstName, 'Lucas');
    assert.equal(setupRec1.lastName, 'Vance');
    assert.equal(setupRec1.birthSex, 'Male');
    assert.equal(setupRec1.examDoctor, 'Dr. McDermed');
    assert.equal(setupRec1.visionTherapist, 'Sarah VT');
    assert.equal(setupRec1.pcTypeRequest, 'Virtual Requested');
    assert.equal(setupRec1.schedulingNotes, 'Mom requested virtual PC; verify approval before confirming.');
    assert.equal(setupRec1.phone, '555-310-9999');

    assert.equal(setupRec2.createdBy, 'Jessica');
    assert.equal(setupRec2.parentName, 'David Vance');
    assert.equal(setupRec2.phone, '555-310-0002');
    assert.equal(setupRec2.email, '');
    assert.equal(setupRec2.examDoctor, 'Dr. Chi');
    assert.equal(setupRec2.pcTypeRequest, '');

    // =========================================================================
    // 4. Handoff Jessica -> Julia across Setup, Schedule Incomplete, Referrals, Waitlist, Cancellations
    // =========================================================================
    userSession.setCurrentUser('Julia');
    advanceClock(120);
    const tJuliaSetup = expectedNow();

    // 4a) Julia completes Crystal & Email checklist on Member 1
    await ipc.invoke('setup:update', setupRec1._row, {
      addPatientCrystal: 'YES',
      schedulePatientCrystal: 'YES',
      sendInitialEmail: 'YES',
      notes: 'Crystal profile & initial email completed by Julia'
    }, { expectedFileHash: setupRec1._fileHash, expectedRecordHash: setupRec1._recordHash, expectedIdentity: setupRec1._identity });
    setupRec1 = await ipc.invoke('setup:get', setupRec1._row);
    assert.equal(setupRec1.createdBy, 'Jessica');
    assert.equal(setupRec1.addPatientCrystalBy, 'Julia');
    assert.equal(setupRec1.addPatientCrystalAt, tJuliaSetup);
    assert.equal(setupRec1.schedulePatientCrystalBy, 'Julia');
    assert.equal(setupRec1.sendInitialEmailBy, 'Julia');
    assert.equal(setupRec1.visionTherapist, 'Sarah VT', 'Updating Setup checklist must preserve Stage 1 admin fields');
    assert.equal(setupRec1.pcTypeRequest, 'Virtual Requested');

    // Julia intentionally clears Birth Sex and Scheduling Notes on Member 2 -> must NOT resurrect from sidecar!
    setupRec2 = await ipc.invoke('setup:get', setupAdd2.rowNumber);
    await ipc.invoke('setup:update', setupRec2._row, {
      birthSex: '',
      schedulingNotes: ''
    }, { expectedFileHash: setupRec2._fileHash, expectedRecordHash: setupRec2._recordHash, expectedIdentity: setupRec2._identity });
    setupRec2 = await ipc.invoke('setup:get', setupRec2._row);
    assert.equal(setupRec2.birthSex, '', 'Intentionally cleared Birth Sex must stay blank');
    assert.equal(setupRec2.schedulingNotes, '', 'Intentionally cleared Scheduling Notes must stay blank');

    // Jessica unchecks Send Initial Email on Member 1 -> clears ONLY that step -> re-checks -> stamps Jessica
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    setupRec1 = await ipc.invoke('setup:get', setupAdd1.rowNumber);
    await ipc.invoke('setup:update', setupRec1._row, { sendInitialEmail: '' }, {
      expectedFileHash: setupRec1._fileHash, expectedRecordHash: setupRec1._recordHash, expectedIdentity: setupRec1._identity
    });
    setupRec1 = await ipc.invoke('setup:get', setupRec1._row);
    assert.equal(setupRec1.sendInitialEmailBy, '');
    assert.equal(setupRec1.sendInitialEmailAt, '');
    assert.equal(setupRec1.addPatientCrystalBy, 'Julia');
    assert.equal(setupRec1.schedulePatientCrystalBy, 'Julia');

    advanceClock(60);
    const tJessicaRecheck = expectedNow();
    await ipc.invoke('setup:update', setupRec1._row, { sendInitialEmail: 'YES' }, {
      expectedFileHash: setupRec1._fileHash, expectedRecordHash: setupRec1._recordHash, expectedIdentity: setupRec1._identity
    });
    setupRec1 = await ipc.invoke('setup:get', setupRec1._row);
    assert.equal(setupRec1.sendInitialEmailBy, 'Jessica');
    assert.equal(setupRec1.sendInitialEmailAt, tJessicaRecheck);

    // 4b) Schedule Incomplete -> Julia marks No Answer -> Jessica marks Scheduled & transfers Member 3 to Setup
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tJuliaNoAns = expectedNow();
    let incRec3 = await ipc.invoke('incomplete:get', incAdd3.rowNumber);
    assert.equal(incRec3.createdBy, 'Jessica');
    assert.equal(incRec3.formData.visionTherapist, 'Alex VT');
    await ipc.invoke('incomplete:update', incRec3._row, { status: 'No Answer', followUpNotes: 'Left voicemail' }, {
      expectedFileHash: incRec3._fileHash, expectedRecordHash: incRec3._recordHash, expectedIdentity: incRec3._identity
    });
    incRec3 = await ipc.invoke('incomplete:get', incRec3._row);
    assert.equal(incRec3.noAnswerBy, 'Julia');
    assert.equal(incRec3.noAnswerAt, tJuliaNoAns);

    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tJessicaSched = expectedNow();
    await ipc.invoke('incomplete:update', incRec3._row, { status: 'Scheduled', comments: 'Confirmed afternoon slot' }, {
      expectedFileHash: incRec3._fileHash, expectedRecordHash: incRec3._recordHash, expectedIdentity: incRec3._identity
    });
    incRec3 = await ipc.invoke('incomplete:get', incRec3._row);
    assert.equal(incRec3.createdBy, 'Jessica');
    assert.equal(incRec3.noAnswerBy, 'Julia');
    assert.equal(incRec3.scheduledBy, 'Jessica');
    assert.equal(incRec3.scheduledAt, tJessicaSched);

    const setupAdd3 = await ipc.invoke('setup:add-from-initial', incRec3.formData);
    const setupRec3 = await ipc.invoke('setup:get', setupAdd3.rowNumber);
    assert.equal(setupRec3.patientName, 'Owen Vance');
    assert.equal(setupRec3.phone, '555-310-0003');
    assert.equal(setupRec3.visionTherapist, 'Alex VT');
    assert.equal(setupRec3.pcTypeRequest, 'In-Person');
    assert.equal(setupRec3.schedulingNotes, 'Schedule after 3pm.');
    assert.equal(setupRec3.createdBy, 'Jessica');

    // 4c) Referrals: Jessica creates, Julia logs 1st contact, Jessica edits comment (preserves Julia!)
    advanceClock(60);
    const tRefCreated = expectedNow();
    const refCreated = await ipc.invoke('referrals:create', {
      'Date': '2026-06-15', 'Patient Name': 'E2E Referral Patient', 'DOB': '2017-05-05', 'Phone': '555-4400'
    });
    let refRec = await ipc.invoke('referrals:get', refCreated.rowNumber);
    assert.equal(refRec['Created By'], 'Jessica');
    assert.equal(refRec['Created At'], tRefCreated);

    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tRefC1 = expectedNow();
    await ipc.invoke('referrals:add-contact', refRec._row, {
      attempt: 1, contact_datetime: '2026-06-15T11:00', comment: 'First call by Julia'
    }, { expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['1st Contact By'], 'Julia');
    assert.equal(refRec['1st Contact Recorded At'], tRefC1);

    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    await ipc.invoke('referrals:update', refRec._row, {
      ...refRec,
      '1st Contact - Comment': 'First call by Julia (clarified by Jessica)'
    }, { expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['1st Contact By'], 'Julia', 'Editing referral contact comment must preserve original author');
    assert.equal(refRec['1st Contact Recorded At'], tRefC1);

    // 4d) Waitlist: Jessica adds to Testings, Julia adds to PC's & edits Jessica's Testings note
    const tWlJess = expectedNow();
    const wlAdded = await ipc.invoke('waitlist:add', 'testings', {
      date: '2026-06-15', patientName: 'E2E WL Patient', type: 'VDE', doctor: 'Dr Jenna'
    });
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tWlJulia = expectedNow();
    await ipc.invoke('waitlist:add', 'pcs', { date: '2026-06-15', patientName: 'E2E WL PC', doctor: 'Dr Chi' });
    const wlListBefore = (await ipc.invoke('waitlist:list', 'testings')).records;
    const wlRow = wlListBefore.find((r) => r._row === wlAdded.rowNumber);
    await ipc.invoke('waitlist:update', 'testings', wlRow._row, { ...wlRow, notes: 'Note edited by Julia' }, {
      expectedFileHash: wlRow._fileHash, expectedRecordHash: wlRow._recordHash, expectedIdentity: wlRow._identity
    });
    const wlAfter = (await ipc.invoke('waitlist:list', 'testings')).records.find((r) => r._row === wlAdded.rowNumber);
    assert.equal(wlAfter.addedBy, 'Jessica');
    assert.equal(wlAfter.addedAt, tWlJess);
    assert.equal((await ipc.invoke('waitlist:list', 'pcs')).records[0].addedBy, 'Julia');
    assert.equal((await ipc.invoke('waitlist:list', 'pcs')).records[0].addedAt, tWlJulia);

    // 4e) Exam Cancellations: Jessica creates, Julia logs 1st attempt & Will Not Reschedule, Jessica edits comment
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const cancCreated = await ipc.invoke('cancellations:create', {
      patientName: 'E2E Cancel Patient', age: '9', examType: 'VDE',
      originalAppointmentDate: '2026-06-25', cancellationDate: '2026-06-15',
      eventType: 'Cancelled', cancellationReason: 'Travel', followUpStatus: 'Follow-up'
    });
    let cancRec = await ipc.invoke('cancellations:get', cancCreated.rowNumber);
    assert.equal(cancRec.createdBy, 'Jessica');

    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tCancA1 = expectedNow();
    await ipc.invoke('cancellations:add-contact', cancRec._row, {
      contact_datetime: '2026-06-16T09:00', comment: 'Called mom'
    }, { expectedFileHash: cancRec._fileHash, expectedRecordHash: cancRec._recordHash, expectedIdentity: cancRec._identity });
    cancRec = await ipc.invoke('cancellations:get', cancRec._row);
    assert.equal(cancRec.attempt1By, 'Julia');
    assert.equal(cancRec.attempt1RecordedAt, tCancA1);

    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    await ipc.invoke('cancellations:update', cancRec._row, {
      attempt1Comment: 'Called mom - left callback number'
    }, { expectedFileHash: cancRec._fileHash, expectedRecordHash: cancRec._recordHash, expectedIdentity: cancRec._identity });
    cancRec = await ipc.invoke('cancellations:get', cancRec._row);
    assert.equal(cancRec.attempt1By, 'Julia', 'Editing cancellation attempt comment must preserve Julia');
    assert.equal(cancRec.attempt1RecordedAt, tCancA1);

    // =========================================================================
    // 5. Repeated migrations idempotency + legacy formulas/styles/untitled cols check
    // =========================================================================
    // Trigger second writes on every module to verify zero header duplication
    await ipc.invoke('setup:add', { patientName: 'Repeat Migration Setup', dob: '2018-08-08' });
    await ipc.invoke('referrals:create', { 'Date': '2026-06-16', 'Patient Name': 'Repeat Migration Ref', 'DOB': '2018-08-08' });
    await ipc.invoke('waitlist:add', 'testings', { date: '2026-06-16', patientName: 'Repeat Migration WL', doctor: 'Dr Jenna' });
    await ipc.invoke('incomplete:add', { date: '2026-06-16', patientName: 'Repeat Migration Inc', dob: '2018-08-08' }, 'Repeat');
    await ipc.invoke('cancellations:create', {
      patientName: 'Repeat Migration Canc', age: '7', examType: 'VIP',
      originalAppointmentDate: '2026-06-28', cancellationDate: '2026-06-16',
      eventType: 'Cancelled', cancellationReason: 'Other', followUpStatus: 'Follow-up'
    });

    const verifySheet = async (filePath, sheetName, checks) => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.readFile(filePath);
      const ws = sheetName ? wb.getWorksheet(sheetName) : wb.worksheets[0];
      assert.ok(ws, `Missing worksheet ${sheetName} in ${filePath}`);
      const hdrs = getRowHeaders(ws, 1);
      assert.equal(new Set(hdrs).size, hdrs.length, `Duplicate headers detected in ${path.basename(filePath)}`);
      checks(ws, hdrs);
    };

    await verifySheet(paths.setupWorkbookPath(), 'New Patient Setup', (ws) => {
      assert.equal(ws.getCell(2, 3).value.formula, '4+5');
      assert.equal(ws.getCell(1, 19).value, null);
      assert.equal(ws.getCell(2, 19).value.formula, '20+22');
      assert.equal(ws.getCell(1, 20).value, 'Clinic Extra');
      assert.equal(ws.getCell(2, 20).value, 'Legacy Custom Setup');
      assert.equal(ws.getCell(1, 21).value, 'Scheduled On');
    });
    await verifySheet(paths.defaultReferralWorkbookPath(), 'Referrals', (ws) => {
      assert.equal(ws.getCell(1, 19).value, null);
      assert.equal(ws.getCell(2, 19).value.formula, '5*5');
      assert.equal(ws.getCell(1, 20).value, 'Parent Name');
    });
    await verifySheet(waitlistPath, 'Testings', (ws) => {
      assert.equal(ws.getCell(2, 7).value.formula, '"W"&2');
      assert.equal(ws.getCell(1, 8).value, null);
      assert.equal(ws.getCell(2, 8).fill.fgColor.argb, 'FFFFFF00');
      assert.equal(ws.getCell(1, 9).value, 'Added By');
    });
    await verifySheet(paths.incompleteWorkbookPath(), 'Schedule Incomplete', (ws) => {
      assert.equal(ws.getCell(1, 14).value, null);
      assert.equal(ws.getCell(2, 14).value.formula, '7+8');
      assert.equal(ws.getCell(1, 15).value, 'Amblyopia/Strabismus');
      assert.equal(ws.getCell(2, 15).value, 'Yes');
    });
    await verifySheet(paths.cancellationSimulationPath(), 'Exam Cancellations', (ws) => {
      assert.equal(ws.getCell(1, 15).value, null);
      assert.equal(ws.getCell(2, 15).value.formula, '9+9');
      assert.equal(ws.getCell(1, 16).value, '1st Contact - Date/Time');
    });

    // =========================================================================
    // 6. Reports (Weekly & Monthly), Official PDF, and Official Script untouched
    // =========================================================================
    const weeklyInfo = await ipc.invoke('weekly:info');
    const weeklyList = await ipc.invoke('weekly:list');
    assert.ok(weeklyInfo && typeof weeklyInfo === 'object' && weeklyList && typeof weeklyList === 'object', 'Weekly backend must load cleanly alongside Stages 1-3');
    const monthlyInfo = await ipc.invoke('monthly:info');
    const monthlyList = await ipc.invoke('monthly:list');
    assert.ok(monthlyInfo && typeof monthlyInfo === 'object' && monthlyList && typeof monthlyList === 'object', 'Monthly backend must load cleanly alongside Stages 1-3');

    const pdfHash = crypto.createHash('sha256')
      .update(fs.readFileSync(path.join(ROOT, 'assets', 'Initial_Contact_Form_2026.pdf')))
      .digest('hex');
    assert.equal(pdfHash, OFFICIAL_PDF_SHA256, 'Official Initial Contact PDF must remain byte-for-byte identical');

    const scriptHash = crypto.createHash('sha256')
      .update(JSON.stringify(evaluateOfficialScripts()))
      .digest('hex');
    assert.equal(scriptHash, OFFICIAL_SCRIPT_SHA256, 'Official Initial Contact script text and order must remain identical');

    console.log('Stage 4 end-to-end integration (Stages 1 + 2 + 3, family workflow, Julia/Jessica handoff, idempotent append-only migrations, Reports, and PDF/script preservation): PASS');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
