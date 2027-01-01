'use strict';

const assert = require('node:assert/strict');
const { spawn } = require('node:child_process');
const crypto = require('node:crypto');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const vm = require('node:vm');
const ExcelJS = require('exceljs');

const WorkbookIO = require('../src/workbook-io');
const WorkbookSettings = require('../src/workbook-settings');
const { ALLOWED_USERS, createSessionUserStore, formatAuditTimestamp, findLastUsedColumn } = require('../src/main/audit-user');
const { createClinicPaths } = require('../src/main/paths');
const { registerSetupBackend, SETUP_FIELDS } = require('../src/main/setup-backend');
const { registerReferralsBackend, DATA_HEADERS, REFERRAL_AUDIT_COLUMNS } = require('../src/main/referrals-backend');
const { registerWaitlistBackend } = require('../src/main/waitlist-backend');
const { registerIncompleteBackend, INCOMPLETE_HEADERS, INCOMPLETE_AUDIT_COLUMNS } = require('../src/main/incomplete-backend');
const { registerCancellationsBackend, CANCELLATION_FIELDS } = require('../src/main/cancellations-backend');

const ROOT = path.resolve(__dirname, '..');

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
  for (let c = 1; c <= ws.columnCount; c++) {
    const v = String(ws.getCell(headerRow, c).value || '').trim();
    if (v) out.push(v);
  }
  return out;
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'clinic-stage3-audit-'));
  try {
    // =========================================================================
    // 1. Session User Store & UI Startup Gate (Julia / Jessica only, never auto-selected)
    // =========================================================================
    let clockMs = new Date(2026, 3, 20, 9, 0, 0).getTime(); // 2026-04-20 09:00:00 local
    const advanceClock = (seconds = 60) => { clockMs += seconds * 1000; };
    const expectedNow = () => formatAuditTimestamp(new Date(clockMs));

    const userSession = createSessionUserStore({ nowFn: () => new Date(clockMs) });
    assert.deepEqual(ALLOWED_USERS, ['Julia', 'Jessica']);
    assert.equal(userSession.getCurrentUser(), null, 'New session must start with NO user selected (never auto-select Julia)');
    assert.throws(() => userSession.requireCurrentUser(), (e) => e.code === 'USER_REQUIRED');
    assert.throws(() => userSession.setCurrentUser(''), (e) => e.code === 'INVALID_USER');
    assert.throws(() => userSession.setCurrentUser('Admin'), (e) => e.code === 'INVALID_USER');
    assert.throws(() => userSession.setCurrentUser('Dr. Jenna'), (e) => e.code === 'INVALID_USER');

    // Separate fresh session check (simulating app restart -> must require selection again)
    const restartedSession = createSessionUserStore();
    assert.equal(restartedSession.getCurrentUser(), null, 'Restarted app session must request user selection again');

    // Verify UI startup gate in ux-core.js (blocks dashboard until Julia or Jessica is clicked, allows switching)
    const uxCoreSrc = fs.readFileSync(path.join(ROOT, 'src', 'ux-core.js'), 'utf8');
    let gateUser = null;
    let dashboardStarted = false;
    const toasts = [];
    const keyListeners = [];
    const makeUiEl = (id = '') => ({
      id, hidden: id === 'activeUserBtn', disabled: false, textContent: '', innerHTML: '',
      classList: { toggle() {}, add() {}, remove() {}, contains() { return false; } },
      dataset: {}, onclick: null,
      setAttribute() {}, removeAttribute() {}, addEventListener() {}
    });
    const activeUserBtn = makeUiEl('activeUserBtn');
    const activeUserName = makeUiEl('activeUserName');
    const userGateRoot = makeUiEl('userGateRoot');
    const uiMap = {
      '#appShell': makeUiEl('appShell'),
      '#activeUserBtn': activeUserBtn,
      '#activeUserName': activeUserName,
      '#userGateRoot': userGateRoot,
      '#toast': makeUiEl('toast'),
      '#drawerRoot': makeUiEl('drawerRoot'),
      '#dialogRoot': makeUiEl('dialogRoot')
    };
    let renderedChoiceButtons = [];
    let renderedCancelBtn = null;
    const uiSandbox = {
      console,
      Promise,
      Set,
      Map,
      Array,
      Object,
      String,
      Number,
      Boolean,
      RegExp,
      Error,
      setTimeout,
      clearTimeout,
      esc: (v) => String(v ?? ''),
      localStorage: { getItem: () => null, setItem() {} },
      window: {
        innerWidth: 1400,
        addEventListener() {},
        clinicAPI: {
          getCurrentUser: async () => ({ user: gateUser, allowedUsers: ALLOWED_USERS }),
          setCurrentUser: async (name) => { gateUser = name; return { user: gateUser, allowedUsers: ALLOWED_USERS }; }
        }
      },
      document: {
        title: '',
        addEventListener(type, fn) { if (type === 'keydown') keyListeners.push(fn); },
        removeEventListener(type, fn) {
          const i = keyListeners.indexOf(fn);
          if (i >= 0) keyListeners.splice(i, 1);
        },
        querySelector(sel, root) {
          if (root === userGateRoot) {
            if (sel === '#userGateCancel') return renderedCancelBtn;
            if (sel === '#userGateErr') return makeUiEl('userGateErr');
            if (sel === '.user-gate-backdrop') return makeUiEl('backdrop');
          }
          return uiMap[sel] || null;
        },
        querySelectorAll(sel, root) {
          if (root === userGateRoot && (sel === '[data-pick-user]' || sel === 'button')) {
            if (sel === '[data-pick-user]') return renderedChoiceButtons;
            return renderedCancelBtn ? [...renderedChoiceButtons, renderedCancelBtn] : [...renderedChoiceButtons];
          }
          return [];
        }
      }
    };
    // Intercept userGateRoot.innerHTML writes to materialize clickable Julia / Jessica / Cancel buttons
    let gateHtml = '';
    userGateRoot.querySelector = (sel) => uiSandbox.document.querySelector(sel, userGateRoot);
    userGateRoot.querySelectorAll = (sel) => uiSandbox.document.querySelectorAll(sel, userGateRoot);
    Object.defineProperty(userGateRoot, 'innerHTML', {
      get: () => gateHtml,
      set: (v) => {
        gateHtml = String(v || '');
        renderedChoiceButtons = [...gateHtml.matchAll(/data-pick-user="([^"]+)"/g)].map((m) => {
          const b = makeUiEl();
          b.dataset = { pickUser: m[1] };
          return b;
        });
        renderedCancelBtn = gateHtml.includes('id="userGateCancel"') ? makeUiEl('userGateCancel') : null;
      }
    });
    vm.runInNewContext(uxCoreSrc, uiSandbox);
    uiSandbox.window.showToast = (m) => toasts.push(m);

    await uiSandbox.window.UX.initSessionUser(() => { dashboardStarted = true; });
    assert.equal(dashboardStarted, false, 'Dashboard must NOT load before selecting Julia or Jessica');
    assert.equal(activeUserBtn.hidden, true, 'Active user badge stays hidden until user is selected');
    assert.deepEqual(renderedChoiceButtons.map((b) => b.dataset.pickUser), ['Julia', 'Jessica']);
    assert.equal(renderedCancelBtn, null, 'Startup user gate must not allow canceling without selecting a user');
    // Pressing Escape on startup gate must NOT dismiss it
    for (const fn of [...keyListeners]) fn({ key: 'Escape', preventDefault() {}, stopPropagation() {} });
    assert.ok(gateHtml.includes('Who is using Clinic Tools?'), 'Escape must not dismiss required startup user gate');
    // User selects Jessica
    await renderedChoiceButtons.find((b) => b.dataset.pickUser === 'Jessica').onclick();
    assert.equal(dashboardStarted, true, 'Dashboard must load immediately after selecting Jessica');
    assert.equal(gateUser, 'Jessica');
    assert.equal(activeUserBtn.hidden, false);
    assert.equal(activeUserName.textContent, 'Jessica');
    assert.equal(gateHtml, '');
    // Switch user via discreet topbar button -> Julia
    activeUserBtn.onclick();
    assert.ok(renderedCancelBtn, 'Switch user modal must include Cancel button');
    await renderedChoiceButtons.find((b) => b.dataset.pickUser === 'Julia').onclick();
    assert.equal(gateUser, 'Julia');
    assert.equal(activeUserName.textContent, 'Julia');

    // =========================================================================
    // Setup isolated backend workspace (ZERO access to real clinic data)
    // =========================================================================
    const dataDir = path.join(tmp, 'data');
    const userData = path.join(tmp, 'userData');
    fs.mkdirSync(dataDir, { recursive: true });
    fs.mkdirSync(userData, { recursive: true });
    const paths = createClinicPaths({
      app: { isPackaged: false, getPath: () => userData },
      appRoot: () => ROOT,
      dataDir: () => dataDir
    });
    let writeChain = Promise.resolve();
    const queueWrite = (fn) => { const next = writeChain.then(fn, fn); writeChain = next.catch(() => {}); return next; };
    const ipc = makeMockIpc();
    const ctx = {
      ipcMain: ipc.ipcMain,
      dialog: { showOpenDialog: async () => ({ canceled: true }), showSaveDialog: async () => ({ canceled: true }) },
      shell: { openPath: async () => '', trashItem: async () => {} },
      getMainWindow: () => null,
      paths,
      queueWrite,
      userSession
    };
    const { markMatchingReferralScheduled } = registerReferralsBackend(ctx);
    registerSetupBackend(ctx);
    registerIncompleteBackend({ ...ctx, markMatchingReferralScheduled });
    registerWaitlistBackend(ctx);
    registerCancellationsBackend(ctx);

    // Prepare LEGACY workbooks for all 5 modules (with existing rows + formulas, NO audit columns yet!)
    // 1) Legacy 20-col Setup workbook
    fs.mkdirSync(path.dirname(paths.setupWorkbookPath()), { recursive: true });
    const setupLegacyWb = new ExcelJS.Workbook();
    const setupLegacyWs = setupLegacyWb.addWorksheet('New Patient Setup');
    setupLegacyWs.addRow(SETUP_FIELDS.slice(0, 20).map((f) => f.label));
    setupLegacyWs.addRow([
      '2026-02-01', 'Legacy Setup Kid', { formula: '5+4', result: 9 }, '2017-01-10', 'Legacy Parent',
      '555-0001', 'legacy@example.invalid', '3rd', 'School', 'VDE', '2026-03-01', '9:00 AM',
      '2026-03-08', '2:00 PM', 'YES', '', '', 'Historical note', '2026-02-01', 'No'
    ]);
    await setupLegacyWb.xlsx.writeFile(paths.setupWorkbookPath());

    // 2) Legacy 18-col Referrals workbook
    const refLegacyWb = new ExcelJS.Workbook();
    const refLegacyWs = refLegacyWb.addWorksheet('Referrals');
    refLegacyWs.addRow(DATA_HEADERS.slice(0, 18));
    refLegacyWs.addRow([
      '2026-02-02', 'Legacy Ref Kid', { formula: '4+4', result: 8 }, '2018-02-02', 'Blurry vision', 'VDE',
      '2026-02-03T10:00', 'Left voicemail', '', '', '', '', '', '', '', '', '', ''
    ]);
    await refLegacyWb.xlsx.writeFile(paths.defaultReferralWorkbookPath());

    // 3) Legacy Waitlist workbook (4 tabs, external path via Settings)
    const waitlistPath = path.join(tmp, 'external_Current_Waitlist.xlsx');
    const wlLegacyWb = new ExcelJS.Workbook();
    const wlTestings = wlLegacyWb.addWorksheet('Testings');
    wlTestings.addRow(['', 'Patient Name', 'Type', 'Doctor', 'Day/Time Pref', 'Date Sched.', 'Notes']);
    wlTestings.addRow(['2026-02-05', 'Legacy Waitlist Kid', 'VDE', 'Dr Jenna', 'Mornings', '2026-05-01', { formula: '"Row "&2', result: 'Row 2' }]);
    const wlPcs = wlLegacyWb.addWorksheet("PC's");
    wlPcs.addRow(['Date', "Patient's Name", 'Doctor', 'Testing Date', 'PC Date', 'Note', 'Contacted']);
    wlPcs.addRow(['2026-02-06', 'Legacy PC Kid', 'Dr Chi', '2026-03-01', '2026-03-08', 'Legacy PC', '']);
    const wlFollow = wlLegacyWb.addWorksheet('Follow-up');
    wlFollow.addRow(['Date', "Patient's Name", 'Type', 'Doctor', 'Day/Time Pref.', 'Date scheduled', 'Request', 'Notes']);
    const wlAnnuals = wlLegacyWb.addWorksheet('Annuals');
    wlAnnuals.addRow(['Date', 'Patient Name', 'Doctor', 'Due', 'Date Sched.', 'Notes', 'Offered']);
    await wlLegacyWb.xlsx.writeFile(waitlistPath);
    await WorkbookSettings.writeWorkbookSetting(paths.waitlistSettingsPath(), { workbookPath: waitlistPath });

    // 4) Legacy 14-col Schedule Incomplete workbook
    const incLegacyWb = new ExcelJS.Workbook();
    const incLegacyWs = incLegacyWb.addWorksheet('Schedule Incomplete');
    incLegacyWs.addRow(INCOMPLETE_HEADERS);
    incLegacyWs.addRow([
      '2026-02-07', 'Legacy Incomplete Kid', 7, '2019-01-01', 'Legacy Mom', '555-0004',
      'inc@example.invalid', '2nd', 'Website', 'No', 'Follow-up', 'Will call back', '2026-02-07T10:00:00Z',
      JSON.stringify({ patientName: 'Legacy Incomplete Kid', dob: '2019-01-01' })
    ]);
    await incLegacyWb.xlsx.writeFile(paths.incompleteWorkbookPath());

    // 5) Legacy 14-col Exam Cancellations workbook
    fs.mkdirSync(path.dirname(paths.cancellationSimulationPath()), { recursive: true });
    const cancLegacyWb = new ExcelJS.Workbook();
    const cancLegacyWs = cancLegacyWb.addWorksheet('Exam Cancellations');
    cancLegacyWs.addRow(CANCELLATION_FIELDS.slice(0, 14).map((f) => f.label));
    cancLegacyWs.addRow([
      'Legacy Cancel Kid', { formula: '3+3', result: 6 }, 'Pediatrician', 'VDE', '2026-02-20', '2026-02-19',
      'Cancelled', 'Sick', 'NO', 'NO', '', 'Follow-up', '', 'Legacy cancel note'
    ]);
    await cancLegacyWb.xlsx.writeFile(paths.cancellationSimulationPath());

    // =========================================================================
    // 2. Legacy workbooks MUST be readable before first write (zero mutation) AND reject writes without user!
    // =========================================================================
    const hashesBefore = {
      setup: WorkbookIO.fileSha256(paths.setupWorkbookPath()),
      ref: WorkbookIO.fileSha256(paths.defaultReferralWorkbookPath()),
      wl: WorkbookIO.fileSha256(waitlistPath),
      inc: WorkbookIO.fileSha256(paths.incompleteWorkbookPath()),
      canc: WorkbookIO.fileSha256(paths.cancellationSimulationPath())
    };

    assert.equal((await ipc.invoke('setup:list')).records[0].createdBy, '');
    assert.equal((await ipc.invoke('referrals:list'))[0]['Created By'], '');
    assert.equal((await ipc.invoke('waitlist:list', 'testings')).records[0].addedBy, '');
    assert.equal((await ipc.invoke('incomplete:list')).records[0].createdBy, '');
    assert.equal((await ipc.invoke('cancellations:list')).records[0].createdBy, '');

    // Reject writes across ALL 5 modules when NO user is selected yet
    await assert.rejects(() => ipc.invoke('setup:add', { patientName: 'No User Setup' }), (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => ipc.invoke('referrals:create', { 'Patient Name': 'No User Ref' }), (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => ipc.invoke('waitlist:add', 'testings', { patientName: 'No User WL' }), (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => ipc.invoke('incomplete:add', { patientName: 'No User Inc' }, 'No user'), (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => ipc.invoke('cancellations:create', { patientName: 'No User Canc' }), (e) => e.code === 'USER_REQUIRED');

    // Confirm ZERO workbook files were modified by reads or rejected writes
    assert.equal(WorkbookIO.fileSha256(paths.setupWorkbookPath()), hashesBefore.setup);
    assert.equal(WorkbookIO.fileSha256(paths.defaultReferralWorkbookPath()), hashesBefore.ref);
    assert.equal(WorkbookIO.fileSha256(waitlistPath), hashesBefore.wl);
    assert.equal(WorkbookIO.fileSha256(paths.incompleteWorkbookPath()), hashesBefore.inc);
    assert.equal(WorkbookIO.fileSha256(paths.cancellationSimulationPath()), hashesBefore.canc);

    // =========================================================================
    // 3. New Patient Setup: migration, Created, Crystal/Email checklist, uncheck/recheck, dedup, family, errors
    // =========================================================================
    userSession.setCurrentUser('Jessica');
    const tSetupCreate = expectedNow();
    const sibA = {
      date: '2026-04-20', patientName: 'Nadia Audit', firstName: 'Nadia', lastName: 'Audit',
      birthSex: 'Female', dob: '2016-05-10', parentName: 'Parent A', phone: '555-1100', email: 'a@example.invalid',
      devExamType: 'VDE', doctor: 'Dr. McDermed', examDoctor: 'Dr. McDermed',
      visionTherapist: 'VT One', pcTypeRequest: 'In-Person', schedulingNotes: 'Note A'
    };
    const sibB = {
      date: '2026-04-20', patientName: 'Pedro Audit', firstName: 'Pedro', lastName: 'Audit',
      birthSex: 'Male', dob: '2019-08-12', parentName: 'Parent B', phone: '555-2200', email: '',
      youngExamType: 'Young Child', examDoctor: 'Dr. Chi', schedulingNotes: 'Note B'
    };
    const addA = await ipc.invoke('setup:add-from-initial', sibA);
    const addB = await ipc.invoke('setup:add-from-initial', sibB);

    // Legacy row preserved (formula intact, audit columns empty — never attributed retroactively!)
    const setupWbCheck = new ExcelJS.Workbook();
    await setupWbCheck.xlsx.readFile(paths.setupWorkbookPath());
    const setupWsCheck = setupWbCheck.getWorksheet('New Patient Setup');
    assert.equal(setupWsCheck.getCell(2, 3).value.formula, '5+4', 'Setup legacy formula must be preserved');
    const setupHeaders = getRowHeaders(setupWsCheck, 1);
    assert.equal(new Set(setupHeaders).size, setupHeaders.length, 'Setup migration must never duplicate columns');
    const legacySetupRec = await ipc.invoke('setup:get', 2);
    assert.equal(legacySetupRec.createdBy, '', 'Legacy Setup row must remain empty for Created By');
    assert.equal(legacySetupRec.addPatientCrystalBy, '', 'Legacy already-checked step must NOT be retroactively attributed');

    // Verify both newly created family members recorded Jessica + timestamp + Etapa 1 & 2 fields intact
    let recA = await ipc.invoke('setup:get', addA.rowNumber);
    const recB = await ipc.invoke('setup:get', addB.rowNumber);
    assert.equal(recA.createdBy, 'Jessica');
    assert.equal(recA.createdAt, tSetupCreate);
    assert.equal(recA.firstName, 'Nadia');
    assert.equal(recA.visionTherapist, 'VT One');
    assert.equal(recB.createdBy, 'Jessica');
    assert.equal(recB.createdAt, tSetupCreate);
    assert.equal(recB.phone, '555-2200');
    assert.equal(recB.email, '');

    // Deduplication / repeated save by Julia must NOT overwrite Jessica as creator
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const retryA = await ipc.invoke('setup:add-from-initial', sibA);
    assert.equal(retryA.existing, true);
    recA = await ipc.invoke('setup:get', addA.rowNumber);
    assert.equal(recA.createdBy, 'Jessica', 'Deduplicated retry must not overwrite original creator');
    assert.equal(recA.createdAt, tSetupCreate);

    // Julia checks Add Patient to Crystal
    const tAddCrystal = expectedNow();
    await ipc.invoke('setup:update', recA._row, { addPatientCrystal: 'YES', notes: 'Added to Crystal' }, {
      expectedFileHash: recA._fileHash, expectedRecordHash: recA._recordHash, expectedIdentity: recA._identity
    });
    recA = await ipc.invoke('setup:get', recA._row);
    assert.equal(recA.addPatientCrystalBy, 'Julia');
    assert.equal(recA.addPatientCrystalAt, tAddCrystal);
    assert.equal(recA.schedulePatientCrystalBy, '');
    assert.equal(recA.sendInitialEmailBy, '');
    assert.equal(recA.createdBy, 'Jessica');

    // Jessica saves Notes + re-sends addPatientCrystal: 'YES' (no real change to that checkbox) + checks Schedule & Email
    userSession.setCurrentUser('Jessica');
    advanceClock(120);
    const tSchedAndEmail = expectedNow();
    await ipc.invoke('setup:update', recA._row, {
      addPatientCrystal: 'YES',
      schedulePatientCrystal: 'YES',
      sendInitialEmail: 'YES',
      notes: 'Updated note by Jessica'
    }, { expectedFileHash: recA._fileHash, expectedRecordHash: recA._recordHash, expectedIdentity: recA._identity });
    recA = await ipc.invoke('setup:get', recA._row);
    assert.equal(recA.addPatientCrystalBy, 'Julia', 'Unchanged checked step must keep Julia as author');
    assert.equal(recA.addPatientCrystalAt, tAddCrystal);
    assert.equal(recA.schedulePatientCrystalBy, 'Jessica');
    assert.equal(recA.schedulePatientCrystalAt, tSchedAndEmail);
    assert.equal(recA.sendInitialEmailBy, 'Jessica');
    assert.equal(recA.sendInitialEmailAt, tSchedAndEmail);

    // Julia unchecks Schedule Patient on Crystal -> clears ONLY that step's metadata!
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    await ipc.invoke('setup:update', recA._row, {
      addPatientCrystal: 'YES',
      schedulePatientCrystal: '',
      sendInitialEmail: 'YES'
    }, { expectedFileHash: recA._fileHash, expectedRecordHash: recA._recordHash, expectedIdentity: recA._identity });
    recA = await ipc.invoke('setup:get', recA._row);
    assert.equal(recA.schedulePatientCrystalBy, '', 'Unchecking step must clear its By metadata');
    assert.equal(recA.schedulePatientCrystalAt, '', 'Unchecking step must clear its At metadata');
    assert.equal(recA.addPatientCrystalBy, 'Julia', 'Other checked step metadata must stay intact');
    assert.equal(recA.sendInitialEmailBy, 'Jessica', 'Other checked step metadata must stay intact');

    // Julia re-checks Schedule Patient on Crystal -> records new completion (Julia + new timestamp)
    advanceClock(90);
    const tRecheck = expectedNow();
    await ipc.invoke('setup:update', recA._row, { schedulePatientCrystal: 'YES' }, {
      expectedFileHash: recA._fileHash, expectedRecordHash: recA._recordHash, expectedIdentity: recA._identity
    });
    recA = await ipc.invoke('setup:get', recA._row);
    assert.equal(recA.schedulePatientCrystalBy, 'Julia');
    assert.equal(recA.schedulePatientCrystalAt, tRecheck);

    // Write failure (stale hash) must not alter workbook or audit fields
    const setupHashBeforeErr = WorkbookIO.fileSha256(paths.setupWorkbookPath());
    await assert.rejects(() => ipc.invoke('setup:update', recA._row, { sendInitialEmail: '' }, {
      expectedFileHash: 'stale-hash', expectedRecordHash: recA._recordHash, expectedIdentity: recA._identity
    }), (e) => e.code === 'WORKBOOK_CONFLICT');
    assert.equal(WorkbookIO.fileSha256(paths.setupWorkbookPath()), setupHashBeforeErr);

    // =========================================================================
    // 4. Referrals: legacy 18-col migration, Created, 3 contacts, Call Referring Dr, Thank You, Not Booked
    // =========================================================================
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tRefCreate = expectedNow();
    const refCreated = await ipc.invoke('referrals:create', {
      'Date': '2026-04-20',
      'Patient Name': 'Ref Audit Kid',
      'DOB': '2017-03-10',
      'Phone': '555-3300'
    });
    const refWbCheck = new ExcelJS.Workbook();
    await refWbCheck.xlsx.readFile(paths.defaultReferralWorkbookPath());
    const refWsCheck = refWbCheck.getWorksheet('Referrals');
    assert.equal(refWsCheck.getCell(2, 3).value.formula, '4+4', 'Referral legacy formula must be preserved');
    const refHeaders = getRowHeaders(refWsCheck, 1);
    assert.equal(new Set(refHeaders).size, refHeaders.length, 'Referral migration must never duplicate columns');
    for (const c of REFERRAL_AUDIT_COLUMNS) assert.ok(refHeaders.includes(c.label), `Missing Referral audit column: ${c.label}`);
    const legacyRef = await ipc.invoke('referrals:get', 2);
    assert.equal(legacyRef['Created By'], '', 'Legacy Referral row must not be retroactively attributed');
    assert.equal(legacyRef['1st Contact By'], '', 'Legacy 1st Contact must not be retroactively attributed');

    let refRec = await ipc.invoke('referrals:get', refCreated.rowNumber);
    assert.equal(refRec['Created By'], 'Jessica');
    assert.equal(refRec['Created At'], tRefCreate);

    // 1st contact by Julia
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tRefC1 = expectedNow();
    await ipc.invoke('referrals:add-contact', refRec._row, { attempt: 1, contact_datetime: '2026-04-20T10:00', comment: 'Left VM 1' }, {
      expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity
    });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['1st Contact By'], 'Julia');
    assert.equal(refRec['1st Contact Recorded At'], tRefC1);

    // 2nd contact by Jessica
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tRefC2 = expectedNow();
    await ipc.invoke('referrals:add-contact', refRec._row, { attempt: 2, contact_datetime: '2026-04-21T11:00', comment: 'Text sent' }, {
      expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity
    });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['1st Contact By'], 'Julia');
    assert.equal(refRec['2nd Contact By'], 'Jessica');
    assert.equal(refRec['2nd Contact Recorded At'], tRefC2);

    // 3rd contact by Julia
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tRefC3 = expectedNow();
    await ipc.invoke('referrals:add-contact', refRec._row, { attempt: 3, contact_datetime: '2026-04-22T14:00', comment: 'Final call' }, {
      expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity
    });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['3rd Contact By'], 'Julia');
    assert.equal(refRec['3rd Contact Recorded At'], tRefC3);

    // Call Referring Dr. by Jessica
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tRefDr = expectedNow();
    await ipc.invoke('referrals:update-next-steps', refRec._row, {
      'Call Referring Dr.': '2026-04-23',
      'Letter to Patient': '',
      'Thank You Letter': '',
      'Reason for Not Booking': ''
    }, { expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['Call Referring Dr. By'], 'Jessica');
    assert.equal(refRec['Call Referring Dr. At'], tRefDr);

    // Thank You Letter by Julia while keeping Call Referring Dr. unchanged -> Call Referring Dr. stays Jessica!
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tRefTy = expectedNow();
    await ipc.invoke('referrals:update-next-steps', refRec._row, {
      'Call Referring Dr.': '2026-04-23',
      'Letter to Patient': '2026-04-24',
      'Thank You Letter': '2026-04-24',
      'Reason for Not Booking': ''
    }, { expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['Call Referring Dr. By'], 'Jessica', 'Unchanged Call Referring Dr. must preserve original author');
    assert.equal(refRec['Call Referring Dr. At'], tRefDr);
    assert.equal(refRec['Thank You Letter By'], 'Julia');
    assert.equal(refRec['Thank You Letter At'], tRefTy);

    // No-op save by Jessica must NOT overwrite Julia's Thank You Letter
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    await ipc.invoke('referrals:update-next-steps', refRec._row, {
      'Call Referring Dr.': '2026-04-23',
      'Letter to Patient': '2026-04-24',
      'Thank You Letter': '2026-04-24',
      'Reason for Not Booking': ''
    }, { expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['Thank You Letter By'], 'Julia', 'Save with no change must not overwrite Thank You Letter author');
    assert.equal(refRec['Thank You Letter At'], tRefTy);

    // Reason for Not Booking by Jessica
    advanceClock(60);
    const tRefNotBooked = expectedNow();
    await ipc.invoke('referrals:update-next-steps', refRec._row, {
      'Call Referring Dr.': '2026-04-23',
      'Letter to Patient': '2026-04-24',
      'Thank You Letter': '2026-04-24',
      'Reason for Not Booking': 'Family moved out of state'
    }, { expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec['Not Booked By'], 'Jessica');
    assert.equal(refRec['Not Booked At'], tRefNotBooked);

    // Unrelated edit via referrals:update by Julia must preserve ALL prior audit columns
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    await ipc.invoke('referrals:update', refRec._row, { ...refRec, Phone: '555-9999' }, {
      expectedFileHash: refRec._fileHash, expectedRecordHash: refRec._recordHash, expectedIdentity: refRec._identity
    });
    refRec = await ipc.invoke('referrals:get', refRec._row);
    assert.equal(refRec.Phone, '555-9999');
    assert.equal(refRec['Created By'], 'Jessica');
    assert.equal(refRec['1st Contact By'], 'Julia');
    assert.equal(refRec['2nd Contact By'], 'Jessica');
    assert.equal(refRec['3rd Contact By'], 'Julia');
    assert.equal(refRec['Call Referring Dr. By'], 'Jessica');
    assert.equal(refRec['Thank You Letter By'], 'Julia');
    assert.equal(refRec['Not Booked By'], 'Jessica');

    // =========================================================================
    // 5. Waitlist: Added By & Added At across Testings, PC's, Follow-up, Annuals (preserving update/legacy)
    // =========================================================================
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tWl1 = expectedNow();
    const wlT1 = await ipc.invoke('waitlist:add', 'testings', { date: '2026-04-20', patientName: 'WL Testing Kid', type: 'VDE', doctor: 'Dr Jenna' });

    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tWl2 = expectedNow();
    await ipc.invoke('waitlist:add', 'testings', { date: '2026-04-20', patientName: 'WL Testing Kid 2', type: 'VIP', doctor: 'Dr Chi' });
    await ipc.invoke('waitlist:add', 'pcs', { date: '2026-04-20', patientName: 'WL PC Kid', doctor: 'Dr Chi' });

    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tWl3 = expectedNow();
    await ipc.invoke('waitlist:add', 'followup', { date: '2026-04-20', patientName: 'WL Followup Kid', doctor: 'Either' });

    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tWl4 = expectedNow();
    await ipc.invoke('waitlist:add', 'annuals', { date: '2026-04-20', patientName: 'WL Annual Kid', doctor: 'Dr Jenna' });

    const wlTestList = await ipc.invoke('waitlist:list', 'testings');
    assert.equal(wlTestList.records[0].addedBy, '', 'Legacy Waitlist row must stay empty for Added By');
    assert.equal(wlTestList.records[1].addedBy, 'Jessica');
    assert.equal(wlTestList.records[1].addedAt, tWl1);
    assert.equal(wlTestList.records[2].addedBy, 'Julia');
    assert.equal(wlTestList.records[2].addedAt, tWl2);

    // Updating Jessica's Waitlist row as Julia must NOT overwrite Added By / Added At
    await ipc.invoke('waitlist:update', 'testings', wlT1.rowNumber, {
      date: '2026-04-20', patientName: 'WL Testing Kid', type: 'VDE', doctor: 'Dr Jenna', notes: 'Updated note'
    }, {
      expectedFileHash: wlTestList.records[1]._fileHash,
      expectedRecordHash: wlTestList.records[1]._recordHash,
      expectedIdentity: wlTestList.records[1]._identity
    });
    const wlAfterUpdate = (await ipc.invoke('waitlist:list', 'testings')).records.find((x) => x.patientName === 'WL Testing Kid');
    assert.equal(wlAfterUpdate.notes, 'Updated note');
    assert.equal(wlAfterUpdate.addedBy, 'Jessica', 'Waitlist update must preserve original Added By');
    assert.equal(wlAfterUpdate.addedAt, tWl1);

    assert.equal((await ipc.invoke('waitlist:list', 'pcs')).records[1].addedBy, 'Julia');
    assert.equal((await ipc.invoke('waitlist:list', 'followup')).records[0].addedBy, 'Jessica');
    assert.equal((await ipc.invoke('waitlist:list', 'followup')).records[0].addedAt, tWl3);
    assert.equal((await ipc.invoke('waitlist:list', 'annuals')).records[0].addedBy, 'Julia');
    assert.equal((await ipc.invoke('waitlist:list', 'annuals')).records[0].addedAt, tWl4);

    // Verify no duplicated headers and legacy formula preserved in Waitlist workbook
    const wlWbCheck = new ExcelJS.Workbook();
    await wlWbCheck.xlsx.readFile(waitlistPath);
    const wlTestHeaders = getRowHeaders(wlWbCheck.getWorksheet('Testings'), 1);
    assert.equal(wlTestHeaders.filter((h) => h === 'Added By').length, 1, 'Waitlist Added By must never duplicate');
    assert.equal(wlWbCheck.getWorksheet('Testings').getCell(2, 7).value.formula, '"Row "&2', 'Waitlist legacy formula must be preserved');

    // =========================================================================
    // 6. Schedule Incomplete: Created, No Answer, Scheduled, Will Not Schedule, dedup & no-op
    // =========================================================================
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tIncCreate = expectedNow();
    const incAdd1 = await ipc.invoke('incomplete:add', {
      date: '2026-04-20', patientName: 'Inc Audit Kid 1', dob: '2018-04-04', phone: '555-4100'
    }, 'Needs to check work schedule');
    const incAdd2 = await ipc.invoke('incomplete:add', {
      date: '2026-04-20', patientName: 'Inc Audit Kid 2', dob: '2019-05-05', phone: '555-4200'
    }, 'Considering options');

    assert.equal((await ipc.invoke('incomplete:get', 2)).createdBy, '', 'Legacy Incomplete row must stay empty for Created By');
    let inc1 = await ipc.invoke('incomplete:get', incAdd1.rowNumber);
    assert.equal(inc1.createdBy, 'Jessica');
    assert.equal(inc1.createdAt, tIncCreate);

    // Dedup retry by Julia must NOT overwrite Jessica as creator
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    await ipc.invoke('incomplete:add', {
      date: '2026-04-20', patientName: 'Inc Audit Kid 1', dob: '2018-04-04', phone: '555-4100'
    }, 'Retry comment');
    inc1 = await ipc.invoke('incomplete:get', incAdd1.rowNumber);
    assert.equal(inc1.createdBy, 'Jessica', 'Incomplete deduplication must preserve original Created By');
    assert.equal(inc1.createdAt, tIncCreate);

    // Julia marks No Answer
    advanceClock(60);
    const tIncNoAns = expectedNow();
    await ipc.invoke('incomplete:update', inc1._row, { status: 'No Answer', comments: 'No pickup' }, {
      expectedFileHash: inc1._fileHash, expectedRecordHash: inc1._recordHash, expectedIdentity: inc1._identity
    });
    inc1 = await ipc.invoke('incomplete:get', inc1._row);
    assert.equal(inc1.noAnswerBy, 'Julia');
    assert.equal(inc1.noAnswerAt, tIncNoAns);

    // Jessica edits followUpNotes with same status -> No Answer By/At must stay Julia
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    await ipc.invoke('incomplete:update', inc1._row, { status: 'No Answer', followUpNotes: 'Sent text' }, {
      expectedFileHash: inc1._fileHash, expectedRecordHash: inc1._recordHash, expectedIdentity: inc1._identity
    });
    inc1 = await ipc.invoke('incomplete:get', inc1._row);
    assert.equal(inc1.noAnswerBy, 'Julia', 'Saving without status change must preserve No Answer author');
    assert.equal(inc1.noAnswerAt, tIncNoAns);

    // Jessica marks Scheduled -> Scheduled By/At stamped AND No Answer By/At preserved!
    advanceClock(60);
    const tIncSched = expectedNow();
    await ipc.invoke('incomplete:update', inc1._row, { status: 'Scheduled', comments: 'Booked VDE' }, {
      expectedFileHash: inc1._fileHash, expectedRecordHash: inc1._recordHash, expectedIdentity: inc1._identity
    });
    inc1 = await ipc.invoke('incomplete:get', inc1._row);
    assert.equal(inc1.scheduledBy, 'Jessica');
    assert.equal(inc1.scheduledAt, tIncSched);
    assert.equal(inc1.noAnswerBy, 'Julia', 'Prior No Answer audit must be preserved when later Scheduled');
    assert.equal(inc1.createdBy, 'Jessica');

    // Julia marks second patient Will Not Schedule
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tIncWillNot = expectedNow();
    let inc2 = await ipc.invoke('incomplete:get', incAdd2.rowNumber);
    await ipc.invoke('incomplete:update', inc2._row, { status: 'Will Not Schedule', comments: 'Chose another clinic' }, {
      expectedFileHash: inc2._fileHash, expectedRecordHash: inc2._recordHash, expectedIdentity: inc2._identity
    });
    inc2 = await ipc.invoke('incomplete:get', inc2._row);
    assert.equal(inc2.willNotScheduleBy, 'Julia');
    assert.equal(inc2.willNotScheduleAt, tIncWillNot);
    assert.equal(inc2.createdBy, 'Jessica');

    const incWbCheck = new ExcelJS.Workbook();
    await incWbCheck.xlsx.readFile(paths.incompleteWorkbookPath());
    const incHeaders = getRowHeaders(incWbCheck.getWorksheet('Schedule Incomplete'), 1);
    assert.equal(new Set(incHeaders).size, incHeaders.length, 'Incomplete migration must never duplicate columns');
    for (const c of INCOMPLETE_AUDIT_COLUMNS) assert.ok(incHeaders.includes(c.label));

    // =========================================================================
    // 7. Exam Cancellations: legacy 14-col migration, Created, 3 contacts, Will Not Reschedule, no-op, failure
    // =========================================================================
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tCancCreate = expectedNow();
    const cancAdd1 = await ipc.invoke('cancellations:create', {
      patientName: 'Cancel Audit Kid 1', age: '8', examType: 'VDE',
      originalAppointmentDate: '2026-04-25', cancellationDate: '2026-04-20',
      eventType: 'Cancelled', cancellationReason: 'Conflict', followUpStatus: 'Follow-up'
    });
    const cancAdd2 = await ipc.invoke('cancellations:create', {
      patientName: 'Cancel Audit Kid 2', age: '10', examType: 'VIP',
      originalAppointmentDate: '2026-04-26', cancellationDate: '2026-04-20',
      eventType: 'No-show', cancellationReason: 'Missed', followUpStatus: 'Follow-up'
    });

    const cancWbCheck = new ExcelJS.Workbook();
    await cancWbCheck.xlsx.readFile(paths.cancellationSimulationPath());
    const cancWsCheck = cancWbCheck.getWorksheet('Exam Cancellations');
    assert.equal(cancWsCheck.getCell(2, 2).value.formula, '3+3', 'Cancellation legacy formula must be preserved');
    const cancHeaders = getRowHeaders(cancWsCheck, 1);
    assert.equal(new Set(cancHeaders).size, cancHeaders.length, 'Cancellation migration must never duplicate columns');
    assert.equal((await ipc.invoke('cancellations:get', 2)).createdBy, '', 'Legacy Cancellation row must stay empty for Created By');

    let canc1 = await ipc.invoke('cancellations:get', cancAdd1.rowNumber);
    assert.equal(canc1.createdBy, 'Jessica');
    assert.equal(canc1.createdAt, tCancCreate);

    // 1st attempt by Julia
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tCancA1 = expectedNow();
    await ipc.invoke('cancellations:add-contact', canc1._row, { contact_datetime: '2026-04-21T09:30', comment: 'Left VM' }, {
      expectedFileHash: canc1._fileHash, expectedRecordHash: canc1._recordHash, expectedIdentity: canc1._identity
    });
    canc1 = await ipc.invoke('cancellations:get', canc1._row);
    assert.equal(canc1.attempt1By, 'Julia');
    assert.equal(canc1.attempt1RecordedAt, tCancA1);

    // 2nd attempt by Jessica
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    const tCancA2 = expectedNow();
    await ipc.invoke('cancellations:add-contact', canc1._row, { contact_datetime: '2026-04-22T11:00', comment: 'Spoke briefly' }, {
      expectedFileHash: canc1._fileHash, expectedRecordHash: canc1._recordHash, expectedIdentity: canc1._identity
    });
    canc1 = await ipc.invoke('cancellations:get', canc1._row);
    assert.equal(canc1.attempt1By, 'Julia');
    assert.equal(canc1.attempt2By, 'Jessica');
    assert.equal(canc1.attempt2RecordedAt, tCancA2);

    // Mark Will Not Reschedule by Julia
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tCancWillNot = expectedNow();
    await ipc.invoke('cancellations:update', canc1._row, { followUpStatus: 'Will Not Reschedule', followUpNotes: 'Parent declined' }, {
      expectedFileHash: canc1._fileHash, expectedRecordHash: canc1._recordHash, expectedIdentity: canc1._identity
    });
    canc1 = await ipc.invoke('cancellations:get', canc1._row);
    assert.equal(canc1.willNotRescheduleBy, 'Julia');
    assert.equal(canc1.willNotRescheduleAt, tCancWillNot);
    assert.equal(canc1.createdBy, 'Jessica');
    assert.equal(canc1.attempt1By, 'Julia');
    assert.equal(canc1.attempt2By, 'Jessica');

    // Editing notes without changing status (by Jessica) must preserve Julia as Will Not Reschedule author
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    await ipc.invoke('cancellations:update', canc1._row, { followUpNotes: 'Added clarification' }, {
      expectedFileHash: canc1._fileHash, expectedRecordHash: canc1._recordHash, expectedIdentity: canc1._identity
    });
    canc1 = await ipc.invoke('cancellations:get', canc1._row);
    assert.equal(canc1.willNotRescheduleBy, 'Julia', 'Editing notes must not overwrite Will Not Reschedule author');
    assert.equal(canc1.willNotRescheduleAt, tCancWillNot);

    // 3 attempts on canc2 (1st Julia, 2nd Jessica, 3rd Julia)
    let canc2 = await ipc.invoke('cancellations:get', cancAdd2.rowNumber);
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    await ipc.invoke('cancellations:add-contact', canc2._row, { contact_datetime: '2026-04-21T10:00', comment: 'A1' }, {
      expectedFileHash: canc2._fileHash, expectedRecordHash: canc2._recordHash, expectedIdentity: canc2._identity
    });
    canc2 = await ipc.invoke('cancellations:get', canc2._row);
    userSession.setCurrentUser('Jessica');
    advanceClock(60);
    await ipc.invoke('cancellations:add-contact', canc2._row, { contact_datetime: '2026-04-22T10:00', comment: 'A2' }, {
      expectedFileHash: canc2._fileHash, expectedRecordHash: canc2._recordHash, expectedIdentity: canc2._identity
    });
    canc2 = await ipc.invoke('cancellations:get', canc2._row);
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tCancA3 = expectedNow();
    await ipc.invoke('cancellations:add-contact', canc2._row, { contact_datetime: '2026-04-23T10:00', comment: 'A3' }, {
      expectedFileHash: canc2._fileHash, expectedRecordHash: canc2._recordHash, expectedIdentity: canc2._identity
    });
    canc2 = await ipc.invoke('cancellations:get', canc2._row);
    assert.equal(canc2.attempt1By, 'Julia');
    assert.equal(canc2.attempt2By, 'Jessica');
    assert.equal(canc2.attempt3By, 'Julia');
    assert.equal(canc2.attempt3RecordedAt, tCancA3);

    // Write failure (stale guard) must not modify cancellation workbook
    const cancHashBeforeErr = WorkbookIO.fileSha256(paths.cancellationSimulationPath());
    await assert.rejects(() => ipc.invoke('cancellations:update', canc2._row, { followUpNotes: 'Fail' }, {
      expectedFileHash: 'wrong-hash', expectedRecordHash: canc2._recordHash, expectedIdentity: canc2._identity
    }), (e) => e.code === 'WORKBOOK_CONFLICT');
    assert.equal(WorkbookIO.fileSha256(paths.cancellationSimulationPath()), cancHashBeforeErr);

    // =========================================================================
    // 8. Official PDF & unrelated modules (Reports, Payment Tracking) remain untouched
    // =========================================================================
    const pdfHash = crypto.createHash('sha256')
      .update(fs.readFileSync(path.join(ROOT, 'assets', 'Initial_Contact_Form_2026.pdf')))
      .digest('hex');
    assert.equal(pdfHash, 'df7d1e0805eb1c37b9ccc636a5b7fc955b8ffcd61c3d1835a1f631212c08864e');
    assert.ok(fs.readdirSync(paths.setupBackupsDir()).length > 0, 'Setup migration/writes must create backups');
    assert.ok(fs.readdirSync(paths.backupsDir()).length > 0, 'Referrals migration/writes must create backups');
    assert.ok(fs.readdirSync(paths.waitlistBackupsDir()).length > 0, 'Waitlist migration/writes must create backups');
    assert.ok(fs.readdirSync(paths.incompleteBackupsDir()).length > 0, 'Incomplete migration/writes must create backups');
    assert.ok(fs.readdirSync(paths.cancellationBackupsDir()).length > 0, 'Cancellations migration/writes must create backups');

    // =========================================================================
    // 9. Fix 1 Regression: Synchronous IPC actor snapshot before queue/lock
    //    (queued/blocked writes keep original initiator + timestamp; no-user rejects immediately)
    // =========================================================================
    let gateRelease = null;
    let queuedChain = Promise.resolve();
    const gatedQueueWrite = (fn) => {
      const next = queuedChain.then(() => fn());
      queuedChain = next.catch(() => {});
      return next;
    };
    const holdQueue = () => {
      const barrier = new Promise((resolve) => { gateRelease = resolve; });
      queuedChain = queuedChain.then(() => barrier);
    };

    const gatedIpc = makeMockIpc();
    let gatedClockMs = new Date(2026, 4, 1, 10, 0, 0).getTime();
    const advanceGatedClock = (sec = 60) => { gatedClockMs += sec * 1000; };
    const gatedExpectedNow = () => formatAuditTimestamp(new Date(gatedClockMs));
    const gatedSession = createSessionUserStore({ nowFn: () => new Date(gatedClockMs) });
    const gatedDeps = {
      ipcMain: gatedIpc.ipcMain,
      dialog: { showOpenDialog: async () => ({ canceled: true, filePaths: [] }), showSaveDialog: async () => ({ canceled: true }) },
      shell: { openPath: async () => '' },
      getMainWindow: () => ({}),
      paths,
      queueWrite: gatedQueueWrite,
      userSession: gatedSession
    };
    registerSetupBackend(gatedDeps);
    const gatedRef = registerReferralsBackend(gatedDeps);
    registerWaitlistBackend(gatedDeps);
    registerIncompleteBackend({ ...gatedDeps, markMatchingReferralScheduled: gatedRef.markMatchingReferralScheduled });
    registerCancellationsBackend(gatedDeps);

    // 9a) Action started with NO user selected while queue is blocked MUST reject even if Julia is selected before queue resumes
    holdQueue();
    const noUserSetupPromise = gatedIpc.invoke('setup:add', { patientName: 'Blocked No User Setup', dob: '2018-01-01' });
    const noUserRefPromise = gatedIpc.invoke('referrals:create', { 'Patient Name': 'Blocked No User Ref', 'DOB': '2018-01-01' });
    const noUserWlPromise = gatedIpc.invoke('waitlist:add', 'testings', { patientName: 'Blocked No User WL' });
    const noUserIncPromise = gatedIpc.invoke('incomplete:add', { patientName: 'Blocked No User Inc', dob: '2018-01-01' }, 'Note');
    const noUserCancPromise = gatedIpc.invoke('cancellations:create', { patientName: 'Blocked No User Canc' });
    // Select Julia while queue is STILL blocked!
    gatedSession.setCurrentUser('Julia');
    gateRelease();
    await assert.rejects(() => noUserSetupPromise, (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => noUserRefPromise, (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => noUserWlPromise, (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => noUserIncPromise, (e) => e.code === 'USER_REQUIRED');
    await assert.rejects(() => noUserCancPromise, (e) => e.code === 'USER_REQUIRED');
    assert.ok(!(await gatedIpc.invoke('setup:list')).records.some((r) => r.patientName === 'Blocked No User Setup'));
    assert.ok(!(await gatedIpc.invoke('referrals:list')).some((r) => r['Patient Name'] === 'Blocked No User Ref'));

    // 9b) Julia starts blocked writes across ALL 5 modules -> switches to Jessica + clock advances -> Jessica enqueues writes -> release barrier!
    const existingCancForChain = (await gatedIpc.invoke('cancellations:list')).records.find((r) => r.patientName === 'Legacy Cancel Kid');
    assert.ok(existingCancForChain);

    gatedSession.setCurrentUser('Julia');
    advanceGatedClock(60);
    const tJuliaQueued = gatedExpectedNow();
    holdQueue();

    const pSetupJulia = gatedIpc.invoke('setup:add', { patientName: 'Queued Julia Setup', dob: '2017-02-02' });
    const pRefJulia = gatedIpc.invoke('referrals:create', { 'Date': '2026-05-01', 'Patient Name': 'Queued Julia Ref', 'DOB': '2017-02-02' });
    const pWlJulia = gatedIpc.invoke('waitlist:add', 'testings', { date: '2026-05-01', patientName: 'Queued Julia WL', doctor: 'Dr Jenna' });
    const pIncJulia = gatedIpc.invoke('incomplete:add', { date: '2026-05-01', patientName: 'Queued Julia Inc', dob: '2017-02-02' }, 'Queued by Julia');
    const pCancChainJulia = gatedIpc.invoke('cancellations:add-contact', existingCancForChain._row, {
      contact_datetime: '2026-05-01T10:05', comment: 'Chained Julia contact'
    }, {
      expectedFileHash: existingCancForChain._fileHash,
      expectedRecordHash: existingCancForChain._recordHash,
      expectedIdentity: existingCancForChain._identity
    });
    const pCancJulia = gatedIpc.invoke('cancellations:create', {
      patientName: 'Queued Julia Canc', age: '9', examType: 'VDE',
      originalAppointmentDate: '2026-05-10', cancellationDate: '2026-05-01',
      eventType: 'Cancelled', cancellationReason: 'Travel', followUpStatus: 'Follow-up'
    });

    // Switch user to Jessica and advance clock WHILE Julia's operations are still blocked in the queue!
    gatedSession.setCurrentUser('Jessica');
    advanceGatedClock(300);
    const tJessicaQueued = gatedExpectedNow();

    const pSetupJessica = gatedIpc.invoke('setup:add', { patientName: 'Queued Jessica Setup', dob: '2017-03-03' });
    const pRefJessica = gatedIpc.invoke('referrals:create', { 'Date': '2026-05-01', 'Patient Name': 'Queued Jessica Ref', 'DOB': '2017-03-03' });
    const pWlJessica = gatedIpc.invoke('waitlist:add', 'testings', { date: '2026-05-01', patientName: 'Queued Jessica WL', doctor: 'Dr Chi' });
    const pIncJessica = gatedIpc.invoke('incomplete:add', { date: '2026-05-01', patientName: 'Queued Jessica Inc', dob: '2017-03-03' }, 'Queued by Jessica');
    const pCancJessica = gatedIpc.invoke('cancellations:create', {
      patientName: 'Queued Jessica Canc', age: '11', examType: 'VIP',
      originalAppointmentDate: '2026-05-12', cancellationDate: '2026-05-01',
      eventType: 'Cancelled', cancellationReason: 'Illness', followUpStatus: 'Follow-up'
    });

    // Release barrier so all queued operations execute sequentially
    gateRelease();
    const [
      resSetupJ, resRefJ, , resIncJ, resCancJ, ,
      resSetupK, resRefK, , resIncK, resCancK
    ] = await Promise.all([
      pSetupJulia, pRefJulia, pWlJulia, pIncJulia, pCancJulia, pCancChainJulia,
      pSetupJessica, pRefJessica, pWlJessica, pIncJessica, pCancJessica
    ]);

    const gotSetupJ = await gatedIpc.invoke('setup:get', resSetupJ.rowNumber);
    const gotSetupK = await gatedIpc.invoke('setup:get', resSetupK.rowNumber);
    assert.equal(gotSetupJ.createdBy, 'Julia', 'Queued Setup op initiated by Julia must stay attributed to Julia');
    assert.equal(gotSetupJ.createdAt, tJuliaQueued);
    assert.equal(gotSetupK.createdBy, 'Jessica');
    assert.equal(gotSetupK.createdAt, tJessicaQueued);

    const gotRefJ = await gatedIpc.invoke('referrals:get', resRefJ.rowNumber);
    const gotRefK = await gatedIpc.invoke('referrals:get', resRefK.rowNumber);
    assert.equal(gotRefJ['Created By'], 'Julia', 'Queued Referrals op initiated by Julia must stay attributed to Julia');
    assert.equal(gotRefJ['Created At'], tJuliaQueued);
    assert.equal(gotRefK['Created By'], 'Jessica');
    assert.equal(gotRefK['Created At'], tJessicaQueued);

    const wlQueuedRecs = (await gatedIpc.invoke('waitlist:list', 'testings')).records;
    const gotWlJ = wlQueuedRecs.find((r) => r.patientName === 'Queued Julia WL');
    const gotWlK = wlQueuedRecs.find((r) => r.patientName === 'Queued Jessica WL');
    assert.equal(gotWlJ.addedBy, 'Julia', 'Queued Waitlist op initiated by Julia must stay attributed to Julia');
    assert.equal(gotWlJ.addedAt, tJuliaQueued);
    assert.equal(gotWlK.addedBy, 'Jessica');
    assert.equal(gotWlK.addedAt, tJessicaQueued);

    const gotIncJ = await gatedIpc.invoke('incomplete:get', resIncJ.rowNumber);
    const gotIncK = await gatedIpc.invoke('incomplete:get', resIncK.rowNumber);
    assert.equal(gotIncJ.createdBy, 'Julia', 'Queued Incomplete op initiated by Julia must stay attributed to Julia');
    assert.equal(gotIncJ.createdAt, tJuliaQueued);
    assert.equal(gotIncK.createdBy, 'Jessica');
    assert.equal(gotIncK.createdAt, tJessicaQueued);

    const gotCancJ = await gatedIpc.invoke('cancellations:get', resCancJ.rowNumber);
    const gotCancK = await gatedIpc.invoke('cancellations:get', resCancK.rowNumber);
    const gotCancChain = await gatedIpc.invoke('cancellations:get', existingCancForChain._row);
    assert.equal(gotCancJ.createdBy, 'Julia', 'Queued Cancellation create initiated by Julia must stay attributed to Julia');
    assert.equal(gotCancJ.createdAt, tJuliaQueued);
    assert.equal(gotCancChain.attempt1By, 'Julia', 'Queued chained cancellations:add-contact initiated by Julia must stay attributed to Julia');
    assert.equal(gotCancChain.attempt1RecordedAt, tJuliaQueued);
    assert.equal(gotCancK.createdBy, 'Jessica');
    assert.equal(gotCancK.createdAt, tJessicaQueued);

    // =========================================================================
    // 10. Fix 2 Regression: Preserve authorship when editing comments/details of
    //     completed contacts & actions; handle legacy rows, removal, re-recording, no-ops
    // =========================================================================
    // 10a) Referrals: Julia logs 1st Contact, Call Referring Dr., Thank You Letter, Reason for Not Booking
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const tRefAuthCreate = expectedNow();
    const refAuthAdded = await ipc.invoke('referrals:create', {
      'Date': '2026-05-02',
      'Patient Name': 'Auth Preserve Ref',
      'DOB': '2016-06-06',
      'Phone': '555-7700'
    });
    let refAuth = await ipc.invoke('referrals:get', refAuthAdded.rowNumber);
    assert.equal(refAuth['Created By'], 'Julia');
    assert.equal(refAuth['Created At'], tRefAuthCreate);

    advanceClock(60);
    const tRefAuthC1 = expectedNow();
    await ipc.invoke('referrals:add-contact', refAuth._row, {
      attempt: 1, contact_datetime: '2026-05-02T09:00', comment: 'Initial VM by Julia'
    }, { expectedFileHash: refAuth._fileHash, expectedRecordHash: refAuth._recordHash, expectedIdentity: refAuth._identity });
    refAuth = await ipc.invoke('referrals:get', refAuth._row);
    assert.equal(refAuth['1st Contact By'], 'Julia');
    assert.equal(refAuth['1st Contact Recorded At'], tRefAuthC1);

    advanceClock(60);
    const tRefAuthSteps = expectedNow();
    await ipc.invoke('referrals:update-next-steps', refAuth._row, {
      'Call Referring Dr.': '2026-05-03',
      'Letter to Patient': '',
      'Thank You Letter': '2026-05-04',
      'Reason for Not Booking': 'Busy this month'
    }, { expectedFileHash: refAuth._fileHash, expectedRecordHash: refAuth._recordHash, expectedIdentity: refAuth._identity });
    refAuth = await ipc.invoke('referrals:get', refAuth._row);
    assert.equal(refAuth['Call Referring Dr. By'], 'Julia');
    assert.equal(refAuth['Call Referring Dr. At'], tRefAuthSteps);
    assert.equal(refAuth['Thank You Letter By'], 'Julia');
    assert.equal(refAuth['Thank You Letter At'], tRefAuthSteps);
    assert.equal(refAuth['Not Booked By'], 'Julia');
    assert.equal(refAuth['Not Booked At'], tRefAuthSteps);

    // Jessica edits 1st Contact comment & datetime + corrects details on Call Referring Dr., Thank You Letter, Reason for Not Booking
    userSession.setCurrentUser('Jessica');
    advanceClock(120);
    await ipc.invoke('referrals:update', refAuth._row, {
      ...refAuth,
      '1st Contact - Date/Time': '2026-05-02T09:15',
      '1st Contact - Comment': 'Initial VM by Julia (typo fixed by Jessica)',
      'Call Referring Dr.': '2026-05-05',
      'Thank You Letter': '2026-05-06',
      'Reason for Not Booking': 'Busy this month - will retry in June'
    }, { expectedFileHash: refAuth._fileHash, expectedRecordHash: refAuth._recordHash, expectedIdentity: refAuth._identity });
    refAuth = await ipc.invoke('referrals:get', refAuth._row);
    assert.equal(refAuth['1st Contact - Comment'], 'Initial VM by Julia (typo fixed by Jessica)');
    assert.equal(refAuth['1st Contact By'], 'Julia', 'Editing 1st contact comment/time must preserve Julia as original author');
    assert.equal(refAuth['1st Contact Recorded At'], tRefAuthC1);
    assert.equal(refAuth['Call Referring Dr. By'], 'Julia', 'Correcting Call Referring Dr. date must preserve Julia');
    assert.equal(refAuth['Call Referring Dr. At'], tRefAuthSteps);
    assert.equal(refAuth['Thank You Letter By'], 'Julia', 'Correcting Thank You Letter date must preserve Julia');
    assert.equal(refAuth['Thank You Letter At'], tRefAuthSteps);
    assert.equal(refAuth['Not Booked By'], 'Julia', 'Refining Reason for Not Booking wording must preserve Julia');
    assert.equal(refAuth['Not Booked At'], tRefAuthSteps);

    // Legacy Referral row (row 2) with pre-existing 1st contact & empty author: Jessica edits comment -> author stays empty!
    let legacyRefEdit = await ipc.invoke('referrals:get', 2);
    assert.equal(legacyRefEdit['1st Contact By'], '');
    await ipc.invoke('referrals:update', legacyRefEdit._row, {
      ...legacyRefEdit,
      '1st Contact - Comment': 'Clarified legacy voicemail note'
    }, { expectedFileHash: legacyRefEdit._fileHash, expectedRecordHash: legacyRefEdit._recordHash, expectedIdentity: legacyRefEdit._identity });
    legacyRefEdit = await ipc.invoke('referrals:get', 2);
    assert.equal(legacyRefEdit['1st Contact - Comment'], 'Clarified legacy voicemail note');
    assert.equal(legacyRefEdit['1st Contact By'], '', 'Editing legacy referral contact must never retroactively attribute author');
    assert.equal(legacyRefEdit['1st Contact Recorded At'], '');

    // Deliberate removal by Jessica -> clears audit pair -> re-recording by Jessica -> stamps Jessica + new timestamp!
    refAuth = await ipc.invoke('referrals:get', refAuth._row);
    advanceClock(60);
    await ipc.invoke('referrals:update', refAuth._row, {
      ...refAuth,
      '1st Contact - Date/Time': '',
      '1st Contact - Comment': '',
      'Reason for Not Booking': ''
    }, { expectedFileHash: refAuth._fileHash, expectedRecordHash: refAuth._recordHash, expectedIdentity: refAuth._identity });
    refAuth = await ipc.invoke('referrals:get', refAuth._row);
    assert.equal(refAuth['1st Contact By'], '', 'Deliberately clearing 1st contact must clear its author');
    assert.equal(refAuth['1st Contact Recorded At'], '');
    assert.equal(refAuth['Not Booked By'], '', 'Deliberately clearing Reason for Not Booking must clear its author');
    assert.equal(refAuth['Not Booked At'], '');
    // Other untouched actions stay attributed to Julia
    assert.equal(refAuth['Call Referring Dr. By'], 'Julia');
    assert.equal(refAuth['Thank You Letter By'], 'Julia');

    advanceClock(60);
    const tRefReRecord = expectedNow();
    await ipc.invoke('referrals:add-contact', refAuth._row, {
      attempt: 1, contact_datetime: '2026-05-07T10:30', comment: 'New 1st contact by Jessica'
    }, { expectedFileHash: refAuth._fileHash, expectedRecordHash: refAuth._recordHash, expectedIdentity: refAuth._identity });
    refAuth = await ipc.invoke('referrals:get', refAuth._row);
    assert.equal(refAuth['1st Contact By'], 'Jessica', 'Re-recording removed contact must attribute to new actor');
    assert.equal(refAuth['1st Contact Recorded At'], tRefReRecord);

    // Repeat no-op save by Julia preserves Jessica on re-recorded 1st contact
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    await ipc.invoke('referrals:update', refAuth._row, { ...refAuth }, {
      expectedFileHash: refAuth._fileHash, expectedRecordHash: refAuth._recordHash, expectedIdentity: refAuth._identity
    });
    refAuth = await ipc.invoke('referrals:get', refAuth._row);
    assert.equal(refAuth['1st Contact By'], 'Jessica');
    assert.equal(refAuth['1st Contact Recorded At'], tRefReRecord);

    // 10b) Exam Cancellations: Julia logs 1st attempt -> Jessica edits comment & time -> Julia preserved;
    //      legacy cancellation contact edit -> stays blank; deliberate removal + re-record -> Jessica stamped
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    const cancAuthAdded = await ipc.invoke('cancellations:create', {
      patientName: 'Auth Preserve Canc', age: '7', examType: 'VDE',
      originalAppointmentDate: '2026-05-15', cancellationDate: '2026-05-02',
      eventType: 'Cancelled', cancellationReason: 'Conflict', followUpStatus: 'Follow-up'
    });
    let cancAuth = await ipc.invoke('cancellations:get', cancAuthAdded.rowNumber);
    advanceClock(60);
    const tCancAuthA1 = expectedNow();
    await ipc.invoke('cancellations:add-contact', cancAuth._row, {
      contact_datetime: '2026-05-03T11:00', comment: 'Left VM (Julia)'
    }, { expectedFileHash: cancAuth._fileHash, expectedRecordHash: cancAuth._recordHash, expectedIdentity: cancAuth._identity });
    cancAuth = await ipc.invoke('cancellations:get', cancAuth._row);
    assert.equal(cancAuth.attempt1By, 'Julia');
    assert.equal(cancAuth.attempt1RecordedAt, tCancAuthA1);

    userSession.setCurrentUser('Jessica');
    advanceClock(120);
    await ipc.invoke('cancellations:update', cancAuth._row, {
      attempt1At: '2026-05-03T11:10',
      attempt1Comment: 'Left VM (Julia) - added callback phone'
    }, { expectedFileHash: cancAuth._fileHash, expectedRecordHash: cancAuth._recordHash, expectedIdentity: cancAuth._identity });
    cancAuth = await ipc.invoke('cancellations:get', cancAuth._row);
    assert.equal(cancAuth.attempt1Comment, 'Left VM (Julia) - added callback phone');
    assert.equal(cancAuth.attempt1By, 'Julia', 'Editing cancellation attempt comment/time must preserve Julia');
    assert.equal(cancAuth.attempt1RecordedAt, tCancAuthA1);

    // Deliberate removal of attempt 1 by Jessica -> clears By/RecordedAt -> re-record by Jessica stamps Jessica
    advanceClock(60);
    await ipc.invoke('cancellations:update', cancAuth._row, {
      attempt1At: '',
      attempt1Comment: ''
    }, { expectedFileHash: cancAuth._fileHash, expectedRecordHash: cancAuth._recordHash, expectedIdentity: cancAuth._identity });
    cancAuth = await ipc.invoke('cancellations:get', cancAuth._row);
    assert.equal(cancAuth.attempt1By, '', 'Removing cancellation attempt must clear attempt1By');
    assert.equal(cancAuth.attempt1RecordedAt, '');

    advanceClock(60);
    const tCancReRecord = expectedNow();
    await ipc.invoke('cancellations:add-contact', cancAuth._row, {
      contact_datetime: '2026-05-04T09:00', comment: 'Re-logged by Jessica'
    }, { expectedFileHash: cancAuth._fileHash, expectedRecordHash: cancAuth._recordHash, expectedIdentity: cancAuth._identity });
    cancAuth = await ipc.invoke('cancellations:get', cancAuth._row);
    assert.equal(cancAuth.attempt1By, 'Jessica');
    assert.equal(cancAuth.attempt1RecordedAt, tCancReRecord);

    // Repeat no-op save by Julia preserves Jessica
    userSession.setCurrentUser('Julia');
    advanceClock(60);
    await ipc.invoke('cancellations:update', cancAuth._row, {
      attempt1At: '2026-05-04T09:00',
      attempt1Comment: 'Re-logged by Jessica'
    }, { expectedFileHash: cancAuth._fileHash, expectedRecordHash: cancAuth._recordHash, expectedIdentity: cancAuth._identity });
    cancAuth = await ipc.invoke('cancellations:get', cancAuth._row);
    assert.equal(cancAuth.attempt1By, 'Jessica');
    assert.equal(cancAuth.attempt1RecordedAt, tCancReRecord);

    // Legacy Cancellation row with pre-existing attempt1At and blank attempt1By -> editing comment keeps author blank!
    const cancLegacyWb2 = new ExcelJS.Workbook();
    await cancLegacyWb2.xlsx.readFile(paths.cancellationSimulationPath());
    const cancLegacyWs2 = cancLegacyWb2.getWorksheet('Exam Cancellations');
    const cancHdrMap = {};
    for (let c = 1; c <= findLastUsedColumn(cancLegacyWs2); c++) {
      const h = String(cancLegacyWs2.getCell(1, c).value || '').trim();
      if (h) cancHdrMap[h] = c;
    }
    const legRowIdx = cancLegacyWs2.rowCount + 1;
    cancLegacyWs2.getCell(legRowIdx, cancHdrMap['Patient Name']).value = 'Legacy Attempt No Author';
    cancLegacyWs2.getCell(legRowIdx, cancHdrMap['Follow-Up Status']).value = 'Follow-up';
    cancLegacyWs2.getCell(legRowIdx, cancHdrMap['1st Contact - Date/Time']).value = '2026-02-10T09:00';
    cancLegacyWs2.getCell(legRowIdx, cancHdrMap['1st Contact - Comment']).value = 'Legacy VM';
    await cancLegacyWb2.xlsx.writeFile(paths.cancellationSimulationPath());
    let legCancRow = await ipc.invoke('cancellations:get', legRowIdx);
    assert.equal(legCancRow.attempt1By, '');
    userSession.setCurrentUser('Jessica');
    await ipc.invoke('cancellations:update', legCancRow._row, {
      attempt1Comment: 'Legacy VM edited'
    }, { expectedFileHash: legCancRow._fileHash, expectedRecordHash: legCancRow._recordHash, expectedIdentity: legCancRow._identity });
    legCancRow = await ipc.invoke('cancellations:get', legRowIdx);
    assert.equal(legCancRow.attempt1Comment, 'Legacy VM edited');
    assert.equal(legCancRow.attempt1By, '', 'Editing legacy cancellation contact must never retroactively attribute author');
    assert.equal(legCancRow.attempt1RecordedAt, '');

    // =========================================================================
    // 11. Fix 3 Regression: Truly append-only migrations past untitled data,
    //     formulas, and formatted columns across ALL 5 modules + 2 concurrent instances
    // =========================================================================
    const tmpAppend = fs.mkdtempSync(path.join(os.tmpdir(), 'clinic-append-only-'));
    try {
      const appendDataDir = path.join(tmpAppend, 'data');
      const appendUserData = path.join(tmpAppend, 'userData');
      fs.mkdirSync(appendDataDir, { recursive: true });
      fs.mkdirSync(appendUserData, { recursive: true });
      const appendPaths = createClinicPaths({
        app: { isPackaged: false, getPath: () => appendUserData },
        appRoot: () => ROOT,
        dataDir: () => appendDataDir
      });
      const appendSession = createSessionUserStore({ nowFn: () => new Date(2026, 5, 1, 14, 0, 0) });
      appendSession.setCurrentUser('Julia');
      const appendIpc = makeMockIpc();
      let appendQ = Promise.resolve();
      const appendQueueWrite = (fn) => {
        const next = appendQ.then(() => fn());
        appendQ = next.catch(() => {});
        return next;
      };
      const appendDeps = {
        ipcMain: appendIpc.ipcMain,
        dialog: { showOpenDialog: async () => ({ canceled: true, filePaths: [] }), showSaveDialog: async () => ({ canceled: true }) },
        shell: { openPath: async () => '' },
        getMainWindow: () => ({}),
        paths: appendPaths,
        queueWrite: appendQueueWrite,
        userSession: appendSession
      };
      registerSetupBackend(appendDeps);
      const appendRef = registerReferralsBackend(appendDeps);
      registerWaitlistBackend(appendDeps);
      registerIncompleteBackend({ ...appendDeps, markMatchingReferralScheduled: appendRef.markMatchingReferralScheduled });
      registerCancellationsBackend(appendDeps);

      const yellowFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };

      // 11a) Legacy 18-col Setup workbook with untitled formula col 19, styled untitled col 20, extra named col 21, and untitled data col 22
      fs.mkdirSync(path.dirname(appendPaths.setupWorkbookPath()), { recursive: true });
      const aSetupWb = new ExcelJS.Workbook();
      const aSetupWs = aSetupWb.addWorksheet('New Patient Setup');
      aSetupWs.addRow(SETUP_FIELDS.slice(0, 18).map((f) => f.label));
      aSetupWs.getCell(1, 21).value = 'Clinic Extra';
      aSetupWs.addRow([
        '2026-03-01', 'Untitled Setup Kid', 9, '2017-01-01', 'Parent', '555-0100', 'p@example.invalid',
        '3rd', 'School', 'VDE', '2026-03-10', '9:00 AM', '2026-03-17', '2:00 PM', '', '', '', 'Note'
      ]);
      aSetupWs.getCell(2, 19).value = { formula: '10+5', result: 15 };
      aSetupWs.getCell(2, 20).fill = yellowFill;
      aSetupWs.getCell(2, 21).value = 'Keep Extra Value';
      aSetupWs.getCell(2, 22).value = 'Untitled Data Rightmost';
      await aSetupWb.xlsx.writeFile(appendPaths.setupWorkbookPath());

      await appendIpc.invoke('setup:add', { patientName: 'Appended Setup Kid', dob: '2018-04-04', firstName: 'Appended', lastName: 'Kid' });
      // Trigger a second migration/write to ensure idempotency
      await appendIpc.invoke('setup:add', { patientName: 'Appended Setup Kid 2', dob: '2018-05-05' });

      const aSetupCheck = new ExcelJS.Workbook();
      await aSetupCheck.xlsx.readFile(appendPaths.setupWorkbookPath());
      const aSetupCheckWs = aSetupCheck.getWorksheet('New Patient Setup');
      assert.equal(aSetupCheckWs.getCell(1, 19).value, null, 'Setup untitled col 19 header must remain blank');
      assert.equal(aSetupCheckWs.getCell(2, 19).value.formula, '10+5', 'Setup untitled formula col 19 must be preserved');
      assert.equal(aSetupCheckWs.getCell(1, 20).value, null, 'Setup styled untitled col 20 header must remain blank');
      assert.equal(aSetupCheckWs.getCell(2, 20).fill.fgColor.argb, 'FFFFFF00', 'Setup styled untitled col 20 fill must be preserved');
      assert.equal(aSetupCheckWs.getCell(1, 21).value, 'Clinic Extra');
      assert.equal(aSetupCheckWs.getCell(2, 21).value, 'Keep Extra Value');
      assert.equal(aSetupCheckWs.getCell(1, 22).value, null, 'Setup untitled data col 22 header must remain blank');
      assert.equal(aSetupCheckWs.getCell(2, 22).value, 'Untitled Data Rightmost');
      assert.equal(aSetupCheckWs.getCell(1, 23).value, 'Scheduled On', 'Setup legacy auxiliary columns must append strictly after col 22');
      const aSetupHdrs = getRowHeaders(aSetupCheckWs, 1);
      assert.equal(new Set(aSetupHdrs).size, aSetupHdrs.length, 'Setup headers must never duplicate across repeated migrations');
      const aSetupRec = (await appendIpc.invoke('setup:list')).records.find((r) => r.patientName === 'Appended Setup Kid');
      assert.equal(aSetupRec.firstName, 'Appended');
      assert.equal(aSetupRec.createdBy, 'Julia');

      // 11b) Legacy 18-col Referrals workbook with untitled formula col 19, extra named col 20, untitled data col 21
      const aRefWb = new ExcelJS.Workbook();
      const aRefWs = aRefWb.addWorksheet('Referrals');
      aRefWs.addRow(DATA_HEADERS.slice(0, 18));
      aRefWs.getCell(1, 20).value = 'Clinic Ref Custom';
      aRefWs.addRow([
        '2026-03-01', 'Untitled Ref Kid', 8, '2018-01-01', 'Blurry', 'VDE',
        '', '', '', '', '', '', '', '', '', '', '', ''
      ]);
      aRefWs.getCell(2, 19).value = { formula: '20+5', result: 25 };
      aRefWs.getCell(2, 20).value = 'Ref Custom Val';
      aRefWs.getCell(2, 21).value = 'Ref Untitled Data';
      await aRefWb.xlsx.writeFile(appendPaths.defaultReferralWorkbookPath());

      // Read BEFORE migration must NOT misread untitled col 19 as Parent Name
      const aRefBefore = (await appendIpc.invoke('referrals:list'))[0];
      assert.equal(aRefBefore['Parent Name'], '', 'Pre-migration Referral read must not misread untitled col 19 as Parent Name');

      await appendIpc.invoke('referrals:create', {
        'Date': '2026-06-01', 'Patient Name': 'Appended Ref Kid', 'DOB': '2017-07-07',
        'Parent Name': 'Real Parent', 'Phone': '555-8888'
      });
      await appendIpc.invoke('referrals:create', {
        'Date': '2026-06-01', 'Patient Name': 'Appended Ref Kid 2', 'DOB': '2017-08-08'
      });

      const aRefCheck = new ExcelJS.Workbook();
      await aRefCheck.xlsx.readFile(appendPaths.defaultReferralWorkbookPath());
      const aRefCheckWs = aRefCheck.getWorksheet('Referrals');
      assert.equal(aRefCheckWs.getCell(1, 19).value, null, 'Referral untitled formula col 19 header must remain blank');
      assert.equal(aRefCheckWs.getCell(2, 19).value.formula, '20+5');
      assert.equal(aRefCheckWs.getCell(1, 20).value, 'Clinic Ref Custom');
      assert.equal(aRefCheckWs.getCell(2, 20).value, 'Ref Custom Val');
      assert.equal(aRefCheckWs.getCell(1, 21).value, null, 'Referral untitled data col 21 header must remain blank');
      assert.equal(aRefCheckWs.getCell(2, 21).value, 'Ref Untitled Data');
      assert.equal(aRefCheckWs.getCell(1, 22).value, 'Parent Name', 'Referral legacy auxiliary cols 19-26 must append strictly after col 21');
      const aRefHdrs = getRowHeaders(aRefCheckWs, 1);
      assert.equal(new Set(aRefHdrs).size, aRefHdrs.length, 'Referral headers must never duplicate');
      const aRefSaved = (await appendIpc.invoke('referrals:list')).find((r) => r['Patient Name'] === 'Appended Ref Kid');
      assert.equal(aRefSaved['Parent Name'], 'Real Parent');
      assert.equal(aRefSaved['Phone'], '555-8888');
      assert.equal(aRefSaved['Created By'], 'Julia');

      // 11c) Legacy Waitlist workbook with untitled formula col 8 & untitled styled col 9
      const aWlPath = path.join(tmpAppend, 'append_Waitlist.xlsx');
      const aWlWb = new ExcelJS.Workbook();
      const aWlTest = aWlWb.addWorksheet('Testings');
      aWlTest.addRow(['', 'Patient Name', 'Type', 'Doctor', 'Day/Time Pref', 'Date Sched.', 'Notes']);
      aWlTest.addRow(['2026-03-01', 'Untitled WL Kid', 'VDE', 'Dr Jenna', 'AM', '2026-04-01', 'Note']);
      aWlTest.getCell(2, 8).value = { formula: '3*7', result: 21 };
      aWlTest.getCell(2, 9).fill = yellowFill;
      aWlWb.addWorksheet("PC's").addRow(['Date', "Patient's Name", 'Doctor', 'Testing Date', 'PC Date', 'Note', 'Contacted']);
      aWlWb.addWorksheet('Follow-up').addRow(['Date', "Patient's Name", 'Type', 'Doctor', 'Day/Time Pref.', 'Date scheduled', 'Request', 'Notes']);
      await aWlWb.xlsx.writeFile(aWlPath);
      await WorkbookSettings.writeWorkbookSetting(appendPaths.waitlistSettingsPath(), { workbookPath: aWlPath });

      await appendIpc.invoke('waitlist:add', 'testings', { date: '2026-06-01', patientName: 'Appended WL Kid', type: 'VIP', doctor: 'Dr Chi' });
      await appendIpc.invoke('waitlist:add', 'testings', { date: '2026-06-01', patientName: 'Appended WL Kid 2', type: 'VDE', doctor: 'Dr Jenna' });

      const aWlCheck = new ExcelJS.Workbook();
      await aWlCheck.xlsx.readFile(aWlPath);
      const aWlCheckWs = aWlCheck.getWorksheet('Testings');
      assert.equal(aWlCheckWs.getCell(1, 8).value, null, 'Waitlist untitled formula col 8 header must remain blank');
      assert.equal(aWlCheckWs.getCell(2, 8).value.formula, '3*7');
      assert.equal(aWlCheckWs.getCell(1, 9).value, null, 'Waitlist styled col 9 header must remain blank');
      assert.equal(aWlCheckWs.getCell(2, 9).fill.fgColor.argb, 'FFFFFF00');
      assert.equal(aWlCheckWs.getCell(1, 10).value, 'Added By', 'Waitlist audit columns must append strictly after col 9');
      assert.equal(getRowHeaders(aWlCheckWs, 1).filter((h) => h === 'Added By').length, 1);
      assert.equal((await appendIpc.invoke('waitlist:list', 'testings')).records.find((r) => r.patientName === 'Appended WL Kid').addedBy, 'Julia');

      // 11d) Legacy 13-col Schedule Incomplete workbook (missing BOTH Amblyopia/Strabismus and Follow-Up Notes)
      //      with untitled formula col 14 and extra named col 15
      const aIncWb = new ExcelJS.Workbook();
      const aIncWs = aIncWb.addWorksheet('Schedule Incomplete');
      const legacy13IncHeaders = INCOMPLETE_HEADERS.filter((h) => h !== 'Amblyopia/Strabismus');
      aIncWs.addRow(legacy13IncHeaders);
      aIncWs.getCell(1, 15).value = 'Inc Extra';
      aIncWs.addRow([
        '2026-03-01', 'Untitled Inc Kid', 7, '2019-01-01', 'Mom', '555-0200', 'm@example.invalid',
        '2nd', 'Website', 'Follow-up', 'Old note', '2026-03-01T10:00:00Z',
        JSON.stringify({ patientName: 'Untitled Inc Kid', dob: '2019-01-01', doctorAmblyopia: true })
      ]);
      aIncWs.getCell(2, 14).value = { formula: '8+9', result: 17 };
      aIncWs.getCell(2, 15).value = 'Keep Inc Extra';
      await aIncWb.xlsx.writeFile(appendPaths.incompleteWorkbookPath());

      const aIncAdded = await appendIpc.invoke('incomplete:add', { date: '2026-06-01', patientName: 'Appended Inc Kid', dob: '2019-02-02' }, 'New inc');
      const aIncRec = await appendIpc.invoke('incomplete:get', aIncAdded.rowNumber);
      await appendIpc.invoke('incomplete:update', aIncRec._row, { status: 'No Answer', followUpNotes: 'Left message' }, {
        expectedFileHash: aIncRec._fileHash, expectedRecordHash: aIncRec._recordHash, expectedIdentity: aIncRec._identity
      });

      const aIncCheck = new ExcelJS.Workbook();
      await aIncCheck.xlsx.readFile(appendPaths.incompleteWorkbookPath());
      const aIncCheckWs = aIncCheck.getWorksheet('Schedule Incomplete');
      assert.equal(aIncCheckWs.getCell(1, 14).value, null, 'Incomplete untitled formula col 14 header must remain blank');
      assert.equal(aIncCheckWs.getCell(2, 14).value.formula, '8+9');
      assert.equal(aIncCheckWs.getCell(1, 15).value, 'Inc Extra');
      assert.equal(aIncCheckWs.getCell(2, 15).value, 'Keep Inc Extra');
      assert.equal(aIncCheckWs.getCell(1, 16).value, 'Amblyopia/Strabismus', 'Incomplete legacy auxiliary column must append strictly after col 15');
      assert.equal(aIncCheckWs.getCell(2, 16).value, 'Yes', 'Backfilled Amblyopia/Strabismus must land on appended col 16');
      const aIncHdrs = getRowHeaders(aIncCheckWs, 1);
      assert.equal(new Set(aIncHdrs).size, aIncHdrs.length, 'Incomplete headers must never duplicate');
      assert.ok(aIncHdrs.includes('Follow-Up Notes'));
      const aIncAfter = await appendIpc.invoke('incomplete:get', aIncAdded.rowNumber);
      assert.equal(aIncAfter.followUpNotes, 'Left message');
      assert.equal(aIncAfter.noAnswerBy, 'Julia');

      // 11e) Legacy 14-col Exam Cancellations workbook with untitled formula col 15, extra named col 16, untitled data col 17
      fs.mkdirSync(path.dirname(appendPaths.cancellationSimulationPath()), { recursive: true });
      const aCancWb = new ExcelJS.Workbook();
      const aCancWs = aCancWb.addWorksheet('Exam Cancellations');
      aCancWs.addRow(CANCELLATION_FIELDS.slice(0, 14).map((f) => f.label));
      aCancWs.getCell(1, 16).value = 'Cancel Extra';
      aCancWs.addRow([
        'Untitled Canc Kid', 6, 'Web', 'VDE', '2026-03-20', '2026-03-19',
        'Cancelled', 'Sick', 'NO', 'NO', '', 'Follow-up', '', 'Note'
      ]);
      aCancWs.getCell(2, 15).value = { formula: '11+22', result: 33 };
      aCancWs.getCell(2, 16).value = 'Keep Canc Extra';
      aCancWs.getCell(2, 17).value = 'Untitled Canc Right';
      await aCancWb.xlsx.writeFile(appendPaths.cancellationSimulationPath());

      await appendIpc.invoke('cancellations:create', {
        patientName: 'Appended Canc Kid', age: '8', examType: 'VDE',
        originalAppointmentDate: '2026-06-10', cancellationDate: '2026-06-01',
        eventType: 'Cancelled', cancellationReason: 'Conflict', followUpStatus: 'Follow-up'
      });
      await appendIpc.invoke('cancellations:create', {
        patientName: 'Appended Canc Kid 2', age: '9', examType: 'VIP',
        originalAppointmentDate: '2026-06-11', cancellationDate: '2026-06-01',
        eventType: 'Cancelled', cancellationReason: 'Travel', followUpStatus: 'Follow-up'
      });

      const aCancCheck = new ExcelJS.Workbook();
      await aCancCheck.xlsx.readFile(appendPaths.cancellationSimulationPath());
      const aCancCheckWs = aCancCheck.getWorksheet('Exam Cancellations');
      assert.equal(aCancCheckWs.getCell(1, 15).value, null, 'Cancellations untitled formula col 15 header must remain blank');
      assert.equal(aCancCheckWs.getCell(2, 15).value.formula, '11+22');
      assert.equal(aCancCheckWs.getCell(1, 16).value, 'Cancel Extra');
      assert.equal(aCancCheckWs.getCell(2, 16).value, 'Keep Canc Extra');
      assert.equal(aCancCheckWs.getCell(1, 17).value, null, 'Cancellations untitled data col 17 header must remain blank');
      assert.equal(aCancCheckWs.getCell(2, 17).value, 'Untitled Canc Right');
      assert.equal(aCancCheckWs.getCell(1, 18).value, '1st Contact - Date/Time', 'Cancellations auxiliary cols must append strictly after col 17');
      const aCancHdrs = getRowHeaders(aCancCheckWs, 1);
      assert.equal(new Set(aCancHdrs).size, aCancHdrs.length, 'Cancellations headers must never duplicate');
      assert.equal((await appendIpc.invoke('cancellations:list')).records.find((r) => r.patientName === 'Appended Canc Kid').createdBy, 'Julia');

      // 11f) Two real concurrent Node child processes migrating & writing the SAME legacy Setup + Referrals workbooks
      const mpDataDir = path.join(tmpAppend, 'mp-data');
      const mpUserData = path.join(tmpAppend, 'mp-userData');
      fs.mkdirSync(mpDataDir, { recursive: true });
      fs.mkdirSync(mpUserData, { recursive: true });
      const mpPaths = createClinicPaths({
        app: { isPackaged: false, getPath: () => mpUserData },
        appRoot: () => ROOT,
        dataDir: () => mpDataDir
      });
      fs.mkdirSync(path.dirname(mpPaths.setupWorkbookPath()), { recursive: true });

      const mpSetupWb = new ExcelJS.Workbook();
      const mpSetupWs = mpSetupWb.addWorksheet('New Patient Setup');
      mpSetupWs.addRow(SETUP_FIELDS.slice(0, 18).map((f) => f.label));
      mpSetupWs.addRow([
        '2026-03-01', 'MP Legacy Setup', 10, '2016-01-01', 'Parent', '555-0300', 'mp@example.invalid',
        '4th', 'School', 'VDE', '2026-03-10', '9:00 AM', '2026-03-17', '2:00 PM', '', '', '', 'Note'
      ]);
      mpSetupWs.getCell(2, 19).value = { formula: '40+2', result: 42 };
      await mpSetupWb.xlsx.writeFile(mpPaths.setupWorkbookPath());

      const mpRefWb = new ExcelJS.Workbook();
      const mpRefWs = mpRefWb.addWorksheet('Referrals');
      mpRefWs.addRow(DATA_HEADERS.slice(0, 18));
      mpRefWs.addRow([
        '2026-03-01', 'MP Legacy Ref', 8, '2018-01-01', 'Headache', 'VDE',
        '', '', '', '', '', '', '', '', '', '', '', ''
      ]);
      mpRefWs.getCell(2, 19).value = { formula: '50+5', result: 55 };
      await mpRefWb.xlsx.writeFile(mpPaths.defaultReferralWorkbookPath());

      const workerScript = `
        const path = require('node:path');
        const { createSessionUserStore } = require(${JSON.stringify(path.join(ROOT, 'src/main/audit-user.js'))});
        const { createClinicPaths } = require(${JSON.stringify(path.join(ROOT, 'src/main/paths.js'))});
        const { registerSetupBackend } = require(${JSON.stringify(path.join(ROOT, 'src/main/setup-backend.js'))});
        const { registerReferralsBackend } = require(${JSON.stringify(path.join(ROOT, 'src/main/referrals-backend.js'))});
        (async () => {
          const dataDir = process.argv[1];
          const user = process.argv[2];
          const tag = process.argv[3];
          const handlers = new Map();
          const ipcMain = { handle(ch, fn) { handlers.set(ch, fn); } };
          let q = Promise.resolve();
          const queueWrite = (fn) => { const n = q.then(() => fn()); q = n.catch(() => {}); return n; };
          const userSession = createSessionUserStore();
          userSession.setCurrentUser(user);
          const paths = createClinicPaths({
            app: { isPackaged: false, getPath: () => ${JSON.stringify(mpUserData)} },
            appRoot: () => ${JSON.stringify(ROOT)},
            dataDir: () => dataDir
          });
          const deps = { ipcMain, dialog: {}, shell: {}, getMainWindow: () => ({}), paths, queueWrite, userSession };
          registerSetupBackend(deps);
          registerReferralsBackend(deps);
          await handlers.get('setup:add')({}, { patientName: 'MP Setup ' + tag, dob: '2018-01-' + (user === 'Julia' ? '11' : '22') });
          await handlers.get('referrals:create')({}, { 'Date': '2026-06-02', 'Patient Name': 'MP Ref ' + tag, 'DOB': '2018-01-' + (user === 'Julia' ? '11' : '22'), 'Phone': '555-' + tag });
        })().catch((e) => { console.error(e); process.exit(1); });
      `;
      const runChild = (user, tag) => new Promise((resolve, reject) => {
        const child = spawn(process.execPath, ['-e', workerScript, mpDataDir, user, tag], { stdio: ['ignore', 'pipe', 'pipe'] });
        let stderr = '';
        child.stderr.on('data', (d) => { stderr += d.toString(); });
        child.on('exit', (code) => {
          if (code === 0) resolve();
          else reject(new Error(`Worker ${user} exited with ${code}: ${stderr}`));
        });
      });

      await Promise.all([runChild('Julia', '1001'), runChild('Jessica', '2002')]);

      const mpSetupCheck = new ExcelJS.Workbook();
      await mpSetupCheck.xlsx.readFile(mpPaths.setupWorkbookPath());
      const mpSetupCheckWs = mpSetupCheck.getWorksheet('New Patient Setup');
      assert.equal(mpSetupCheckWs.getCell(1, 19).value, null, 'Concurrent Setup migration must preserve untitled col 19');
      assert.equal(mpSetupCheckWs.getCell(2, 19).value.formula, '40+2');
      const mpSetupHdrs = getRowHeaders(mpSetupCheckWs, 1);
      assert.equal(new Set(mpSetupHdrs).size, mpSetupHdrs.length, 'Concurrent Setup migration must produce ZERO duplicate headers');
      const mpSetupBy = {};
      for (let r = 2; r <= mpSetupCheckWs.rowCount; r++) {
        const nm = String(mpSetupCheckWs.getCell(r, 2).value || '').trim();
        if (nm) mpSetupBy[nm] = r;
      }
      assert.ok(mpSetupBy['MP Setup 1001'] && mpSetupBy['MP Setup 2002'], 'Both concurrent Setup rows must be persisted');
      let mpCreatedByCol = 0;
      for (let c = 1; c <= findLastUsedColumn(mpSetupCheckWs); c++) {
        if (String(mpSetupCheckWs.getCell(1, c).value || '').trim() === 'Created By') mpCreatedByCol = c;
      }
      assert.equal(mpSetupCheckWs.getCell(mpSetupBy['MP Setup 1001'], mpCreatedByCol).value, 'Julia');
      assert.equal(mpSetupCheckWs.getCell(mpSetupBy['MP Setup 2002'], mpCreatedByCol).value, 'Jessica');

      const mpRefCheck = new ExcelJS.Workbook();
      await mpRefCheck.xlsx.readFile(mpPaths.defaultReferralWorkbookPath());
      const mpRefCheckWs = mpRefCheck.getWorksheet('Referrals');
      assert.equal(mpRefCheckWs.getCell(1, 19).value, null, 'Concurrent Referrals migration must preserve untitled col 19');
      assert.equal(mpRefCheckWs.getCell(2, 19).value.formula, '50+5');
      const mpRefHdrs = getRowHeaders(mpRefCheckWs, 1);
      assert.equal(new Set(mpRefHdrs).size, mpRefHdrs.length, 'Concurrent Referrals migration must produce ZERO duplicate headers');
      let mpRefCreatedByCol = 0;
      let mpRefPhoneCol = 0;
      for (let c = 1; c <= findLastUsedColumn(mpRefCheckWs); c++) {
        const h = String(mpRefCheckWs.getCell(1, c).value || '').trim();
        if (h === 'Created By') mpRefCreatedByCol = c;
        if (h === 'Phone') mpRefPhoneCol = c;
      }
      assert.ok(mpRefPhoneCol >= 20, 'Concurrent Referrals Phone column must append past untitled col 19');
      const mpRefRows = {};
      for (let r = 2; r <= mpRefCheckWs.rowCount; r++) {
        const nm = String(mpRefCheckWs.getCell(r, 2).value || '').trim();
        if (nm) mpRefRows[nm] = r;
      }
      assert.ok(mpRefRows['MP Ref 1001'] && mpRefRows['MP Ref 2002'], 'Both concurrent Referral rows must be persisted');
      assert.equal(mpRefCheckWs.getCell(mpRefRows['MP Ref 1001'], mpRefCreatedByCol).value, 'Julia');
      assert.equal(mpRefCheckWs.getCell(mpRefRows['MP Ref 2002'], mpRefCreatedByCol).value, 'Jessica');
      assert.equal(mpRefCheckWs.getCell(mpRefRows['MP Ref 1001'], mpRefPhoneCol).value, '555-1001');
      assert.equal(mpRefCheckWs.getCell(mpRefRows['MP Ref 2002'], mpRefPhoneCol).value, '555-2002');
    } finally {
      fs.rmSync(tmpAppend, { recursive: true, force: true });
    }

    console.log('Stage 3 user selection (Julia/Jessica), session gate, and audit logging across Setup, Referrals, Waitlist, Schedule Incomplete, and Exam Cancellations: PASS');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
