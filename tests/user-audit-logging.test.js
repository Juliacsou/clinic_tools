'use strict';

const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const vm = require('node:vm');
const ExcelJS = require('exceljs');

const WorkbookIO = require('../src/workbook-io');
const WorkbookSettings = require('../src/workbook-settings');
const { ALLOWED_USERS, createSessionUserStore, formatAuditTimestamp } = require('../src/main/audit-user');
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

    console.log('Stage 3 user selection (Julia/Jessica), session gate, and audit logging across Setup, Referrals, Waitlist, Schedule Incomplete, and Exam Cancellations: PASS');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
