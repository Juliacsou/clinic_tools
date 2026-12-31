'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const fsp = fs.promises;
const os = require('node:os');
const path = require('node:path');
const Module = require('node:module');

const ws = require('../src/workbook-settings');
const { manager } = require('../src/data-directory');

(async () => {
  const temp = await fsp.mkdtemp(path.join(os.tmpdir(), 'clinic-wb-settings-'));
  try {
    // 1. resolveWorkbookPath / writeWorkbookSetting / clearWorkbookSetting
    const defaultWb = path.join(temp, 'data', 'Referral_Follow_Up.xlsx');
    const customWb = path.join(temp, 'external', 'My_Referrals.xlsx');
    const missingWb = path.join(temp, 'external', 'Missing.xlsx');
    const settingsPath = path.join(temp, 'data', 'referrals', 'settings.json');
    await fsp.mkdir(path.dirname(defaultWb), { recursive: true });
    await fsp.mkdir(path.dirname(customWb), { recursive: true });
    await fsp.writeFile(defaultWb, 'DEFAULT');
    await fsp.writeFile(customWb, 'CUSTOM');

    let state = ws.resolveWorkbookPath(settingsPath, defaultWb);
    assert.equal(state.workbookPath, defaultWb);
    assert.equal(state.configured, false);
    assert.equal(state.usingDefault, true);
    assert.equal(state.missingWorkbook, false);

    await ws.writeWorkbookSetting(settingsPath, { workbookPath: customWb });
    state = ws.resolveWorkbookPath(settingsPath, defaultWb);
    assert.equal(state.workbookPath, customWb);
    assert.equal(state.configured, true);
    assert.equal(state.usingDefault, false);
    assert.equal(state.missingWorkbook, false);

    await ws.writeWorkbookSetting(settingsPath, { workbookPath: missingWb });
    state = ws.resolveWorkbookPath(settingsPath, defaultWb);
    assert.equal(state.workbookPath, missingWb);
    assert.equal(state.configured, true);
    assert.equal(state.usingDefault, false);
    assert.equal(state.missingWorkbook, true);

    await ws.clearWorkbookSetting(settingsPath);
    state = ws.resolveWorkbookPath(settingsPath, defaultWb);
    assert.equal(state.workbookPath, defaultWb);
    assert.equal(state.configured, false);
    assert.equal(state.usingDefault, true);

    // 2. Header validation for Referrals, New Patient Setup, Schedule Incomplete, Waitlist Openings
    const referralExpected = [
      'Date', 'Patient Name', 'Age', 'DOB', 'Patient/Parent Concerns or Symptoms',
      'Recommended Evaluation', '1st Contact - Date/Time', '1st Contact - Comment',
      '2nd Contact - Date/Time', '2nd Contact - Comment', '3rd Contact - Date/Time',
      '3rd Contact - Comment', 'Call Referring Dr.', 'Letter to Patient',
      'Thank You Letter', 'Reason for Not Booking', 'Referral PDF', 'Booking Status',
      'Parent Name', 'Phone', 'Email', 'Grade', 'Referring Doctor',
      'Office Name', 'Referring Doctor Phone', 'Amblyopia/Strabismus'
    ];
    const refFull = ws.validateReferralHeaders(referralExpected, referralExpected);
    assert.equal(refFull.ok, true);
    assert.equal(refFull.matched, 26);

    const refLegacy = ws.validateReferralHeaders(referralExpected.slice(0, 18), referralExpected);
    assert.equal(refLegacy.ok, true);
    assert.equal(refLegacy.matched, 18);

    const refBad = ws.validateReferralHeaders(['Wrong', ...referralExpected.slice(1)], referralExpected);
    assert.equal(refBad.ok, false);
    assert.deepEqual(refBad.missing, ['Date']);

    const setupAll = [
      'Initial Contact Date', 'Patient Name', 'Age', 'DOB', 'Parent Name', 'Phone', 'Email',
      'Grade', 'Referral Source', 'Exam Type', 'Exam Date', 'Exam Time', 'Parent Meeting Date',
      'Parent Meeting Time', 'Add Patient to Crystal', 'Schedule Patient on Crystal',
      'Send Initial Email', 'Notes', 'Scheduled On', 'Amblyopia/Strabismus'
    ];
    assert.equal(ws.validateSetupHeaders(setupAll, setupAll).ok, true);
    assert.equal(ws.validateSetupHeaders(setupAll.slice(0, 18), setupAll).ok, true);
    assert.equal(ws.validateSetupHeaders(setupAll.slice(0, 10), setupAll).ok, false);

    const incompleteAll = [
      'Date', 'Patient Name', 'Age', 'DOB', 'Parent Name', 'Phone', 'Email', 'Grade',
      'Referral Source', 'Amblyopia/Strabismus', 'Status', 'Comments', 'Last Updated', 'Form Data JSON'
    ];
    assert.equal(ws.validateIncompleteHeaders(incompleteAll, incompleteAll).ok, true);
    assert.equal(ws.validateIncompleteHeaders(incompleteAll.filter((h) => h !== 'Amblyopia/Strabismus'), incompleteAll).ok, true);
    assert.equal(ws.validateIncompleteHeaders(['Date', 'Patient Name'], incompleteAll).ok, false);

    assert.equal(ws.validateOpeningsHeaders(['Dr', 'Appointment Type', 'Date', 'Time']).ok, true);
    assert.equal(ws.validateOpeningsHeaders(['dr', 'appointment type', 'date', 'time']).ok, true);
    assert.equal(ws.validateOpeningsHeaders(['Doctor', 'Appointment Type', 'Date', 'Time']).ok, false);

    // 3. Data-directory copy rebases ALL 9 workbook settings files (internal rebased, external preserved)
    const oldData = path.join(temp, 'old-data');
    const newData = path.join(temp, 'new-data');
    const prefDir = path.join(temp, 'prefs');
    await fsp.mkdir(oldData, { recursive: true });
    await fsp.mkdir(newData, { recursive: true });
    await fsp.mkdir(prefDir, { recursive: true });
    const extBook = path.join(temp, 'external', 'Clinic_Shared.xlsx');
    await fsp.writeFile(extBook, 'SHARED');

    assert.equal(ws.WORKBOOK_SETTINGS_FILES.length, 9);
    for (let i = 0; i < ws.WORKBOOK_SETTINGS_FILES.length; i++) {
      const rel = ws.WORKBOOK_SETTINGS_FILES[i];
      const target = i % 2 === 0
        ? path.join(oldData, `internal_${i}.xlsx`)
        : extBook;
      if (i % 2 === 0) await fsp.writeFile(target, `INT-${i}`);
      await ws.writeWorkbookSetting(path.join(oldData, rel), { workbookPath: target });
    }
    const appStub = { getPath: () => prefDir };
    const dm = manager(appStub, () => oldData);
    dm.initialise();
    await dm.switchTo(newData, 'copy');

    for (let i = 0; i < ws.WORKBOOK_SETTINGS_FILES.length; i++) {
      const rel = ws.WORKBOOK_SETTINGS_FILES[i];
      const copiedCfg = JSON.parse(await fsp.readFile(path.join(newData, rel), 'utf8'));
      if (i % 2 === 0) {
        assert.equal(copiedCfg.workbookPath, path.join(newData, `internal_${i}.xlsx`), `Internal path must rebase for ${rel}`);
      } else {
        assert.equal(copiedCfg.workbookPath, extBook, `External path must be preserved for ${rel}`);
      }
    }

    // 4. Monthly backend: shares Weekly Reports by default, can connect its own file, and revert to Weekly
    const monthlyRoot = path.join(temp, 'monthly-test');
    const weeklyBook = path.join(temp, 'weekly.xlsx');
    const customMonthlyBook = path.join(temp, 'monthly-only.xlsx');
    await fsp.mkdir(path.join(monthlyRoot, 'weekly-reports'), { recursive: true });
    await fsp.writeFile(weeklyBook, 'WEEKLY');
    await fsp.writeFile(customMonthlyBook, 'MONTHLY');
    await ws.writeWorkbookSetting(path.join(monthlyRoot, 'weekly-reports', 'settings.json'), { workbookPath: weeklyBook });

    const mockExcel = {
      inspect: async (file) => ({
        months: [{ month: file === customMonthlyBook ? '2026-11' : '2026-10', values: {}, row: 2 }],
        latest: file === customMonthlyBook ? '2026-11' : '2026-10',
        exists: false,
        existing: {},
        duplicateMonths: {}
      }),
      requireFile: () => {}
    };
    const origLoad = Module._load;
    Module._load = function (request, parent) {
      if (request === './monthly-excel' && parent?.filename?.endsWith('monthly-backend.js')) return mockExcel;
      return origLoad.apply(this, arguments);
    };
    let registerMonthly;
    try {
      delete require.cache[require.resolve('../src/monthly-backend')];
      registerMonthly = require('../src/monthly-backend');
    } finally {
      Module._load = origLoad;
    }

    const handlers = new Map();
    let openedPath = null;
    registerMonthly({
      ipcMain: { handle: (k, fn) => handlers.set(k, fn) },
      dialog: { showOpenDialog: async () => ({ canceled: false, filePaths: [customMonthlyBook] }) },
      shell: { openPath: async (p) => { openedPath = p; return ''; } },
      mainWindow: () => null,
      dataDir: () => monthlyRoot,
      queueWrite: async (fn) => fn()
    });
    const invoke = (k, ...args) => handlers.get(k)({}, ...args);

    const sharedInfo = await invoke('monthly:info');
    assert.equal(sharedInfo.connected, true);
    assert.equal(sharedInfo.workbookPath, weeklyBook);
    assert.equal(sharedInfo.sharedWithWeekly, true);
    assert.equal(sharedInfo.latest, '2026-10');

    const connectedInfo = await invoke('monthly:connect');
    assert.equal(connectedInfo.connected, true);
    assert.equal(connectedInfo.workbookPath, customMonthlyBook);
    assert.equal(connectedInfo.sharedWithWeekly, false);
    assert.equal(connectedInfo.latest, '2026-11');

    await invoke('monthly:open-workbook');
    assert.equal(openedPath, customMonthlyBook);

    const revertedInfo = await invoke('monthly:use-weekly');
    assert.equal(revertedInfo.connected, true);
    assert.equal(revertedInfo.workbookPath, weeklyBook);
    assert.equal(revertedInfo.sharedWithWeekly, true);

    // 5. Static wiring checks across main backends, preload.js, and ux-pages.js for all 9 Excel connections
    const mainDir = path.join(__dirname, '../src/main');
    const mainSrc = [
      fs.readFileSync(path.join(__dirname, '../src/main.js'), 'utf8'),
      ...fs.readdirSync(mainDir).filter(f => f.endsWith('.js')).map(f => fs.readFileSync(path.join(mainDir, f), 'utf8'))
    ].join('\n');
    const preloadSrc = fs.readFileSync(path.join(__dirname, '../src/preload.js'), 'utf8');
    const uxPagesSrc = fs.readFileSync(path.join(__dirname, '../src/ux-pages.js'), 'utf8');

    for (const channel of [
      'referrals:info', 'referrals:choose-workbook', 'referrals:use-default', 'referrals:open-workbook',
      'setup:info', 'setup:choose-workbook', 'setup:use-default', 'setup:open-workbook',
      'incomplete:info', 'incomplete:choose-workbook', 'incomplete:use-default', 'incomplete:open-workbook',
      'initial:open-workbook', 'cancellations:open-workbook',
      'openings:info', 'openings:choose-workbook', 'openings:use-default', 'openings:open-workbook'
    ]) {
      assert.ok(mainSrc.includes(`'${channel}'`), `main backends missing IPC handler ${channel}`);
      assert.ok(preloadSrc.includes(`'${channel}'`), `preload.js missing IPC bridge ${channel}`);
    }

    for (const cardId of [
      'setReferral', 'setSetup', 'setIncomplete', 'setPayment', 'setCancel',
      'setWaitlist', 'setOpenings', 'setWeekly', 'setMonthly'
    ]) {
      assert.ok(uxPagesSrc.includes(`id="${cardId}"`), `ux-pages.js Settings missing card ${cardId}`);
    }

    console.log('All 9 Excel workbook connections, validators, data-folder rebasing, Monthly override, and Settings wiring: PASS');
  } finally {
    await fsp.rm(temp, { recursive: true, force: true });
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
