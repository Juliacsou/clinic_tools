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

const WorkbookSettings = require('../src/workbook-settings');
const WorkbookIO = require('../src/workbook-io');
const InitialFamily = require('../src/initial-family');
const { createClinicPaths } = require('../src/main/paths');
const { registerSetupBackend, SETUP_FIELDS } = require('../src/main/setup-backend');
const { registerIncompleteBackend, INCOMPLETE_HEADERS } = require('../src/main/incomplete-backend');
const { registerInitialBackend } = require('../src/main/initial-backend');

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

function decodePdfText(pdfPath) {
  const bytes = fs.readFileSync(pdfPath);
  const latin = bytes.toString('latin1');
  let out = latin;
  for (const m of latin.matchAll(/stream\r?\n([\s\S]*?)\r?\nendstream/g)) {
    try {
      const inflated = zlib.inflateSync(Buffer.from(m[1], 'latin1')).toString('latin1');
      out += '\n' + inflated;
      for (const hm of inflated.matchAll(/<([0-9A-Fa-f]{4,})>/g)) {
        out += '\n' + Buffer.from(hm[1], 'hex').toString('latin1');
      }
    } catch {}
  }
  return out;
}

function createInteractiveDomStub() {
  const elementsById = new Map();
  const elementsByName = new Map();
  const renderedSlots = {};
  const tabLabels = new Map();

  function makeControl(initial = {}) {
    const listeners = {};
    return {
      value: initial.value ?? '',
      checked: !!initial.checked,
      hidden: !!initial.hidden,
      textContent: initial.textContent ?? '',
      innerHTML: '',
      dataset: initial.dataset || {},
      classList: { toggle() {} },
      onclick: null,
      addEventListener(type, fn) {
        if (!listeners[type]) listeners[type] = [];
        listeners[type].push(fn);
      },
      dispatch(type) {
        for (const fn of listeners[type] || []) fn({ target: this, currentTarget: this });
      },
      querySelector() { return makeControl(); }
    };
  }

  const appEl = { innerHTML: '' };
  const controlNames = [
    'patientName', 'firstName', 'lastName', 'birthSex', 'doctor', 'examDoctor',
    'visionTherapist', 'pcTypeRequest', 'schedulingNotes',
    'youngExamType', 'youngExamDate', 'youngExamTime', 'youngWaitingList',
    'devExamType', 'devExamDate', 'devExamTime', 'devWaitingList',
    'parentMeetingDate', 'parentMeetingTime'
  ];
  const elementIds = [
    'initialForm', 'fillAdminNameFromPatient', 'adminExamDoctorField',
    'adminVisionTherapistField', 'adminPcTypeField', 'adminSchedulingHint',
    'waitlistExtraFields', 'initialBackLink', 'cancelInitial', 'saveIncompleteBtn',
    'saveSetupOnly', 'addInitialSibling', 'amblyopiaInfoSlot'
  ];

  function resetFromPrefill(prefill = {}) {
    elementsById.clear();
    elementsByName.clear();
    tabLabels.clear();
    for (const id of elementIds) elementsById.set(id, makeControl());
    for (const name of controlNames) {
      const val = name === 'examDoctor' ? (prefill.examDoctor || prefill.doctor || '') : (prefill[name] ?? '');
      elementsByName.set(name, makeControl({
        value: typeof val === 'boolean' ? '' : String(val),
        checked: typeof val === 'boolean' ? val : false
      }));
    }
  }

  const document = {
    getElementById(id) {
      if (!elementsById.has(id)) elementsById.set(id, makeControl());
      return elementsById.get(id);
    },
    querySelector(sel) {
      const slotMatch = /^\[data-script-slot="([^"]+)"\]$/.exec(sel);
      if (slotMatch) {
        return {
          set innerHTML(v) { renderedSlots[slotMatch[1]] = v; },
          get innerHTML() { return renderedSlots[slotMatch[1]] || ''; }
        };
      }
      const tabMatch = /^\[data-family-index="(\d+)"\]$/.exec(sel);
      if (tabMatch) {
        if (!tabLabels.has(tabMatch[1])) tabLabels.set(tabMatch[1], makeControl());
        return tabLabels.get(tabMatch[1]);
      }
      const nameMatch = /\[name=([^\]]+)\]/.exec(sel);
      if (nameMatch) {
        if (!elementsByName.has(nameMatch[1])) elementsByName.set(nameMatch[1], makeControl());
        return elementsByName.get(nameMatch[1]);
      }
      return makeControl();
    },
    querySelectorAll() { return []; }
  };

  return { appEl, document, elementsById, elementsByName, renderedSlots, tabLabels, resetFromPrefill };
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'clinic-stage1-admin-'));
  try {
    const dataDir = path.join(tmp, 'data');
    const userData = path.join(tmp, 'userData');
    fs.mkdirSync(path.join(dataDir, 'new-patient-setup'), { recursive: true });
    fs.mkdirSync(path.join(dataDir, 'schedule-incomplete'), { recursive: true });
    fs.mkdirSync(path.join(dataDir, 'initial-contact', 'forms'), { recursive: true });
    fs.mkdirSync(userData, { recursive: true });

    const paths = createClinicPaths({
      app: { isPackaged: false, getPath: () => userData },
      appRoot: () => ROOT,
      dataDir: () => dataDir
    });
    const queueWrite = (fn) => Promise.resolve().then(fn);
    const ipc = makeMockIpc();
    const exportDir = path.join(tmp, 'pdf-exports');
    fs.mkdirSync(exportDir, { recursive: true });
    let nextExportPdf = path.join(exportDir, 'default.pdf');

    const ctx = {
      ipcMain: ipc.ipcMain,
      dialog: {
        showOpenDialog: async () => ({ canceled: true }),
        showSaveDialog: async () => ({ canceled: false, filePath: nextExportPdf })
      },
      shell: { openPath: async () => '' },
      getMainWindow: () => null,
      paths,
      queueWrite
    };

    registerSetupBackend(ctx);
    registerIncompleteBackend({ ...ctx, markMatchingReferralScheduled: async () => ({ matched: false }) });
    registerInitialBackend(ctx);

    // ------------------------------------------------------------------
    // 1. Legacy 18-col & 20-col Setup Excel compatibility + idempotent migration
    // ------------------------------------------------------------------
    const allLabels = SETUP_FIELDS.map((f) => f.label);
    const legacy18 = allLabels.slice(0, 18);
    const legacy20 = allLabels.slice(0, 20);
    assert.equal(WorkbookSettings.validateSetupHeaders(legacy18, allLabels).ok, true, '18-col legacy Setup workbook must validate');
    assert.equal(WorkbookSettings.validateSetupHeaders(legacy20, allLabels).ok, true, '20-col legacy Setup workbook must validate');
    assert.equal(WorkbookSettings.validateSetupHeaders(allLabels, allLabels).ok, true, '27-col Setup workbook must validate');

    const legacyWb = new ExcelJS.Workbook();
    const legacyWs = legacyWb.addWorksheet('New Patient Setup');
    legacyWs.addRow(legacy20);
    legacyWs.getCell(1, 20).font = { bold: true, color: { argb: 'FF123456' } };
    legacyWs.addRow([
      new Date('2026-01-10T00:00:00Z'), 'Legacy Maria Clara', 9, new Date('2016-09-01T00:00:00Z'),
      'Legacy Parent', '555-0100', 'legacy@example.invalid', '4th', 'Dr. Legacy',
      'VDE', new Date('2026-02-01T00:00:00Z'), '9:00 AM', new Date('2026-02-08T00:00:00Z'), '10:00 AM',
      'YES', '', '', 'Existing note', new Date('2026-01-10T00:00:00Z'), 'No'
    ]);
    // Preserve an existing formula cell on the legacy sheet
    legacyWs.getCell(2, 3).value = { formula: '5+4', result: 9 };
    await legacyWb.xlsx.writeFile(paths.setupWorkbookPath());

    const hashBeforeRead = WorkbookIO.fileSha256(paths.setupWorkbookPath());
    const legacyList = await ipc.invoke('setup:list');
    assert.equal(WorkbookIO.fileSha256(paths.setupWorkbookPath()), hashBeforeRead, 'Reading legacy Setup workbook must NOT modify file');
    assert.equal(legacyList.records.length, 1);
    const legacyRec = legacyList.records[0];
    assert.equal(legacyRec.patientName, 'Legacy Maria Clara');
    // Must NEVER auto-infer surname/firstName/birthSex on legacy records
    assert.equal(legacyRec.firstName, '');
    assert.equal(legacyRec.lastName, '');
    assert.equal(legacyRec.birthSex, '');
    assert.equal(legacyRec.examDoctor, '');
    assert.equal(legacyRec.visionTherapist, '');
    assert.equal(legacyRec.pcTypeRequest, '');
    assert.equal(legacyRec.schedulingNotes, '');

    // ------------------------------------------------------------------
    // 2. Child VDE (In-Person PC), Adult VIP (Virtual Requested PC), Young Child 99203 (blank optional fields)
    // ------------------------------------------------------------------
    const childVde = {
      date: '2026-04-10',
      patientName: 'Lucas Synthetic',
      firstName: 'Lucas',
      lastName: 'Synthetic',
      birthSex: 'Male',
      age: '8',
      dob: '2018-03-14',
      parentName: 'Paula Synthetic',
      phone: '555-0101',
      email: 'paula.synthetic@example.invalid',
      grade: '2nd',
      referralSource: 'Dr. Referrer One',
      doctor: 'Dr. McDermed',
      examDoctor: 'Dr. McDermed',
      visionTherapist: 'Fictional VT Alpha',
      devExamType: 'VDE',
      devExamDate: '2026-05-05',
      devExamTime: '09:00',
      parentMeetingDate: '2026-05-12',
      parentMeetingTime: '10:30',
      pcTypeRequest: 'In-Person',
      schedulingNotes: 'CHILD-NOTE-MARKER: Parent needs bilingual packet in Crystal.',
      vtCostPerSession: '190'
    };
    const adultVip = {
      date: '2026-04-11',
      patientName: 'Elena Adulto',
      firstName: 'Elena',
      lastName: 'Adulto',
      birthSex: 'Female',
      age: '34',
      dob: '1992-07-22',
      parentName: '',
      phone: '555-0102',
      email: 'elena.adulto@example.invalid',
      grade: '',
      referralSource: 'Self',
      doctor: 'Dr. Chi',
      examDoctor: 'Dr. Chi',
      visionTherapist: 'Fictional VT Beta',
      devExamType: 'VIP',
      devExamDate: '2026-05-14',
      devExamTime: '10:00',
      parentMeetingDate: '2026-05-21',
      parentMeetingTime: '13:00',
      pcTypeRequest: 'Virtual Requested',
      schedulingNotes: 'ADULT-NOTE-MARKER: Requested virtual PC, awaiting approval.',
      vtCostPerSession: '210'
    };
    const youngChild = {
      date: '2026-04-12',
      patientName: 'Toby Toddler',
      firstName: 'Toby',
      lastName: 'Toddler',
      birthSex: '',
      age: '3',
      dob: '2023-02-01',
      parentName: 'Sam Toddler',
      phone: '555-0103',
      email: 'sam.toddler@example.invalid',
      grade: 'Preschool',
      referralSource: 'Pediatrician',
      doctor: '', // official VDE/VIP doctor stays blank for 99203
      examDoctor: 'Dr. Chi',
      visionTherapist: '',
      youngExamType: 'Young Child',
      youngExamDate: '2026-05-18',
      youngExamTime: '11:00',
      pcTypeRequest: '',
      schedulingNotes: ''
    };

    const childRes = await ipc.invoke('setup:add-from-initial', childVde);
    await ipc.invoke('setup:save-form-data', childRes.rowNumber, childVde, { expectedSignature: childRes.signature, guard: { expectedFileHash: childRes.fileHash, expectedRecordHash: childRes.recordHash, expectedIdentity: childRes.identity } });

    const adultRes = await ipc.invoke('setup:add-from-initial', adultVip);
    await ipc.invoke('setup:save-form-data', adultRes.rowNumber, adultVip, { expectedSignature: adultRes.signature, guard: { expectedFileHash: adultRes.fileHash, expectedRecordHash: adultRes.recordHash, expectedIdentity: adultRes.identity } });

    const youngRes = await ipc.invoke('setup:add-from-initial', youngChild);
    await ipc.invoke('setup:save-form-data', youngRes.rowNumber, youngChild, { expectedSignature: youngRes.signature, guard: { expectedFileHash: youngRes.fileHash, expectedRecordHash: youngRes.recordHash, expectedIdentity: youngRes.identity } });

    // Verify migrated workbook structure, idempotence, preserved legacy row & formula, and new rows
    const migratedWb = new ExcelJS.Workbook();
    await migratedWb.xlsx.readFile(paths.setupWorkbookPath());
    const migratedWs = migratedWb.getWorksheet('New Patient Setup');
    const migratedHeaders = [];
    for (let c = 1; c <= migratedWs.columnCount; c++) {
      migratedHeaders.push(String(migratedWs.getCell(1, c).value || '').trim());
    }
    assert.deepEqual(migratedHeaders, allLabels, 'Migrated Setup workbook must have exact 27 columns in order (idempotent)');
    assert.deepEqual(migratedWs.getCell(1, 21).font, { bold: true, color: { argb: 'FF123456' } }, 'New header style must match existing header style');
    assert.equal(migratedWs.getCell(2, 3).value.formula, '5+4', 'Existing formula on legacy row must be preserved');

    const afterList = (await ipc.invoke('setup:list')).records;
    assert.equal(afterList.length, 4);
    const rLegacy = afterList.find((x) => x.patientName === 'Legacy Maria Clara');
    const rChild = afterList.find((x) => x.patientName === 'Lucas Synthetic');
    const rAdult = afterList.find((x) => x.patientName === 'Elena Adulto');
    const rYoung = afterList.find((x) => x.patientName === 'Toby Toddler');
    assert.equal(rLegacy.firstName, '');
    assert.equal(rLegacy.lastName, '');
    assert.equal(rChild.firstName, 'Lucas');
    assert.equal(rChild.lastName, 'Synthetic');
    assert.equal(rChild.birthSex, 'Male');
    assert.equal(rChild.examDoctor, 'Dr. McDermed');
    assert.equal(rChild.visionTherapist, 'Fictional VT Alpha');
    assert.equal(rChild.pcTypeRequest, 'In-Person');
    assert.equal(rChild.schedulingNotes, 'CHILD-NOTE-MARKER: Parent needs bilingual packet in Crystal.');
    assert.equal(rAdult.age, '34');
    assert.equal(rAdult.parentName, '');
    assert.equal(rAdult.birthSex, 'Female');
    assert.equal(rAdult.examDoctor, 'Dr. Chi');
    assert.equal(rAdult.visionTherapist, 'Fictional VT Beta');
    assert.equal(rAdult.pcTypeRequest, 'Virtual Requested');
    assert.equal(rAdult.schedulingNotes, 'ADULT-NOTE-MARKER: Requested virtual PC, awaiting approval.');
    assert.equal(rYoung.examType, 'Young Child');
    assert.equal(rYoung.examDoctor, 'Dr. Chi');
    assert.equal(rYoung.birthSex, '');
    assert.equal(rYoung.visionTherapist, '');
    assert.equal(rYoung.pcTypeRequest, '');
    assert.equal(rYoung.schedulingNotes, '');

    // ------------------------------------------------------------------
    // 3. Checklist edit MUST NOT erase administrative fields or mix patients
    // ------------------------------------------------------------------
    const adultGuard = { expectedFileHash: rAdult._fileHash, expectedRecordHash: rAdult._recordHash, expectedIdentity: rAdult._identity };
    await ipc.invoke('setup:update', rAdult._row, {
      addPatientCrystal: 'YES',
      schedulePatientCrystal: 'YES',
      sendInitialEmail: '',
      notes: 'Julia added profile in Crystal'
    }, adultGuard);

    const adultAfterChecklist = await ipc.invoke('setup:get', rAdult._row);
    assert.equal(adultAfterChecklist.addPatientCrystal, 'YES');
    assert.equal(adultAfterChecklist.notes, 'Julia added profile in Crystal');
    assert.equal(adultAfterChecklist.firstName, 'Elena');
    assert.equal(adultAfterChecklist.lastName, 'Adulto');
    assert.equal(adultAfterChecklist.birthSex, 'Female');
    assert.equal(adultAfterChecklist.examDoctor, 'Dr. Chi');
    assert.equal(adultAfterChecklist.visionTherapist, 'Fictional VT Beta');
    assert.equal(adultAfterChecklist.pcTypeRequest, 'Virtual Requested');
    assert.equal(adultAfterChecklist.schedulingNotes, 'ADULT-NOTE-MARKER: Requested virtual PC, awaiting approval.');
    const childUnchanged = await ipc.invoke('setup:get', rChild._row);
    assert.equal(childUnchanged.schedulingNotes, 'CHILD-NOTE-MARKER: Parent needs bilingual packet in Crystal.');

    // ------------------------------------------------------------------
    // 4. Schedule Incomplete -> edit basic info -> reopen -> schedule -> Setup
    // ------------------------------------------------------------------
    const incWb = new ExcelJS.Workbook();
    incWb.addWorksheet('Schedule Incomplete').addRow(INCOMPLETE_HEADERS);
    await incWb.xlsx.writeFile(paths.defaultIncompleteWorkbookPath());

    const incompleteIntake = {
      date: '2026-04-13',
      patientName: 'Maya Callback',
      firstName: 'Maya',
      lastName: 'Callback',
      birthSex: 'Female',
      age: '10',
      dob: '2016-01-20',
      parentName: 'Carlos Callback',
      phone: '555-0104',
      email: 'carlos.callback@example.invalid',
      grade: '4th',
      referralSource: 'School',
      examDoctor: 'Dr. McDermed',
      visionTherapist: 'Fictional VT Gamma',
      pcTypeRequest: 'Virtual Requested',
      schedulingNotes: 'INCOMPLETE-NOTE-MARKER: Mom prefers Tuesdays after 10am.'
    };
    const incAdd = await ipc.invoke('incomplete:add', incompleteIntake, 'Needs to verify work calendar');
    const incLoaded1 = await ipc.invoke('incomplete:get', incAdd.rowNumber);
    // Simulate editIncompletePatient preserving admin fields inside formData
    await ipc.invoke('incomplete:update', incAdd.rowNumber, {
      formData: { ...incLoaded1.formData, phone: '555-9999' },
      amblyopiaStrabismus: 'No'
    }, { expectedFileHash: incLoaded1._fileHash, expectedRecordHash: incLoaded1._recordHash, expectedIdentity: incLoaded1._identity });

    const incReopened = await ipc.invoke('incomplete:get', incAdd.rowNumber);
    assert.equal(incReopened.phone, '555-9999');
    assert.equal(incReopened.formData.firstName, 'Maya');
    assert.equal(incReopened.formData.lastName, 'Callback');
    assert.equal(incReopened.formData.birthSex, 'Female');
    assert.equal(incReopened.formData.examDoctor, 'Dr. McDermed');
    assert.equal(incReopened.formData.visionTherapist, 'Fictional VT Gamma');
    assert.equal(incReopened.formData.pcTypeRequest, 'Virtual Requested');
    assert.equal(incReopened.formData.schedulingNotes, 'INCOMPLETE-NOTE-MARKER: Mom prefers Tuesdays after 10am.');

    // Complete scheduling from reopened Schedule Incomplete
    const scheduledFromInc = {
      ...incReopened.formData,
      doctor: 'Dr. McDermed',
      devExamType: 'VDE',
      devExamDate: '2026-05-26',
      devExamTime: '10:00',
      parentMeetingDate: '2026-06-02',
      parentMeetingTime: '11:00'
    };
    const setupFromInc = await ipc.invoke('setup:add-from-initial', scheduledFromInc);
    await ipc.invoke('setup:save-form-data', setupFromInc.rowNumber, scheduledFromInc, {
      expectedSignature: setupFromInc.signature,
      guard: { expectedFileHash: setupFromInc.fileHash, expectedRecordHash: setupFromInc.recordHash, expectedIdentity: setupFromInc.identity }
    });
    await ipc.invoke('incomplete:update', incAdd.rowNumber, { status: 'Scheduled', formData: scheduledFromInc });
    const setupMaya = await ipc.invoke('setup:get', setupFromInc.rowNumber);
    assert.equal(setupMaya.firstName, 'Maya');
    assert.equal(setupMaya.lastName, 'Callback');
    assert.equal(setupMaya.birthSex, 'Female');
    assert.equal(setupMaya.examDoctor, 'Dr. McDermed');
    assert.equal(setupMaya.visionTherapist, 'Fictional VT Gamma');
    assert.equal(setupMaya.pcTypeRequest, 'Virtual Requested');
    assert.equal(setupMaya.schedulingNotes, 'INCOMPLETE-NOTE-MARKER: Mom prefers Tuesdays after 10am.');

    // ------------------------------------------------------------------
    // 5. Family / sibling intake: distinct admin & contact fields per member, shared date/referralSource preserved
    // ------------------------------------------------------------------
    assert.deepEqual(InitialFamily.sharedFields, ['date', 'referralSource'], 'Only date and referralSource remain synchronized across family members');
    assert.deepEqual(InitialFamily.initialContactDefaults, ['parentName', 'phone', 'email'], 'Contact fields are initial editable defaults per member');
    const sib1 = {
      date: '2026-04-14',
      patientName: 'Noah Family',
      firstName: 'Noah',
      lastName: 'Family',
      birthSex: 'Male',
      age: '7',
      dob: '2019-06-10',
      parentName: 'Pat Family',
      phone: '555-0105',
      email: 'pat.family@example.invalid',
      referralSource: 'Dr. FamilyRef',
      devExamType: 'VDE',
      devExamDate: '2026-06-05',
      devExamTime: '09:00',
      doctor: 'Dr. McDermed',
      examDoctor: 'Dr. McDermed',
      visionTherapist: 'Fictional VT Sib1',
      pcTypeRequest: 'In-Person',
      schedulingNotes: 'SIB1-NOTE: Needs extra breaks.'
    };
    const sib2Base = InitialFamily.makeSibling(sib1);
    assert.equal(sib2Base.parentName, 'Pat Family', 'New sibling receives initial Parent Name from first patient');
    assert.equal(sib2Base.phone, '555-0105', 'New sibling receives initial Phone from first patient');
    assert.equal(sib2Base.email, 'pat.family@example.invalid', 'New sibling receives initial Email from first patient');
    assert.equal(sib2Base.firstName, undefined, 'Sibling must not inherit firstName');
    assert.equal(sib2Base.birthSex, undefined, 'Sibling must not inherit birthSex');
    assert.equal(sib2Base.schedulingNotes, undefined, 'Sibling must not inherit schedulingNotes');
    const sib2 = {
      ...sib2Base,
      patientName: 'Chloe Family',
      firstName: 'Chloe',
      lastName: 'Family',
      birthSex: 'Female',
      age: '4',
      dob: '2022-04-02',
      parentName: 'Alex Family',
      phone: '555-0205',
      email: 'alex.family@example.invalid',
      youngExamType: 'Young Child',
      youngExamDate: '2026-06-05',
      youngExamTime: '11:00',
      examDoctor: 'Dr. Chi',
      visionTherapist: '',
      pcTypeRequest: '',
      schedulingNotes: 'SIB2-NOTE: Same-day morning with brother.'
    };
    const syncedFamily = InitialFamily.syncShared(
      [{ ...sib1, phone: '555-7777', referralSource: 'Updated Family Ref' }, sib2],
      { ...sib1, phone: '555-7777', referralSource: 'Updated Family Ref' }
    );
    assert.equal(syncedFamily[0].referralSource, 'Updated Family Ref');
    assert.equal(syncedFamily[1].referralSource, 'Updated Family Ref');
    assert.equal(syncedFamily[0].phone, '555-7777');
    assert.equal(syncedFamily[1].phone, '555-0205', 'Sibling phone must stay independent when first patient phone changes');
    assert.equal(syncedFamily[0].firstName, 'Noah');
    assert.equal(syncedFamily[1].firstName, 'Chloe');
    assert.equal(syncedFamily[0].examDoctor, 'Dr. McDermed');
    assert.equal(syncedFamily[1].examDoctor, 'Dr. Chi');
    assert.equal(syncedFamily[0].schedulingNotes, 'SIB1-NOTE: Needs extra breaks.');
    assert.equal(syncedFamily[1].schedulingNotes, 'SIB2-NOTE: Same-day morning with brother.');

    const sib1Res = await ipc.invoke('setup:add-from-initial', syncedFamily[0]);
    const sib2Res = await ipc.invoke('setup:add-from-initial', syncedFamily[1]);
    const sib1Rec = await ipc.invoke('setup:get', sib1Res.rowNumber);
    const sib2Rec = await ipc.invoke('setup:get', sib2Res.rowNumber);
    assert.equal(sib1Rec.birthSex, 'Male');
    assert.equal(sib2Rec.birthSex, 'Female');
    assert.equal(sib1Rec.visionTherapist, 'Fictional VT Sib1');
    assert.equal(sib2Rec.visionTherapist, '');
    assert.equal(sib1Rec.pcTypeRequest, 'In-Person');
    assert.equal(sib2Rec.pcTypeRequest, '');

    // ------------------------------------------------------------------
    // 6. Initial Contact UI behavior: name coherence, no legacy inference, conditional visibility, doctor sync, edit/reopen
    // ------------------------------------------------------------------
    const initialContactSrc = fs.readFileSync(path.join(ROOT, 'src', 'renderer', 'initial-contact.js'), 'utf8');
    const dom = createInteractiveDomStub();
    const uiSandbox = {
      window: { clinicAPI: {}, UX: {} },
      appEl: dom.appEl,
      document: dom.document,
      InitialFamily,
      setHeader() {},
      usDateValue: (v) => String(v || ''),
      todayIso: () => '2026-04-10',
      time12Value: (v) => String(v || ''),
      normalizeExamType: (v) => String(v || ''),
      boolAttr: (b) => (b ? ' checked' : ''),
      selectedAttr: (a, b) => (String(a || '') === String(b || '') ? ' selected' : ''),
      esc: (v) => String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'),
      dateTextInput: (name, val) => `<input type="text" name="${name}" value="${val || ''}">`,
      timeTextInput: (name, val) => `<input type="text" name="${name}" value="${val || ''}">`
    };
    vm.runInNewContext(initialContactSrc, uiSandbox);

    // 6a. Brand-new call: typing First Name + Last Name composes Patient Name (no double typing), and scheduling admin fields start hidden
    dom.resetFromPrefill({});
    uiSandbox.renderInitialForm({}, {});
    assert.ok(dom.appEl.innerHTML.includes('<h2>Administrative Information</h2>'), 'Administrative Information heading must render');
    assert.equal(dom.elementsById.get('adminExamDoctorField').hidden, true, 'Exam Doctor hidden before scheduling');
    assert.equal(dom.elementsById.get('adminVisionTherapistField').hidden, true, 'Vision Therapist hidden before scheduling');
    assert.equal(dom.elementsById.get('adminPcTypeField').hidden, true, 'PC Type / Request hidden before scheduling');
    dom.elementsByName.get('firstName').value = 'Liam';
    dom.elementsByName.get('firstName').dispatch('input');
    dom.elementsByName.get('lastName').value = 'Tester';
    dom.elementsByName.get('lastName').dispatch('input');
    assert.equal(dom.elementsByName.get('patientName').value, 'Liam Tester', 'First + Last Name must compose Patient Name automatically');

    // 6b. Young Child 99203 selected: Exam Doctor visible, Vision Therapist & PC hidden, selecting Exam Doctor does NOT touch official VDE/VIP doctor
    dom.elementsByName.get('youngExamType').value = 'Young Child';
    dom.elementsByName.get('youngExamType').dispatch('change');
    assert.equal(dom.elementsById.get('adminExamDoctorField').hidden, false, 'Exam Doctor must show for Young Child scheduling');
    assert.equal(dom.elementsById.get('adminVisionTherapistField').hidden, true, 'Vision Therapist stays hidden for Young Child');
    assert.equal(dom.elementsById.get('adminPcTypeField').hidden, true, 'PC Type stays hidden for Young Child');
    dom.elementsByName.get('examDoctor').value = 'Dr. Chi';
    dom.elementsByName.get('examDoctor').dispatch('change');
    assert.equal(dom.elementsByName.get('doctor').value, '', 'Young Child Exam Doctor must NOT populate official VDE/VIP doctor field');

    // 6c. VDE selected: all 3 scheduling admin fields visible + bidirectional doctor sync without contradiction
    dom.resetFromPrefill({});
    uiSandbox.renderInitialForm({}, {});
    dom.elementsByName.get('devExamType').value = 'VDE';
    dom.elementsByName.get('devExamType').dispatch('change');
    assert.equal(dom.elementsById.get('adminExamDoctorField').hidden, false);
    assert.equal(dom.elementsById.get('adminVisionTherapistField').hidden, false);
    assert.equal(dom.elementsById.get('adminPcTypeField').hidden, false);
    dom.elementsByName.get('doctor').value = 'Dr. McDermed';
    dom.elementsByName.get('doctor').dispatch('change');
    assert.equal(dom.elementsByName.get('examDoctor').value, 'Dr. McDermed', 'Official doctor selection must sync to Exam Doctor');
    dom.elementsByName.get('examDoctor').value = 'Dr. Chi';
    dom.elementsByName.get('examDoctor').dispatch('change');
    assert.equal(dom.elementsByName.get('doctor').value, 'Dr. Chi', 'Exam Doctor change during VDE must sync official doctor without contradiction');

    // 6d. Legacy record reopen: NEVER auto-infers First/Last Name; explicit button fills on click only
    const legacyPrefill = uiSandbox.setupRecordToForm(rLegacy, {});
    assert.equal(legacyPrefill.firstName, '', 'Legacy setupRecordToForm must keep firstName blank');
    assert.equal(legacyPrefill.lastName, '', 'Legacy setupRecordToForm must keep lastName blank');
    dom.resetFromPrefill(legacyPrefill);
    uiSandbox.renderInitialForm(legacyPrefill, { setupRow: rLegacy._row });
    assert.equal(dom.elementsByName.get('firstName').value, '');
    assert.equal(dom.elementsByName.get('lastName').value, '');
    assert.equal(dom.elementsById.get('fillAdminNameFromPatient').hidden, false, 'Opt-in fill button available when Patient Name exists and First/Last are blank');
    dom.elementsById.get('fillAdminNameFromPatient').onclick();
    assert.equal(dom.elementsByName.get('firstName').value, 'Legacy');
    assert.equal(dom.elementsByName.get('lastName').value, 'Maria Clara');

    // 6e. Reopening a Stage 1 record from Setup preserves all 7 admin fields + update payload transports all 7 fields
    const childExtra = await ipc.invoke('setup:get-form-data', rChild._row);
    const childReopenForm = uiSandbox.setupRecordToForm(rChild, childExtra);
    assert.equal(childReopenForm.firstName, 'Lucas');
    assert.equal(childReopenForm.lastName, 'Synthetic');
    assert.equal(childReopenForm.birthSex, 'Male');
    assert.equal(childReopenForm.examDoctor, 'Dr. McDermed');
    assert.equal(childReopenForm.visionTherapist, 'Fictional VT Alpha');
    assert.equal(childReopenForm.pcTypeRequest, 'In-Person');
    assert.equal(childReopenForm.schedulingNotes, 'CHILD-NOTE-MARKER: Parent needs bilingual packet in Crystal.');
    const updatePayload = uiSandbox.setupUpdatePayloadFromForm({ ...childReopenForm, schedulingNotes: 'UPDATED-ADMIN-NOTE' });
    assert.equal(updatePayload.schedulingNotes, 'UPDATED-ADMIN-NOTE');
    assert.equal(updatePayload.firstName, 'Lucas');
    assert.equal(updatePayload.visionTherapist, 'Fictional VT Alpha');

    // ------------------------------------------------------------------
    // 7. Setup Drawer UI: Crystal copy buttons + Scheduling Notes highlight
    // ------------------------------------------------------------------
    const uxPagesSrc = fs.readFileSync(path.join(ROOT, 'src', 'ux-pages.js'), 'utf8');
    let capturedDrawer = null;
    const uxSandbox = {
      window: {
        clinicAPI: {
          getSetup: (row) => ipc.invoke('setup:get', row),
          getSetupFormData: (row) => ipc.invoke('setup:get-form-data', row)
        },
        UX: {
          $: () => null,
          $$: () => [],
          ico: () => '',
          chip: (label, kind) => `<span class="chip chip-${kind}">${label}</span>`,
          baseName: (p) => path.basename(String(p || '')),
          openDrawer(cfg) { capturedDrawer = cfg; },
          closeDrawer() {},
          switchTab() {},
          markClean() {},
          renderList() {},
          loading() {},
          fatal() {},
          showToast() {},
          copyToClipboard() {},
          setHeader() {},
          rowGuard: (rec) => ({ expectedFileHash: rec._fileHash, expectedRecordHash: rec._recordHash, expectedIdentity: rec._identity })
        }
      },
      appEl: { innerHTML: '' },
      esc: (v) => String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'),
      fmtDate: (v) => String(v || ''),
      time12Value: (v) => String(v || ''),
      setupAppointmentPhrase: () => '',
      errorMessage: (e) => String(e?.message || e)
    };
    vm.runInNewContext(uxPagesSrc, uxSandbox);

    await uxSandbox.window.renderSetupSidePanel(rAdult._row);
    assert.ok(capturedDrawer, 'Setup drawer should open for Adult VIP patient');
    const adultChecklistTab = capturedDrawer.tabs.find((t) => t.key === 'checklist').html;
    const adultInfoTab = capturedDrawer.tabs.find((t) => t.key === 'info').html;
    assert.ok(adultChecklistTab.includes('setup-scheduling-notes'), 'Non-empty Scheduling Notes must be highlighted in Checklist tab');
    assert.ok(adultChecklistTab.includes('ADULT-NOTE-MARKER: Requested virtual PC, awaiting approval.'));
    assert.ok(adultInfoTab.includes('setup-scheduling-notes'), 'Non-empty Scheduling Notes must be highlighted in Copy details tab');
    assert.ok(adultInfoTab.includes('Virtual Requested · Pending Approval'), 'Virtual PC request must clearly state pending approval (not approved)');
    for (const copyKey of ['firstName', 'lastName', 'patientName', 'dob', 'birthSex', 'phone', 'email', 'examDoctor', 'visionTherapist', 'pcTypeRequest', 'schedulingNotes']) {
      assert.ok(adultInfoTab.includes(`data-copy="${copyKey}"`), `Setup Copy details must include individual copy button for ${copyKey}`);
    }

    // Patient with empty Scheduling Notes must NOT show highlight block
    capturedDrawer = null;
    await uxSandbox.window.renderSetupSidePanel(rYoung._row);
    assert.equal(capturedDrawer.tabs.find((t) => t.key === 'checklist').html.includes('setup-scheduling-notes'), false, 'Empty Scheduling Notes must not show highlight block');
    assert.ok(capturedDrawer.tabs.find((t) => t.key === 'info').html.includes('data-copy="examDoctor"'));

    // ------------------------------------------------------------------
    // 8. Official PDF & Official Script MUST remain untouched; NO admin-only fields in PDF
    // ------------------------------------------------------------------
    const officialPdfHash = crypto.createHash('sha256')
      .update(fs.readFileSync(path.join(ROOT, 'assets', 'Initial_Contact_Form_2026.pdf')))
      .digest('hex');
    assert.equal(officialPdfHash, 'df7d1e0805eb1c37b9ccc636a5b7fc955b8ffcd61c3d1835a1f631212c08864e', 'Official PDF asset must remain bit-for-bit identical');

    const officialScripts = {
      standard: uiSandbox.initialScriptSections('standard'),
      concussion: uiSandbox.initialScriptSections('concussion'),
      amblyopia: uiSandbox.initialScriptSections('amblyopia')
    };
    assert.equal(
      crypto.createHash('sha256').update(JSON.stringify(officialScripts)).digest('hex'),
      'fceebed841c92e1aa8b72e7bb32293b084a4e97bf8932c40d7cb36d2999c3378',
      'Official script must remain bit-for-bit identical in all 3 variants'
    );

    nextExportPdf = path.join(exportDir, 'adult-vip-export.pdf');
    await ipc.invoke('initial:generate-pdf', adultVip);
    const adultPdfDoc = await PDFDocument.load(fs.readFileSync(nextExportPdf));
    assert.equal(adultPdfDoc.getPageCount(), 3);
    const adultPdfText = decodePdfText(nextExportPdf);
    assert.ok(adultPdfText.includes('Elena Adulto'), 'Official Patient Name must be written to PDF');
    assert.ok(adultPdfText.includes('elena.adulto@example.invalid'), 'Official Email must be written to PDF');
    assert.ok(adultPdfText.includes('VIP'), 'Official Exam Type must be written to PDF');
    assert.ok(adultPdfText.includes('210'), 'Official VT cost must be written to PDF');
    for (const adminOnlyMarker of ['Fictional VT Beta', 'Virtual Requested', 'ADULT-NOTE-MARKER', 'Administrative Information']) {
      assert.equal(adultPdfText.includes(adminOnlyMarker), false, `Admin-only value must NOT appear in official PDF: ${adminOnlyMarker}`);
    }

    // Also verify Young Child PDF does NOT contain examDoctor marker or admin fields
    nextExportPdf = path.join(exportDir, 'young-child-export.pdf');
    await ipc.invoke('initial:generate-pdf', youngChild);
    const youngPdfText = decodePdfText(nextExportPdf);
    assert.ok(youngPdfText.includes('Toby Toddler'));
    assert.ok(youngPdfText.includes('Young Child'));
    assert.equal(youngPdfText.includes('Administrative Information'), false);

    // ------------------------------------------------------------------
    // 9. Clearing administrative fields vs legacy missing columns + repeated save backfill
    // ------------------------------------------------------------------
    // 9a. Clear Birth Sex, Scheduling Notes, Exam Doctor, and PC Type via Setup update on Adult VIP
    const adultLatest = await ipc.invoke('setup:get', rAdult._row);
    assert.equal(adultLatest._presentColumns.birthSex, true);
    assert.equal(adultLatest._presentColumns.schedulingNotes, true);
    assert.equal(adultLatest._presentColumns.examDoctor, true);
    assert.equal(adultLatest._presentColumns.pcTypeRequest, true);
    await ipc.invoke('setup:update', adultLatest._row, {
      birthSex: '',
      schedulingNotes: '',
      examDoctor: '',
      pcTypeRequest: ''
    }, { expectedFileHash: adultLatest._fileHash, expectedRecordHash: adultLatest._recordHash, expectedIdentity: adultLatest._identity });

    const adultCleared = await ipc.invoke('setup:get', adultLatest._row);
    const adultClearedSidecar = await ipc.invoke('setup:get-form-data', adultLatest._row);
    assert.equal(adultCleared.birthSex, '');
    assert.equal(adultCleared.schedulingNotes, '');
    assert.equal(adultCleared.examDoctor, '');
    assert.equal(adultCleared.pcTypeRequest, '');
    assert.equal(adultClearedSidecar.birthSex, '', 'Sidecar must reflect cleared birthSex');
    assert.equal(adultClearedSidecar.schedulingNotes, '', 'Sidecar must reflect cleared schedulingNotes');
    assert.equal(adultClearedSidecar.examDoctor, '', 'Sidecar must reflect cleared examDoctor');
    assert.equal(adultClearedSidecar.doctor, '', 'Sidecar official doctor must also clear when examDoctor cleared');
    assert.equal(adultClearedSidecar.pcTypeRequest, '', 'Sidecar must reflect cleared pcTypeRequest');

    // Even if a stale sidecar object still had old values, _presentColumns prevents resurrection in BOTH setupRecordToForm and openSetupDrawer
    const staleSidecar = {
      ...adultVip,
      birthSex: 'Female',
      schedulingNotes: 'STALE-GHOST-NOTE',
      examDoctor: 'Dr. Chi',
      doctor: 'Dr. Chi',
      pcTypeRequest: 'Virtual Requested'
    };
    const reopenedCleared = uiSandbox.setupRecordToForm(adultCleared, staleSidecar);
    assert.equal(reopenedCleared.birthSex, '', 'Reopen must NOT resurrect cleared birthSex from stale sidecar');
    assert.equal(reopenedCleared.schedulingNotes, '', 'Reopen must NOT resurrect cleared schedulingNotes from stale sidecar');
    assert.equal(reopenedCleared.examDoctor, '', 'Reopen must NOT resurrect cleared examDoctor from stale sidecar');
    assert.equal(reopenedCleared.doctor, '', 'Reopen must NOT resurrect official doctor when examDoctor cleared in Excel');
    assert.equal(reopenedCleared.pcTypeRequest, '', 'Reopen must NOT resurrect cleared pcTypeRequest from stale sidecar');

    // Verify openSetupDrawer does NOT resurrect stale sidecar values when columns exist in Excel
    let staleDrawer = null;
    const staleUxSandbox = {
      ...uxSandbox,
      window: {
        ...uxSandbox.window,
        clinicAPI: {
          getSetup: async () => adultCleared,
          getSetupFormData: async () => staleSidecar
        },
        UX: {
          ...uxSandbox.window.UX,
          openDrawer(cfg) { staleDrawer = cfg; }
        }
      }
    };
    vm.runInNewContext(uxPagesSrc, staleUxSandbox);
    await staleUxSandbox.window.renderSetupSidePanel(adultCleared._row);
    const clearedInfoHtml = staleDrawer.tabs.find((t) => t.key === 'info').html;
    const clearedCheckHtml = staleDrawer.tabs.find((t) => t.key === 'checklist').html;
    assert.equal(clearedCheckHtml.includes('STALE-GHOST-NOTE'), false, 'Setup drawer Checklist must not resurrect cleared Scheduling Notes');
    assert.equal(clearedInfoHtml.includes('STALE-GHOST-NOTE'), false, 'Setup drawer Copy details must not resurrect cleared Scheduling Notes');
    assert.equal(clearedInfoHtml.includes('data-copy="birthSex"'), false, 'Cleared Birth Sex must not show copy button or stale value');
    assert.equal(clearedInfoHtml.includes('data-copy="examDoctor"'), false, 'Cleared Exam Doctor must not show copy button or stale value');
    assert.equal(clearedInfoHtml.includes('data-copy="pcTypeRequest"'), false, 'Cleared PC Type must not show copy button or stale value');

    // 9b. Repeated save via setup:add-from-initial MUST NOT backfill/resurrect intentionally cleared fields
    const retryRes = await ipc.invoke('setup:add-from-initial', adultVip);
    assert.equal(retryRes.existing, true);
    const adultAfterRetry = await ipc.invoke('setup:get', adultCleared._row);
    assert.equal(adultAfterRetry.birthSex, '', 'Repeated save must not resurrect cleared birthSex');
    assert.equal(adultAfterRetry.schedulingNotes, '', 'Repeated save must not resurrect cleared schedulingNotes');
    assert.equal(adultAfterRetry.examDoctor, '', 'Repeated save must not resurrect cleared examDoctor');
    assert.equal(adultAfterRetry.pcTypeRequest, '', 'Repeated save must not resurrect cleared pcTypeRequest');

    // 9c. Contrast with a genuinely legacy 20-col record (_presentColumns[k] === false): sidecar fallback works on read, and migrating save backfills newly added column
    const legacyOnlyRec = {
      ...adultCleared,
      _presentColumns: {
        ...adultCleared._presentColumns,
        birthSex: false,
        schedulingNotes: false,
        examDoctor: false,
        pcTypeRequest: false
      }
    };
    const reopenedLegacyFallback = uiSandbox.setupRecordToForm(legacyOnlyRec, staleSidecar);
    assert.equal(reopenedLegacyFallback.birthSex, 'Female', 'Legacy record missing column may still read sidecar value');
    assert.equal(reopenedLegacyFallback.examDoctor, 'Dr. Chi', 'Legacy record missing column may still read sidecar doctor');

    // ------------------------------------------------------------------
    // 10. Name coherence (Patient Name vs First Name + Last Name) in Initial Contact & Manual Setup Form
    // ------------------------------------------------------------------
    // 10a. Pure helper behavior: legacy untouched, auto-compose when patientName empty, confirm on divergence
    assert.equal(uiSandbox.evaluatePatientNameCoherence('Legacy Maria Clara', '', '').coherent, true, 'Legacy name without parts must be coherent without guessing');
    const autoCompRec = { patientName: '', firstName: 'Sofia', lastName: 'Martins' };
    const autoCompRes = await uiSandbox.resolvePatientNameCoherence(autoCompRec);
    assert.equal(autoCompRes.ok, true);
    assert.equal(autoCompRec.patientName, 'Sofia Martins');

    const divergeCancelRec = { patientName: 'Different Person', firstName: 'Sofia', lastName: 'Martins' };
    let confirmPromptCount = 0;
    const cancelRes = await uiSandbox.resolvePatientNameCoherence(divergeCancelRec, {
      confirmFn: async () => { confirmPromptCount += 1; return false; }
    });
    assert.equal(confirmPromptCount, 1);
    assert.equal(cancelRes.ok, false, 'Canceling divergence confirmation must abort save');
    assert.equal(divergeCancelRec.patientName, 'Different Person');

    const divergeAcceptRec = { patientName: 'Different Person', firstName: 'Sofia', lastName: 'Martins' };
    const acceptRes = await uiSandbox.resolvePatientNameCoherence(divergeAcceptRec, {
      confirmFn: async () => true
    });
    assert.equal(acceptRes.ok, true);
    assert.equal(divergeAcceptRec.patientName, 'Sofia Martins', 'Confirming divergence must synchronize Patient Name coherently');

    // 10b. Live Initial Contact UI mismatch warning + Sync button + submit gate
    dom.resetFromPrefill({});
    let initialConfirmReply = false;
    let initialConfirmCalls = 0;
    let initialPdfPayload = null;
    uiSandbox.window.UX.confirm = async () => { initialConfirmCalls += 1; return initialConfirmReply; };
    uiSandbox.window.clinicAPI.generateInitialPdf = async (p) => { initialPdfPayload = p; return null; };
    uiSandbox.collectForm = () => {
      const out = {};
      for (const [k, el] of dom.elementsByName.entries()) out[k] = el.value;
      out.date = '04/15/2026';
      return out;
    };
    uiSandbox.normalizeDates = (d) => d;
    uiSandbox.normalizeTimes = (d) => d;
    uiSandbox.showToast = () => {};
    uiSandbox.renderInitialForm({}, {});
    dom.elementsByName.get('firstName').value = 'Lucas';
    dom.elementsByName.get('firstName').dispatch('input');
    dom.elementsByName.get('lastName').value = 'Oliveira';
    dom.elementsByName.get('lastName').dispatch('input');
    assert.equal(dom.elementsById.get('adminNameMismatchWarn').hidden, true);
    // User manually edits Patient Name to contradict First + Last
    dom.elementsByName.get('patientName').value = 'Mateus Pereira';
    dom.elementsByName.get('patientName').dispatch('input');
    assert.equal(dom.elementsById.get('adminNameMismatchWarn').hidden, false, 'Inline mismatch warning must appear when Patient Name diverges from First + Last');
    // Submit with cancel -> must NOT call generateInitialPdf
    initialConfirmReply = false;
    await dom.elementsById.get('initialForm').onsubmit({ preventDefault() {}, currentTarget: dom.elementsById.get('initialForm') });
    assert.equal(initialConfirmCalls, 1);
    assert.equal(initialPdfPayload, null, 'Initial Contact submit must NOT save silently when names diverge and user cancels');
    // Submit with confirm -> syncs Patient Name to "Lucas Oliveira" and proceeds
    initialConfirmReply = true;
    await dom.elementsById.get('initialForm').onsubmit({ preventDefault() {}, currentTarget: dom.elementsById.get('initialForm') });
    assert.equal(initialConfirmCalls, 2);
    assert.ok(initialPdfPayload && initialPdfPayload.patientName === 'Lucas Oliveira', 'Confirming divergence must pass synchronized Patient Name to PDF/save');
    assert.equal(dom.elementsByName.get('patientName').value, 'Lucas Oliveira');
    assert.equal(dom.elementsById.get('adminNameMismatchWarn').hidden, true);

    // 10c. Manual New Patient Setup form (renderSetupForm): legacy untouched + mismatch confirmation gate
    const formsHelpersSrc = fs.readFileSync(path.join(ROOT, 'src', 'renderer', 'forms-helpers.js'), 'utf8');
    let setupSavedPayload = null;
    let setupConfirmReply = false;
    let setupConfirmCalls = 0;
    const setupElsById = new Map();
    const setupElsByName = new Map();
    const makeSetupEl = (val = '') => {
      const listeners = {};
      return {
        value: val, hidden: false, textContent: '', onclick: null, onsubmit: null,
        addEventListener(t, fn) { (listeners[t] = listeners[t] || []).push(fn); },
        dispatch(t) { for (const fn of listeners[t] || []) fn({ target: this, currentTarget: this }); },
        querySelector(sel) {
          const m = /\[name=([^\]]+)\]/.exec(sel);
          if (m) {
            if (!setupElsByName.has(m[1])) setupElsByName.set(m[1], makeSetupEl());
            return setupElsByName.get(m[1]);
          }
          return makeSetupEl();
        }
      };
    };
    const setupFormSandbox = {
      ...uiSandbox,
      window: {
        clinicAPI: {
          addSetup: async (d) => { setupSavedPayload = d; },
          updateSetup: async (_, d) => { setupSavedPayload = d; }
        },
        UX: {
          confirm: async () => { setupConfirmCalls += 1; return setupConfirmReply; },
          rowGuard: () => null
        }
      },
      appEl: { innerHTML: '' },
      document: {
        getElementById(id) {
          if (!setupElsById.has(id)) setupElsById.set(id, makeSetupEl());
          return setupElsById.get(id);
        },
        querySelector() { return makeSetupEl(); },
        querySelectorAll() { return []; }
      },
      FormData: class FakeFormData {
        entries() { return [...setupElsByName.entries()].map(([k, el]) => [k, el.value]); }
      },
      renderSetupLanding() {},
      errorMessage: (e) => String(e?.message || e)
    };
    vm.runInNewContext(initialContactSrc + '\n' + formsHelpersSrc, setupFormSandbox);
    // Legacy record in manual Setup form: no guessing
    setupElsById.clear(); setupElsByName.clear();
    setupElsByName.set('patientName', makeSetupEl('Legacy Manual Name'));
    setupElsByName.set('firstName', makeSetupEl(''));
    setupElsByName.set('lastName', makeSetupEl(''));
    setupFormSandbox.renderSetupForm(null, { patientName: 'Legacy Manual Name' });
    assert.equal(setupElsByName.get('firstName').value, '', 'Manual Setup form must NOT guess First Name for legacy record');
    assert.equal(setupElsByName.get('lastName').value, '', 'Manual Setup form must NOT guess Last Name for legacy record');
    assert.equal(setupElsById.get('fillSetupNameFromPatient').hidden, false);
    assert.equal(setupElsById.get('setupNameMismatchWarn').hidden, true);
    // Introduce contradiction in manual Setup form
    setupElsByName.get('firstName').value = 'Clara';
    setupElsByName.get('firstName').dispatch('input');
    setupElsByName.get('lastName').value = 'Mendes';
    setupElsByName.get('lastName').dispatch('input');
    assert.equal(setupElsById.get('setupNameMismatchWarn').hidden, false, 'Manual Setup form must flag mismatch when Patient Name diverges from First + Last');
    setupConfirmReply = false;
    await setupElsById.get('setupForm').onsubmit({ preventDefault() {}, currentTarget: setupElsById.get('setupForm') });
    assert.equal(setupConfirmCalls, 1);
    assert.equal(setupSavedPayload, null, 'Manual Setup form must NOT save contradictory names when user cancels');
    setupConfirmReply = true;
    await setupElsById.get('setupForm').onsubmit({ preventDefault() {}, currentTarget: setupElsById.get('setupForm') });
    assert.equal(setupConfirmCalls, 2);
    assert.ok(setupSavedPayload && setupSavedPayload.patientName === 'Clara Mendes', 'Manual Setup form must sync Patient Name on confirm before saving');

    // ------------------------------------------------------------------
    // 11. Exam Doctor <-> official doctor consistency across Young Child <-> VIP/VDE transitions and reopen/edit
    // ------------------------------------------------------------------
    // 11a. Live UI transition: Young Child -> VDE/VIP syncs Exam Doctor into official doctor
    dom.resetFromPrefill({});
    uiSandbox.renderInitialForm({}, {});
    dom.elementsByName.get('youngExamType').value = 'Young Child';
    dom.elementsByName.get('youngExamType').dispatch('change');
    dom.elementsByName.get('examDoctor').value = 'Dr. Chi';
    dom.elementsByName.get('examDoctor').dispatch('change');
    assert.equal(dom.elementsByName.get('doctor').value, '', 'Young Child must keep official VDE/VIP doctor blank');
    // Switch to VDE: clear Young Child and select VDE
    dom.elementsByName.get('youngExamType').value = '';
    dom.elementsByName.get('youngExamType').dispatch('change');
    dom.elementsByName.get('devExamType').value = 'VDE';
    dom.elementsByName.get('devExamType').dispatch('change');
    assert.equal(dom.elementsByName.get('doctor').value, 'Dr. Chi', 'Switching Young Child -> VDE must propagate Exam Doctor into official doctor');
    assert.equal(dom.elementsByName.get('examDoctor').value, 'Dr. Chi');

    // 11b. Live UI transition: VIP/VDE -> Young Child keeps Exam Doctor and CLEARS official VDE/VIP doctor
    dom.elementsByName.get('doctor').value = 'Dr. McDermed';
    dom.elementsByName.get('doctor').dispatch('change');
    assert.equal(dom.elementsByName.get('examDoctor').value, 'Dr. McDermed');
    dom.elementsByName.get('devExamType').value = '';
    dom.elementsByName.get('devExamType').dispatch('change');
    dom.elementsByName.get('youngExamType').value = 'Young Child';
    dom.elementsByName.get('youngExamType').dispatch('change');
    assert.equal(dom.elementsByName.get('examDoctor').value, 'Dr. McDermed', 'Switching VDE -> Young Child must preserve Exam Doctor for Setup');
    assert.equal(dom.elementsByName.get('doctor').value, '', 'Switching VDE -> Young Child must clear official VDE/VIP doctor so PDF box stays unchecked');
    assert.equal(dom.elementsById.get('adminVisionTherapistField').hidden, true, 'Vision Therapist must hide again after switching back to Young Child');
    assert.equal(dom.elementsById.get('adminPcTypeField').hidden, true, 'PC Type must hide again after switching back to Young Child');

    // Verify submitting after VDE -> Young Child sends doctor === '' and examDoctor === 'Dr. McDermed'
    dom.elementsByName.get('patientName').value = 'Toby Switched';
    initialPdfPayload = null;
    await dom.elementsById.get('initialForm').onsubmit({ preventDefault() {}, currentTarget: dom.elementsById.get('initialForm') });
    assert.ok(initialPdfPayload, 'Submit should invoke generateInitialPdf');
    assert.equal(initialPdfPayload.doctor, '', 'Submitted Young Child payload must have official VDE/VIP doctor empty');
    assert.equal(initialPdfPayload.examDoctor, 'Dr. McDermed', 'Submitted Young Child payload must preserve Exam Doctor');

    // 11c. Reopening & editing records via setupRecordToForm: Young Child vs VIP/VDE
    const youngReopenNoSidecar = uiSandbox.setupRecordToForm(rYoung, {});
    assert.equal(youngReopenNoSidecar.youngExamType, 'Young Child', 'Reopening Young Child without sidecar must route to youngExamType');
    assert.equal(youngReopenNoSidecar.devExamType, '', 'Reopening Young Child without sidecar must leave devExamType blank');
    assert.equal(youngReopenNoSidecar.examDoctor, 'Dr. Chi');
    assert.equal(youngReopenNoSidecar.doctor, '', 'Reopening Young Child must NEVER populate official VDE/VIP doctor');

    const youngReopenStaleVdeSidecar = uiSandbox.setupRecordToForm(rYoung, { devExamType: 'VDE', doctor: 'Dr. McDermed', examDoctor: 'Dr. McDermed' });
    assert.equal(youngReopenStaleVdeSidecar.youngExamType, 'Young Child');
    assert.equal(youngReopenStaleVdeSidecar.devExamType, '');
    assert.equal(youngReopenStaleVdeSidecar.examDoctor, 'Dr. Chi');
    assert.equal(youngReopenStaleVdeSidecar.doctor, '', 'Reopening Young Child with stale VDE sidecar must keep official VDE/VIP doctor empty');

    const vdeReopenNoSidecar = uiSandbox.setupRecordToForm(rChild, {});
    assert.equal(vdeReopenNoSidecar.devExamType, 'VDE');
    assert.equal(vdeReopenNoSidecar.youngExamType, '');
    assert.equal(vdeReopenNoSidecar.examDoctor, 'Dr. McDermed');
    assert.equal(vdeReopenNoSidecar.doctor, 'Dr. McDermed', 'Reopening VDE without sidecar must populate official doctor consistently');

    const vdeReopenMismatchedSidecar = uiSandbox.setupRecordToForm(rChild, { devExamType: 'VDE', doctor: 'Dr. Chi', examDoctor: 'Dr. Chi' });
    assert.equal(vdeReopenMismatchedSidecar.examDoctor, 'Dr. McDermed');
    assert.equal(vdeReopenMismatchedSidecar.doctor, 'Dr. McDermed', 'Reopening VDE must keep official doctor aligned with Setup Exam Doctor');

    // ------------------------------------------------------------------
    // 12. Legacy VDE doctor preservation across migration triggered by another patient + intentional clear
    // ------------------------------------------------------------------
    const migTmp = path.join(tmp, 'legacy-doctor-mig');
    const migDataDir = path.join(migTmp, 'data');
    const migUserDataDir = path.join(migTmp, 'userData');
    fs.mkdirSync(migDataDir, { recursive: true });
    fs.mkdirSync(migUserDataDir, { recursive: true });
    const migPaths = createClinicPaths({
      app: { isPackaged: false, getPath: () => migUserDataDir },
      appRoot: () => ROOT,
      dataDir: () => migDataDir
    });
    const migIpc = makeMockIpc();
    let migWriteChain = Promise.resolve();
    const migQueueWrite = (fn) => { const n = migWriteChain.then(fn, fn); migWriteChain = n.catch(() => {}); return n; };
    registerSetupBackend({
      ipcMain: migIpc.ipcMain,
      dialog: { showOpenDialog: async () => ({ canceled: true, filePaths: [] }) },
      shell: { openPath: async () => '' },
      getMainWindow: () => null,
      paths: migPaths,
      queueWrite: migQueueWrite
    });

    // Build legacy 20-col workbook with a legacy VDE record (no Exam Doctor column yet)
    const migWb = new ExcelJS.Workbook();
    const migWs = migWb.addWorksheet('New Patient Setup');
    const legacy20Headers = SETUP_FIELDS.slice(0, 20).map((f) => f.label);
    migWs.addRow(legacy20Headers);
    migWs.addRow([
      '2026-03-10', 'Legacy VDE Doctor Kid', 10, '2016-06-15', 'Parent Legacy', '555-0190',
      'legacy.vde@example.invalid', '4th', 'School', 'VDE', '2026-04-01', '9:00 AM',
      '2026-04-08', '2:00 PM', '', '', '', 'Legacy VDE note', '2026-03-10', 'No'
    ]);
    fs.mkdirSync(path.dirname(migPaths.setupWorkbookPath()), { recursive: true });
    await migWb.xlsx.writeFile(migPaths.setupWorkbookPath());

    // Write legacy sidecar with official `doctor` ONLY (no `examDoctor` key)
    const legacyVdeSidecarForm = {
      date: '2026-03-10',
      patientName: 'Legacy VDE Doctor Kid',
      age: '10',
      dob: '2016-06-15',
      parentName: 'Parent Legacy',
      phone: '555-0190',
      email: 'legacy.vde@example.invalid',
      grade: '4th',
      referralSource: 'School',
      devExamType: 'VDE',
      devExamDate: '2026-04-01',
      devExamTime: '09:00',
      parentMeetingDate: '2026-04-08',
      parentMeetingTime: '14:00',
      doctor: 'Dr. McDermed'
    };
    const legacyVdeRecPre = await migIpc.invoke('setup:get', 2);
    const migHashBefore = WorkbookIO.fileSha256(migPaths.setupWorkbookPath());
    await migIpc.invoke('setup:save-form-data', 2, legacyVdeSidecarForm, {
      guard: {
        expectedFileHash: legacyVdeRecPre._fileHash,
        expectedRecordHash: legacyVdeRecPre._recordHash,
        expectedIdentity: legacyVdeRecPre._identity
      }
    });

    // Helper to render openSetupDrawer against migIpc
    async function renderMigDrawer(rowNum, overrideSidecar = undefined) {
      let drawerOut = null;
      const sb = {
        ...uxSandbox,
        window: {
          ...uxSandbox.window,
          clinicAPI: {
            getSetup: (r) => migIpc.invoke('setup:get', r),
            getSetupFormData: (r) => overrideSidecar !== undefined ? Promise.resolve(overrideSidecar) : migIpc.invoke('setup:get-form-data', r)
          },
          UX: {
            ...uxSandbox.window.UX,
            openDrawer(cfg) { drawerOut = cfg; }
          }
        }
      };
      vm.runInNewContext(uxPagesSrc, sb);
      await sb.window.renderSetupSidePanel(rowNum);
      return drawerOut;
    }

    // 12a. BEFORE migration: read-only does NOT mutate file; drawer & reopen both show Dr. McDermed
    const preRec = await migIpc.invoke('setup:get', 2);
    const preSidecar = await migIpc.invoke('setup:get-form-data', 2);
    assert.equal(WorkbookIO.fileSha256(migPaths.setupWorkbookPath()), migHashBefore, 'Reads must not mutate legacy workbook before migration');
    assert.equal(preRec._presentColumns.examDoctor, false);
    assert.equal(preRec.examDoctor, '');
    const preDrawer = await renderMigDrawer(2);
    assert.ok(preDrawer.subtitle.includes('Dr. McDermed'), 'Pre-migration drawer subtitle must show legacy sidecar doctor');
    assert.ok(preDrawer.tabs.find((t) => t.key === 'info').html.includes('data-copy="examDoctor"'), 'Pre-migration drawer must expose legacy sidecar doctor');
    const preReopen = uiSandbox.setupRecordToForm(preRec, preSidecar);
    assert.equal(preReopen.examDoctor, 'Dr. McDermed');
    assert.equal(preReopen.doctor, 'Dr. McDermed');

    // 12b. ANOTHER patient triggers migration
    await migIpc.invoke('setup:add-from-initial', {
      date: '2026-04-15',
      patientName: 'Other Patient Trigger',
      firstName: 'Other',
      lastName: 'Trigger',
      dob: '2018-09-20',
      devExamType: 'VIP',
      examDoctor: 'Dr. Chi',
      doctor: 'Dr. Chi'
    });

    // AFTER migration: legacy row MUST retain Dr. McDermed in Excel, drawer, and reopen!
    const postRec = await migIpc.invoke('setup:get', 2);
    const postSidecar = await migIpc.invoke('setup:get-form-data', 2);
    assert.equal(postRec._presentColumns.examDoctor, true, 'Migration must add Exam Doctor column');
    assert.equal(postRec.examDoctor, 'Dr. McDermed', 'Migration triggered by another patient must preserve legacy VDE doctor from sidecar');
    const postDrawer = await renderMigDrawer(2);
    assert.ok(postDrawer.subtitle.includes('Dr. McDermed'), 'Post-migration drawer subtitle must preserve Dr. McDermed');
    assert.ok(postDrawer.tabs.find((t) => t.key === 'info').html.includes('data-copy="examDoctor"'), 'Post-migration drawer must preserve Exam Doctor copy row');
    const postReopen = uiSandbox.setupRecordToForm(postRec, postSidecar);
    assert.equal(postReopen.examDoctor, 'Dr. McDermed', 'Post-migration reopen must preserve examDoctor');
    assert.equal(postReopen.doctor, 'Dr. McDermed', 'Post-migration reopen must preserve official VDE doctor');

    // 12c. Subsequent INTENTIONAL clearing must stay cleared and NEVER resurrect
    await migIpc.invoke('setup:update', 2, { examDoctor: '' }, {
      expectedFileHash: postRec._fileHash,
      expectedRecordHash: postRec._recordHash,
      expectedIdentity: postRec._identity
    });
    const clearedMigRec = await migIpc.invoke('setup:get', 2);
    const clearedMigSidecar = await migIpc.invoke('setup:get-form-data', 2);
    assert.equal(clearedMigRec.examDoctor, '', 'Intentionally cleared examDoctor must stay blank in Excel');
    assert.equal(clearedMigSidecar.examDoctor, '', 'Intentionally cleared examDoctor must sync blank to sidecar');
    assert.equal(clearedMigSidecar.doctor, '', 'Intentionally cleared examDoctor must sync blank official doctor to sidecar');
    const clearedMigDrawer = await renderMigDrawer(2, legacyVdeSidecarForm);
    assert.equal(clearedMigDrawer.subtitle.includes('Dr. McDermed'), false, 'Cleared examDoctor must not resurrect in drawer even with stale sidecar');
    assert.equal(clearedMigDrawer.tabs.find((t) => t.key === 'info').html.includes('data-copy="examDoctor"'), false);
    const clearedMigReopen = uiSandbox.setupRecordToForm(clearedMigRec, legacyVdeSidecarForm);
    assert.equal(clearedMigReopen.examDoctor, '', 'Cleared examDoctor must not resurrect on reopen even with stale sidecar');
    assert.equal(clearedMigReopen.doctor, '', 'Cleared official doctor must not resurrect on reopen');

    // Retrying setup:add-from-initial or adding another patient must NOT resurrect cleared examDoctor
    await migIpc.invoke('setup:add-from-initial', legacyVdeSidecarForm);
    assert.equal((await migIpc.invoke('setup:get', 2)).examDoctor, '', 'Repeated save after migration must never resurrect cleared examDoctor');

    // 12d. Direct checklist update on an unmigrated legacy workbook with pre-migration guard succeeds & preserves doctor
    const migTmp2 = path.join(tmp, 'legacy-doctor-direct-update');
    const migDataDir2 = path.join(migTmp2, 'data');
    const migUserDataDir2 = path.join(migTmp2, 'userData');
    fs.mkdirSync(migDataDir2, { recursive: true });
    fs.mkdirSync(migUserDataDir2, { recursive: true });
    const migPaths2 = createClinicPaths({
      app: { isPackaged: false, getPath: () => migUserDataDir2 },
      appRoot: () => ROOT,
      dataDir: () => migDataDir2
    });
    const migIpc2 = makeMockIpc();
    registerSetupBackend({
      ipcMain: migIpc2.ipcMain,
      dialog: { showOpenDialog: async () => ({ canceled: true, filePaths: [] }) },
      shell: { openPath: async () => '' },
      getMainWindow: () => null,
      paths: migPaths2,
      queueWrite: migQueueWrite
    });
    fs.mkdirSync(path.dirname(migPaths2.setupWorkbookPath()), { recursive: true });
    await migWb.xlsx.writeFile(migPaths2.setupWorkbookPath());
    const directPre = await migIpc2.invoke('setup:get', 2);
    await migIpc2.invoke('setup:save-form-data', 2, legacyVdeSidecarForm, {
      guard: { expectedFileHash: directPre._fileHash, expectedRecordHash: directPre._recordHash, expectedIdentity: directPre._identity }
    });
    await migIpc2.invoke('setup:update', 2, { addPatientCrystal: 'YES' }, {
      expectedFileHash: directPre._fileHash,
      expectedRecordHash: directPre._recordHash,
      expectedIdentity: directPre._identity
    });
    const directPost = await migIpc2.invoke('setup:get', 2);
    assert.equal(directPost.addPatientCrystal, 'YES');
    assert.equal(directPost.examDoctor, 'Dr. McDermed', 'Checklist save triggering migration must preserve legacy sidecar doctor without guard conflict');

    // ------------------------------------------------------------------
    // 13. Setup patientName precedence over stale sidecar on reopen + sidecar sync on legacy name edit
    // ------------------------------------------------------------------
    const legacyNameForm = {
      date: '2026-03-18',
      patientName: 'Maria Typo Legacy',
      firstName: '',
      lastName: '',
      dob: '2015-11-04',
      devExamType: 'VDE',
      doctor: 'Dr. McDermed',
      doctorNotes: 'Legacy clinical note'
    };
    const legacyNameAdd = await ipc.invoke('setup:add-from-initial', legacyNameForm);
    await ipc.invoke('setup:save-form-data', legacyNameAdd.rowNumber, legacyNameForm, {
      expectedSignature: legacyNameAdd.signature,
      guard: {
        expectedFileHash: legacyNameAdd.fileHash,
        expectedRecordHash: legacyNameAdd.recordHash,
        expectedIdentity: legacyNameAdd.identity
      }
    });
    const beforeNameFix = await ipc.invoke('setup:get', legacyNameAdd.rowNumber);
    assert.equal(beforeNameFix.patientName, 'Maria Typo Legacy');
    assert.equal(beforeNameFix.firstName, '');
    assert.equal(beforeNameFix.lastName, '');

    // 13a. Correct legacy patientName in Setup (still without First/Last Name) -> sidecar syncs & reopen keeps corrected name
    await ipc.invoke('setup:update', beforeNameFix._row, {
      patientName: 'Maria Corrected Legacy'
    }, {
      expectedFileHash: beforeNameFix._fileHash,
      expectedRecordHash: beforeNameFix._recordHash,
      expectedIdentity: beforeNameFix._identity
    });
    const afterNameFix = await ipc.invoke('setup:get', beforeNameFix._row);
    const afterNameSidecar = await ipc.invoke('setup:get-form-data', beforeNameFix._row);
    assert.equal(afterNameFix.patientName, 'Maria Corrected Legacy');
    assert.equal(afterNameFix.firstName, '', 'Correcting legacy patientName must not guess First Name');
    assert.equal(afterNameFix.lastName, '', 'Correcting legacy patientName must not guess Last Name');
    assert.equal(afterNameSidecar.patientName, 'Maria Corrected Legacy', 'Relinked sidecar must sync updated patientName');
    assert.equal(afterNameSidecar.doctorNotes, 'Legacy clinical note', 'Relinked sidecar must preserve historical notes');

    // Reopen with synced sidecar AND with a stale sidecar (e.g. external Excel edit) -> Setup name MUST prevail
    const reopenedSynced = uiSandbox.setupRecordToForm(afterNameFix, afterNameSidecar);
    assert.equal(reopenedSynced.patientName, 'Maria Corrected Legacy');
    assert.equal(reopenedSynced.firstName, '');
    assert.equal(reopenedSynced.lastName, '');

    const reopenedStaleSidecar = uiSandbox.setupRecordToForm(afterNameFix, {
      ...legacyNameForm,
      patientName: 'Maria Typo Legacy'
    });
    assert.equal(reopenedStaleSidecar.patientName, 'Maria Corrected Legacy', 'Current Setup patientName must prevail over stale extra.patientName on reopen');
    assert.equal(reopenedStaleSidecar.firstName, '', 'Reopening corrected legacy record must not infer First Name');
    assert.equal(reopenedStaleSidecar.lastName, '', 'Reopening corrected legacy record must not infer Last Name');

    // Render Initial Contact form with the reopened corrected legacy record -> no reversion and no false mismatch warning
    dom.resetFromPrefill(reopenedStaleSidecar);
    uiSandbox.renderInitialForm(reopenedStaleSidecar, { setupRow: afterNameFix._row });
    assert.equal(dom.elementsByName.get('patientName').value, 'Maria Corrected Legacy');
    assert.equal(dom.elementsByName.get('firstName').value, '');
    assert.equal(dom.elementsByName.get('lastName').value, '');
    assert.equal(dom.elementsById.get('adminNameMismatchWarn').hidden, true);

    // 13b. Capitalization-only patientName edit (same normalized signature) also syncs sidecar
    await ipc.invoke('setup:update', afterNameFix._row, {
      patientName: 'MARIA CORRECTED LEGACY'
    }, {
      expectedFileHash: afterNameFix._fileHash,
      expectedRecordHash: afterNameFix._recordHash,
      expectedIdentity: afterNameFix._identity
    });
    const afterCasingFix = await ipc.invoke('setup:get', afterNameFix._row);
    const afterCasingSidecar = await ipc.invoke('setup:get-form-data', afterNameFix._row);
    assert.equal(afterCasingFix.patientName, 'MARIA CORRECTED LEGACY');
    assert.equal(afterCasingSidecar.patientName, 'MARIA CORRECTED LEGACY', 'Casing-only patientName edit must also sync to sidecar');
    assert.equal(uiSandbox.setupRecordToForm(afterCasingFix, afterCasingSidecar).patientName, 'MARIA CORRECTED LEGACY');

    console.log('Stage 1 administrative fields, legacy migration, Schedule Incomplete handoff, family independence, Setup copy UI, and script/PDF preservation: PASS');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
