'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const fsp = fs.promises;
const os = require('node:os');
const path = require('node:path');
const ExcelJS = require('exceljs');

const ROOT = path.resolve(__dirname, '..');
const WorkbookIO = require('../src/workbook-io');
const SetupFormStore = require('../src/setup-form-store');
const { createClinicPaths } = require('../src/main/paths');
const { registerSetupBackend, SETUP_FIELDS } = require('../src/main/setup-backend');

function createMockIpc() {
  const handlers = new Map();
  return {
    ipcMain: { handle(channel, fn) { handlers.set(channel, fn); } },
    invoke(channel, ...args) {
      const fn = handlers.get(channel);
      assert.ok(fn, `Missing handler ${channel}`);
      return fn({}, ...args);
    }
  };
}

async function swapSetupRows(workbookPath, rowA, rowB) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(workbookPath);
  const ws = wb.getWorksheet('New Patient Setup') || wb.worksheets[0];
  const valsA = [];
  const valsB = [];
  for (let c = 1; c <= ws.columnCount; c++) {
    valsA.push(ws.getCell(rowA, c).value);
    valsB.push(ws.getCell(rowB, c).value);
  }
  for (let c = 1; c <= ws.columnCount; c++) {
    ws.getCell(rowA, c).value = valsB[c - 1];
    ws.getCell(rowB, c).value = valsA[c - 1];
  }
  await wb.xlsx.writeFile(workbookPath);
}

(async () => {
  const tmpDir = await fsp.mkdtemp(path.join(os.tmpdir(), 'clinic-setup-integrity-'));
  try {
    const dataDir = path.join(tmpDir, 'data');
    await fsp.mkdir(path.join(dataDir, 'new-patient-setup'), { recursive: true });

    const paths = createClinicPaths({
      app: { isPackaged: false },
      appRoot: () => ROOT,
      dataDir: () => dataDir
    });
    // Create clean fictional New_Patient_Setup.xlsx in temp dataDir
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('New Patient Setup');
    ws.addRow(SETUP_FIELDS.map((f) => f.label));
    await wb.xlsx.writeFile(paths.defaultSetupWorkbookPath());

    const mock = createMockIpc();
    registerSetupBackend({
      ipcMain: mock.ipcMain,
      dialog: { showOpenDialog: async () => ({ canceled: true }) },
      shell: { openPath: async () => '' },
      getMainWindow: () => null,
      paths,
      queueWrite: (fn) => Promise.resolve().then(fn)
    });

    // 1. Homonyms with distinct DOBs: add both and save separate sidecar forms
    const homA = {
      initialContactDate: '2026-04-01', scheduledOn: '2026-04-01',
      patientName: 'Alex Carter', age: '8', dob: '2018-02-10',
      parentName: 'Parent A', phone: '555-0101', email: 'a@example.invalid',
      examType: 'VDE', examDate: '2026-04-20', examTime: '09:00'
    };
    const homB = {
      initialContactDate: '2026-04-01', scheduledOn: '2026-04-01',
      patientName: 'Alex Carter', age: '10', dob: '2016-09-22',
      parentName: 'Parent B', phone: '555-0102', email: 'b@example.invalid',
      examType: 'VIP', examDate: '2026-04-21', examTime: '10:00'
    };
    const resA = await mock.invoke('setup:add', homA);
    const resB = await mock.invoke('setup:add', homB);
    assert.equal(resA.rowNumber, 2);
    assert.equal(resB.rowNumber, 3);
    assert.ok(resA.recordHash && resA.fileHash && resA.signature);

    await mock.invoke('setup:save-form-data', resA.rowNumber, { ...homA, doctorNotes: 'Notes for Alex A' }, {
      expectedSignature: resA.signature,
      guard: { expectedFileHash: resA.fileHash, expectedRecordHash: resA.recordHash, expectedIdentity: resA.identity }
    });
    await mock.invoke('setup:save-form-data', resB.rowNumber, { ...homB, doctorNotes: 'Notes for Alex B' }, {
      expectedSignature: resB.signature,
      guard: { expectedFileHash: resB.fileHash, expectedRecordHash: resB.recordHash, expectedIdentity: resB.identity }
    });

    // 2. Signature collision on updateSetup: trying to change Alex A's DOB to match Alex B MUST fail BEFORE writing Excel
    const recA = await mock.invoke('setup:get', 2);
    const excelHashBeforeCollision = WorkbookIO.fileSha256(paths.setupWorkbookPath());
    await assert.rejects(
      () => mock.invoke('setup:update', 2, { ...recA, dob: '2016-09-22' }, {
        expectedFileHash: recA._fileHash,
        expectedRecordHash: recA._recordHash,
        expectedIdentity: recA._identity
      }),
      (err) => err.code === 'SETUP_FORM_CONFLICT'
    );
    assert.equal(WorkbookIO.fileSha256(paths.setupWorkbookPath()), excelHashBeforeCollision, 'Excel must not change when sidecar relink collides');
    assert.equal((await mock.invoke('setup:get-form-data', 2)).doctorNotes, 'Notes for Alex A');
    assert.equal((await mock.invoke('setup:get-form-data', 3)).doctorNotes, 'Notes for Alex B');

    // 3. Alias collision protection in SetupFormStore:
    // Rename Alex A -> Alex A. Carter (old sig becomes alias of Alex A)
    const updA = await mock.invoke('setup:update', 2, { ...recA, patientName: 'Alex A. Carter' }, {
      expectedFileHash: recA._fileHash,
      expectedRecordHash: recA._recordHash,
      expectedIdentity: recA._identity
    });
    // Now trying to save a form for Alex B using Alex A's old alias signature must throw SETUP_FORM_CONFLICT
    await assert.rejects(
      () => SetupFormStore.saveSetupFormEntry(
        paths.setupFormDataPath(),
        { patientName: 'Alex Carter', dob: '2018-02-10', initialContactDate: '2026-04-01' },
        { patientName: 'Alex Carter', doctorNotes: 'Should fail' },
        { previousSignature: resB.signature }
      ),
      (err) => err.code === 'SETUP_FORM_CONFLICT'
    );
    assert.equal((await mock.invoke('setup:get-form-data', 2)).doctorNotes, 'Notes for Alex A');
    assert.equal((await mock.invoke('setup:get-form-data', 3)).doctorNotes, 'Notes for Alex B');

    // 4. Reordering between setup:update and setup:save-form-data:
    // Swap rows 2 and 3 externally AFTER updateSetup returned rowNumber=2!
    await swapSetupRows(paths.setupWorkbookPath(), 2, 3);
    // Now row 2 is Alex B, and row 3 is Alex A. Carter!
    // Calling save-form-data with rowNumber=2 + updA's validated identity MUST relocate to row 3 (Alex A. Carter)
    // and NEVER overwrite Alex B!
    await mock.invoke('setup:save-form-data', 2, { ...homA, patientName: 'Alex A. Carter', doctorNotes: 'Updated after reorder' }, {
      previousSignature: updA.previousSignature,
      expectedSignature: updA.signature,
      guard: { expectedFileHash: updA.fileHash, expectedRecordHash: updA.recordHash, expectedIdentity: updA.identity }
    });
    assert.equal((await mock.invoke('setup:get-form-data', 3)).doctorNotes, 'Updated after reorder');
    assert.equal((await mock.invoke('setup:get-form-data', 2)).doctorNotes, 'Notes for Alex B', 'Other patient at original row must remain untouched');

    // 5. Reordering/mismatch when caller passes wrong patient for a row (or target deleted) -> ROW_CONFLICT
    await assert.rejects(
      () => mock.invoke('setup:save-form-data', 2, { patientName: 'Completely Different', dob: '2015-01-01', doctorNotes: 'Bad' }),
      (err) => err.code === 'ROW_CONFLICT'
    );
    await assert.rejects(
      () => mock.invoke('setup:save-form-data', 2, { patientName: 'Ghost Patient', doctorNotes: 'Bad' }, {
        expectedSignature: 'ghost patient|2015-01-01|2026-04-01',
        guard: { expectedRecordHash: 'nonexistent-hash', expectedIdentity: { patientName: 'Ghost Patient', dob: '2015-01-01', initialContactDate: '2026-04-01' } }
      }),
      (err) => err.code === 'ROW_CONFLICT'
    );

    // 6. Concurrent edit rejection (stale guard after external change)
    const staleRec = await mock.invoke('setup:get', 2);
    await swapSetupRows(paths.setupWorkbookPath(), 2, 3); // external concurrent reorder
    await assert.rejects(
      () => mock.invoke('setup:update', 2, { ...staleRec, notes: 'Stale write' }, {
        expectedFileHash: staleRec._fileHash,
        expectedRecordHash: staleRec._recordHash,
        expectedIdentity: staleRec._identity
      }),
      (err) => err.code === 'ROW_CONFLICT' || err.code === 'WORKBOOK_CONFLICT'
    );

    // 7. Ambiguous duplicate entries in sidecar store must throw SETUP_FORM_CONFLICT on get, save, and relink
    const dupStorePath = path.join(tmpDir, 'ambiguous-store.json');
    const dupSig = SetupFormStore.setupFormSignature(homB);
    await fsp.writeFile(dupStorePath, JSON.stringify({
      entries: [
        { signature: dupSig, aliases: [], formData: { doctorNotes: 'First dup' } },
        { signature: dupSig, aliases: [], formData: { doctorNotes: 'Second dup' } }
      ]
    }), 'utf8');
    await assert.rejects(() => SetupFormStore.getSetupFormEntry(dupStorePath, homB), (e) => e.code === 'SETUP_FORM_CONFLICT');
    await assert.rejects(() => SetupFormStore.saveSetupFormEntry(dupStorePath, homB, { doctorNotes: 'Overwrite' }), (e) => e.code === 'SETUP_FORM_CONFLICT');
    await assert.rejects(() => SetupFormStore.relinkSetupFormEntry(dupStorePath, homB, { ...homB, patientName: 'Alex B New' }), (e) => e.code === 'SETUP_FORM_CONFLICT');

    // 8. Corrupt JSON in initial-contact-data.json must block setup:update relink BEFORE modifying Excel
    const rec2Now = await mock.invoke('setup:get', 2);
    const excelHashBeforeCorrupt = WorkbookIO.fileSha256(paths.setupWorkbookPath());
    await fsp.writeFile(paths.setupFormDataPath(), '{corrupt-json', 'utf8');
    await assert.rejects(
      () => mock.invoke('setup:update', 2, { ...rec2Now, patientName: 'Alex Renamed Under Corrupt' }, {
        expectedFileHash: rec2Now._fileHash,
        expectedRecordHash: rec2Now._recordHash,
        expectedIdentity: rec2Now._identity
      }),
      (err) => err.code === 'JSON_CORRUPT'
    );
    assert.equal(WorkbookIO.fileSha256(paths.setupWorkbookPath()), excelHashBeforeCorrupt, 'Excel must remain unchanged if sidecar JSON is corrupt');
    assert.equal(await fsp.readFile(paths.setupFormDataPath(), 'utf8'), '{corrupt-json', 'Corrupt JSON must remain preserved');

    console.log('Setup integrity (homonyms, alias collisions, reordering, concurrent edits, corrupt JSON): PASS');
  } finally {
    await fsp.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
