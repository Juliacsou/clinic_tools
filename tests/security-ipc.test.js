'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const ExcelJS = require('exceljs');

const ROOT = path.resolve(__dirname, '..');

function read(rel) {
  return fs.readFileSync(path.join(ROOT, rel), 'utf8');
}

function makeTempDir(prefix) {
  return fs.mkdtempSync(path.join(os.tmpdir(), prefix));
}

function createMockIpc() {
  const handlers = new Map();
  return {
    ipcMain: {
      handle(channel, fn) {
        assert.ok(!handlers.has(channel), `Duplicate IPC handler registered: ${channel}`);
        handlers.set(channel, fn);
      }
    },
    async invoke(channel, ...args) {
      const fn = handlers.get(channel);
      assert.ok(fn, `Missing IPC handler: ${channel}`);
      return fn({}, ...args);
    },
    handlers
  };
}

// 1. Electron BrowserWindow hardening
const mainSrc = read('src/main.js');
assert.match(mainSrc, /contextIsolation:\s*true/, 'contextIsolation must be true');
assert.match(mainSrc, /nodeIntegration:\s*false/, 'nodeIntegration must be false');
assert.match(mainSrc, /sandbox:\s*true/, 'sandbox must be enabled');
assert.match(mainSrc, /webSecurity:\s*true/, 'webSecurity must be true');
assert.match(mainSrc, /setWindowOpenHandler/, 'setWindowOpenHandler must block popups');
assert.match(mainSrc, /will-navigate/, 'will-navigate must restrict navigation');
assert.match(mainSrc, /will-attach-webview/, 'will-attach-webview must be blocked');

// 2. CSP and inline script hygiene in src/index.html
const html = read('src/index.html');
const cspMatch = html.match(/<meta\s+http-equiv="Content-Security-Policy"\s+content="([^"]+)"/i);
assert.ok(cspMatch, 'src/index.html must define a Content-Security-Policy meta tag');
const csp = cspMatch[1];
assert.match(csp, /default-src\s+'self'/, 'CSP must restrict default-src to self');
assert.match(csp, /script-src\s+'self'(?:;|$)/, 'CSP must restrict script-src strictly to self');
assert.doesNotMatch(csp, /unsafe-eval/, 'CSP must not allow unsafe-eval');
assert.match(csp, /object-src\s+'none'/, 'CSP must disallow plugins/objects');
assert.doesNotMatch(html, /<script(?![^>]*\bsrc=)[^>]*>/i, 'src/index.html must not contain inline <script> blocks');
assert.doesNotMatch(html, /\son[a-z]+\s*=/i, 'src/index.html must not contain inline event attributes');

// 3. Zero global function/window overrides across loaded renderer scripts
const scripts = [...html.matchAll(/<script\s+src="([^"]+)"><\/script>/g)].map((m) => m[1]);
const declLocations = new Map();
const overlaps = [];
for (const rel of scripts) {
  const src = read(path.join('src', rel));
  for (const m of src.matchAll(/^(?:async\s+)?function\s+([A-Za-z_$][\w$]*)\s*\(/gm)) {
    const name = m[1];
    if (declLocations.has(name)) overlaps.push(`${name}: ${declLocations.get(name)} -> ${rel}`);
    else declLocations.set(name, rel);
  }
  for (const m of src.matchAll(/^\s*window\.([A-Za-z_$][\w$]*)\s*=\s*(?:async\s+)?(?:function|\()/gm)) {
    const name = m[1];
    if (declLocations.has(name)) overlaps.push(`window.${name}: ${declLocations.get(name)} -> ${rel}`);
    else declLocations.set(name, rel);
  }
}
assert.deepEqual(overlaps, [], `Renderer scripts must not redefine globals: ${overlaps.join(', ')}`);

// 4. Exact 1-to-1 IPC channel parity between preload.js and main backend
const preloadSrc = read('src/preload.js');
const preloadChannels = new Set([...preloadSrc.matchAll(/ipcRenderer\.invoke\(\s*['"]([^'"]+)['"]/g)].map((m) => m[1]));
const backendFiles = [
  'src/main.js',
  'src/weekly-backend.js',
  'src/monthly-backend.js',
  ...fs.readdirSync(path.join(ROOT, 'src/main')).filter((f) => f.endsWith('.js')).map((f) => `src/main/${f}`)
];
const mainChannels = new Set();
for (const rel of backendFiles) {
  for (const m of read(rel).matchAll(/ipcMain\.handle\(\s*['"]([^'"]+)['"]/g)) {
    assert.ok(!mainChannels.has(m[1]), `Duplicate ipcMain.handle channel: ${m[1]}`);
    mainChannels.add(m[1]);
  }
}
const missingInMain = [...preloadChannels].filter((c) => !mainChannels.has(c));
const extraInMain = [...mainChannels].filter((c) => !preloadChannels.has(c));
assert.deepEqual(missingInMain, [], `Preload invokes unregistered IPC channels: ${missingInMain.join(', ')}`);
assert.deepEqual(extraInMain, [], `Unused IPC handlers registered in main: ${extraInMain.join(', ')}`);

// 5. HTML escaping regression check for referral PDF filename input
const formsHelpers = read('src/renderer/forms-helpers.js');
assert.match(formsHelpers, /id="pdfName"[^>]*value="\$\{esc\(/, 'Referral PDF names must be HTML-escaped in input attribute');

// 6. .gitignore and Windows batch script hygiene
const gitignore = read('.gitignore');
for (const pattern of ['node_modules/', 'dist/', 'diagnostico_npm/', 'data/', '*.clinic.lock', '.env']) {
  assert.ok(gitignore.includes(pattern), `.gitignore missing required pattern: ${pattern}`);
}
const fastUpdateBat = read('ATUALIZAR_RAPIDO.bat');
assert.match(fastUpdateBat, /git pull --ff-only origin main[\s\S]*if errorlevel 1/, 'ATUALIZAR_RAPIDO.bat must fail on git pull error');
assert.ok(fastUpdateBat.includes('scripts\\preflight.js'), 'ATUALIZAR_RAPIDO.bat must run preflight.js');
assert.ok(fastUpdateBat.includes('scripts\\audit-gate.js'), 'ATUALIZAR_RAPIDO.bat must run audit-gate.js');
assert.ok(fastUpdateBat.includes('npm ci --no-fund'), 'ATUALIZAR_RAPIDO.bat must sync dependencies via npm ci');
assert.ok(fastUpdateBat.includes('test:all'), 'ATUALIZAR_RAPIDO.bat must run test:all before building');

// 7. Runtime IPC path/extension validation in isolated temp directory
(async () => {
  const tmp = makeTempDir('clinic-sec-');
  try {
    const dataDir = path.join(tmp, 'data');
    fs.mkdirSync(dataDir, { recursive: true });
    const outsideDir = path.join(tmp, 'outside');
    fs.mkdirSync(outsideDir, { recursive: true });
    const outsidePdf = path.join(outsideDir, 'external.pdf');
    fs.writeFileSync(outsidePdf, '%PDF-1.4\n%%EOF\n');
    const outsideTxt = path.join(outsideDir, 'secret.txt');
    fs.writeFileSync(outsideTxt, 'do not touch');

    const { createClinicPaths } = require('../src/main/paths');
    const { registerReferralsBackend, DATA_HEADERS } = require('../src/main/referrals-backend');
    const { registerInitialBackend } = require('../src/main/initial-backend');
    const { registerCancellationsBackend } = require('../src/main/cancellations-backend');

    const paths = createClinicPaths({
      app: { isPackaged: false },
      appRoot: () => ROOT,
      dataDir: () => dataDir
    });
    // Create clean fictional Referral workbook directly in temp dataDir (never touching production data)
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Referrals');
    ws.addRow(DATA_HEADERS);
    await wb.xlsx.writeFile(paths.defaultReferralWorkbookPath());

    const mock = createMockIpc();
    let openedPaths = [];
    let trashedPaths = [];
    let dialogResult = { canceled: true, filePaths: [] };
    const ctx = {
      ipcMain: mock.ipcMain,
      dialog: {
        showOpenDialog: async () => dialogResult,
        showSaveDialog: async () => ({ canceled: true })
      },
      shell: {
        openPath: async (p) => { openedPaths.push(p); return ''; },
        trashItem: async (p) => { trashedPaths.push(p); }
      },
      getMainWindow: () => null,
      paths,
      queueWrite: (fn) => Promise.resolve().then(fn)
    };
    registerReferralsBackend(ctx);
    registerInitialBackend(ctx);
    registerCancellationsBackend(ctx);

    // 7a. initial:open-pdf rejects non-PDF and unapproved external PDF
    await assert.rejects(
      () => mock.invoke('initial:open-pdf', outsideTxt),
      /Only PDF files can be opened here/
    );
    await assert.rejects(
      () => mock.invoke('initial:open-pdf', outsidePdf),
      /Only Initial Contact PDFs generated by Clinic Tools can be opened here/
    );
    assert.equal(openedPaths.length, 0);

    // 7b. initial:connect-workbook & cancellations:connect-workbook reject non-.xlsx and unpicked files
    await assert.rejects(
      () => mock.invoke('initial:connect-workbook', outsideTxt),
      /Only \.xlsx Excel workbooks/
    );
    await assert.rejects(
      () => mock.invoke('initial:connect-workbook', paths.defaultReferralWorkbookPath()),
      /Select the workbook through the file picker/
    );
    await assert.rejects(
      () => mock.invoke('cancellations:connect-workbook', outsideTxt),
      /Only \.xlsx Excel workbooks/
    );
    await assert.rejects(
      () => mock.invoke('cancellations:connect-workbook', paths.defaultReferralWorkbookPath()),
      /Select the workbook through the file picker/
    );

    // 7c. referrals:create rejects unpicked PDF source paths and leaves external files intact
    await assert.rejects(
      () => mock.invoke('referrals:create', {
        'Date': '2026-04-01',
        'Patient Name': 'Fictional Patient',
        _pdfSourcePaths: [outsidePdf]
      }),
      /Only PDF files chosen through the file picker can be attached/
    );
    await assert.rejects(
      () => mock.invoke('referrals:create', {
        'Date': '2026-04-01',
        'Patient Name': 'Fictional Patient',
        _pdfSourcePaths: [outsideTxt]
      }),
      /Referral document must be a PDF file/
    );
    assert.ok(fs.existsSync(outsidePdf), 'Unpicked external PDF must not be deleted');
    assert.ok(fs.existsSync(outsideTxt), 'Unpicked external TXT must not be deleted');
    assert.equal(trashedPaths.length, 0);

    // 7d. Legitimate flow: user picks PDF via pdf:choose, attaches to referral, and opens it via pdf:open
    dialogResult = { canceled: false, filePaths: [outsidePdf] };
    const picked = await mock.invoke('pdf:choose');
    assert.deepEqual(picked, [path.resolve(outsidePdf)]);
    const created = await mock.invoke('referrals:create', {
      'Date': '2026-04-01',
      'Patient Name': 'Fictional Patient',
      _pdfSourcePaths: picked
    });
    assert.equal(created.rowNumber, 2);
    const opened = await mock.invoke('pdf:open', 2, 0);
    assert.equal(opened, true);
    assert.equal(openedPaths.length, 1);
    assert.ok(openedPaths[0].startsWith(path.resolve(paths.referralsDir()) + path.sep));

    // 8. Distributed Referral_Follow_Up.xlsx template must contain valid headers and zero populated data rows
    const tmplWb = new ExcelJS.Workbook();
    await tmplWb.xlsx.readFile(path.join(ROOT, 'assets/Referral_Follow_Up.xlsx'));
    const tmplRef = tmplWb.getWorksheet('Referrals');
    assert.ok(tmplRef, 'Referral_Follow_Up.xlsx template must contain Referrals sheet');
    assert.ok(tmplWb.getWorksheet('Field Guide'), 'Referral_Follow_Up.xlsx template must contain Field Guide sheet');
    const tmplHeaders = DATA_HEADERS.map((_, i) => tmplRef.getCell(1, i + 1).value);
    assert.deepEqual(tmplHeaders, DATA_HEADERS, 'Referral_Follow_Up.xlsx template headers must match DATA_HEADERS');
    let populatedTemplateRows = 0;
    for (let r = 2; r <= tmplRef.rowCount; r++) {
      for (let c = 1; c <= tmplRef.columnCount; c++) {
        const v = tmplRef.getCell(r, c).value;
        if (v !== null && v !== undefined && v !== '') { populatedTemplateRows++; break; }
      }
    }
    assert.equal(populatedTemplateRows, 0, 'Distributed Referral_Follow_Up.xlsx template must not contain populated rows');

    // 9. Payment card data must NEVER be persisted to JSON sidecar, Schedule Incomplete Excel, backups, or PDFs
    const zlib = require('node:zlib');
    const SetupFormStore = require('../src/setup-form-store');
    const { registerIncompleteBackend, INCOMPLETE_HEADERS } = require('../src/main/incomplete-backend');
    const dummyCardNumber = 'DUMMY-NOT-A-CARD-0000';
    const dummyCardCode = 'DUMMY-CVV-000';
    const dummyCardExp = '00/00';
    const dummyCardHolder = 'DUMMY HOLDER';
    const dummyCardZip = '00000';
    const intakeWithDummyCard = {
      date: '2026-04-05',
      patientName: 'Fictional Payment Safety Kid',
      age: '8',
      dob: '2018-04-05',
      parentName: 'Fictional Parent',
      phone: '555-0199',
      email: 'fictional@example.invalid',
      doctorNotes: 'Preserved clinical note',
      cardType: 'Visa',
      cardNumber: dummyCardNumber,
      cardExpiration: dummyCardExp,
      cardholderName: dummyCardHolder,
      cardZip: dummyCardZip,
      cardCode: dummyCardCode
    };

    // 9a. Setup sidecar store & backups must strip all sensitive card fields
    const sidecarTestPath = path.join(dataDir, 'new-patient-setup', 'initial-contact-data.json');
    const sidecarBackupDir = path.join(dataDir, 'new-patient-setup', 'backups');
    await SetupFormStore.saveSetupFormEntry(sidecarTestPath, {
      patientName: intakeWithDummyCard.patientName,
      dob: intakeWithDummyCard.dob,
      initialContactDate: intakeWithDummyCard.date
    }, intakeWithDummyCard, { backupDir: sidecarBackupDir });
    const rawSidecar = fs.readFileSync(sidecarTestPath, 'utf8');
    for (const secretVal of [dummyCardNumber, dummyCardCode, dummyCardExp, dummyCardHolder, dummyCardZip]) {
      assert.equal(rawSidecar.includes(secretVal), false, `Sidecar JSON must not contain ${secretVal}`);
    }
    assert.ok(rawSidecar.includes('Preserved clinical note'), 'Non-card clinical notes must be preserved');

    // 9b. Schedule Incomplete Excel (Form Data JSON column) must strip all sensitive card fields on add & update
    fs.mkdirSync(path.join(dataDir, 'schedule-incomplete'), { recursive: true });
    const incWb = new ExcelJS.Workbook();
    incWb.addWorksheet('Schedule Incomplete').addRow(INCOMPLETE_HEADERS);
    await incWb.xlsx.writeFile(paths.defaultIncompleteWorkbookPath());
    registerIncompleteBackend({ ...ctx, markMatchingReferralScheduled: async () => ({ matched: false }) });

    const addedInc = await mock.invoke('incomplete:add', intakeWithDummyCard, 'Needs callback');
    await mock.invoke('incomplete:update', addedInc.rowNumber, { formData: { ...intakeWithDummyCard, doctorNotes: 'Updated note' } });
    const incReadWb = new ExcelJS.Workbook();
    await incReadWb.xlsx.readFile(paths.defaultIncompleteWorkbookPath());
    const incWs = incReadWb.getWorksheet('Schedule Incomplete');
    const jsonCol = INCOMPLETE_HEADERS.indexOf('Form Data JSON') + 1;
    const storedJson = String(incWs.getCell(addedInc.rowNumber, jsonCol).value || '');
    for (const secretVal of [dummyCardNumber, dummyCardCode, dummyCardExp, dummyCardHolder, dummyCardZip]) {
      assert.equal(storedJson.includes(secretVal), false, `Schedule Incomplete Excel JSON must not contain ${secretVal}`);
    }
    assert.ok(storedJson.includes('Updated note'));

    // 9c. Generated Initial Contact PDF must NOT contain dummy card number or security code in any stream
    fs.mkdirSync(paths.initialFormsDir(), { recursive: true });
    const exportPdfPath = path.join(tmp, 'exported-fictional-initial.pdf');
    const pdfMock = createMockIpc();
    registerInitialBackend({
      ...ctx,
      ipcMain: pdfMock.ipcMain,
      dialog: {
        showOpenDialog: async () => ({ canceled: true }),
        showSaveDialog: async () => ({ canceled: false, filePath: exportPdfPath })
      }
    });
    const genRes = await pdfMock.invoke('initial:generate-pdf', intakeWithDummyCard);
    assert.ok(genRes && fs.existsSync(genRes.localPath) && fs.existsSync(exportPdfPath));
    for (const pdfFile of [genRes.localPath, exportPdfPath]) {
      const pdfBytes = fs.readFileSync(pdfFile);
      const latin = pdfBytes.toString('latin1');
      let allDecoded = latin;
      for (const m of latin.matchAll(/stream\r?\n([\s\S]*?)\r?\nendstream/g)) {
        try {
          const inflated = zlib.inflateSync(Buffer.from(m[1], 'latin1')).toString('latin1');
          allDecoded += '\n' + inflated;
          for (const hm of inflated.matchAll(/<([0-9A-Fa-f]{4,})>/g)) {
            allDecoded += '\n' + Buffer.from(hm[1], 'hex').toString('latin1');
          }
        } catch {}
      }
      assert.ok(allDecoded.includes('Fictional Payment Safety Kid'), 'Generated PDF must still include patient name');
      for (const secretVal of [dummyCardNumber, dummyCardCode, dummyCardHolder]) {
        assert.equal(allDecoded.includes(secretVal), false, `Generated PDF ${path.basename(pdfFile)} must not contain ${secretVal}`);
      }
    }

    // 9d. Weave deposit status flow in renderer must remain intact
    const initialContactSrc = read('src/renderer/initial-contact.js');
    for (const depositChip of ['YES via link', 'YES via cc', 'NO/FES']) {
      assert.ok(initialContactSrc.includes(depositChip), `Weave/Payment deposit option missing: ${depositChip}`);
    }

    console.log('Electron security, CSP, global hygiene, IPC parity, template hygiene, payment redaction, and path validation: PASS');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
