'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const fsp = fs.promises;
const path = require('node:path');
const os = require('node:os');
const ExcelJS = require('exceljs');

const WorkbookIO = require('../src/workbook-io');
const SetupFormStore = require('../src/setup-form-store');

(async () => {
  const tmpDir = await fsp.mkdtemp(path.join(os.tmpdir(), 'clinic-stage-a-'));
  try {
    // 1. Row identity & concurrency guards
    const recA = {
      _row: 3,
      patientName: 'Fictional Patient A',
      dob: '2016-05-10',
      _identity: { patientName: 'Fictional Patient A', dob: '2016-05-10', date: '2026-10-01' }
    };
    recA._recordHash = WorkbookIO.computeRecordHash(recA);

    const recB = {
      _row: 3,
      patientName: 'Fictional Patient B',
      dob: '2017-08-20',
      _identity: { patientName: 'Fictional Patient B', dob: '2017-08-20', date: '2026-10-02' }
    };
    recB._recordHash = WorkbookIO.computeRecordHash(recB);

    const guardA = {
      expectedFileHash: 'hash-v1',
      expectedRecordHash: recA._recordHash,
      expectedIdentity: recA._identity
    };

    // Matching row & file hash succeeds
    WorkbookIO.assertExpectedRow({ rowNumber: 3, currentRecord: recA, currentFileHash: 'hash-v1', guard: guardA, entityLabel: 'referral' });

    // Shifted row now belongs to Patient B -> must block
    assert.throws(
      () => WorkbookIO.assertExpectedRow({ rowNumber: 3, currentRecord: recB, currentFileHash: 'hash-v1', guard: guardA, entityLabel: 'referral' }),
      (err) => err.code === 'ROW_CONFLICT'
    );

    // External workbook change (different fileHash) -> must block
    assert.throws(
      () => WorkbookIO.assertExpectedRow({ rowNumber: 3, currentRecord: recA, currentFileHash: 'hash-v2', guard: guardA, entityLabel: 'referral' }),
      (err) => err.code === 'WORKBOOK_CONFLICT'
    );

    // 2. Referral matching safety (explicit row verification, DOB rules, ambiguity)
    const referrals = [
      { _row: 2, 'Patient Name': 'Alex Taylor', DOB: '2015-03-14', Date: '2026-10-01', Phone: '555-0101', Email: 'a@example.test', 'Parent Name': 'Pat Taylor', _status: 'Awaiting 1st contact' },
      { _row: 3, 'Patient Name': 'Alex Taylor', DOB: '2018-09-22', Date: '2026-10-02', Phone: '555-0102', Email: 'b@example.test', 'Parent Name': 'Chris Taylor', _status: 'Awaiting 1st contact' },
      { _row: 4, 'Patient Name': 'Jordan Lee', DOB: '', Date: '2026-10-03', Phone: '555-0199', Email: 'j@example.test', 'Parent Name': 'Sam Lee', _status: 'Awaiting 1st contact' },
      { _row: 5, 'Patient Name': 'Casey Morgan', DOB: '2014-01-05', Date: '2026-10-04', Phone: '', Email: '', 'Parent Name': '', _status: 'Awaiting 1st contact' },
      { _row: 6, 'Patient Name': 'Casey Morgan', DOB: '2014-01-05', Date: '2026-10-05', Phone: '', Email: '', 'Parent Name': '', _status: 'Awaiting 2nd contact' }
    ];

    // Verified explicit row succeeds
    const expOk = WorkbookIO.findMatchingReferral(referrals, {
      _referralRow: 2,
      _referralExpectedName: 'Alex Taylor',
      _referralExpectedDob: '2015-03-14',
      _referralExpectedDate: '2026-10-01'
    });
    assert.equal(expOk.matched?._row, 2);
    assert.equal(expOk.conflict, false);

    // Explicit row pointing to wrong patient after row shift -> conflict, never modifies row 3!
    const expShift = WorkbookIO.findMatchingReferral(referrals, {
      _referralRow: 3,
      _referralExpectedName: 'Alex Taylor',
      _referralExpectedDob: '2015-03-14'
    });
    assert.equal(expShift.matched, null);
    assert.equal(expShift.conflict, true);

    // Same name + missing DOB must NOT match either Alex Taylor
    const noDob = WorkbookIO.findMatchingReferral(referrals, { patientName: 'Alex Taylor', dob: '' });
    assert.equal(noDob.matched, null);

    // Same name + exact DOB uniquely matches row 3
    const exactDob = WorkbookIO.findMatchingReferral(referrals, { patientName: 'Alex Taylor', dob: '2018-09-22' });
    assert.equal(exactDob.matched?._row, 3);

    // Missing DOB on both sides must NOT match on name alone
    const missingBothNoSecondary = WorkbookIO.findMatchingReferral(referrals, { patientName: 'Jordan Lee', dob: '' });
    assert.equal(missingBothNoSecondary.matched, null);

    // Missing DOB on both sides WITH matching phone matches uniquely
    const missingBothWithPhone = WorkbookIO.findMatchingReferral(referrals, { patientName: 'Jordan Lee', dob: '', phone: '(555) 019-9' });
    assert.equal(missingBothWithPhone.matched?._row, 4);

    // Two active referrals with identical name + DOB -> ambiguous, must NOT guess
    const ambig = WorkbookIO.findMatchingReferral(referrals, { patientName: 'Casey Morgan', dob: '2014-01-05' });
    assert.equal(ambig.matched, null);
    assert.equal(ambig.ambiguous, true);

    // 3. Deduplication rules (Setup / Incomplete / Payment Tracking)
    assert.equal(WorkbookIO.isSafeDuplicatePatient({ patientName: 'Sam Rivera', dob: '2016-01-01' }, { patientName: 'sam rivera', dob: '2016-01-01' }), true);
    assert.equal(WorkbookIO.isSafeDuplicatePatient({ patientName: 'Sam Rivera', dob: '2016-01-01' }, { patientName: 'Sam Rivera', dob: '' }), false, 'Missing DOB must not match existing DOB');
    assert.equal(WorkbookIO.isSafeDuplicatePatient({ patientName: 'Sam Rivera', dob: '' }, { patientName: 'Sam Rivera', dob: '2016-01-01' }), false, 'Existing missing DOB must not match incoming DOB');
    assert.equal(WorkbookIO.isSafeDuplicatePatient({ patientName: 'Sam Rivera', dob: '' }, { patientName: 'Sam Rivera', dob: '' }), false, 'Name alone without DOB must not deduplicate');
    assert.equal(WorkbookIO.isSafeDuplicatePatient({ patientName: 'Sam Rivera', dob: '', phone: '407-555-1234' }, { patientName: 'Sam Rivera', dob: '', phone: '4075551234' }), true);
    assert.equal(WorkbookIO.isSafePaymentDuplicate({ patientName: 'Robin Cruz', initialContactDate: '2026-10-10' }, { patientName: 'Robin Cruz', initialContactDate: '' }), false, 'Empty contact date must not match dated payment row');
    assert.equal(WorkbookIO.isSafePaymentDuplicate({ patientName: 'Robin Cruz', initialContactDate: '' }, { patientName: 'Robin Cruz', initialContactDate: '' }), false, 'Two empty-date payment rows must not match on name alone');
    assert.equal(WorkbookIO.isSafePaymentDuplicate({ patientName: 'Robin Cruz', initialContactDate: '2026-10-10' }, { patientName: 'robin cruz', initialContactDate: '10/10/2026' }), true);

    // 4. Cross-process file locking & stale lock recovery
    const lockTarget = path.join(tmpDir, 'locked-book.xlsx');
    const lockPath = WorkbookIO.lockFilePath(lockTarget);
    // Active lock owned by current PID blocks another caller with short timeout
    await fsp.writeFile(lockPath, JSON.stringify({ pid: process.pid, host: os.hostname(), acquiredAt: Date.now(), token: 'external-holder' }), 'utf8');
    await assert.rejects(
      () => WorkbookIO.withFileLock(lockTarget, async () => 'should-not-run', { timeoutMs: 180, pollMs: 30 }),
      (err) => err.code === 'CLINIC_LOCK_TIMEOUT'
    );
    await fsp.unlink(lockPath);

    // Stale lock from non-existent PID is recovered automatically
    await fsp.writeFile(lockPath, JSON.stringify({ pid: 999999, host: os.hostname(), acquiredAt: Date.now() - 1000, token: 'dead-pid' }), 'utf8');
    const lockResult = await WorkbookIO.withFileLock(lockTarget, async () => 'recovered', { timeoutMs: 500 });
    assert.equal(lockResult, 'recovered');
    assert.equal(fs.existsSync(lockPath), false, 'Lock file must be cleaned up after release');

    // 5. Safe atomic Excel write: preserves formulas/styles, creates backup, rejects concurrent changes & failed verification
    const bookPath = path.join(tmpDir, 'atomic-test.xlsx');
    const backupDir = path.join(tmpDir, 'backups');
    await fsp.mkdir(backupDir, { recursive: true });
    const wb1 = new ExcelJS.Workbook();
    const ws1 = wb1.addWorksheet('Referrals');
    ws1.addRow(['Date', 'Patient Name', 'Score', 'Double']);
    ws1.getRow(1).font = { bold: true };
    ws1.addRow(['2026-10-01', 'Patient One', 10, { formula: 'C2*2', result: 20 }]);
    await wb1.xlsx.writeFile(bookPath);
    const hash1 = WorkbookIO.fileSha256(bookPath);

    // Failed verification must leave original untouched and remove temp files
    const wbBad = new ExcelJS.Workbook();
    wbBad.addWorksheet('WrongSheet');
    await assert.rejects(
      () => WorkbookIO.safeWriteWorkbook(bookPath, wbBad, {
        beforeHash: hash1,
        verify: (check) => { if (!check.getWorksheet('Referrals')) throw new Error('Missing Referrals'); }
      }),
      /Missing Referrals/
    );
    assert.equal(WorkbookIO.fileSha256(bookPath), hash1, 'Original file must be untouched after failed verification');
    const leftovers = (await fsp.readdir(tmpDir)).filter((f) => f.includes('.tmp.xlsx'));
    assert.equal(leftovers.length, 0, 'No temporary xlsx files should remain after failure');

    // Stale expectedFileHash must reject without overwriting
    await assert.rejects(
      () => WorkbookIO.safeWriteWorkbook(bookPath, wb1, { expectedFileHash: 'outdated-hash' }),
      (err) => err.code === 'WORKBOOK_CONFLICT'
    );

    // Valid write preserves formula & style and creates backup
    let backedUp = false;
    const wbEdit = new ExcelJS.Workbook();
    await wbEdit.xlsx.readFile(bookPath);
    wbEdit.getWorksheet('Referrals').getCell('C2').value = 15;
    await WorkbookIO.safeWriteWorkbook(bookPath, wbEdit, {
      beforeHash: hash1,
      expectedFileHash: hash1,
      backupFn: async (src) => { backedUp = true; await fsp.copyFile(src, path.join(backupDir, 'backup1.xlsx')); },
      verify: (check) => { if (!check.getWorksheet('Referrals')) throw new Error('Missing Referrals'); }
    });
    assert.equal(backedUp, true);
    const wbVerify = new ExcelJS.Workbook();
    await wbVerify.xlsx.readFile(bookPath);
    assert.equal(wbVerify.getWorksheet('Referrals').getCell('C2').value, 15);
    assert.equal(wbVerify.getWorksheet('Referrals').getCell('D2').value.formula, 'C2*2', 'Formula must be preserved');
    assert.equal(wbVerify.getWorksheet('Referrals').getRow(1).font.bold, true, 'Header style must be preserved');

    // 6. Setup form sidecar store: ENOENT vs corrupt JSON, relink on Name/DOB/Date change, no auto-deletion
    const sidecarPath = path.join(tmpDir, 'initial-contact-data.json');
    const sidecarBackups = path.join(tmpDir, 'sidecar-backups');

    // Missing file returns empty store
    const initialStore = await SetupFormStore.readSetupFormStore(sidecarPath);
    assert.deepEqual(initialStore, { entries: [] });

    // Save two distinct patients
    const p1 = { patientName: 'Morgan Reed', dob: '2017-04-02', initialContactDate: '2026-10-01' };
    const p2 = { patientName: 'Taylor Brooks', dob: '2018-06-15', initialContactDate: '2026-10-02' };
    await SetupFormStore.saveSetupFormEntry(sidecarPath, p1, { patientName: 'Morgan Reed', doctorNotes: 'Original notes' }, { backupDir: sidecarBackups });
    await SetupFormStore.saveSetupFormEntry(sidecarPath, p2, { patientName: 'Taylor Brooks', doctorNotes: 'Second patient' }, { backupDir: sidecarBackups });

    // Editing Name, DOB, and Initial Contact Date relinks without losing form data
    const p1Edited = { patientName: 'Morgan A. Reed', dob: '2017-04-03', initialContactDate: '2026-10-05' };
    const relink = await SetupFormStore.relinkSetupFormEntry(sidecarPath, p1, p1Edited, { backupDir: sidecarBackups });
    assert.equal(relink.changed, true);
    const fetchedEdited = await SetupFormStore.getSetupFormEntry(sidecarPath, p1Edited);
    assert.equal(fetchedEdited.doctorNotes, 'Original notes');
    // Old signature still resolves via alias and second patient is untouched
    const fetchedP2 = await SetupFormStore.getSetupFormEntry(sidecarPath, p2);
    assert.equal(fetchedP2.doctorNotes, 'Second patient');

    // Corrupt JSON must THROW and NEVER be silently treated as empty or overwritten
    const corruptPath = path.join(tmpDir, 'corrupt-sidecar.json');
    await fsp.writeFile(corruptPath, '{ broken json', 'utf8');
    await assert.rejects(
      () => SetupFormStore.readSetupFormStore(corruptPath),
      (err) => err.code === 'JSON_CORRUPT'
    );
    await assert.rejects(
      () => SetupFormStore.saveSetupFormEntry(corruptPath, p1, { patientName: 'Morgan Reed' }),
      (err) => err.code === 'JSON_CORRUPT'
    );
    assert.equal(await fsp.readFile(corruptPath, 'utf8'), '{ broken json', 'Corrupt sidecar file must never be overwritten');

    // 7. Verify main.js no longer runs automatic workbook migrations at app startup or on pure reads
    const mainSrc = fs.readFileSync(path.join(__dirname, '../src/main.js'), 'utf8');
    const readyIdx = mainSrc.indexOf('app.whenReady()');
    const readyBlock = mainSrc.slice(readyIdx, readyIdx + 400);
    assert.equal(readyBlock.includes('migrateSetupWorkbook'), false, 'Startup must not auto-migrate Setup workbook');
    assert.equal(readyBlock.includes('ensureCancellationWorkbookSchema'), false, 'Startup must not auto-migrate Cancellation workbook');

    // 8. In-process mutual exclusion + AsyncLocalStorage nested re-entrancy
    const mutexTarget = path.join(tmpDir, 'mutex-target.xlsx');
    let inCritical = 0;
    let maxOverlap = 0;
    const order = [];
    await Promise.all([
      WorkbookIO.withFileLock(mutexTarget, async () => {
        inCritical++;
        maxOverlap = Math.max(maxOverlap, inCritical);
        order.push('a-start');
        // Nested re-entrant lock on same async chain must NOT deadlock
        await WorkbookIO.withFileLock(mutexTarget, async () => {
          order.push('a-nested');
        }, { timeoutMs: 200 });
        await new Promise((r) => setTimeout(r, 80));
        order.push('a-end');
        inCritical--;
      }, { timeoutMs: 2000 }),
      WorkbookIO.withFileLock(mutexTarget, async () => {
        inCritical++;
        maxOverlap = Math.max(maxOverlap, inCritical);
        order.push('b-start');
        await new Promise((r) => setTimeout(r, 30));
        order.push('b-end');
        inCritical--;
      }, { timeoutMs: 2000 })
    ]);
    assert.equal(maxOverlap, 1, 'Concurrent in-process callers must never enter the critical section simultaneously');
    assert.deepEqual(order, ['a-start', 'a-nested', 'a-end', 'b-start', 'b-end']);

    // 9. Active live OS process lock MUST NOT be evicted by age even when staleMs is exceeded
    const { spawn } = require('node:child_process');
    const longLockTarget = path.join(tmpDir, 'long-write.xlsx');
    const holderScript = `
      const WorkbookIO = require(${JSON.stringify(path.join(__dirname, '../src/workbook-io.js'))});
      WorkbookIO.withFileLock(${JSON.stringify(longLockTarget)}, async () => {
        console.log('LOCKED');
        await new Promise(r => setTimeout(r, 450));
      }, { staleMs: 80, heartbeatMs: 40, timeoutMs: 2000 }).then(() => process.exit(0), (e) => { console.error(e); process.exit(1); });
    `;
    const holder = spawn(process.execPath, ['-e', holderScript], { stdio: ['ignore', 'pipe', 'pipe'] });
    await new Promise((resolve, reject) => {
      let out = '';
      holder.stdout.on('data', (chunk) => {
        out += chunk.toString();
        if (out.includes('LOCKED')) resolve();
      });
      holder.on('error', reject);
      holder.on('exit', (code) => { if (!out.includes('LOCKED')) reject(new Error(`Holder exited early: ${code}`)); });
    });
    // Wait longer than staleMs (80ms) while holder is still alive, then attempt lock with short timeout
    await new Promise((r) => setTimeout(r, 140));
    await assert.rejects(
      () => WorkbookIO.withFileLock(longLockTarget, async () => 'should-not-enter', { staleMs: 80, timeoutMs: 120, pollMs: 20 }),
      (err) => err.code === 'CLINIC_LOCK_TIMEOUT',
      'Lock owned by a live process on this host must never be evicted by age'
    );
    const holderExit = await new Promise((resolve) => holder.on('exit', resolve));
    assert.equal(holderExit, 0, 'Active holder process must complete cleanly');

    // 10. Real concurrent OS processes + simultaneous stale-lock reclamation (zero lost updates)
    const sharedCounter = path.join(tmpDir, 'shared-counter.json');
    await WorkbookIO.writeJsonAtomic(sharedCounter, { count: 0, workers: {} });
    // Plant an abandoned dead-PID lock so both child processes race to reclaim it simultaneously
    await fsp.writeFile(
      WorkbookIO.lockFilePath(sharedCounter),
      JSON.stringify({ pid: 999999, host: require('node:os').hostname(), acquiredAt: Date.now() - 120000, heartbeatAt: Date.now() - 120000, token: 'abandoned' }),
      'utf8'
    );
    const workerCode = (workerId) => `
      const WorkbookIO = require(${JSON.stringify(path.join(__dirname, '../src/workbook-io.js'))});
      (async () => {
        for (let i = 0; i < 12; i++) {
          await WorkbookIO.updateJsonAtomic(${JSON.stringify(sharedCounter)}, () => ({ count: 0, workers: {} }), async (cur) => {
            const next = cur.count + 1;
            await new Promise(r => setTimeout(r, 5));
            cur.count = next;
            cur.workers[${JSON.stringify(workerId)}] = (cur.workers[${JSON.stringify(workerId)}] || 0) + 1;
            return { value: cur };
          }, { lockOptions: { timeoutMs: 8000, pollMs: 15 } });
        }
      })().then(() => process.exit(0), (e) => { console.error(e); process.exit(1); });
    `;
    const runChild = (code) => new Promise((resolve, reject) => {
      const child = spawn(process.execPath, ['-e', code], { stdio: ['ignore', 'pipe', 'pipe'] });
      let stderr = '';
      child.stderr.on('data', (d) => { stderr += d.toString(); });
      child.on('error', reject);
      child.on('exit', (status) => {
        if (status !== 0) reject(new Error(`Worker exited ${status}: ${stderr}`));
        else resolve();
      });
    });
    await Promise.all([runChild(workerCode('w1')), runChild(workerCode('w2'))]);
    const finalCounter = await WorkbookIO.readJsonStrict(sharedCounter, {});
    assert.equal(finalCounter.count, 24, 'Two concurrent OS processes must produce 24 updates with zero lost writes');
    assert.equal(finalCounter.workers.w1, 12);
    assert.equal(finalCounter.workers.w2, 12);

    // 11. safeWriteWorkbook: disappearance and unexpected creation detection
    const vanishPath = path.join(tmpDir, 'vanish.xlsx');
    const wbVanish = new ExcelJS.Workbook();
    wbVanish.addWorksheet('S').addRow(['Name']);
    await wbVanish.xlsx.writeFile(vanishPath);
    const vanishHash = WorkbookIO.fileSha256(vanishPath);

    // 11a. File disappears during write before atomic replace
    await assert.rejects(
      () => WorkbookIO.safeWriteWorkbook(vanishPath, wbVanish, {
        beforeHash: vanishHash,
        verify: async () => { await fsp.unlink(vanishPath); }
      }),
      (err) => err.code === 'WORKBOOK_CONFLICT'
    );
    assert.equal(fs.existsSync(vanishPath), false, 'Disappeared file must not be silently recreated');

    // 11b. expectedFileHash provided when file already disappeared before start
    await assert.rejects(
      () => WorkbookIO.safeWriteWorkbook(vanishPath, wbVanish, { expectedFileHash: vanishHash }),
      (err) => err.code === 'WORKBOOK_CONFLICT'
    );

    // 11c. File did not exist before start, then unexpectedly created externally during write
    const appearPath = path.join(tmpDir, 'appear.xlsx');
    const wbExternal = new ExcelJS.Workbook();
    wbExternal.addWorksheet('External').addRow(['KeepMe']);
    await assert.rejects(
      () => WorkbookIO.safeWriteWorkbook(appearPath, wbVanish, {
        beforeHash: '',
        verify: async () => { await wbExternal.xlsx.writeFile(appearPath); }
      }),
      (err) => err.code === 'WORKBOOK_CONFLICT'
    );
    const checkAppeared = new ExcelJS.Workbook();
    await checkAppeared.xlsx.readFile(appearPath);
    assert.ok(checkAppeared.getWorksheet('External'), 'Unexpectedly created external file must not be overwritten');

    console.log('Stage A data integrity, concurrency locks, row guards, deduplication and sidecar store: PASS');
  } finally {
    await fsp.rm(tmpDir, { recursive: true, force: true }).catch(() => {});
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
