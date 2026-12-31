'use strict';

const fs = require('fs');
const fsp = fs.promises;
const path = require('path');
const os = require('os');
const crypto = require('crypto');
const ExcelJS = require('exceljs');
const ClinicDates = require('./us-dates');

const activeInProcessLocks = new Set();

function normalizeText(v) {
  return String(v ?? '').toLowerCase().replace(/\s+/g, ' ').replace(/[“”]/g, '"').trim();
}

function normalizePhone(v) {
  const digits = String(v ?? '').replace(/\D/g, '');
  return digits.length >= 7 ? digits : '';
}

function normalizeEmail(v) {
  const s = String(v ?? '').trim().toLowerCase();
  return s.includes('@') ? s : '';
}

function normalizeDateKey(v) {
  if (!v) return '';
  const iso = ClinicDates.toISODate(v);
  if (iso) return iso;
  const s = String(v).trim();
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : s;
}

function fileSha256(filePath) {
  if (!filePath || !fs.existsSync(filePath)) return '';
  return crypto.createHash('sha256').update(fs.readFileSync(filePath)).digest('hex');
}

function isProcessAlive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return err && err.code === 'EPERM';
  }
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function lockFilePath(targetPath) {
  const resolved = path.resolve(targetPath);
  return path.join(path.dirname(resolved), `.${path.basename(resolved)}.clinic.lock`);
}

async function tryClearStaleLock(lockPath, staleMs) {
  try {
    const raw = await fsp.readFile(lockPath, 'utf8');
    let meta = null;
    try { meta = JSON.parse(raw); } catch { meta = null; }
    const stat = await fsp.stat(lockPath);
    const age = Date.now() - (meta && Number.isFinite(meta.acquiredAt) ? meta.acquiredAt : stat.mtimeMs);
    const sameHostDeadPid = meta && meta.host === os.hostname() && Number.isInteger(meta.pid) && !isProcessAlive(meta.pid);
    if (sameHostDeadPid || age > staleMs) {
      await fsp.unlink(lockPath).catch(() => {});
      return true;
    }
  } catch (err) {
    if (err && err.code === 'ENOENT') return true;
  }
  return false;
}

async function withFileLock(targetPath, fn, options = {}) {
  const resolved = path.resolve(targetPath);
  if (activeInProcessLocks.has(resolved)) {
    return fn();
  }
  const timeoutMs = options.timeoutMs ?? 4000;
  const staleMs = options.staleMs ?? 60000;
  const pollMs = options.pollMs ?? 50;
  const lockPath = lockFilePath(resolved);
  const token = crypto.randomUUID();
  const payload = JSON.stringify({
    pid: process.pid,
    host: os.hostname(),
    acquiredAt: Date.now(),
    token
  });

  await fsp.mkdir(path.dirname(resolved), { recursive: true });
  const deadline = Date.now() + timeoutMs;
  let acquired = false;

  while (!acquired) {
    try {
      const handle = await fsp.open(lockPath, 'wx');
      try {
        await handle.writeFile(payload, 'utf8');
      } finally {
        await handle.close();
      }
      acquired = true;
    } catch (err) {
      if (!err || err.code !== 'EEXIST') throw err;
      const cleared = await tryClearStaleLock(lockPath, staleMs);
      if (cleared) continue;
      if (Date.now() >= deadline) {
        const lockErr = new Error('Another Clinic Tools session is currently saving this file. Wait a moment and try again.');
        lockErr.code = 'CLINIC_LOCK_TIMEOUT';
        throw lockErr;
      }
      await sleep(pollMs);
    }
  }

  activeInProcessLocks.add(resolved);
  try {
    return await fn();
  } finally {
    activeInProcessLocks.delete(resolved);
    try {
      const current = await fsp.readFile(lockPath, 'utf8');
      if (current.includes(token)) {
        await fsp.unlink(lockPath).catch(() => {});
      }
    } catch {
      // Lock already removed.
    }
  }
}

function makeConflictError(message, code = 'WORKBOOK_CONFLICT') {
  const err = new Error(message);
  err.code = code;
  return err;
}

function isLockOrPermissionError(err) {
  return !!(err && (err.code === 'EBUSY' || err.code === 'EPERM' || err.code === 'EACCES'));
}

async function replaceFileAtomically(tempPath, targetPath, label = 'Excel workbook') {
  try {
    await fsp.rename(tempPath, targetPath);
  } catch (err) {
    if (isLockOrPermissionError(err)) {
      const busy = new Error(`The ${label} appears to be open in Excel or locked. Close it and try again.`);
      busy.code = err.code;
      throw busy;
    }
    throw err;
  }
}

async function safeWriteWorkbook(filePath, wb, options = {}) {
  const {
    backupFn = null,
    expectedFileHash = '',
    beforeHash = undefined,
    label = 'Excel workbook',
    verify = null
  } = options;

  return withFileLock(filePath, async () => {
    const existsBefore = fs.existsSync(filePath);
    const currentHash = existsBefore ? fileSha256(filePath) : '';

    if (expectedFileHash && existsBefore && currentHash !== expectedFileHash) {
      throw makeConflictError(`The ${label} was modified externally or in another window since it was loaded. Refresh and review before saving.`);
    }
    if (beforeHash !== undefined && existsBefore && currentHash !== beforeHash) {
      throw makeConflictError(`The ${label} changed on disk while preparing this update. Reload and try again.`);
    }

    await fsp.mkdir(path.dirname(filePath), { recursive: true });
    const tempPath = path.join(
      path.dirname(filePath),
      `.${path.basename(filePath)}.${process.pid}.${crypto.randomUUID()}.tmp.xlsx`
    );

    try {
      await wb.xlsx.writeFile(tempPath);
      const stat = await fsp.stat(tempPath);
      if (!stat || stat.size < 100) {
        throw new Error(`The temporary ${label} file was empty or incomplete. The original file was left unchanged.`);
      }
      const checkWb = new ExcelJS.Workbook();
      await checkWb.xlsx.readFile(tempPath);
      if (!checkWb.worksheets.length) {
        throw new Error(`Verification of the updated ${label} failed (no worksheets found). The original file was left unchanged.`);
      }
      if (typeof verify === 'function') {
        await verify(checkWb);
      }

      if (beforeHash !== undefined && fs.existsSync(filePath)) {
        const latestHash = fileSha256(filePath);
        if (latestHash !== beforeHash) {
          throw makeConflictError(`The ${label} was modified externally before saving completed. Your original file was not overwritten.`);
        }
      }

      if (typeof backupFn === 'function' && existsBefore) {
        await backupFn(filePath);
      }

      await replaceFileAtomically(tempPath, filePath, label);
      return { fileHash: fileSha256(filePath) };
    } catch (err) {
      if (isLockOrPermissionError(err) && !String(err.message || '').includes('appears to be open')) {
        const busy = new Error(`The ${label} appears to be open in Excel or locked. Close it and try again.`);
        busy.code = err.code;
        throw busy;
      }
      throw err;
    } finally {
      await fsp.unlink(tempPath).catch(() => {});
    }
  });
}

async function readJsonStrict(filePath, fallback) {
  let raw;
  try {
    raw = await fsp.readFile(filePath, 'utf8');
  } catch (err) {
    if (err && err.code === 'ENOENT') {
      return typeof fallback === 'function' ? fallback() : fallback;
    }
    throw new Error(`Unable to read ${path.basename(filePath)}: ${err.message || err}`);
  }
  try {
    return JSON.parse(raw);
  } catch (err) {
    const parseErr = new Error(`${path.basename(filePath)} could not be parsed as valid JSON (${err.message || err}). The existing file was preserved without overwriting.`);
    parseErr.code = 'JSON_CORRUPT';
    throw parseErr;
  }
}

function readJsonStrictSync(filePath, fallback) {
  let raw;
  try {
    raw = fs.readFileSync(filePath, 'utf8');
  } catch (err) {
    if (err && err.code === 'ENOENT') {
      return typeof fallback === 'function' ? fallback() : fallback;
    }
    throw new Error(`Unable to read ${path.basename(filePath)}: ${err.message || err}`);
  }
  try {
    return JSON.parse(raw);
  } catch (err) {
    const parseErr = new Error(`${path.basename(filePath)} could not be parsed as valid JSON (${err.message || err}). The existing file was preserved without overwriting.`);
    parseErr.code = 'JSON_CORRUPT';
    throw parseErr;
  }
}

async function writeJsonAtomic(filePath, payload, options = {}) {
  const { backupDir = '', backupPrefix = '', label = path.basename(filePath) } = options;
  return withFileLock(filePath, async () => {
    await fsp.mkdir(path.dirname(filePath), { recursive: true });
    const text = JSON.stringify(payload, null, 2);
    const tempPath = path.join(
      path.dirname(filePath),
      `.${path.basename(filePath)}.${process.pid}.${crypto.randomUUID()}.tmp`
    );
    try {
      await fsp.writeFile(tempPath, text, 'utf8');
      JSON.parse(await fsp.readFile(tempPath, 'utf8'));
      if (backupDir && fs.existsSync(filePath)) {
        await fsp.mkdir(backupDir, { recursive: true });
        const stamp = new Date().toISOString().replace(/[-:T.Z]/g, '').slice(0, 17);
        const prefix = backupPrefix || path.basename(filePath, path.extname(filePath));
        await fsp.copyFile(filePath, path.join(backupDir, `${prefix}_${stamp}_${crypto.randomBytes(3).toString('hex')}.json`));
      }
      await replaceFileAtomically(tempPath, filePath, label);
    } finally {
      await fsp.unlink(tempPath).catch(() => {});
    }
  });
}

function computeRecordHash(record) {
  const canonical = {};
  const keys = Object.keys(record || {}).filter((k) => !k.startsWith('_')).sort();
  for (const k of keys) {
    const val = record[k];
    canonical[k] = val && typeof val === 'object' ? JSON.stringify(val) : String(val ?? '').trim();
  }
  return crypto.createHash('sha256').update(JSON.stringify(canonical)).digest('hex');
}

function normalizeGuard(rawGuard, data) {
  if (rawGuard && typeof rawGuard === 'object') return rawGuard;
  if (data && typeof data === 'object' && data._guard && typeof data._guard === 'object') return data._guard;
  return null;
}

function assertExpectedRow({ rowNumber, currentRecord, currentFileHash, guard, entityLabel = 'record' }) {
  if (!currentRecord) {
    throw new Error(`${entityLabel} row ${rowNumber} was not found.`);
  }
  if (!guard || typeof guard !== 'object') return;

  if (guard.expectedRecordHash && currentRecord._recordHash && guard.expectedRecordHash !== currentRecord._recordHash) {
    throw makeConflictError(
      `This ${entityLabel} (row ${rowNumber}) changed or moved in Excel since it was loaded. Refresh and try again.`,
      'ROW_CONFLICT'
    );
  }

  if (guard.expectedIdentity && currentRecord._identity && typeof guard.expectedIdentity === 'object') {
    for (const [key, expectedVal] of Object.entries(guard.expectedIdentity)) {
      const exp = normalizeText(expectedVal);
      const cur = normalizeText(currentRecord._identity[key]);
      if (exp !== cur) {
        throw makeConflictError(
          `Row ${rowNumber} no longer matches the expected ${entityLabel}. The Excel file may have been edited or reordered. Refresh and try again.`,
          'ROW_CONFLICT'
        );
      }
    }
  }

  if (guard.expectedFileHash && currentFileHash && guard.expectedFileHash !== currentFileHash) {
    throw makeConflictError(
      `The ${entityLabel} Excel workbook was modified externally or in another session since it was loaded. Refresh and review before saving.`,
      'WORKBOOK_CONFLICT'
    );
  }
}

/**
 * Conservative patient duplicate check.
 * - Never matches different names.
 * - Never matches when one side has a DOB and the other does not.
 * - When both DOBs are missing, requires corroborating secondary data
 *   (phone, email, or contactDate + parentName/examDate) rather than name alone.
 */
function isSafeDuplicatePatient(existing, incoming) {
  const nameA = normalizeText(existing && existing.patientName);
  const nameB = normalizeText(incoming && incoming.patientName);
  if (!nameA || !nameB || nameA !== nameB) return false;

  const dobA = normalizeDateKey(existing && existing.dob);
  const dobB = normalizeDateKey(incoming && incoming.dob);
  if (dobA || dobB) {
    return !!dobA && !!dobB && dobA === dobB;
  }

  // Both DOBs are absent: require corroborating non-empty secondary identifiers.
  const phoneA = normalizePhone(existing && existing.phone);
  const phoneB = normalizePhone(incoming && incoming.phone);
  if (phoneA && phoneB && phoneA === phoneB) return true;

  const emailA = normalizeEmail(existing && existing.email);
  const emailB = normalizeEmail(incoming && incoming.email);
  if (emailA && emailB && emailA === emailB) return true;

  const dateA = normalizeDateKey(existing && (existing.initialContactDate || existing.date));
  const dateB = normalizeDateKey(incoming && (incoming.initialContactDate || incoming.date));
  const parentA = normalizeText(existing && existing.parentName);
  const parentB = normalizeText(incoming && incoming.parentName);
  if (dateA && dateB && dateA === dateB && parentA && parentB && parentA === parentB) return true;

  const examA = normalizeDateKey(existing && (existing.examDate || existing.examScheduled));
  const examB = normalizeDateKey(incoming && (incoming.examDate || incoming.examScheduled));
  if (dateA && dateB && dateA === dateB && examA && examB && examA === examB) return true;

  return false;
}

/**
 * Conservative duplicate check for Payment Tracking rows (no DOB column).
 * Requires matching name AND matching non-empty Initial Contact Date
 * (or matching non-empty Exam Scheduled + Exam Type + Age when contact date is missing on both).
 */
function isSafePaymentDuplicate(existing, incoming) {
  const nameA = normalizeText(existing && existing.patientName);
  const nameB = normalizeText(incoming && incoming.patientName);
  if (!nameA || !nameB || nameA !== nameB) return false;

  const dateA = normalizeDateKey(existing && existing.initialContactDate);
  const dateB = normalizeDateKey(incoming && incoming.initialContactDate);
  if (dateA || dateB) {
    return !!dateA && !!dateB && dateA === dateB;
  }

  const examA = normalizeDateKey(existing && existing.examScheduled);
  const examB = normalizeDateKey(incoming && incoming.examScheduled);
  const typeA = normalizeText(existing && existing.examType);
  const typeB = normalizeText(incoming && incoming.examType);
  const ageA = normalizeText(existing && existing.age);
  const ageB = normalizeText(incoming && incoming.age);
  return !!(examA && examB && examA === examB && typeA && typeB && typeA === typeB && ageA && ageB && ageA === ageB);
}

/**
 * Verifies an explicit referral row or finds a unique unambiguous active referral match.
 * Never modifies a mismatched explicit row and never guesses among multiple candidates.
 */
function findMatchingReferral(records, criteria = {}) {
  const explicitRow = Number(criteria._referralRow || criteria.referralRow || 0);
  const expectedName = normalizeText(criteria._referralExpectedName || criteria.expectedName || criteria.patientName);
  const expectedDob = normalizeDateKey(criteria._referralExpectedDob || criteria.expectedDob || criteria.dob);
  const expectedDate = normalizeDateKey(criteria._referralExpectedDate || criteria.expectedDate);

  if (Number.isInteger(explicitRow) && explicitRow >= 2) {
    const rec = records.find((r) => r._row === explicitRow);
    if (!rec) {
      return { matched: null, conflict: true, ambiguous: false, reason: 'explicit-row-missing' };
    }
    const recName = normalizeText(rec['Patient Name']);
    const recDob = normalizeDateKey(rec['DOB']);
    const recDate = normalizeDateKey(rec['Date']);
    if (expectedName && recName !== expectedName) {
      return { matched: null, conflict: true, ambiguous: false, reason: 'explicit-row-name-mismatch' };
    }
    if (criteria._referralExpectedDob !== undefined && expectedDob !== recDob) {
      return { matched: null, conflict: true, ambiguous: false, reason: 'explicit-row-dob-mismatch' };
    }
    if (expectedDob && recDob && expectedDob !== recDob) {
      return { matched: null, conflict: true, ambiguous: false, reason: 'explicit-row-dob-mismatch' };
    }
    if (expectedDate && recDate && expectedDate !== recDate) {
      return { matched: null, conflict: true, ambiguous: false, reason: 'explicit-row-date-mismatch' };
    }
    return { matched: rec, conflict: false, ambiguous: false, reason: 'explicit-row-verified' };
  }

  const targetName = normalizeText(criteria.patientName);
  if (!targetName) {
    return { matched: null, conflict: false, ambiguous: false, reason: 'missing-name' };
  }

  const active = records.filter((rec) => !['Scheduled', 'Not booked'].includes(rec._status));
  const candidates = active.filter((rec) => isSafeDuplicatePatient(
    {
      patientName: rec['Patient Name'],
      dob: rec['DOB'],
      phone: rec['Phone'],
      email: rec['Email'],
      parentName: rec['Parent Name'],
      date: rec['Date']
    },
    {
      patientName: criteria.patientName,
      dob: criteria.dob,
      phone: criteria.phone,
      email: criteria.email,
      parentName: criteria.parentName,
      date: criteria.date
    }
  ));

  if (candidates.length === 1) {
    return { matched: candidates[0], conflict: false, ambiguous: false, reason: 'unique-match' };
  }
  if (candidates.length > 1) {
    return {
      matched: null,
      conflict: false,
      ambiguous: true,
      candidateRows: candidates.map((c) => c._row),
      reason: 'ambiguous-match'
    };
  }
  return { matched: null, conflict: false, ambiguous: false, reason: 'no-match' };
}

module.exports = {
  normalizeText,
  normalizePhone,
  normalizeEmail,
  normalizeDateKey,
  fileSha256,
  lockFilePath,
  withFileLock,
  safeWriteWorkbook,
  readJsonStrict,
  readJsonStrictSync,
  writeJsonAtomic,
  computeRecordHash,
  normalizeGuard,
  assertExpectedRow,
  isSafeDuplicatePatient,
  isSafePaymentDuplicate,
  findMatchingReferral
};
