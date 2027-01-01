'use strict';

const fs = require('fs');
const fsp = fs.promises;
const path = require('path');

// Canonical list of every workbook settings JSON stored inside dataDir().
// Used by data-directory.js so copying a data folder rebases internal paths
// while leaving external clinic workbook paths untouched.
const WORKBOOK_SETTINGS_FILES = [
  'referrals/settings.json',
  'new-patient-setup/setup-settings.json',
  'new-patient-setup/incomplete-settings.json',
  'initial-contact/settings.json',
  'exam-cancellations/settings.json',
  'waitlist/settings.json',
  'waitlist/openings-settings.json',
  'weekly-reports/settings.json',
  'monthly-reports/settings.json'
];

const REFERRAL_BASE_COUNT = 18;
const OPENINGS_HEADERS = ['Dr', 'Appointment Type', 'Date', 'Time'];

function readWorkbookSetting(settingsPath) {
  try {
    const parsed = JSON.parse(fs.readFileSync(settingsPath, 'utf8'));
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch {
    return null;
  }
}

async function writeWorkbookSetting(settingsPath, payload) {
  await fsp.mkdir(path.dirname(settingsPath), { recursive: true });
  const tmp = `${settingsPath}.tmp-${process.pid}-${Date.now()}`;
  try {
    await fsp.writeFile(tmp, JSON.stringify(payload, null, 2), 'utf8');
    await fsp.rename(tmp, settingsPath);
  } catch (err) {
    await fsp.unlink(tmp).catch(() => {});
    throw err;
  }
}

async function clearWorkbookSetting(settingsPath) {
  try {
    await fsp.unlink(settingsPath);
  } catch (err) {
    if (err && err.code !== 'ENOENT') throw err;
  }
}

function resolveWorkbookPath(settingsPath, defaultPath) {
  const setting = readWorkbookSetting(settingsPath);
  const custom = setting && typeof setting.workbookPath === 'string' ? setting.workbookPath.trim() : '';
  if (custom) {
    return {
      workbookPath: custom,
      configured: true,
      usingDefault: path.resolve(custom) === path.resolve(defaultPath),
      missingWorkbook: !fs.existsSync(custom)
    };
  }
  return {
    workbookPath: defaultPath,
    configured: false,
    usingDefault: true,
    missingWorkbook: !fs.existsSync(defaultPath)
  };
}

function cleanHeader(v) {
  if (v && typeof v === 'object') {
    if (typeof v.text === 'string') v = v.text;
    else if (Array.isArray(v.richText)) v = v.richText.map((x) => x.text || '').join('');
    else if (v.result !== undefined && v.result !== null) v = v.result;
  }
  return String(v ?? '').trim();
}

function validateReferralHeaders(rowHeaders, expectedHeaders) {
  const missing = [];
  const mismatched = [];
  let matched = 0;
  const cleaned = (rowHeaders || []).map(cleanHeader);
  const presentSet = new Set(cleaned.filter(Boolean));
  for (let i = 0; i < expectedHeaders.length; i++) {
    const expected = expectedHeaders[i];
    if (i < REFERRAL_BASE_COUNT) {
      const actual = cleaned[i] || '';
      if (actual === expected) {
        matched++;
      } else {
        missing.push(expected);
      }
    } else if (presentSet.has(expected)) {
      matched++;
    }
  }
  return {
    ok: missing.length === 0 && mismatched.length === 0,
    matched,
    total: expectedHeaders.length,
    required: REFERRAL_BASE_COUNT,
    missing,
    mismatched
  };
}

function validateHeaderSet(rowHeaders, allLabels, optionalLabels = []) {
  const optional = new Set(optionalLabels);
  const present = new Set(rowHeaders.map(cleanHeader).filter(Boolean));
  const required = allLabels.filter((h) => !optional.has(h));
  const missing = required.filter((h) => !present.has(h));
  const matched = allLabels.filter((h) => present.has(h)).length;
  return {
    ok: missing.length === 0,
    matched,
    total: allLabels.length,
    required: required.length,
    missing
  };
}

const SETUP_OPTIONAL_HEADERS = Object.freeze([
  'Scheduled On',
  'Amblyopia/Strabismus',
  'First Name',
  'Last Name',
  'Birth Sex',
  'Exam Doctor',
  'Vision Therapist',
  'PC Type / Request',
  'Scheduling Notes',
  'Created By',
  'Created At',
  'Add Patient Crystal By',
  'Add Patient Crystal At',
  'Schedule Patient Crystal By',
  'Schedule Patient Crystal At',
  'Send Initial Email By',
  'Send Initial Email At'
]);

function validateSetupHeaders(rowHeaders, allLabels, optionalLabels = SETUP_OPTIONAL_HEADERS) {
  return validateHeaderSet(rowHeaders, allLabels, optionalLabels);
}

function validateIncompleteHeaders(rowHeaders, allLabels, optionalLabels = ['Amblyopia/Strabismus']) {
  return validateHeaderSet(rowHeaders, allLabels, optionalLabels);
}

function validateOpeningsHeaders(rowHeaders) {
  const missing = [];
  let matched = 0;
  for (let i = 0; i < OPENINGS_HEADERS.length; i++) {
    const expected = OPENINGS_HEADERS[i];
    const actual = cleanHeader(rowHeaders[i]);
    if (actual.toLowerCase() === expected.toLowerCase()) {
      matched++;
    } else {
      missing.push(expected);
    }
  }
  return {
    ok: missing.length === 0,
    matched,
    total: OPENINGS_HEADERS.length,
    required: OPENINGS_HEADERS.length,
    missing
  };
}

module.exports = {
  WORKBOOK_SETTINGS_FILES,
  REFERRAL_BASE_COUNT,
  OPENINGS_HEADERS,
  readWorkbookSetting,
  writeWorkbookSetting,
  clearWorkbookSetting,
  resolveWorkbookPath,
  cleanHeader,
  validateReferralHeaders,
  validateSetupHeaders,
  validateIncompleteHeaders,
  validateOpeningsHeaders
};
