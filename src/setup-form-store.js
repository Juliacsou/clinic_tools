'use strict';

const fs = require('fs');
const {
  normalizeText,
  normalizeDateKey,
  stripSensitivePaymentData,
  withFileLock,
  readJsonStrict,
  writeJsonAtomic
} = require('./workbook-io');

function setupFormSignature(rec = {}) {
  return [
    normalizeText(rec.patientName),
    normalizeDateKey(rec.dob),
    normalizeDateKey(rec.initialContactDate)
  ].join('|');
}

function validateStoreShape(store, filePath) {
  if (!store || typeof store !== 'object' || !Array.isArray(store.entries)) {
    const err = new Error(`Invalid format in ${filePath}: expected an object with an "entries" array. The existing file was preserved without overwriting.`);
    err.code = 'JSON_CORRUPT';
    throw err;
  }
  return store;
}

async function readSetupFormStore(filePath) {
  const store = await readJsonStrict(filePath, () => ({ entries: [] }));
  return validateStoreShape(store, filePath);
}

async function writeSetupFormStore(filePath, store, options = {}) {
  validateStoreShape(store, filePath);
  await writeJsonAtomic(filePath, store, {
    backupDir: options.backupDir || '',
    backupPrefix: 'initial-contact-data',
    label: 'Initial Contact sidecar store'
  });
}

function makeFormConflictError(message, code = 'SETUP_FORM_CONFLICT') {
  const err = new Error(message);
  err.code = code;
  return err;
}

function entryOwnsKey(entry, key) {
  if (!entry || !key) return false;
  if (entry.signature === key) return true;
  return Array.isArray(entry.aliases) && entry.aliases.includes(key);
}

function findCollisions(entries, keys, excludeIdx = -1) {
  const keySet = new Set((keys || []).filter(Boolean));
  if (!keySet.size) return [];
  const collisions = [];
  for (let i = 0; i < entries.length; i++) {
    if (i === excludeIdx) continue;
    const e = entries[i];
    if (!e) continue;
    for (const k of keySet) {
      if (entryOwnsKey(e, k)) {
        collisions.push({ index: i, key: k });
        break;
      }
    }
  }
  return collisions;
}

function findEntryIndex(entries, sig) {
  if (!sig || !sig.split('|')[0]) return -1;
  const exactMatches = [];
  for (let i = 0; i < entries.length; i++) {
    if (entries[i] && entries[i].signature === sig) exactMatches.push(i);
  }
  if (exactMatches.length === 1) return exactMatches[0];
  if (exactMatches.length > 1) return -2; // Ambiguous

  const aliasMatches = [];
  for (let i = 0; i < entries.length; i++) {
    const aliases = entries[i] && Array.isArray(entries[i].aliases) ? entries[i].aliases : [];
    if (aliases.includes(sig)) aliasMatches.push(i);
  }
  if (aliasMatches.length === 1) return aliasMatches[0];
  if (aliasMatches.length > 1) return -2; // Ambiguous
  return -1;
}

function lookupSetupFormInStore(store, rec) {
  if (!store || !Array.isArray(store.entries) || !rec) return null;
  const sig = setupFormSignature(rec);
  const idx = findEntryIndex(store.entries, sig);
  if (idx < 0) return null;
  return store.entries[idx].formData || null;
}

async function getSetupFormEntry(filePath, rec) {
  if (!rec) return null;
  const store = await readSetupFormStore(filePath);
  const sig = setupFormSignature(rec);
  const idx = findEntryIndex(store.entries, sig);
  if (idx === -2) {
    throw makeFormConflictError('Multiple historical Initial Contact form records match this patient signature. Review before editing.');
  }
  if (idx < 0) return null;
  return store.entries[idx].formData || null;
}

async function saveSetupFormEntry(filePath, rec, formData, options = {}) {
  if (!rec) throw new Error('New Patient Setup row was not found.');
  const sig = setupFormSignature(rec);
  if (!sig.split('|')[0]) {
    throw new Error('Patient Name is required to associate an Initial Contact form.');
  }
  return withFileLock(filePath, async () => {
    const store = await readSetupFormStore(filePath);
    const prevSig = options.previousSignature ? String(options.previousSignature) : '';
    const now = new Date().toISOString();

    const sigIdx = findEntryIndex(store.entries, sig);
    if (sigIdx === -2) {
      throw makeFormConflictError('Multiple historical Initial Contact form records match this patient signature. No record was overwritten.');
    }
    const prevIdx = (prevSig && prevSig !== sig) ? findEntryIndex(store.entries, prevSig) : -1;
    if (prevIdx === -2) {
      throw makeFormConflictError('Multiple historical Initial Contact form records match the previous patient signature. No record was overwritten.');
    }
    if (sigIdx >= 0 && prevIdx >= 0 && sigIdx !== prevIdx) {
      throw makeFormConflictError('Cannot save Initial Contact form: the updated patient signature collides with another existing patient record. No record was overwritten.');
    }

    const idx = sigIdx >= 0 ? sigIdx : prevIdx;
    const existing = idx >= 0 ? store.entries[idx] : null;
    const aliasSet = new Set(Array.isArray(existing?.aliases) ? existing.aliases : []);
    if (existing?.signature && existing.signature !== sig) aliasSet.add(existing.signature);
    if (prevSig && prevSig !== sig) aliasSet.add(prevSig);
    aliasSet.delete(sig);

    const candidateKeys = [sig, ...Array.from(aliasSet)];
    const collisions = findCollisions(store.entries, candidateKeys, idx);
    if (collisions.length) {
      throw makeFormConflictError('Cannot save Initial Contact form: patient signature or alias collides with another existing record. No record was overwritten.');
    }

    const entry = {
      ...(existing || {}),
      signature: sig,
      aliases: Array.from(aliasSet),
      patientName: rec.patientName || '',
      dob: rec.dob || '',
      initialContactDate: rec.initialContactDate || '',
      createdAt: existing?.createdAt || now,
      updatedAt: now,
      formData: stripSensitivePaymentData({ ...(formData || {}) })
    };

    if (idx >= 0) store.entries[idx] = entry;
    else store.entries.push(entry);

    await writeSetupFormStore(filePath, store, options);
    return { saved: true, signature: sig };
  });
}

function planRelink(store, oldSig, newSig) {
  if (!oldSig || !newSig || !oldSig.split('|')[0] || !newSig.split('|')[0] || oldSig === newSig) {
    return { action: 'noop' };
  }
  const oldIdx = findEntryIndex(store.entries, oldSig);
  if (oldIdx === -2) {
    throw makeFormConflictError('Multiple historical Initial Contact form records match the previous patient signature. Relink aborted without overwriting any record.');
  }
  if (oldIdx < 0) return { action: 'missing' };

  const conflictIdx = findEntryIndex(store.entries, newSig);
  if (conflictIdx === -2 || (conflictIdx >= 0 && conflictIdx !== oldIdx)) {
    throw makeFormConflictError('Cannot relink Initial Contact form: the new patient signature collides with another existing patient record. No record was overwritten.');
  }

  const entry = store.entries[oldIdx];
  const aliasSet = new Set(Array.isArray(entry.aliases) ? entry.aliases : []);
  if (entry.signature && entry.signature !== newSig) aliasSet.add(entry.signature);
  aliasSet.add(oldSig);
  aliasSet.delete(newSig);

  const collisions = findCollisions(store.entries, [newSig, ...Array.from(aliasSet)], oldIdx);
  if (collisions.length) {
    throw makeFormConflictError('Cannot relink Initial Contact form: an alias collides with another existing patient record. No record was overwritten.');
  }
  return { action: 'relink', oldIdx, entry, aliases: Array.from(aliasSet) };
}

async function assertRelinkSafe(filePath, oldRec, newRec) {
  const oldSig = setupFormSignature(oldRec);
  const newSig = setupFormSignature(newRec);
  if (!oldSig || !newSig || oldSig === newSig) return { ok: true, action: 'noop' };
  return withFileLock(filePath, async () => {
    if (!fs.existsSync(filePath)) return { ok: true, action: 'missing' };
    const store = await readSetupFormStore(filePath);
    const plan = planRelink(store, oldSig, newSig);
    return { ok: true, action: plan.action };
  });
}

async function relinkSetupFormEntry(filePath, oldRec, newRec, options = {}) {
  const oldSig = setupFormSignature(oldRec);
  const newSig = setupFormSignature(newRec);
  if (!oldSig || !newSig || oldSig === newSig) return { changed: false };
  return withFileLock(filePath, async () => {
    if (!fs.existsSync(filePath)) return { changed: false };
    const store = await readSetupFormStore(filePath);
    const plan = planRelink(store, oldSig, newSig);
    if (plan.action !== 'relink') return { changed: false };

    const nextFormData = plan.entry.formData && typeof plan.entry.formData === 'object'
      ? stripSensitivePaymentData({
        ...plan.entry.formData,
        ...(newRec.patientName ? { patientName: newRec.patientName } : {})
      })
      : plan.entry.formData;

    store.entries[plan.oldIdx] = {
      ...plan.entry,
      signature: newSig,
      aliases: plan.aliases,
      patientName: newRec.patientName || '',
      dob: newRec.dob || '',
      initialContactDate: newRec.initialContactDate || '',
      formData: nextFormData,
      updatedAt: new Date().toISOString()
    };

    await writeSetupFormStore(filePath, store, options);
    return { changed: true, oldSig, newSig };
  });
}

module.exports = {
  setupFormSignature,
  readSetupFormStore,
  writeSetupFormStore,
  lookupSetupFormInStore,
  getSetupFormEntry,
  saveSetupFormEntry,
  assertRelinkSafe,
  relinkSetupFormEntry
};
