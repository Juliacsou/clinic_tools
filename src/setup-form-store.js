'use strict';

const fs = require('fs');
const {
  normalizeText,
  normalizeDateKey,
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

function findEntryIndex(entries, sig) {
  if (!sig) return -1;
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

async function getSetupFormEntry(filePath, rec) {
  if (!rec) return null;
  const store = await readSetupFormStore(filePath);
  const sig = setupFormSignature(rec);
  const idx = findEntryIndex(store.entries, sig);
  if (idx < 0) return null;
  return store.entries[idx].formData || null;
}

async function saveSetupFormEntry(filePath, rec, formData, options = {}) {
  if (!rec) throw new Error('New Patient Setup row was not found.');
  return withFileLock(filePath, async () => {
    const store = await readSetupFormStore(filePath);
    const sig = setupFormSignature(rec);
    const prevSig = options.previousSignature ? String(options.previousSignature) : '';
    const now = new Date().toISOString();

    let idx = findEntryIndex(store.entries, sig);
    if (idx === -2) {
      throw new Error('Multiple historical Initial Contact form records match this patient signature. No record was overwritten.');
    }
    if (idx === -1 && prevSig && prevSig !== sig) {
      const prevIdx = findEntryIndex(store.entries, prevSig);
      if (prevIdx >= 0) idx = prevIdx;
    }

    const existing = idx >= 0 ? store.entries[idx] : null;
    const aliasSet = new Set(Array.isArray(existing?.aliases) ? existing.aliases : []);
    if (existing?.signature && existing.signature !== sig) aliasSet.add(existing.signature);
    if (prevSig && prevSig !== sig) aliasSet.add(prevSig);
    aliasSet.delete(sig);

    const entry = {
      ...(existing || {}),
      signature: sig,
      aliases: Array.from(aliasSet),
      patientName: rec.patientName || '',
      dob: rec.dob || '',
      initialContactDate: rec.initialContactDate || '',
      createdAt: existing?.createdAt || now,
      updatedAt: now,
      formData: { ...(formData || {}) }
    };

    if (idx >= 0) store.entries[idx] = entry;
    else store.entries.push(entry);

    await writeSetupFormStore(filePath, store, options);
    return { saved: true, signature: sig };
  });
}

async function relinkSetupFormEntry(filePath, oldRec, newRec, options = {}) {
  const oldSig = setupFormSignature(oldRec);
  const newSig = setupFormSignature(newRec);
  if (!oldSig || !newSig || oldSig === newSig) return { changed: false };
  return withFileLock(filePath, async () => {
    if (!fs.existsSync(filePath)) return { changed: false };
    const store = await readSetupFormStore(filePath);
    const oldIdx = findEntryIndex(store.entries, oldSig);
    if (oldIdx < 0) return { changed: false };

    const conflictIdx = findEntryIndex(store.entries, newSig);
    if (conflictIdx >= 0 && conflictIdx !== oldIdx) {
      return { changed: false, conflict: true };
    }
    if (conflictIdx === -2) {
      return { changed: false, conflict: true };
    }

    const entry = store.entries[oldIdx];
    const aliasSet = new Set(Array.isArray(entry.aliases) ? entry.aliases : []);
    if (entry.signature && entry.signature !== newSig) aliasSet.add(entry.signature);
    aliasSet.add(oldSig);
    aliasSet.delete(newSig);

    store.entries[oldIdx] = {
      ...entry,
      signature: newSig,
      aliases: Array.from(aliasSet),
      patientName: newRec.patientName || '',
      dob: newRec.dob || '',
      initialContactDate: newRec.initialContactDate || '',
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
  getSetupFormEntry,
  saveSetupFormEntry,
  relinkSetupFormEntry
};
