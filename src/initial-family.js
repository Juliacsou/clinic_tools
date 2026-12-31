/* Initial Contact family intake: keep each child independent while sharing call metadata and copying initial contact defaults from the first patient. */
(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (root) root.InitialFamily = api;
})(typeof window !== 'undefined' ? window : null, function () {
  'use strict';
  // Truly shared call-level fields synchronized across all family members.
  const sharedFields = Object.freeze(['date', 'referralSource']);
  // Contact fields prefilled from the first patient when adding a new member, then edited independently per patient.
  const initialContactDefaults = Object.freeze(['parentName', 'phone', 'email']);
  // Keep appointments, concerns, diagnoses and payment card details per patient.
  const privateCardFields = Object.freeze(['cardType','cardNumber','cardExpiration','cardholderName','cardZip','cardCode']);
  function makeSibling(source, activeSource) {
    const src = source || {};
    const active = activeSource || src;
    const entry = { scriptVariant: active.scriptVariant || 'standard' };
    for (const key of sharedFields) entry[key] = src[key] || '';
    for (const key of initialContactDefaults) entry[key] = src[key] || '';
    return entry;
  }
  function syncShared(patients, source) {
    const src = source || {};
    return patients.map(patient => {
      const result = { ...patient };
      for (const key of sharedFields) result[key] = src[key] || '';
      return result;
    });
  }
  function collectNames(patients) {
    if (!Array.isArray(patients) || patients.length < 1) throw new Error('Add at least one patient.');
    if (patients.length > 8) throw new Error('A family can have at most eight patients in one intake.');
    const keys = new Set();
    for (let i = 0; i < patients.length; i++) {
      const p = patients[i] || {};
      const name = String(p.patientName || '').trim();
      if (!name) throw new Error(`Enter the name for patient ${i + 1}.`);
      const key = `${name.toLowerCase().replace(/\s+/g, ' ')}|${String(p.dob || '').trim()}`;
      if (keys.has(key)) throw new Error(`The patient ${name} was added more than once.`);
      keys.add(key);
    }
  }
  return { sharedFields, initialContactDefaults, privateCardFields, makeSibling, syncShared, collectNames };
});
