'use strict';

const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const vm = require('node:vm');
const zlib = require('node:zlib');
const { PDFDocument } = require('pdf-lib');

const InitialFamily = require('../src/initial-family');
const ClinicDates = require('../src/us-dates');
const { createClinicPaths } = require('../src/main/paths');
const { registerSetupBackend } = require('../src/main/setup-backend');
const { registerIncompleteBackend } = require('../src/main/incomplete-backend');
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

function decodeHtmlEntities(str) {
  return String(str || '')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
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

/**
 * Lightweight HTML-backed DOM stub for renderInitialForm that parses every input, select,
 * textarea, and family tab from appEl.innerHTML so clicking tabs, adding/removing siblings,
 * clearing fields, and submitting run the exact production renderer logic.
 */
function createHtmlBackedInitialDom() {
  let byId = new Map();
  let byName = new Map();
  let allNamedControls = [];
  let familyTabs = [];
  let scriptButtons = [];
  let renderedSlots = {};
  let rawHtml = '';

  function makeEl(attrs = {}) {
    const listeners = {};
    return {
      tag: attrs.tag || 'div',
      type: attrs.type || '',
      id: attrs.id || '',
      name: attrs.name || '',
      value: attrs.value ?? '',
      checked: !!attrs.checked,
      hidden: !!attrs.hidden,
      disabled: !!attrs.disabled,
      textContent: attrs.textContent ?? '',
      innerHTML: '',
      dataset: attrs.dataset || {},
      classList: { toggle() {} },
      onclick: null,
      onsubmit: null,
      reportValidity() { return true; },
      addEventListener(type, fn) {
        if (!listeners[type]) listeners[type] = [];
        listeners[type].push(fn);
      },
      dispatch(type) {
        for (const fn of listeners[type] || []) fn({ target: this, currentTarget: this });
      },
      querySelector(sel) {
        if (sel === '[type=submit]') {
          if (!byId.has('__submitBtn')) byId.set('__submitBtn', makeEl({ tag: 'button', type: 'submit', textContent: 'Submit' }));
          return byId.get('__submitBtn');
        }
        const nm = /\[name=([^\]]+)\]/.exec(sel);
        if (nm) return byName.get(nm[1]) || null;
        return null;
      },
      querySelectorAll(sel) {
        if (sel === 'input[type=checkbox]') return allNamedControls.filter((c) => c.type === 'checkbox');
        return [];
      }
    };
  }

  function parseAttrs(attrStr) {
    const out = {};
    for (const m of attrStr.matchAll(/([a-zA-Z0-9_-]+)(?:="([^"]*)")?/g)) {
      const k = m[1];
      out[k] = m[2] !== undefined ? decodeHtmlEntities(m[2]) : true;
    }
    return out;
  }

  function parseHtml(html) {
    rawHtml = String(html || '');
    byId = new Map();
    byName = new Map();
    allNamedControls = [];
    familyTabs = [];
    scriptButtons = [];
    renderedSlots = {};

    // Ensure key containers exist if present in HTML
    for (const m of rawHtml.matchAll(/<([a-z0-9]+)\b([^>]*)\bid="([^"]+)"([^>]*)>/gi)) {
      const tag = m[1].toLowerCase();
      const attrs = parseAttrs(`${m[2]} id="${m[3]}" ${m[4]}`);
      const el = makeEl({
        tag,
        id: attrs.id,
        hidden: attrs.hidden === true,
        disabled: attrs.disabled === true
      });
      byId.set(attrs.id, el);
    }

    // Parse <input ...>
    for (const m of rawHtml.matchAll(/<input\b([^>]*)>/gi)) {
      const attrs = parseAttrs(m[1]);
      if (!attrs.name) continue;
      const type = String(attrs.type || 'text').toLowerCase();
      const el = makeEl({
        tag: 'input',
        type,
        id: attrs.id || '',
        name: attrs.name,
        value: attrs.value ?? '',
        checked: attrs.checked === true
      });
      if (type === 'radio') {
        if (!byName.has(attrs.name) || el.checked) byName.set(attrs.name, el);
      } else {
        byName.set(attrs.name, el);
      }
      allNamedControls.push(el);
      if (el.id) byId.set(el.id, el);
    }

    // Parse <select ...>...</select>
    for (const m of rawHtml.matchAll(/<select\b([^>]*)>([\s\S]*?)<\/select>/gi)) {
      const attrs = parseAttrs(m[1]);
      if (!attrs.name) continue;
      let selectedVal = '';
      for (const om of m[2].matchAll(/<option\b([^>]*)>([\s\S]*?)<\/option>/gi)) {
        const oAttrs = parseAttrs(om[1]);
        const text = decodeHtmlEntities(om[2].replace(/<[^>]+>/g, '').trim());
        const val = oAttrs.value !== undefined ? oAttrs.value : text;
        if (oAttrs.selected === true) {
          selectedVal = val;
          break;
        }
      }
      const el = makeEl({
        tag: 'select',
        type: 'select',
        id: attrs.id || '',
        name: attrs.name,
        value: selectedVal
      });
      byName.set(attrs.name, el);
      allNamedControls.push(el);
      if (el.id) byId.set(el.id, el);
    }

    // Parse <textarea ...>...</textarea>
    for (const m of rawHtml.matchAll(/<textarea\b([^>]*)>([\s\S]*?)<\/textarea>/gi)) {
      const attrs = parseAttrs(m[1]);
      if (!attrs.name) continue;
      const el = makeEl({
        tag: 'textarea',
        type: 'textarea',
        id: attrs.id || '',
        name: attrs.name,
        value: decodeHtmlEntities(m[2])
      });
      byName.set(attrs.name, el);
      allNamedControls.push(el);
      if (el.id) byId.set(el.id, el);
    }

    // Parse family tabs <button ... data-family-index="N">Label</button>
    for (const m of rawHtml.matchAll(/<button\b([^>]*data-family-index="(\d+)"[^>]*)>([\s\S]*?)<\/button>/gi)) {
      const el = makeEl({
        tag: 'button',
        dataset: { familyIndex: m[2] },
        textContent: decodeHtmlEntities(m[3].replace(/<[^>]+>/g, '').trim())
      });
      familyTabs.push(el);
    }

    // Parse script variant buttons
    for (const m of rawHtml.matchAll(/<button\b([^>]*data-script-variant="([^"]+)"[^>]*)>([\s\S]*?)<\/button>/gi)) {
      scriptButtons.push(makeEl({ tag: 'button', dataset: { scriptVariant: m[2] } }));
    }
  }

  const appEl = {
    get innerHTML() { return rawHtml; },
    set innerHTML(v) { parseHtml(v); }
  };

  const document = {
    getElementById(id) {
      if (id === 'app') return appEl;
      return byId.get(id) || null;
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
        return familyTabs.find((t) => t.dataset.familyIndex === tabMatch[1]) || null;
      }
      const nameMatch = /\[name=([^\]]+)\]/.exec(sel);
      if (nameMatch) {
        return byName.get(nameMatch[1]) || null;
      }
      return null;
    },
    querySelectorAll(sel) {
      if (sel === '[data-family-index]') return familyTabs;
      if (sel === '[data-script-variant]') return scriptButtons;
      if (sel.includes('devWaitingList')) {
        return ['devWaitingList', 'youngWaitingList'].map((k) => byName.get(k)).filter(Boolean);
      }
      return [];
    }
  };

  function collectForm() {
    const out = {};
    for (const el of allNamedControls) {
      if (!el.name) continue;
      if (el.type === 'checkbox') {
        out[el.name] = !!el.checked;
      } else if (el.type === 'radio') {
        if (el.checked) out[el.name] = el.value;
      } else {
        out[el.name] = el.value;
      }
    }
    return out;
  }

  return {
    appEl,
    document,
    collectForm,
    get(name) {
      const el = byName.get(name);
      if (!el) throw new Error(`Control not found: [name=${name}]`);
      return el;
    },
    set(name, value) {
      const el = byName.get(name);
      if (!el) throw new Error(`Control not found: [name=${name}]`);
      el.value = value;
      el.dispatch('input');
      el.dispatch('change');
    },
    id(id) { return byId.get(id) || null; },
    tabs() { return familyTabs; },
    clickTab(index) {
      const tab = familyTabs.find((t) => Number(t.dataset.familyIndex) === index);
      assert.ok(tab, `Family tab ${index} must exist`);
      tab.onclick();
    },
    clickScriptVariant(variant) {
      const btn = scriptButtons.find((b) => b.dataset.scriptVariant === variant);
      assert.ok(btn, `Script variant button ${variant} must exist`);
      btn.onclick();
    }
  };
}

(async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'clinic-stage2-family-'));
  try {
    const dataDir = path.join(tmp, 'data');
    const userData = path.join(tmp, 'userData');
    const familyPdfDir = path.join(tmp, 'family-pdfs');
    const singlePdfPath = path.join(tmp, 'single-patient.pdf');
    fs.mkdirSync(dataDir, { recursive: true });
    fs.mkdirSync(userData, { recursive: true });
    fs.mkdirSync(familyPdfDir, { recursive: true });

    const paths = createClinicPaths({
      app: { isPackaged: false, getPath: () => userData },
      appRoot: () => ROOT,
      dataDir: () => dataDir
    });
    let writeChain = Promise.resolve();
    const queueWrite = (fn) => { const next = writeChain.then(fn, fn); writeChain = next.catch(() => {}); return next; };
    const ipc = makeMockIpc();

    const ctx = {
      ipcMain: ipc.ipcMain,
      dialog: {
        showOpenDialog: async () => ({ canceled: false, filePaths: [familyPdfDir] }),
        showSaveDialog: async () => ({ canceled: false, filePath: singlePdfPath })
      },
      shell: { openPath: async () => '' },
      getMainWindow: () => null,
      paths,
      queueWrite
    };
    registerSetupBackend(ctx);
    registerIncompleteBackend({ ...ctx, markMatchingReferralScheduled: async () => ({ matched: false }) });
    registerInitialBackend(ctx);

    const dom = createHtmlBackedInitialDom();
    const toasts = [];
    let lastFamilyTrackingEntries = null;
    let lastSingleTrackingData = null;
    let incompleteLandingCalls = 0;

    const commonSrc = fs.readFileSync(path.join(ROOT, 'src', 'renderer', 'common.js'), 'utf8');
    const initialContactSrc = fs.readFileSync(path.join(ROOT, 'src', 'renderer', 'initial-contact.js'), 'utf8');

    const sandbox = {
      console,
      Date,
      Math,
      JSON,
      Array,
      Object,
      String,
      Number,
      Boolean,
      RegExp,
      Set,
      Map,
      Promise,
      Error,
      encodeURIComponent,
      decodeURIComponent,
      InitialFamily,
      ClinicDates,
      appEl: dom.appEl,
      document: {
        ...dom.document,
        addEventListener() {}
      },
      confirm: () => true,
      window: {
        clinicAPI: {
          generateInitialPdf: (d) => ipc.invoke('initial:generate-pdf', d),
          generateInitialFamilyPdfs: (pts) => ipc.invoke('initial:generate-family-pdfs', pts),
          addSetupFromInitial: (d) => ipc.invoke('setup:add-from-initial', d),
          saveSetupFormData: (row, d, opts) => ipc.invoke('setup:save-form-data', row, d, opts),
          updateSetup: (row, d, g) => ipc.invoke('setup:update', row, d, g),
          getSetup: (row) => ipc.invoke('setup:get', row),
          getSetupFormData: (row) => ipc.invoke('setup:get-form-data', row),
          addIncomplete: (d, reason) => ipc.invoke('incomplete:add', d, reason),
          updateIncomplete: (row, patch, g) => ipc.invoke('incomplete:update', row, patch, g),
          getIncomplete: (row) => ipc.invoke('incomplete:get', row)
        },
        UX: {
          confirm: async () => true,
          askReason: async () => 'Family checking school calendar',
          rowGuard: (r) => r ? { expectedFileHash: r._fileHash, expectedRecordHash: r._recordHash, expectedIdentity: r._identity } : null
        }
      },
      currentInitialForm: null,
      currentInitialContext: {},
      generatedInitialPdf: null,
      setHeader() {},
      showToast(msg, kind = 'info') { toasts.push({ msg, kind }); },
      renderSetupLanding() {},
      renderReferralDetail() {},
      renderScheduleIncompleteLanding() { incompleteLandingCalls += 1; },
      saveInitialWaitlistIfNeeded: async () => null,
      usDateValue(v) {
        const s = String(v || '').trim();
        const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
        return iso ? `${iso[2]}/${iso[3]}/${iso[1]}` : s;
      },
      parseUsDate(v) {
        const s = String(v || '').trim();
        if (!s) return '';
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
        const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
        if (!m) throw new Error(`Invalid date: ${s}`);
        return `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
      },
      dateTextInput(name, value = '') {
        const v = value ? sandbox.usDateValue(value) : '';
        return `<input type="text" class="us-date" name="${name}" value="${v}">`;
      },
      time12Value(v) { return String(v || '').trim(); },
      normalizeDates(obj, pairs) {
        for (const [k] of pairs) {
          if (obj[k]) obj[k] = sandbox.parseUsDate(obj[k]);
        }
        return obj;
      },
      normalizeTimes(obj) { return obj; },
      initialAmblyopiaInfo() { return ''; },
      initialClinicalReferenceHtml() { return ''; }
    };

    // Load common helpers, then override collectForm with our HTML-backed collector, then load initial-contact.js
    vm.runInNewContext(commonSrc, sandbox);
    sandbox.collectForm = () => dom.collectForm();
    vm.runInNewContext(initialContactSrc, sandbox);
    // Capture completion screens while still exercising real PDF + Setup + sidecar persistence
    const origFamilyTracking = sandbox.renderInitialFamilyTracking;
    sandbox.renderInitialFamilyTracking = (entries) => {
      lastFamilyTrackingEntries = entries;
      return origFamilyTracking(entries);
    };
    const origSingleTracking = sandbox.renderInitialTracking;
    sandbox.renderInitialTracking = (data, pdf, setup) => {
      lastSingleTrackingData = { data, pdf, setup };
      return origSingleTracking(data, pdf, setup);
    };

    // =========================================================================
    // 1. Register 3 family members and verify initial contact copy from patient 1
    // =========================================================================
    sandbox.renderInitialForm({ date: '04/20/2026' }, {});
    dom.set('date', '04/20/2026');
    dom.set('firstName', 'Luna');
    dom.set('lastName', 'River');
    dom.set('birthSex', 'Female');
    dom.set('age', '9');
    dom.set('dob', '03/15/2017');
    dom.set('parentName', 'Ana River');
    dom.set('phone', '555-1001');
    dom.set('email', 'ana.river@example.invalid');
    dom.set('grade', '3rd');
    dom.set('referralSource', 'Pediatrician A');
    dom.set('devExamType', 'VDE');
    dom.set('doctor', 'Dr. McDermed');
    dom.set('devExamDate', '05/12/2026');
    dom.set('devExamTime', '09:00 AM');
    dom.set('parentMeetingDate', '05/19/2026');
    dom.set('parentMeetingTime', '02:00 PM');
    dom.set('visionTherapist', 'Fictional VT Alpha');
    dom.set('pcTypeRequest', 'In-Person');
    dom.set('schedulingNotes', 'P1-NOTE: Prefers Tuesday morning.');
    assert.equal(dom.get('patientName').value, 'Luna River');

    // Add member 2 -> must prefill contacts & shared call fields from member 1
    dom.id('addInitialSibling').onclick();
    assert.equal(dom.tabs().length, 2);
    assert.equal(dom.get('parentName').value, 'Ana River', 'Member 2 must start with member 1 Parent Name');
    assert.equal(dom.get('phone').value, '555-1001', 'Member 2 must start with member 1 Phone');
    assert.equal(dom.get('email').value, 'ana.river@example.invalid', 'Member 2 must start with member 1 Email');
    assert.equal(dom.get('date').value, '04/20/2026', 'Member 2 must inherit shared Date');
    assert.equal(dom.get('referralSource').value, 'Pediatrician A', 'Member 2 must inherit shared Referral Source');
    assert.equal(dom.get('firstName').value, '', 'Member 2 admin First Name must start blank');
    assert.equal(dom.get('schedulingNotes').value, '', 'Member 2 Scheduling Notes must start blank');

    dom.set('firstName', 'Mateo');
    dom.set('lastName', 'River');
    dom.set('birthSex', 'Male');
    dom.set('age', '3');
    dom.set('dob', '06/10/2023');
    dom.set('youngExamType', 'Young Child');
    dom.set('youngExamDate', '05/14/2026');
    dom.set('youngExamTime', '10:30 AM');
    dom.set('examDoctor', 'Dr. Chi');
    dom.set('schedulingNotes', 'P2-NOTE: Young child appointment.');
    assert.equal(dom.get('patientName').value, 'Mateo River');
    assert.equal(dom.get('doctor').value, '', 'Young Child official VDE/VIP doctor must stay blank');

    // Add member 3 -> must also start with member 1 contacts
    dom.id('addInitialSibling').onclick();
    assert.equal(dom.tabs().length, 3);
    assert.equal(dom.get('parentName').value, 'Ana River');
    assert.equal(dom.get('phone').value, '555-1001');
    assert.equal(dom.get('email').value, 'ana.river@example.invalid');

    dom.set('firstName', 'Sofia');
    dom.set('lastName', 'River');
    dom.set('birthSex', 'Female');
    dom.set('age', '12');
    dom.set('dob', '08/22/2014');
    dom.set('devExamType', 'VIP');
    dom.set('doctor', 'Dr. Chi');
    dom.set('devExamDate', '05/20/2026');
    dom.set('devExamTime', '09:30 AM');
    dom.set('parentMeetingDate', '05/27/2026');
    dom.set('parentMeetingTime', '01:00 PM');
    dom.set('visionTherapist', 'Fictional VT Gamma');
    dom.set('pcTypeRequest', 'Virtual Requested');
    dom.set('schedulingNotes', 'P3-NOTE: Virtual PC requested.');

    // =========================================================================
    // 2. Edit Member 2 contacts independently, switch tabs, verify no other member changes
    // =========================================================================
    dom.clickTab(1);
    dom.set('parentName', 'Bruno River');
    dom.set('phone', '555-2002');
    dom.set('email', 'bruno.river@example.invalid');

    // Check Member 1
    dom.clickTab(0);
    assert.equal(dom.get('patientName').value, 'Luna River');
    assert.equal(dom.get('parentName').value, 'Ana River', 'Editing Member 2 must NOT alter Member 1 Parent Name');
    assert.equal(dom.get('phone').value, '555-1001', 'Editing Member 2 must NOT alter Member 1 Phone');
    assert.equal(dom.get('email').value, 'ana.river@example.invalid', 'Editing Member 2 must NOT alter Member 1 Email');

    // Check Member 3
    dom.clickTab(2);
    assert.equal(dom.get('patientName').value, 'Sofia River');
    assert.equal(dom.get('parentName').value, 'Ana River', 'Editing Member 2 must NOT alter Member 3 Parent Name');
    assert.equal(dom.get('phone').value, '555-1001', 'Editing Member 2 must NOT alter Member 3 Phone');
    assert.equal(dom.get('email').value, 'ana.river@example.invalid', 'Editing Member 2 must NOT alter Member 3 Email');

    // Check Member 2 preserved
    dom.clickTab(1);
    assert.equal(dom.get('parentName').value, 'Bruno River');
    assert.equal(dom.get('phone').value, '555-2002');
    assert.equal(dom.get('email').value, 'bruno.river@example.invalid');

    // =========================================================================
    // 3. Edit Member 1 contacts AFTER others exist:
    //    - existing members 2 & 3 stay untouched
    //    - shared Referral Source & Date STILL sync across all members
    //    - adding Member 4 (even while on Member 2's tab!) copies Member 1's CURRENT contacts
    // =========================================================================
    dom.clickTab(0);
    dom.clickScriptVariant('amblyopia');
    assert.equal(dom.get('scriptVariant').value, 'amblyopia');
    dom.set('parentName', 'Ana River Updated');
    dom.set('phone', '555-9001');
    dom.set('email', 'ana.updated@example.invalid');
    dom.set('referralSource', 'Dr. Shared Ref');
    dom.set('date', '04/21/2026');

    dom.clickTab(1);
    dom.clickScriptVariant('concussion');
    assert.equal(dom.get('scriptVariant').value, 'concussion');
    assert.equal(dom.get('parentName').value, 'Bruno River', 'Editing Member 1 must NOT overwrite Member 2 Parent Name');
    assert.equal(dom.get('phone').value, '555-2002', 'Editing Member 1 must NOT overwrite Member 2 Phone');
    assert.equal(dom.get('email').value, 'bruno.river@example.invalid', 'Editing Member 1 must NOT overwrite Member 2 Email');
    assert.equal(dom.get('referralSource').value, 'Dr. Shared Ref', 'Shared Referral Source must still synchronize');
    assert.equal(dom.get('date').value, '04/21/2026', 'Shared Date must still synchronize');

    // While standing on Member 2's tab (concussion), add Member 4:
    // - scriptVariant MUST be inherited from the active patient (Member 2 -> concussion)
    // - Parent Name, Phone, and Email MUST still come from the first patient (Member 1)
    dom.id('addInitialSibling').onclick();
    assert.equal(dom.tabs().length, 4);
    assert.equal(dom.get('scriptVariant').value, 'concussion', 'Member 4 must inherit scriptVariant from active Member 2');
    assert.equal(dom.get('parentName').value, 'Ana River Updated', 'Member 4 must copy current Parent Name from first patient');
    assert.equal(dom.get('phone').value, '555-9001', 'Member 4 must copy current Phone from first patient');
    assert.equal(dom.get('email').value, 'ana.updated@example.invalid', 'Member 4 must copy current Email from first patient');
    assert.equal(dom.get('referralSource').value, 'Dr. Shared Ref');
    assert.equal(dom.get('date').value, '04/21/2026');

    // =========================================================================
    // 4. Remove Member 4 + intentionally clear fields on Member 3, switch tabs, confirm empty persists
    // =========================================================================
    dom.id('removeInitialSibling').onclick();
    assert.equal(dom.tabs().length, 3, 'Removing 4th member must leave 3 members intact');

    // Go to Member 3 (tab 2) and intentionally clear Phone and Email
    dom.clickTab(2);
    assert.equal(dom.get('patientName').value, 'Sofia River');
    assert.equal(dom.get('parentName').value, 'Ana River', 'Member 3 must still keep its original Parent Name');
    dom.set('phone', '');
    dom.set('email', '');

    // Switch across tabs and return to Member 3 -> blank fields must NEVER be refilled
    dom.clickTab(0);
    assert.equal(dom.get('phone').value, '555-9001');
    assert.equal(dom.get('email').value, 'ana.updated@example.invalid');
    dom.clickTab(1);
    assert.equal(dom.get('phone').value, '555-2002');
    assert.equal(dom.get('email').value, 'bruno.river@example.invalid');
    dom.clickTab(2);
    assert.equal(dom.get('phone').value, '', 'Intentionally cleared Phone on Member 3 must stay empty after tab switch');
    assert.equal(dom.get('email').value, '', 'Intentionally cleared Email on Member 3 must stay empty after tab switch');
    assert.equal(dom.get('parentName').value, 'Ana River');

    // =========================================================================
    // 5. Submit family: generate 3 separate PDFs, save to New Patient Setup + sidecar, and reopen each
    // =========================================================================
    await dom.id('initialForm').onsubmit({ preventDefault() {}, currentTarget: dom.id('initialForm') });
    assert.ok(lastFamilyTrackingEntries && lastFamilyTrackingEntries.length === 3, 'Family submit must generate 3 individual entries');

    const setupList = await ipc.invoke('setup:list');
    assert.equal(setupList.records.length, 3, 'All 3 family members must be saved independently in New Patient Setup');

    const byPatient = new Map(setupList.records.map((r) => [r.patientName, r]));
    const rec1 = byPatient.get('Luna River');
    const rec2 = byPatient.get('Mateo River');
    const rec3 = byPatient.get('Sofia River');
    assert.ok(rec1 && rec2 && rec3);

    // Verify independent contacts & shared fields in Setup Excel
    assert.equal(rec1.parentName, 'Ana River Updated');
    assert.equal(rec1.phone, '555-9001');
    assert.equal(rec1.email, 'ana.updated@example.invalid');
    assert.equal(rec1.referralSource, 'Dr. Shared Ref');
    assert.equal(rec1.firstName, 'Luna');
    assert.equal(rec1.lastName, 'River');
    assert.equal(rec1.birthSex, 'Female');
    assert.equal(rec1.examDoctor, 'Dr. McDermed');
    assert.equal(rec1.visionTherapist, 'Fictional VT Alpha');
    assert.equal(rec1.pcTypeRequest, 'In-Person');
    assert.equal(rec1.schedulingNotes, 'P1-NOTE: Prefers Tuesday morning.');

    assert.equal(rec2.parentName, 'Bruno River');
    assert.equal(rec2.phone, '555-2002');
    assert.equal(rec2.email, 'bruno.river@example.invalid');
    assert.equal(rec2.referralSource, 'Dr. Shared Ref');
    assert.equal(rec2.firstName, 'Mateo');
    assert.equal(rec2.lastName, 'River');
    assert.equal(rec2.birthSex, 'Male');
    assert.equal(rec2.examType, 'Young Child');
    assert.equal(rec2.examDoctor, 'Dr. Chi');
    assert.equal(rec2.visionTherapist, '');
    assert.equal(rec2.pcTypeRequest, '');
    assert.equal(rec2.schedulingNotes, 'P2-NOTE: Young child appointment.');

    assert.equal(rec3.parentName, 'Ana River');
    assert.equal(rec3.phone, '', 'Saved Member 3 Phone must remain blank in Setup Excel');
    assert.equal(rec3.email, '', 'Saved Member 3 Email must remain blank in Setup Excel');
    assert.equal(rec3.referralSource, 'Dr. Shared Ref');
    assert.equal(rec3.firstName, 'Sofia');
    assert.equal(rec3.lastName, 'River');
    assert.equal(rec3.birthSex, 'Female');
    assert.equal(rec3.examType, 'VIP');
    assert.equal(rec3.examDoctor, 'Dr. Chi');
    assert.equal(rec3.visionTherapist, 'Fictional VT Gamma');
    assert.equal(rec3.pcTypeRequest, 'Virtual Requested');
    assert.equal(rec3.schedulingNotes, 'P3-NOTE: Virtual PC requested.');

    // Verify independent sidecar entries AND reopen fidelity
    const side1 = await ipc.invoke('setup:get-form-data', rec1._row);
    const side2 = await ipc.invoke('setup:get-form-data', rec2._row);
    const side3 = await ipc.invoke('setup:get-form-data', rec3._row);
    assert.equal(side1.phone, '555-9001');
    assert.equal(side2.phone, '555-2002');
    assert.equal(side3.phone, '');
    assert.equal(side3.email, '');

    const reopen1 = sandbox.setupRecordToForm(rec1, side1);
    const reopen2 = sandbox.setupRecordToForm(rec2, side2);
    const reopen3 = sandbox.setupRecordToForm(rec3, side3);
    assert.equal(reopen1.parentName, 'Ana River Updated');
    assert.equal(reopen1.phone, '555-9001');
    assert.equal(reopen1.email, 'ana.updated@example.invalid');
    assert.equal(reopen1.doctor, 'Dr. McDermed');
    assert.equal(reopen2.parentName, 'Bruno River');
    assert.equal(reopen2.phone, '555-2002');
    assert.equal(reopen2.email, 'bruno.river@example.invalid');
    assert.equal(reopen2.examDoctor, 'Dr. Chi');
    assert.equal(reopen2.doctor, '', 'Reopening Young Child sibling must keep official VDE/VIP doctor blank');
    assert.equal(reopen3.parentName, 'Ana River');
    assert.equal(reopen3.phone, '', 'Reopening Member 3 must keep Phone blank');
    assert.equal(reopen3.email, '', 'Reopening Member 3 must keep Email blank');
    assert.equal(reopen3.doctor, 'Dr. Chi');

    // Reopen Member 2 from Setup, edit its Phone via Save changes only, confirm siblings 1 & 3 stay untouched
    sandbox.renderInitialForm(reopen2, { setupRow: rec2._row, setupGuard: sandbox.window.UX.rowGuard(rec2) });
    assert.equal(dom.get('patientName').value, 'Mateo River');
    assert.equal(dom.get('phone').value, '555-2002');
    assert.equal(dom.id('addInitialSibling'), null, 'Setup edit mode must keep sibling bar disabled');
    dom.set('phone', '555-2999');
    await dom.id('saveSetupOnly').onclick();
    assert.equal((await ipc.invoke('setup:get', rec2._row)).phone, '555-2999');
    assert.equal((await ipc.invoke('setup:get-form-data', rec2._row)).phone, '555-2999');
    assert.equal((await ipc.invoke('setup:get', rec1._row)).phone, '555-9001', 'Reopening and editing Member 2 must not affect Member 1');
    assert.equal((await ipc.invoke('setup:get', rec3._row)).phone, '', 'Reopening and editing Member 2 must not affect Member 3');

    // Verify each generated PDF contains ONLY that child's own contact data & ZERO admin-only fields
    const pdfByName = new Map(lastFamilyTrackingEntries.map((e) => [e.data.patientName, e.pdf.exportedPath]));
    const pdfText1 = decodePdfText(pdfByName.get('Luna River'));
    const pdfText2 = decodePdfText(pdfByName.get('Mateo River'));
    const pdfText3 = decodePdfText(pdfByName.get('Sofia River'));
    assert.equal((await PDFDocument.load(fs.readFileSync(pdfByName.get('Luna River')))).getPageCount(), 3);

    assert.ok(pdfText1.includes('Luna River') && pdfText1.includes('Ana River Updated') && pdfText1.includes('555-9001') && pdfText1.includes('ana.updated@example.invalid'));
    assert.equal(pdfText1.includes('555-2002'), false, 'PDF 1 must not leak Member 2 phone');
    assert.equal(pdfText1.includes('Bruno River'), false, 'PDF 1 must not leak Member 2 parent');

    assert.ok(pdfText2.includes('Mateo River') && pdfText2.includes('Bruno River') && pdfText2.includes('555-2002') && pdfText2.includes('bruno.river@example.invalid'));
    assert.equal(pdfText2.includes('555-9001'), false, 'PDF 2 must not leak Member 1 phone');
    assert.equal(pdfText2.includes('Ana River Updated'), false, 'PDF 2 must not leak Member 1 parent');

    assert.ok(pdfText3.includes('Sofia River') && pdfText3.includes('Ana River'));
    assert.equal(pdfText3.includes('555-9001'), false, 'PDF 3 must not contain Member 1 phone when Member 3 phone was cleared');
    assert.equal(pdfText3.includes('555-2002'), false, 'PDF 3 must not contain Member 2 phone');
    assert.equal(pdfText3.includes('ana.updated@example.invalid'), false, 'PDF 3 must not contain Member 1 email when Member 3 email was cleared');
    assert.equal(pdfText3.includes('bruno.river@example.invalid'), false, 'PDF 3 must not contain Member 2 email');

    for (const [label, txt] of [['PDF 1', pdfText1], ['PDF 2', pdfText2], ['PDF 3', pdfText3]]) {
      for (const adminMarker of ['Fictional VT Alpha', 'Fictional VT Gamma', 'P1-NOTE', 'P2-NOTE', 'P3-NOTE', 'Virtual Requested', 'Administrative Information']) {
        assert.equal(txt.includes(adminMarker), false, `${label} must not contain admin-only value: ${adminMarker}`);
      }
    }

    // =========================================================================
    // 6. Save family to Schedule Incomplete (preserving independent contacts & blank fields)
    // =========================================================================
    sandbox.renderInitialForm({ date: '04/22/2026' }, {});
    dom.set('date', '04/22/2026');
    dom.set('firstName', 'Owen');
    dom.set('lastName', 'Lake');
    dom.set('dob', '02/05/2018');
    dom.set('parentName', 'Clara Lake');
    dom.set('phone', '555-3100');
    dom.set('email', 'clara.lake@example.invalid');
    dom.set('referralSource', 'School Nurse');
    dom.set('schedulingNotes', 'INC-SIB-1');

    dom.id('addInitialSibling').onclick();
    dom.set('firstName', 'Nora');
    dom.set('lastName', 'Lake');
    dom.set('dob', '09/14/2020');
    dom.set('parentName', 'David Lake');
    dom.set('phone', '555-3200');
    dom.set('email', ''); // intentionally blank
    dom.set('schedulingNotes', 'INC-SIB-2');

    await dom.id('saveIncompleteBtn').onclick();
    assert.equal(incompleteLandingCalls, 1);
    const incList = await ipc.invoke('incomplete:list');
    assert.equal(incList.records.length, 2, 'Both family members must be saved to Schedule Incomplete');
    const incByName = new Map(incList.records.map((r) => [r.patientName, r]));
    const inc1 = incByName.get('Owen Lake');
    const inc2 = incByName.get('Nora Lake');
    assert.equal(inc1.parentName, 'Clara Lake');
    assert.equal(inc1.phone, '555-3100');
    assert.equal(inc1.email, 'clara.lake@example.invalid');
    assert.equal(inc1.referralSource, 'School Nurse');
    assert.equal(inc1.formData.schedulingNotes, 'INC-SIB-1');

    assert.equal(inc2.parentName, 'David Lake');
    assert.equal(inc2.phone, '555-3200');
    assert.equal(inc2.email, '', 'Incomplete sibling intentionally blank email must stay blank');
    assert.equal(inc2.referralSource, 'School Nurse');
    assert.equal(inc2.formData.schedulingNotes, 'INC-SIB-2');

    // Resume Member 2 from Schedule Incomplete -> exact contacts & blank email restored
    sandbox.renderInitialForm({ ...inc2.formData }, { incompleteRow: inc2._row });
    assert.equal(dom.get('patientName').value, 'Nora Lake');
    assert.equal(dom.get('parentName').value, 'David Lake');
    assert.equal(dom.get('phone').value, '555-3200');
    assert.equal(dom.get('email').value, '');
    assert.equal(dom.get('schedulingNotes').value, 'INC-SIB-2');

    // =========================================================================
    // 7. Single-patient flow regression check (no siblings added)
    // =========================================================================
    sandbox.renderInitialForm({ date: '04/23/2026' }, {});
    dom.set('date', '04/23/2026');
    dom.set('firstName', 'Elena');
    dom.set('lastName', 'Solo');
    dom.set('birthSex', 'Female');
    dom.set('dob', '05/01/2015');
    dom.set('parentName', 'Solo Guardian');
    dom.set('phone', '555-4400');
    dom.set('email', 'solo@example.invalid');
    dom.set('referralSource', 'Website');
    dom.set('devExamType', 'VDE');
    dom.set('doctor', 'Dr. McDermed');
    dom.set('devExamDate', '06/01/2026');
    dom.set('devExamTime', '09:00 AM');
    dom.set('schedulingNotes', 'SOLO-NOTE');

    await dom.id('initialForm').onsubmit({ preventDefault() {}, currentTarget: dom.id('initialForm') });
    assert.ok(lastSingleTrackingData && lastSingleTrackingData.data.patientName === 'Elena Solo');
    const soloList = await ipc.invoke('setup:list');
    const soloRec = soloList.records.find((r) => r.patientName === 'Elena Solo');
    assert.ok(soloRec);
    assert.equal(soloRec.parentName, 'Solo Guardian');
    assert.equal(soloRec.phone, '555-4400');
    assert.equal(soloRec.email, 'solo@example.invalid');
    assert.equal(soloRec.schedulingNotes, 'SOLO-NOTE');
    assert.ok(decodePdfText(singlePdfPath).includes('Solo Guardian'));

    // =========================================================================
    // 8. Official PDF and official script remain bit-for-bit preserved
    // =========================================================================
    const pdfHash = crypto.createHash('sha256')
      .update(fs.readFileSync(path.join(ROOT, 'assets', 'Initial_Contact_Form_2026.pdf')))
      .digest('hex');
    assert.equal(pdfHash, 'df7d1e0805eb1c37b9ccc636a5b7fc955b8ffcd61c3d1835a1f631212c08864e');
    const scriptHash = crypto.createHash('sha256')
      .update(JSON.stringify({
        standard: sandbox.initialScriptSections('standard'),
        concussion: sandbox.initialScriptSections('concussion'),
        amblyopia: sandbox.initialScriptSections('amblyopia')
      }))
      .digest('hex');
    assert.equal(scriptHash, 'fceebed841c92e1aa8b72e7bb32293b084a4e97bf8932c40d7cb36d2999c3378');

    console.log('Stage 2 family contact independence (3+ members, tab switching, clearing, removal, PDFs, Setup, sidecar, reopen, Schedule Incomplete, single-patient): PASS');
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
})().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
