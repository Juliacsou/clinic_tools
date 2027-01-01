'use strict';

const ALLOWED_USERS = Object.freeze(['Julia', 'Jessica']);

function normalizeClinicUser(value) {
  const raw = String(value ?? '').trim().toLowerCase();
  if (raw === 'julia') return 'Julia';
  if (raw === 'jessica') return 'Jessica';
  return '';
}

function formatAuditTimestamp(date = new Date()) {
  const d = date instanceof Date && !Number.isNaN(date.getTime()) ? date : new Date();
  const pad = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

function createSessionUserStore({ nowFn } = {}) {
  let currentUser = null;
  const clock = typeof nowFn === 'function' ? nowFn : () => new Date();

  function getCurrentUser() {
    return currentUser;
  }

  function setCurrentUser(name) {
    const normalized = normalizeClinicUser(name);
    if (!normalized) {
      const err = new Error('Please select Julia or Jessica.');
      err.code = 'INVALID_USER';
      throw err;
    }
    currentUser = normalized;
    return { user: currentUser, allowedUsers: ALLOWED_USERS };
  }

  function requireCurrentUser() {
    if (!currentUser || !ALLOWED_USERS.includes(currentUser)) {
      const err = new Error('Please select Julia or Jessica before saving changes.');
      err.code = 'USER_REQUIRED';
      throw err;
    }
    return currentUser;
  }

  function nowTimestamp() {
    return formatAuditTimestamp(clock());
  }

  function getAuditStamp() {
    return {
      user: requireCurrentUser(),
      at: nowTimestamp()
    };
  }

  return {
    ALLOWED_USERS,
    getCurrentUser,
    setCurrentUser,
    requireCurrentUser,
    nowTimestamp,
    getAuditStamp
  };
}

/**
 * Resolves the active session actor and consistent timestamp for audited backend writes.
 * - When userSession is provided (production and session-aware tests), strictly requires
 *   Julia or Jessica to be selected before any audited write proceeds.
 * - When userSession is omitted (legacy unit tests without session injection), returns
 *   empty strings and never fabricates a default user.
 */
function resolveAuditActor(userSession, presetActor) {
  if (presetActor !== undefined && presetActor !== null) {
    return Object.isFrozen(presetActor) ? presetActor : Object.freeze({ ...presetActor });
  }
  if (!userSession) return Object.freeze({ user: '', at: '' });
  return Object.freeze(userSession.getAuditStamp());
}

function cleanHeaderLabel(v) {
  if (v && typeof v === 'object') {
    if (typeof v.text === 'string') v = v.text;
    else if (Array.isArray(v.richText)) v = v.richText.map((x) => x.text || '').join('');
    else if (v.result !== undefined && v.result !== null) v = v.result;
  }
  return String(v ?? '').trim();
}

function normalizeHeaderKey(v) {
  return cleanHeaderLabel(v).toLowerCase().replace(/\s+/g, ' ');
}

/**
 * Idempotent, append-only header migration for any worksheet.
 * Never reorders, renames, or duplicates existing columns; always resolves by header text.
 */
function ensureColumnsOnRow(ws, headerRow, headerMap, columnDefs, options = {}) {
  const map = headerMap || {};
  const normMap = {};
  let lastCol = Number(options.minLastCol || 0);
  const scanMax = Math.max(ws.columnCount || 0, lastCol);

  for (let c = 1; c <= scanMax; c++) {
    const label = cleanHeaderLabel(ws.getCell(headerRow, c).value);
    if (!label) continue;
    if (!map[label]) map[label] = c;
    const norm = normalizeHeaderKey(label);
    if (!normMap[norm]) normMap[norm] = c;
    if (c > lastCol) lastCol = c;
  }

  const styleCol = Number(options.styleCol || lastCol || 1);
  const sampleStyle = styleCol > 0 && ws.getCell(headerRow, styleCol).style
    ? ws.getCell(headerRow, styleCol).style
    : null;
  const added = [];

  for (const def of columnDefs || []) {
    const label = def.label;
    const norm = normalizeHeaderKey(label);
    if (normMap[norm]) {
      map[label] = normMap[norm];
      continue;
    }
    lastCol += 1;
    const cell = ws.getCell(headerRow, lastCol);
    cell.value = label;
    if (sampleStyle) {
      cell.style = JSON.parse(JSON.stringify(sampleStyle));
    } else if (options.fallbackStyle) {
      if (options.fallbackStyle.font) cell.font = { ...options.fallbackStyle.font };
      if (options.fallbackStyle.fill) cell.fill = { ...options.fallbackStyle.fill };
      if (options.fallbackStyle.alignment) cell.alignment = { ...options.fallbackStyle.alignment };
    }
    if (def.width) ws.getColumn(lastCol).width = def.width;
    map[label] = lastCol;
    normMap[norm] = lastCol;
    added.push(label);
  }

  return { changed: added.length > 0, added, lastCol, headerMap: map };
}

module.exports = {
  ALLOWED_USERS,
  normalizeClinicUser,
  formatAuditTimestamp,
  createSessionUserStore,
  resolveAuditActor,
  cleanHeaderLabel,
  normalizeHeaderKey,
  ensureColumnsOnRow
};
