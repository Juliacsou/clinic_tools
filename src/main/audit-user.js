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

function hasNonDefaultCellStyle(style) {
  if (!style || typeof style !== 'object') return false;
  return Boolean(
    (style.font && Object.keys(style.font).length)
    || (style.fill && Object.keys(style.fill).length)
    || (style.border && Object.keys(style.border).length)
    || (style.alignment && Object.keys(style.alignment).length)
    || (style.numFmt && style.numFmt !== 'General')
  );
}

/**
 * Returns the 1-based index of the rightmost column actually used anywhere in the worksheet,
 * considering ws.columnCount, non-empty values, formulas, and non-default cell formatting.
 * Guarantees append-only migrations never overwrite untitled data/formula/styled columns.
 */
function findLastUsedColumn(ws, options = {}) {
  let lastCol = Math.max(Number(options.minLastCol || 0), Number(ws && ws.columnCount ? ws.columnCount : 0));
  if (!ws || typeof ws.eachRow !== 'function') return lastCol;
  ws.eachRow({ includeEmpty: true }, (row) => {
    if (row && Number(row.cellCount || 0) > lastCol) {
      lastCol = Number(row.cellCount);
    }
    if (row && typeof row.eachCell === 'function') {
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        if (colNumber <= lastCol) return;
        const val = cell.value;
        const hasVal = val !== null && val !== undefined && (typeof val === 'object' || String(val) !== '');
        if (hasVal || hasNonDefaultCellStyle(cell.style)) {
          lastCol = colNumber;
        }
      });
    }
  });
  return lastCol;
}

function peekCellValue(ws, rowNum, colNum) {
  if (!ws || typeof ws.findRow !== 'function') return null;
  const row = ws.findRow(rowNum);
  if (!row || typeof row.findCell !== 'function') return null;
  const cell = row.findCell(colNum);
  return cell ? cell.value : null;
}

/**
 * Idempotent, strictly append-only header migration for any worksheet.
 * Never reorders, renames, duplicates existing columns, or reuses untitled columns
 * that already hold data, formulas, or formatting; always appends after the last used column.
 */
function ensureColumnsOnRow(ws, headerRow, headerMap, columnDefs, options = {}) {
  const map = headerMap || {};
  const normMap = {};
  const initialUsedCol = findLastUsedColumn(ws, options);
  let lastHeaderCol = 0;

  for (let c = 1; c <= initialUsedCol; c++) {
    const label = cleanHeaderLabel(peekCellValue(ws, headerRow, c));
    if (!label) continue;
    if (!map[label]) map[label] = c;
    const norm = normalizeHeaderKey(label);
    if (!normMap[norm]) normMap[norm] = c;
    if (c > lastHeaderCol) lastHeaderCol = c;
  }

  let lastCol = initialUsedCol;
  const styleCol = Number(options.styleCol || lastHeaderCol || 1);
  const styleRow = typeof ws.findRow === 'function' ? ws.findRow(headerRow) : null;
  const styleCell = styleRow && typeof styleRow.findCell === 'function' && styleCol > 0
    ? styleRow.findCell(styleCol)
    : null;
  const sampleStyle = styleCell && styleCell.style ? styleCell.style : null;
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
  findLastUsedColumn,
  peekCellValue,
  ensureColumnsOnRow
};
