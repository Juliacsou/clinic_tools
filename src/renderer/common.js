'use strict';

// Shared renderer DOM references, escaping, US date/time helpers, and form utilities.
const appEl = document.getElementById('app');
const toastEl = document.getElementById('toast');
const primaryActionBtn = document.getElementById('primaryActionBtn');
const homeBtn = document.getElementById('homeBtn');
const brandHome = document.getElementById('brandHome');
const subbrand = document.getElementById('subbrand');

const esc = (v = '') => String(v ?? '').replace(/[&<>'"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[c]));
function fmtDate(v) { if (!v) return '—'; return esc(ClinicDates.toUSDate(v) || v); }
function fmtDateTime(v) { if (!v) return '—'; const d = new Date(v); if (Number.isNaN(d.getTime())) return esc(v); return d.toLocaleString('en-US', { month: '2-digit', day: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }); }
function usDateValue(v) { if (!v) return ''; return ClinicDates.toUSDate(v) || String(v); }
function usDateTimeValue(v) { if (!v) return ''; const d = new Date(v); if (Number.isNaN(d.getTime())) return String(v); return d.toLocaleString('en-US', { month: '2-digit', day: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit', hour12: true }).replace(',', ''); }
function parseUsDate(v, label = 'Date') {
  const x = String(v || '').trim();
  if (!x) return '';
  const m = x.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) throw new Error(`${label} must use MM/DD/YYYY.`);
  const month = Number(m[1]), day = Number(m[2]), year = Number(m[3]);
  const d = new Date(year, month - 1, day);
  if (d.getFullYear() !== year || d.getMonth() !== month - 1 || d.getDate() !== day) throw new Error(`${label} is not a valid date.`);
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}
function parseUsDateTime(v, label = 'Date/Time') {
  const x = String(v || '').trim();
  if (!x) return '';
  const m = x.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (!m) throw new Error(`${label} must use MM/DD/YYYY hh:mm AM/PM.`);
  const month = Number(m[1]), day = Number(m[2]), year = Number(m[3]), minute = Number(m[5]);
  let hour = Number(m[4]);
  if (month < 1 || month > 12 || day < 1 || day > 31 || hour < 1 || hour > 12 || minute < 0 || minute > 59) throw new Error(`${label} is not valid.`);
  const ap = m[6].toUpperCase();
  if (ap === 'AM' && hour === 12) hour = 0;
  if (ap === 'PM' && hour !== 12) hour += 12;
  const d = new Date(year, month - 1, day, hour, minute);
  if (d.getFullYear() !== year || d.getMonth() !== month - 1 || d.getDate() !== day) throw new Error(`${label} is not valid.`);
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}T${String(hour).padStart(2, '0')}:${String(minute).padStart(2, '0')}`;
}
function normalizeDates(data, fields) { for (const [key, label] of fields) data[key] = parseUsDate(data[key], label || key); return data; }
function dateTextInput(name, value = '', required = false) { return `<input type="text" class="us-date" inputmode="numeric" autocomplete="off" placeholder="MM/DD/YYYY" name="${name}" value="${esc(usDateValue(value))}"${required ? ' required' : ''}>`; }
function time12Value(v) {
  const x = String(v || '').trim();
  if (!x) return '';
  let m = x.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (m) { const h = Number(m[1]), min = Number(m[2]); if (h >= 1 && h <= 12 && min >= 0 && min <= 59) return `${String(h).padStart(2, '0')}:${String(min).padStart(2, '0')} ${m[3].toUpperCase()}`; return x; }
  m = x.match(/^(\d{1,2}):(\d{2})$/);
  if (m) { const h24 = Number(m[1]), min = Number(m[2]); if (h24 >= 0 && h24 <= 23 && min >= 0 && min <= 59) { const ap = h24 >= 12 ? 'PM' : 'AM', h = h24 % 12 || 12; return `${String(h).padStart(2, '0')}:${String(min).padStart(2, '0')} ${ap}`; } }
  return x;
}
function parseTime12(v, label = 'Time') {
  const x = String(v || '').trim();
  if (!x) return '';
  const m = x.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (!m) throw new Error(`${label} must use hh:mm AM/PM.`);
  const h = Number(m[1]), min = Number(m[2]);
  if (h < 1 || h > 12 || min < 0 || min > 59) throw new Error(`${label} is not valid.`);
  return `${String(h).padStart(2, '0')}:${String(min).padStart(2, '0')} ${m[3].toUpperCase()}`;
}
function normalizeTimes(data, fields) { for (const [key, label] of fields) data[key] = parseTime12(data[key], label || key); return data; }
function normalizeExamType(v) {
  const x = String(v || '').trim().toUpperCase();
  if (['FVDE', 'FDEV', 'VDE/FVDE', 'FVDE/VDE'].includes(x)) return 'VDE';
  if (['FVIP', 'VIP/FVIP', 'FVIP/VIP'].includes(x)) return 'VIP';
  return String(v || '').trim();
}
function todayIso() { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function timeTextInput(name, value = '', required = false) { return `<input type="text" class="us-time" inputmode="text" autocomplete="off" placeholder="hh:mm AM/PM" name="${name}" value="${esc(time12Value(value))}"${required ? ' required' : ''}>`; }
function nowUsDateTime() { return new Date().toLocaleString('en-US', { month: '2-digit', day: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit', hour12: true }).replace(',', ''); }
function errorMessage(e) { return e?.message || String(e || 'Unknown error'); }
function normalizeHeaderUI(v) { return String(v ?? '').trim().toLowerCase().replace(/\s+/g, ' '); }
function boolAttr(v) { return v ? ' checked' : ''; }
function selectedAttr(v, x) { return String(v || '') === String(x) ? ' selected' : ''; }
function formValue(r, k) { return esc(r?.[k] || ''); }
function collectForm(form) {
  const fd = new FormData(form), o = {};
  for (const [k, v] of fd.entries()) o[k] = v;
  form.querySelectorAll('input[type=checkbox]').forEach(el => { o[el.name] = el.checked; });
  return o;
}
function wireScriptCopyButtons() {
  document.querySelectorAll('.copy-script-btn').forEach(btn => {
    btn.onclick = async () => {
      try {
        await window.clinicAPI.copyText(decodeURIComponent(btn.dataset.copyText || ''));
        showToast('Message copied.');
      } catch (e) {
        showToast(errorMessage(e), 'error');
      }
    };
  });
}

document.addEventListener('input', e => {
  if (!e.target.classList?.contains('us-date')) return;
  const raw = e.target.value.replace(/\D/g, '').slice(0, 8);
  let out = raw;
  if (raw.length > 2) out = raw.slice(0, 2) + '/' + raw.slice(2);
  if (raw.length > 4) out = raw.slice(0, 2) + '/' + raw.slice(2, 4) + '/' + raw.slice(4);
  e.target.value = out;
});
