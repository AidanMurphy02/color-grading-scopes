'use strict';

// ============ storage (IndexedDB: survives reloads, holds receipt files) ============
const DB = (() => {
  let dbp;
  function open() {
    if (!dbp) dbp = new Promise((res, rej) => {
      const req = indexedDB.open('finances', 1);
      req.onupgradeneeded = () => {
        req.result.createObjectStore('kv');
        req.result.createObjectStore('files');
      };
      req.onsuccess = () => res(req.result);
      req.onerror = () => rej(req.error);
    });
    return dbp;
  }
  async function tx(store, mode, fn) {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction(store, mode);
      const r = fn(t.objectStore(store));
      t.oncomplete = () => res(r && 'result' in r ? r.result : undefined);
      t.onerror = () => rej(t.error);
    });
  }
  return {
    get: (k) => tx('kv', 'readonly', (s) => s.get(k)),
    set: (k, v) => tx('kv', 'readwrite', (s) => s.put(v, k)),
    getFile: (id) => tx('files', 'readonly', (s) => s.get(id)),
    putFile: (id, f) => tx('files', 'readwrite', (s) => s.put(f, id)),
    delFile: (id) => tx('files', 'readwrite', (s) => s.delete(id)),
    allFiles: () => tx('files', 'readonly', (s) => s.getAll()),
    allFileKeys: () => tx('files', 'readonly', (s) => s.getAllKeys()),
    clearAll: async () => { await tx('kv', 'readwrite', (s) => s.clear()); await tx('files', 'readwrite', (s) => s.clear()); },
  };
})();

// ============ state ============
const CATEGORIES = [
  'Equipment & gear', 'Software & subscriptions', 'Computer & tech', 'Home office', 'Internet & phone',
  'Vehicle mileage', 'Vehicle (actual costs)', 'Travel', 'Meals (50%)', 'Advertising & marketing', 'Contract labor',
  'Professional services', 'Education & training', 'Insurance', 'Office supplies', 'Rent & studio',
  'Bank & payment fees', 'Other',
];

const DEFAULT_STATE = {
  invoices: [],
  expenses: [],
  settings: {
    year: new Date().getFullYear(),
    filingStatus: 'single',
    stateRate: 0,
    otherIncome: 0,
    w2Wages: 0,
    withholding: 0,
    estimatedPaid: 0,
    includePending: true,
    mileageRate: 0.725,
    defaultRate: '',
    yourName: '',
    payRules: { dayMin: 10, otAfter: 10, dtAfter: 16, otMult: 1.5, dtMult: 2 },
  },
};

let S = structuredClone(DEFAULT_STATE);
let saveTimer;
function save() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => DB.set('state', S).catch((e) => toast('Could not save: ' + e.message, true)), 150);
}

// ============ utils ============
const $ = (sel, el = document) => el.querySelector(sel);
const $$ = (sel, el = document) => [...el.querySelectorAll(sel)];
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD' });
const money = (n) => fmt.format(Number(n) || 0);
const money0 = (n) => new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD', maximumFractionDigits: 0 }).format(Number(n) || 0);
const pct = (n) => `${(n * 100).toFixed(1)}%`;
const num = (v) => { const n = parseFloat(v); return isFinite(n) ? n : 0; };
const round2 = (n) => Math.round(n * 100) / 100;
const today = () => new Date().toISOString().slice(0, 10);
const yearOf = (d) => (d ? Number(String(d).slice(0, 4)) : null);
const prettyDate = (d) => {
  if (!d) return '—';
  const [y, m, dd] = d.split('-').map(Number);
  return new Date(y, m - 1, dd).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
};
const daysSince = (d) => Math.floor((Date.now() - new Date(d + 'T00:00:00').getTime()) / 86400000);

function toast(msg, bad) {
  const t = $('#toast');
  t.textContent = msg;
  t.className = 'toast show' + (bad ? ' bad' : '');
  clearTimeout(toast.t);
  toast.t = setTimeout(() => (t.className = 'toast'), Math.max(3200, msg.length * 60));
}

// ============ derived numbers ============

const year = () => Number(S.settings.year);
// Invoices for the selected year: by the invoice date (or paid date when there's no invoice date).
const invoicesInYear = () => S.invoices.filter((i) => yearOf(i.date || i.paidDate) === year());
// Taxable income is cash-basis: counted in the year the money arrived.
const paidInYear = () => S.invoices.filter((i) => i.status === 'paid' && yearOf(i.paidDate || i.date) === year());
const pendingInYear = () => S.invoices.filter((i) => i.status !== 'paid' && yearOf(i.date) === year());
const expensesInYear = () => S.expenses.filter((e) => yearOf(e.date) === year());

function expDeductible(e) {
  let base = e.category === 'Vehicle mileage' ? num(e.miles) * num(S.settings.mileageRate) : num(e.amount);
  base *= (e.businessPct === '' || e.businessPct == null ? 100 : num(e.businessPct)) / 100;
  if (e.category === 'Meals (50%)') base *= 0.5;
  return round2(base);
}

function totals() {
  const paid = paidInYear().reduce((a, i) => a + invAmount(i), 0);
  const pending = pendingInYear().reduce((a, i) => a + invAmount(i), 0);
  const writeoffs = expensesInYear().reduce((a, e) => a + expDeductible(e), 0);
  const gross = paid + (S.settings.includePending ? pending : 0);
  const st = S.settings;
  const tax = estimateTax({
    year: year(), filingStatus: st.filingStatus,
    grossIncome: gross, expenses: writeoffs,
    otherIncome: num(st.otherIncome), w2Wages: num(st.w2Wages),
    stateRate: num(st.stateRate), withholding: num(st.withholding), estimatedPaid: num(st.estimatedPaid),
  });
  return { paid, pending, writeoffs, gross, tax };
}

// ============ navigation ============
function showTab(name) {
  $$('.tab').forEach((t) => t.classList.toggle('active', t.dataset.tab === name));
  $$('.panel').forEach((p) => (p.hidden = p.id !== `panel-${name}`));
  history.replaceState(null, '', '#' + name);
  render();
  window.scrollTo(0, 0);
}

function render() {
  renderYearSelect();
  renderOverview();
  renderInvoices();
  renderTaxes();
  renderExpenses();
}

function renderYearSelect() {
  const ys = new Set([new Date().getFullYear(), year()]);
  S.invoices.forEach((i) => { const y = yearOf(i.date || i.paidDate); if (y) ys.add(y); });
  S.expenses.forEach((e) => { const y = yearOf(e.date); if (y) ys.add(y); });
  const sel = $('#yearSelect');
  const sorted = [...ys].sort((a, b) => b - a);
  sel.innerHTML = sorted.map((y) => `<option ${y === year() ? 'selected' : ''}>${y}</option>`).join('');
}

// ============ overview ============
function renderOverview() {
  const t = totals();
  $('#ov-tiles').innerHTML = `
    ${tile('Paid to you', money(t.paid), `${paidInYear().length} invoice${paidInYear().length === 1 ? '' : 's'} paid in ${year()}`)}
    ${tile('Waiting on', money(t.pending), `${pendingInYear().length} pending`, t.pending > 0 ? 'warn' : '')}
    ${tile('Write-offs', money(t.writeoffs), `${expensesInYear().length} expense${expensesInYear().length === 1 ? '' : 's'}`)}
    ${tile('Estimated tax', money(t.tax.total), t.tax.net > 0 ? `≈ ${pct(t.tax.effectiveOnBusiness)} of profit` : 'no profit yet')}
    ${tile('Kept after tax', money(Math.max(0, t.gross - t.writeoffs - t.tax.total)), 'income − expenses − tax')}
  `;
  const setAside = t.tax.net > 0 ? Math.ceil(t.tax.effectiveOnBusiness * 100) : 25;
  $('#ov-setaside').innerHTML = `Set aside about <strong>${setAside}%</strong> of every payment for taxes.`;

  // Monthly chart
  const months = Array.from({ length: 12 }, () => ({ paid: 0, pending: 0 }));
  paidInYear().forEach((i) => { const m = Number((i.paidDate || i.date).slice(5, 7)) - 1; if (m >= 0) months[m].paid += invAmount(i); });
  pendingInYear().forEach((i) => { const m = Number(i.date.slice(5, 7)) - 1; if (m >= 0) months[m].pending += invAmount(i); });
  renderChart($('#ov-chart'), months);

  // Pending list
  const pend = S.invoices.filter((i) => i.status !== 'paid').sort((a, b) => (a.date || '').localeCompare(b.date || ''));
  $('#ov-pending').innerHTML = pend.length ? pend.slice(0, 8).map((i) => `
      <li>
        <div><strong>${esc(i.client || 'No client')}</strong> <span class="muted">${esc(i.number ? '#' + i.number : '')}</span>
        <div class="muted small">${i.date ? `sent ${prettyDate(i.date)} · ${daysSince(i.date)} days ago` : 'no date'}</div></div>
        <div class="right"><div class="amt">${money(invAmount(i))}</div>
        <button class="btn tiny" data-markpaid="${i.id}">Mark paid</button></div>
      </li>`).join('') + (pend.length > 8 ? `<li class="muted small">+ ${pend.length - 8} more</li>` : '')
    : `<li class="empty">Nothing pending. Nice.</li>`;
}

function tile(label, value, sub, cls = '') {
  return `<div class="tile ${cls}"><div class="tile-label">${label}</div><div class="tile-value">${value}</div><div class="tile-sub">${esc(sub)}</div></div>`;
}

function renderChart(el, months) {
  const names = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const max = Math.max(1, ...months.map((m) => m.paid + m.pending));
  const step = niceStep(max / 4);
  const top = Math.ceil(max / step) * step;
  const W = 640, H = 220, L = 52, R = 8, T = 10, B = 24;
  const bw = (W - L - R) / 12;
  const y = (v) => T + (H - T - B) * (1 - v / top);
  let s = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Income by month in ${year()}">`;
  for (let v = 0; v <= top + 1e-6; v += step) {
    s += `<line class="grid" x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}"/><text class="axis" x="${L - 6}" y="${y(v) + 4}" text-anchor="end">${shortMoney(v)}</text>`;
  }
  months.forEach((m, i) => {
    const x = L + i * bw + 3, w = bw - 6;
    const yPaid = y(m.paid), yTop = y(m.paid + m.pending);
    const tip = `${names[i]} ${year()}: paid ${money(m.paid)}, pending ${money(m.pending)}`;
    if (m.paid > 0) s += `<path class="bar-paid" d="${barPath(x, yPaid, w, y(0) - yPaid, m.pending > 0 ? 0 : 4)}"/>`;
    if (m.pending > 0) s += `<path class="bar-pending" d="${barPath(x, yTop, w, Math.max(0, yPaid - yTop - (m.paid > 0 ? 2 : 0)), 4)}"/>`;
    s += `<rect class="hit" x="${L + i * bw}" y="${T}" width="${bw}" height="${H - T - B}" data-tip="${esc(tip)}"><title>${esc(tip)}</title></rect>`;
    s += `<text class="axis" x="${x + w / 2}" y="${H - 6}" text-anchor="middle">${names[i]}</text>`;
  });
  s += `<line class="baseline" x1="${L}" x2="${W - R}" y1="${y(0)}" y2="${y(0)}"/></svg>`;
  el.innerHTML = s;
  // table view for accessibility
  $('#ov-chart-table').innerHTML = `<table class="mini"><thead><tr><th>Month</th><th>Paid</th><th>Pending</th></tr></thead><tbody>${months.map((m, i) => `<tr><td>${names[i]}</td><td>${money(m.paid)}</td><td>${money(m.pending)}</td></tr>`).join('')}</tbody></table>`;
}
// bar with rounded top corners only, anchored at baseline
function barPath(x, y, w, h, r) {
  if (h <= 0) return '';
  r = Math.min(r, h, w / 2);
  return `M${x},${y + h}V${y + r}Q${x},${y} ${x + r},${y}H${x + w - r}Q${x + w},${y} ${x + w},${y + r}V${y + h}Z`;
}
function niceStep(raw) {
  const p = Math.pow(10, Math.floor(Math.log10(raw)));
  for (const m of [1, 2, 2.5, 5, 10]) if (raw <= m * p) return m * p;
  return 10 * p;
}
const shortMoney = (v) => (v >= 1000 ? `$${(v / 1000).toFixed(v % 1000 ? 1 : 0)}k` : `$${v}`);

// ============ invoices ============
let invFilter = 'all';
let invSearch = '';
const expanded = new Set();

const LINE_COLS = [
  ['date', 'Date'], ['job', 'Job title / description'], ['in', 'In'], ['out', 'Out'], ['hours', 'Hours'],
  ['ot', 'OT'], ['dt', 'DT'], ['rate', 'Rate'], ['subtotal', 'Subtotal'], ['perDiem', 'Per diem'],
  ['expenses', 'Expenses'], ['total', 'Total'],
];
const NUM_KEYS = new Set(['hours', 'ot', 'dt', 'rate', 'subtotal', 'perDiem', 'expenses', 'total']);
const MONEY_KEYS = new Set(['rate', 'subtotal', 'perDiem', 'expenses', 'total']);
const blankish = (v) => v === '' || v == null;
const fmtCell = (k, v) => (blankish(v) ? '' : k === 'date' ? shortDate(v) : MONEY_KEYS.has(k) ? money(v) : NUM_KEYS.has(k) ? String(+v) : String(v));
const shortDate = (d) => { const [y, m, dd] = d.split('-').map(Number); return `${m}/${dd}/${String(y).slice(2)}`; };
const rules = () => ({ dayMin: 10, otAfter: 10, dtAfter: 16, otMult: 1.5, dtMult: 2, ...(S.settings.payRules || {}) });

// --- time math ---
function parseTime(s) {
  const t = String(s || '').trim().toLowerCase().replace(/\s+/g, '').replace(/\./g, '');
  const m = t.match(/^(\d{1,2})(?::?(\d{2}))?(a|p)?m?$/);
  if (!m) return null;
  let h = +m[1];
  const min = +(m[2] || 0);
  if (h > 24 || min > 59) return null;
  if (m[3]) h = (h % 12) + (m[3] === 'p' ? 12 : 0);
  return h * 60 + min;
}
function workedHours(a, b) {
  const s = parseTime(a), e = parseTime(b);
  if (s == null || e == null) return null;
  let d = e - s;
  if (d <= 0) d += 24 * 60; // past midnight
  return Math.round((d / 60) * 4) / 4;
}

// Recalculate whatever depends on the field that changed:
// in/out → hours → OT/DT → subtotal → total
function recalcLine(l, key) {
  const R = rules();
  let k = key;
  if (k === 'in' || k === 'out') {
    const w = workedHours(l.in, l.out);
    if (w == null) return;
    l.hours = Math.max(w, R.dayMin);
    k = 'hours';
  }
  if (k === 'hours') {
    if (blankish(l.hours)) { l.ot = ''; l.dt = ''; }
    else {
      const h = +l.hours;
      l.ot = round2(Math.max(0, Math.min(h, R.dtAfter) - R.otAfter)) || '';
      l.dt = round2(Math.max(0, h - R.dtAfter)) || '';
    }
  }
  if (['hours', 'ot', 'dt', 'rate'].includes(k) && !blankish(l.rate)) {
    const h = blankish(l.hours) ? R.dayMin : +l.hours;
    const ot = num(l.ot), dt = num(l.dt), r = +l.rate;
    l.subtotal = round2(r * (h - ot - dt) + r * R.otMult * ot + r * R.dtMult * dt);
  }
  if (k !== 'total') {
    const any = !blankish(l.subtotal) || !blankish(l.perDiem) || !blankish(l.expenses);
    l.total = any ? round2(num(l.subtotal) + num(l.perDiem) + num(l.expenses)) : '';
  }
}

const linesSum = (lines) => round2((lines || []).reduce((a, l) => a + Importers.lineTotal(l), 0));
const hasOverride = (i) => !blankish(i.amountOverride);
function invAmount(i) {
  if (i.lines && i.lines.length) return hasOverride(i) ? num(i.amountOverride) : linesSum(i.lines);
  return (!blankish(i.hours) && !blankish(i.rate) && !i.flat) ? round2(num(i.hours) * num(i.rate)) : num(i.amount);
}
const invHours = (i) => (i.lines && i.lines.length ? i.lines.reduce((a, l) => a + num(l.hours), 0) : num(i.hours));
function mainRate(lines) {
  const c = {};
  lines.map((l) => l.rate).filter((r) => !blankish(r) && +r).forEach((r) => (c[r] = (c[r] || 0) + 1));
  const top = Object.entries(c).sort((a, b) => b[1] - a[1])[0];
  return top ? Number(top[0]) : '';
}

// --- list ---
function renderInvoices() {
  const list = invoicesInYear()
    .filter((i) => invFilter === 'all' || (invFilter === 'paid' ? i.status === 'paid' : i.status !== 'paid'))
    .filter((i) => !invSearch || `${i.client} ${i.number} ${i.description} ${i.location || ''} ${(i.lines || []).map((l) => l.job).join(' ')}`.toLowerCase().includes(invSearch))
    .sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const all = invoicesInYear();
  const sum = (arr) => arr.reduce((a, i) => a + invAmount(i), 0);
  const hours = all.reduce((a, i) => a + invHours(i), 0);
  $('#inv-summary').innerHTML = `
    <span>Invoiced in ${year()}: <strong>${money(sum(all))}</strong></span>
    <span>Paid: <strong>${money(sum(all.filter((i) => i.status === 'paid')))}</strong></span>
    <span>Pending: <strong class="warn-text">${money(sum(all.filter((i) => i.status !== 'paid')))}</strong></span>
    <span>Hours: <strong>${hours.toLocaleString('en-US', { maximumFractionDigits: 2 })}</strong></span>`;

  $('#inv-rows').innerHTML = list.length ? list.map((i) => {
    const n = (i.lines || []).length;
    const days = (i.lines || []).filter((l) => l.date).length;
    const open = expanded.has(i.id);
    const sub = [i.location, i.description].filter(Boolean).join(' · ');
    return `
    <tr class="${open ? 'open' : ''}">
      <td data-l="Date">${prettyDate(i.date)}</td>
      <td data-l="Invoice">${esc(i.number || '—')}</td>
      <td data-l="Client"><strong>${esc(i.client || '—')}</strong>${sub ? `<div class="muted small">${esc(sub)}</div>` : ''}
        ${n ? `<button class="linkbtn small" data-toggleinv="${i.id}">${open ? '▾ Hide' : '▸ Show'} ${days} day${days === 1 ? '' : 's'}</button>` : ''}</td>
      <td data-l="Hours" class="num">${invHours(i) ? +invHours(i).toFixed(2) : '—'}</td>
      <td data-l="Rate" class="num">${!blankish(i.rate) ? money(i.rate) : '—'}</td>
      <td data-l="Amount" class="num"><strong>${money(invAmount(i))}</strong></td>
      <td data-l="Status">${i.status === 'paid'
        ? `<span class="pill paid">✓ Paid</span><div class="muted small">${i.paidDate ? prettyDate(i.paidDate) : ''}</div>`
        : `<span class="pill pending">● Pending</span><div><button class="btn tiny" data-markpaid="${i.id}">Mark paid</button></div>`}</td>
      <td class="actions">
        ${i.fileId ? `<button class="icon" title="View original file" data-viewfile="${i.fileId}">📎</button>` : ''}
        <button class="icon" title="View / print invoice" data-printinv="${i.id}">🖨</button>
        <button class="icon" title="Edit" data-editinv="${i.id}">✎</button>
        <button class="icon" title="Delete" data-delinv="${i.id}">🗑</button>
      </td>
    </tr>
    ${n && open ? `<tr class="detail"><td colspan="8">${linesTableHTML(i)}</td></tr>` : ''}`;
  }).join('')
    : `<tr><td colspan="8" class="empty">No ${invFilter === 'all' ? '' : invFilter + ' '}invoices for ${year()} yet. Add one above, or bring in your old ones on the Import tab.</td></tr>`;

  const clients = [...new Set(S.invoices.map((i) => i.client).filter(Boolean))].sort();
  $('#clientList').innerHTML = clients.map((c) => `<option value="${esc(c)}">`).join('');
}

// Read-only table of an invoice's rows (used in the list and the print view)
function linesTableHTML(i, forPrint) {
  const lines = i.lines || [];
  const show = LINE_COLS.filter(([k]) => !['perDiem', 'expenses'].includes(k) || lines.some((l) => !blankish(l[k])));
  const tot = (k) => round2(lines.reduce((a, l) => a + num(l[k]), 0));
  const totalKeys = new Set(['hours', 'ot', 'dt', 'subtotal', 'perDiem', 'expenses', 'total']);
  const notes = lines.filter((l) => l.expNote).map((l) => `${l.date ? shortDate(l.date) : esc(l.job)}: ${esc(l.expNote)}`);
  const sum = linesSum(lines);
  const mismatch = hasOverride(i) && Math.abs(sum - num(i.amountOverride)) > 0.01;
  return `
    <table class="lineview${forPrint ? ' print' : ''}">
      <thead><tr>${show.map(([k, h]) => `<th class="${NUM_KEYS.has(k) ? 'num' : ''}">${forPrint && k === 'hours' ? 'Total Hours' : h}</th>`).join('')}</tr></thead>
      <tbody>${lines.map((l) => `<tr>${show.map(([k]) => {
        const v = k === 'total' ? (blankish(l.total) ? Importers.lineTotal(l) || '' : l.total) : l[k];
        return `<td class="${NUM_KEYS.has(k) ? 'num' : ''}">${esc(fmtCell(k, v))}</td>`;
      }).join('')}</tr>`).join('')}</tbody>
      <tfoot><tr>${show.map(([k], idx) => `<td class="${NUM_KEYS.has(k) ? 'num' : ''}">${idx === 0 ? 'Total' : totalKeys.has(k) && (k === 'total' || lines.some((l) => !blankish(l[k])))
        ? esc(k === 'total' ? money(invAmount(i)) : MONEY_KEYS.has(k) ? money(tot(k)) : String(tot(k)))
        : ''}</td>`).join('')}</tr></tfoot>
    </table>
    ${notes.length ? `<div class="muted small">Expenses: ${notes.join(' · ')}</div>` : ''}
    ${mismatch && !forPrint ? `<div class="warn-text small">The rows add up to ${money(sum)}; the invoice total billed is ${money(i.amountOverride)}.</div>` : ''}`;
}

function printInvoice(id) {
  const i = S.invoices.find((x) => x.id === id);
  if (!i) return;
  const area = $('#printArea');
  const name = S.settings.yourName || '';
  const body = i.lines && i.lines.length ? linesTableHTML(i, true)
    : `<table class="lineview print"><thead><tr><th>Date</th><th>Description</th><th class="num">Hours</th><th class="num">Rate</th><th class="num">Total</th></tr></thead>
       <tbody><tr><td>${esc(i.date ? shortDate(i.date) : '')}</td><td>${esc(i.description)}</td><td class="num">${esc(i.hours)}</td><td class="num">${blankish(i.rate) ? '' : money(i.rate)}</td><td class="num">${money(invAmount(i))}</td></tr></tbody></table>`;
  area.innerHTML = `
    <div class="print-head">
      <span>Name: ${esc(name)}</span><span>Event: ${esc(i.client || '')}</span>
      <span>Location: ${esc(i.location || '')}</span><span>Invoice number: ${esc(i.number || '')}</span>
    </div>
    ${body}
    <div class="print-actions"><button class="btn primary" id="printNow">Print / save as PDF</button> <button class="btn" id="printClose">Close</button>
      ${name ? '' : '<span class="muted small">Tip: add your name under “Pay rules &amp; your name” on the invoice form.</span>'}</div>`;
  area.hidden = false;
  document.body.classList.add('printing');
  $('#printNow').onclick = () => window.print();
  $('#printClose').onclick = closePrint;
  window.scrollTo(0, 0);
}
function closePrint() {
  $('#printArea').hidden = true;
  document.body.classList.remove('printing');
}

// --- editor ---
let formLines = [];

function newLine(prev) {
  const l = {
    date: prev && prev.date ? nextDay(prev.date) : today(),
    job: prev ? prev.job : '', in: '', out: '', hours: '', ot: '', dt: '',
    rate: prev && !blankish(prev.rate) ? prev.rate : (S.settings.defaultRate || ''),
    subtotal: '', perDiem: prev ? prev.perDiem : '', expenses: '', total: '',
  };
  if (!blankish(l.rate)) recalcLine(l, 'rate'); else recalcLine(l, 'perDiem');
  return l;
}
const nextDay = (d) => { const [y, m, dd] = d.split('-').map(Number); const t = new Date(Date.UTC(y, m - 1, dd + 1)); return t.toISOString().slice(0, 10); };

function renderLines() {
  $('#lineRows').innerHTML = formLines.map((l, i) => `
    <tr data-i="${i}">
      <td><input type="date" data-k="date" value="${esc(l.date)}"></td>
      <td><input data-k="job" value="${esc(l.job)}" class="w-job" placeholder="e.g. Media Server / Records"></td>
      <td><input data-k="in" value="${esc(l.in)}" class="w-time" placeholder="8am"></td>
      <td><input data-k="out" value="${esc(l.out)}" class="w-time" placeholder="6pm"></td>
      ${['hours', 'ot', 'dt', 'rate', 'subtotal', 'perDiem', 'expenses', 'total'].map((k) =>
        `<td><input type="number" step="any" inputmode="decimal" data-k="${k}" value="${esc(l[k])}" class="w-n${k === 'total' ? ' w-total' : ''}"></td>`).join('')}
      <td><button type="button" class="icon" title="Remove this row" data-delline="${i}">✕</button></td>
    </tr>${l.expNote ? `<tr class="note-row"><td></td><td colspan="12" class="muted small">Expenses: ${esc(l.expNote)}</td></tr>` : ''}`).join('');
  renderLineTotals();
}

function syncRow(tr, l, except) {
  for (const inp of $$('input[data-k]', tr)) if (inp !== except) inp.value = l[inp.dataset.k] ?? '';
}

function renderLineTotals() {
  const f = $('#invForm');
  const t = (k) => round2(formLines.reduce((a, l) => a + num(l[k]), 0));
  const sum = linesSum(formLines);
  $('#lineTotals').innerHTML = `<tr><td colspan="4">Total</td>${['hours', 'ot', 'dt'].map((k) => `<td class="num">${t(k) || ''}</td>`).join('')}<td></td>
    ${['subtotal', 'perDiem', 'expenses'].map((k) => `<td class="num">${t(k) ? money(t(k)) : ''}</td>`).join('')}<td class="num"><strong>${money(sum)}</strong></td><td></td></tr>`;
  const ov = f.amountOverride.value;
  $('#inv-calc').innerHTML = !blankish(ov) && Math.abs(num(ov) - sum) > 0.01
    ? `Rows add up to ${money(sum)} · invoice total billed: <strong>${money(ov)}</strong>`
    : `Invoice total: <strong>${money(sum)}</strong>`;
  f.amountOverride.placeholder = sum ? `${sum.toFixed(2)} (from rows)` : 'from rows';
}

function renderRulesSummary() {
  const R = rules();
  $('#rulesSummary').textContent = `Pay rules: ${R.dayMin}-hr day minimum · OT ×${R.otMult} after ${R.otAfter} hrs · DT ×${R.dtMult} after ${R.dtAfter} hrs`;
  for (const k of ['dayMin', 'otAfter', 'dtAfter', 'otMult', 'dtMult']) { const el = $(`#rule-${k}`); if (document.activeElement !== el) el.value = R[k]; }
  const yn = $('#rule-yourName'); if (document.activeElement !== yn) yn.value = S.settings.yourName || '';
}

function resetInvForm() {
  const f = $('#invForm');
  f.reset();
  f.id.value = '';
  f.date.value = today();
  f.amountOverride.value = '';
  formLines = [newLine()];
  formLines[0].date = today();
  renderLines();
  $('#inv-paiddate-wrap').hidden = true;
  $('#invFormTitle').textContent = 'New invoice';
  $('#invSubmit').textContent = 'Add invoice';
  $('#invCancel').hidden = true;
  renderRulesSummary();
}

function nextInvoiceNumber() {
  const nums = S.invoices.map((i) => String(i.number || '')).map((n) => n.match(/^(.*?)(\d+)$/)).filter(Boolean);
  if (!nums.length) return '';
  nums.sort((a, b) => Number(b[2]) - Number(a[2]));
  const [, prefix, d] = nums[0];
  return prefix + String(Number(d) + 1).padStart(d.length, '0');
}

function submitInvoice(e) {
  e.preventDefault();
  const f = e.target;
  const lines = formLines.filter((l) => l.date || l.job || LINE_COLS.some(([k]) => NUM_KEYS.has(k) && !blankish(l[k])));
  if (!lines.length) { toast('Add at least one day.', true); return; }
  const dates = lines.map((l) => l.date).filter(Boolean).sort();
  const inv = {
    id: f.id.value || uid(),
    client: f.client.value.trim(),
    location: f.location.value.trim(),
    number: f.number.value.trim(),
    date: f.date.value || dates[dates.length - 1] || today(),
    description: f.description.value.trim(),
    lines: lines.map((l) => ({ ...l })),
    amountOverride: f.amountOverride.value === '' ? '' : num(f.amountOverride.value),
    status: f.status.value,
    paidDate: f.status.value === 'paid' ? (f.paidDate.value || today()) : '',
  };
  inv.hours = round2(invHours(inv)) || '';
  inv.rate = mainRate(inv.lines);
  inv.amount = invAmount(inv);
  if (!inv.amount) { toast('This invoice adds up to $0 — add a rate or amounts.', true); return; }
  const existing = S.invoices.find((i) => i.id === inv.id);
  if (existing) { delete existing.flat; Object.assign(existing, inv); } else S.invoices.push(inv);
  if (inv.rate) S.settings.defaultRate = inv.rate;
  save();
  toast(existing ? 'Invoice updated' : `Invoice added — ${money(inv.amount)}`);
  resetInvForm();
  render();
}

function editInvoice(id) {
  const i = S.invoices.find((x) => x.id === id);
  if (!i) return;
  showTab('invoices');
  const f = $('#invForm');
  for (const k of ['client', 'location', 'number', 'date', 'description', 'status', 'paidDate']) f[k].value = i[k] ?? '';
  f.id.value = i.id;
  if (i.lines && i.lines.length) {
    formLines = i.lines.map((l) => ({ ...l }));
    f.amountOverride.value = i.amountOverride ?? '';
  } else {
    // older single-line invoice → one row
    const amt = invAmount(i);
    formLines = [{ date: i.date, job: i.description || '', in: '', out: '', hours: i.hours ?? '', ot: '', dt: '', rate: i.rate ?? '', subtotal: amt, perDiem: '', expenses: '', total: amt }];
    f.amountOverride.value = '';
  }
  renderLines();
  $('#inv-paiddate-wrap').hidden = i.status !== 'paid';
  $('#invFormTitle').textContent = `Edit invoice${i.number ? ' #' + i.number : ''}`;
  $('#invSubmit').textContent = 'Save changes';
  $('#invCancel').hidden = false;
  f.scrollIntoView({ behavior: 'smooth' });
  f.client.focus();
}

function wireLineEditor() {
  const tbody = $('#lineRows');
  tbody.addEventListener('input', (e) => {
    const inp = e.target.closest('input[data-k]');
    if (!inp) return;
    const tr = inp.closest('tr[data-i]');
    const l = formLines[+tr.dataset.i];
    const k = inp.dataset.k;
    l[k] = NUM_KEYS.has(k) ? (inp.value === '' ? '' : +inp.value) : inp.value;
    recalcLine(l, k);
    syncRow(tr, l, inp);
    renderLineTotals();
  });
  tbody.addEventListener('click', (e) => {
    const b = e.target.closest('[data-delline]');
    if (!b) return;
    formLines.splice(+b.dataset.delline, 1);
    if (!formLines.length) formLines.push(newLine());
    renderLines();
  });
  $('#addLine').addEventListener('click', () => {
    formLines.push(newLine(formLines[formLines.length - 1]));
    renderLines();
    const rows = $$('#lineRows tr[data-i]');
    $('input[data-k="in"]', rows[rows.length - 1]).focus();
  });
  $('#invForm').amountOverride.addEventListener('input', renderLineTotals);
  $('#rulesToggle').addEventListener('click', () => { $('#rulesPanel').hidden = !$('#rulesPanel').hidden; });
  $('#rulesPanel').addEventListener('input', (e) => {
    const k = e.target.id.replace('rule-', '');
    if (k === 'yourName') S.settings.yourName = e.target.value;
    else if (e.target.value !== '') S.settings.payRules = { ...rules(), [k]: +e.target.value };
    save();
    renderRulesSummary();
  });
}

async function markPaid(id) {
  const i = S.invoices.find((x) => x.id === id);
  if (!i) return;
  const d = await askDate(`When did ${i.client || 'the client'} pay ${money(invAmount(i))}?`);
  if (!d) return;
  i.status = 'paid';
  i.paidDate = d;
  save();
  toast(`Marked paid — ${money(invAmount(i))}`);
  render();
}

function askDate(message) {
  return new Promise((resolve) => {
    const dlg = $('#dateDialog');
    $('#dateDialogMsg').textContent = message;
    $('#dateDialogInput').value = today();
    dlg.showModal();
    dlg.onclose = () => resolve(dlg.returnValue === 'ok' ? $('#dateDialogInput').value || today() : null);
  });
}

async function deleteInvoice(id) {
  const i = S.invoices.find((x) => x.id === id);
  if (!i || !confirm(`Delete invoice ${i.number ? '#' + i.number + ' ' : ''}for ${i.client || 'no client'} (${money(invAmount(i))})?`)) return;
  S.invoices = S.invoices.filter((x) => x.id !== id);
  if (i.fileId && !S.invoices.some((x) => x.fileId === i.fileId)) await DB.delFile(i.fileId);
  save();
  render();
}

// ============ taxes ============
function renderTaxes() {
  const t = totals();
  const x = t.tax;
  const st = S.settings;
  const f = $('#taxSettings');
  for (const k of ['filingStatus', 'stateRate', 'otherIncome', 'w2Wages', 'withholding', 'estimatedPaid', 'mileageRate']) {
    if (document.activeElement !== f[k]) f[k].value = st[k];
  }
  f.includePending.checked = !!st.includePending;

  $('#tax-headline').innerHTML = `
    <div class="hero-label">Estimated ${year()} tax bill</div>
    <div class="hero-value">${money0(x.total)}</div>
    <div class="hero-sub">${x.paid > 0
      ? (x.remaining > 0 ? `You've paid ${money0(x.paid)} — about <strong>${money0(x.remaining)}</strong> still to go.` : `You've paid ${money0(x.paid)} — you may be <strong>overpaid by ${money0(-x.remaining)}</strong>.`)
      : `Based on ${money0(t.gross)} income${st.includePending && t.pending ? ' (including pending)' : ''} and ${money0(t.writeoffs)} in write-offs.`}</div>
    ${!x.exactYear ? `<div class="note">Using ${x.usedYear} tax tables for ${year()} — update when the IRS publishes new numbers.</div>` : ''}`;

  const row = (label, value, cls = '', hint = '') => `<tr class="${cls}"><td>${label}${hint ? `<div class="muted small">${hint}</div>` : ''}</td><td class="num">${value}</td></tr>`;
  $('#tax-breakdown').innerHTML = `
    ${row('Paid invoices', money(t.paid))}
    ${st.includePending ? row('Pending invoices', money(t.pending), '', 'Counted because “include pending” is on') : ''}
    ${row('Write-offs', '− ' + money(t.writeoffs))}
    ${row('Business profit', money(x.net + x.loss), 'sub')}
    ${row('Self-employment tax', money(x.seTax), '', `15.3% Social Security + Medicare on 92.35% of profit${x.ssTax < x.seBase * 0.124 - 1 ? ' (Social Security capped)' : ''}`)}
    ${x.addlMedicare ? row('Additional Medicare tax', money(x.addlMedicare), '', '0.9% over the threshold') : ''}
    ${num(st.otherIncome) ? row('Other income (W-2 etc.)', money(num(st.otherIncome))) : ''}
    ${row('Half of SE tax deduction', '− ' + money(x.halfSE))}
    ${row('Standard deduction', '− ' + money(x.standard))}
    ${row('Qualified business income deduction', '− ' + money(x.qbi), '', x.overQbiThreshold ? '⚠ Your income is above the QBI limit; this deduction may be smaller. Check with a tax pro.' : '20% of business profit')}
    ${row('Taxable income', money(x.taxable), 'sub')}
    ${row('Federal income tax', money(x.federalIncomeTax), '', `Top bracket: ${(x.marginal * 100).toFixed(0)}%`)}
    ${num(st.stateRate) ? row(`State income tax (${num(st.stateRate)}%)`, money(x.stateTax)) : row('State income tax', '—', '', 'Add your state rate below')}
    ${row('Estimated total tax', money(x.total), 'total')}
    ${x.paid ? row('Already paid (withholding + estimates)', '− ' + money(x.paid)) : ''}
    ${x.paid ? row(x.remaining >= 0 ? 'Still owed' : 'Possible refund', money(Math.abs(x.remaining)), 'total') : ''}
  `;

  // Quarterly payments
  const qs = quarterlyDueDates(year());
  const perQ = Math.max(0, (x.total - num(st.withholding)) / 4);
  const t0 = today();
  const nextIdx = qs.findIndex((q) => q.due >= t0);
  $('#tax-quarters').innerHTML = qs.map((q, idx) => `
    <li class="${q.due < t0 ? 'past' : ''} ${idx === nextIdx ? 'next' : ''}">
      <div><strong>${q.label}</strong> <span class="muted small">${q.period}</span></div>
      <div class="muted small">due ${prettyDate(q.due)}${idx === nextIdx ? ' · next' : ''}</div>
      <div class="amt">${money0(perQ)}</div>
    </li>`).join('');
}

function onTaxSettingChange(e) {
  const el = e.target;
  if (!el.name) return;
  S.settings[el.name] = el.type === 'checkbox' ? el.checked : (el.tagName === 'SELECT' ? el.value : (el.value === '' ? 0 : num(el.value)));
  save();
  renderOverview();
  renderTaxes();
  renderExpenses();
}

// ============ write-offs ============
const thumbURLs = new Map();

async function renderExpenses() {
  const list = expensesInYear().sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  const byCat = {};
  list.forEach((e) => { byCat[e.category] = (byCat[e.category] || 0) + expDeductible(e); });
  const totalW = list.reduce((a, e) => a + expDeductible(e), 0);
  $('#exp-summary').innerHTML = `<span>Total write-offs in ${year()}: <strong>${money(totalW)}</strong></span>` +
    Object.entries(byCat).sort((a, b) => b[1] - a[1]).map(([c, v]) => `<span class="chip">${esc(c)} <strong>${money0(v)}</strong></span>`).join('');

  const needs = list.filter((e) => !(num(e.amount) || num(e.miles))).length;
  $('#exp-needs').hidden = !needs;
  $('#exp-needs').textContent = `${needs} receipt${needs === 1 ? ' needs' : 's need'} an amount — click ✎ to fill ${needs === 1 ? 'it' : 'them'} in.`;

  $('#exp-rows').innerHTML = list.length ? list.map((e) => {
    const missing = !(num(e.amount) || num(e.miles));
    const amt = e.category === 'Vehicle mileage' ? `${num(e.miles)} mi` : money(e.amount);
    return `
    <tr class="${missing ? 'needs' : ''}">
      <td class="thumbcell">${(e.fileIds || []).map((fid) => `<button class="thumb" data-viewfile="${fid}" data-thumb="${fid}" title="View receipt"></button>`).join('') || '<span class="muted small">—</span>'}</td>
      <td data-l="Date">${prettyDate(e.date)}</td>
      <td data-l="Vendor"><strong>${esc(e.vendor || (missing ? 'New receipt' : '—'))}</strong>${e.notes ? `<div class="muted small">${esc(e.notes)}</div>` : ''}</td>
      <td data-l="Category">${esc(e.category)}${num(e.businessPct) && num(e.businessPct) < 100 ? `<div class="muted small">${num(e.businessPct)}% business</div>` : ''}</td>
      <td data-l="Amount" class="num">${missing ? '<span class="warn-text">add amount</span>' : amt}</td>
      <td data-l="Deductible" class="num"><strong>${money(expDeductible(e))}</strong></td>
      <td class="actions">
        <button class="icon" title="Edit" data-editexp="${e.id}">✎</button>
        <button class="icon" title="Delete" data-delexp="${e.id}">🗑</button>
      </td>
    </tr>`;
  }).join('') : `<tr><td colspan="7" class="empty">No write-offs for ${year()} yet. Drop receipts above or type one in.</td></tr>`;

  // Load thumbnails lazily
  for (const btn of $$('[data-thumb]')) {
    const id = btn.dataset.thumb;
    let url = thumbURLs.get(id);
    let type = thumbURLs.get(id + ':type');
    if (!url) {
      const f = await DB.getFile(id);
      if (!f) { btn.textContent = '?'; continue; }
      url = URL.createObjectURL(f.blob);
      type = f.type || '';
      thumbURLs.set(id, url); thumbURLs.set(id + ':type', type);
      thumbURLs.set(id + ':name', f.name);
    }
    if (type.startsWith('image/') && !/heic|heif/.test(type)) btn.style.backgroundImage = `url("${url}")`;
    else btn.textContent = type.includes('pdf') ? 'PDF' : 'FILE';
  }
}

function expFormSync() {
  const f = $('#expForm');
  const isMiles = f.category.value === 'Vehicle mileage';
  $('#exp-amount-wrap').hidden = isMiles;
  $('#exp-miles-wrap').hidden = !isMiles;
  $('#exp-mileage-note').textContent = isMiles ? `× ${money(S.settings.mileageRate)}/mile = ${money(num(f.miles.value) * num(S.settings.mileageRate))}` : '';
  $('#exp-meals-note').hidden = f.category.value !== 'Meals (50%)';
}

let pendingExpFiles = [];
function resetExpForm() {
  const f = $('#expForm');
  f.reset();
  f.id.value = '';
  f.date.value = today();
  f.businessPct.value = 100;
  pendingExpFiles = [];
  $('#exp-attached').innerHTML = '';
  $('#expSubmit').textContent = 'Add write-off';
  $('#expCancel').hidden = true;
  expFormSync();
}

async function submitExpense(e) {
  e.preventDefault();
  const f = e.target;
  const id = f.id.value || uid();
  const existing = S.expenses.find((x) => x.id === id);
  const fileIds = existing ? [...(existing.fileIds || [])] : [];
  for (const file of pendingExpFiles) fileIds.push(await storeFile(file));
  const exp = {
    id, date: f.date.value, vendor: f.vendor.value.trim(), category: f.category.value,
    amount: f.amount.value === '' ? '' : num(f.amount.value),
    miles: f.miles.value === '' ? '' : num(f.miles.value),
    businessPct: f.businessPct.value === '' ? 100 : num(f.businessPct.value),
    notes: f.notes.value.trim(), fileIds,
  };
  if (existing) Object.assign(existing, exp); else S.expenses.push(exp);
  save();
  toast(existing ? 'Write-off updated' : `Write-off added — ${money(expDeductible(exp))} deductible`);
  resetExpForm();
  render();
}

function editExpense(id) {
  const x = S.expenses.find((e) => e.id === id);
  if (!x) return;
  const f = $('#expForm');
  for (const k of ['date', 'vendor', 'category', 'amount', 'miles', 'businessPct', 'notes']) f[k].value = x[k] ?? '';
  f.id.value = x.id;
  pendingExpFiles = [];
  $('#exp-attached').innerHTML = (x.fileIds || []).length ? `${x.fileIds.length} file${x.fileIds.length > 1 ? 's' : ''} attached · ` + x.fileIds.map((fid) => `<button type="button" class="linkbtn" data-viewfile="${fid}">view</button>`).join(' ') : '';
  $('#expSubmit').textContent = 'Save changes';
  $('#expCancel').hidden = false;
  expFormSync();
  f.scrollIntoView({ behavior: 'smooth' });
  (num(x.amount) ? f.vendor : f.amount).focus();
}

async function deleteExpense(id) {
  const x = S.expenses.find((e) => e.id === id);
  if (!x || !confirm(`Delete ${x.vendor || 'this write-off'}${num(x.amount) ? ` (${money(x.amount)})` : ''}? Attached receipts are deleted too.`)) return;
  S.expenses = S.expenses.filter((e) => e.id !== id);
  for (const fid of x.fileIds || []) await DB.delFile(fid);
  save();
  render();
}

async function storeFile(file) {
  const id = uid();
  await DB.putFile(id, { id, name: file.name, type: file.type || guessType(file.name), blob: file, added: Date.now() });
  return id;
}
const guessType = (n) => (/\.pdf$/i.test(n) ? 'application/pdf' : /\.(jpe?g)$/i.test(n) ? 'image/jpeg' : /\.png$/i.test(n) ? 'image/png' : /\.hei[cf]$/i.test(n) ? 'image/heic' : '');

// Dropping receipts: each file becomes its own write-off with the file attached.
async function addReceipts(files) {
  files = [...files];
  if (!files.length) return;
  let added = 0, firstId = null;
  for (const file of files) {
    const guess = await Importers.readReceiptFile(file);
    const id = uid();
    const fileId = await storeFile(file);
    S.expenses.push({
      id, date: guess.date || today(), vendor: guess.vendor || file.name.replace(/\.[^.]+$/, ''),
      category: 'Other', amount: guess.amount || '', miles: '', businessPct: 100, notes: '', fileIds: [fileId],
    });
    firstId ??= id;
    added++;
  }
  save();
  await renderExpenses();
  renderOverview(); renderTaxes();
  toast(`${added} receipt${added > 1 ? 's' : ''} added — check the amount and category.`);
  if (added === 1) editExpense(firstId);
}

// ============ file viewer ============
async function viewFile(id) {
  const f = await DB.getFile(id);
  if (!f) return toast('File not found', true);
  const url = URL.createObjectURL(f.blob);
  const dlg = $('#fileDialog');
  $('#fileDialogName').textContent = f.name;
  $('#fileDialogOpen').href = url;
  $('#fileDialogOpen').download = f.name;
  const body = $('#fileDialogBody');
  if ((f.type || '').startsWith('image/')) body.innerHTML = `<img src="${url}" alt="${esc(f.name)}">`;
  else if ((f.type || '').includes('pdf')) body.innerHTML = `<iframe src="${url}" title="${esc(f.name)}"></iframe>`;
  else body.innerHTML = `<p class="muted">Preview not available. Use “Download” to open it.</p>`;
  dlg.showModal();
  dlg.onclose = () => setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// ============ import ============
let importBatch = { drafts: [], tables: [] };

// A write-off list (JSON with kind "writeoffs") is added to what's already here, never replacing it.
// Items whose id is already in the tracker are skipped, so adding the same list twice is harmless.
async function readWriteoffPack(file) {
  if (!/\.json$/i.test(file.name) && file.type !== 'application/json') return null;
  let j; try { j = JSON.parse(await file.text()); } catch { return null; }
  return j && j.app === 'finances' && j.kind === 'writeoffs' && Array.isArray(j.expenses) ? j : null;
}
function addWriteoffPack(j) {
  const have = new Set(S.expenses.map((e) => e.id));
  const fresh = j.expenses.filter((e) => e && e.date && !have.has(e.id)).map((e) => ({
    id: e.id || uid(), date: e.date, vendor: e.vendor || '', category: CATEGORIES.includes(e.category) ? e.category : 'Other',
    amount: e.amount ?? '', miles: e.miles ?? '', businessPct: e.businessPct ?? 100, notes: e.notes || '', fileIds: [],
  }));
  S.expenses.push(...fresh);
  save(); render();
  const skipped = j.expenses.length - fresh.length;
  toast(fresh.length ? `Added ${fresh.length} write-off${fresh.length > 1 ? 's' : ''}${skipped ? ` (${skipped} were already here)` : ''}. Your invoices weren't changed.`
    : 'Those write-offs are already in your tracker.');
  if (fresh.length) showTab('taxes');
}

async function handleImportFiles(files) {
  files = [...files];
  if (!files.length) return;
  const rest = [];
  for (const f of files) { const pack = await readWriteoffPack(f); if (pack) addWriteoffPack(pack); else rest.push(f); }
  files = rest;
  if (!files.length) return;
  $('#imp-status').textContent = `Reading ${files.length} file${files.length > 1 ? 's' : ''}…`;
  const errors = [];
  for (const file of files) {
    const r = await Importers.readInvoiceFile(file);
    if (r.error) { errors.push(`${file.name}: ${r.error}`); continue; }
    for (const d of r.drafts) importBatch.drafts.push({ ...d, _id: uid(), _file: d.attachFile ? file : null, _include: true, status: d.status || $('#impDefaultStatus').value });
    for (const t of r.tables) importBatch.tables.push({ ...t, _id: uid(), file: file.name, _file: file });
  }
  $('#imp-status').innerHTML = errors.length ? errors.map((e) => `<div class="err">⚠ ${esc(e)}</div>`).join('') : '';
  renderImport();
}

function renderImport() {
  const FIELDS = [['', '— ignore —'], ['date', 'Date'], ['number', 'Invoice #'], ['client', 'Client'], ['description', 'Description'], ['hours', 'Hours'], ['rate', 'Rate'], ['amount', 'Amount / total'], ['status', 'Paid? / status'], ['paidDate', 'Date paid']];
  $('#imp-tables').innerHTML = importBatch.tables.map((t) => `
    <div class="card inner">
      <div class="row between"><div><strong>${esc(t.file)}</strong> <span class="muted">› ${esc(t.sheet)} · ${t.rows.length} rows</span></div>
      <button class="btn tiny ghost" data-droptable="${t._id}">Remove</button></div>
      <p class="muted small">Tell me what each column is (I guessed), then press “Use these rows”.</p>
      <div class="scroll"><table class="maptable">
        <thead><tr>${t.headers.map((h, ci) => `<th><div class="small">${esc(h || `Column ${ci + 1}`)}</div>
          <select data-map="${t._id}" data-col="${ci}">${FIELDS.map(([v, l]) => `<option value="${v}" ${t.mapping[ci] === v ? 'selected' : ''}>${l}</option>`).join('')}</select></th>`).join('')}</tr></thead>
        <tbody>${t.rows.slice(0, 5).map((r) => `<tr>${t.headers.map((_, ci) => `<td>${esc(cellPreview(r[ci]))}</td>`).join('')}</tr>`).join('')}
        ${t.rows.length > 5 ? `<tr><td colspan="${t.headers.length}" class="muted small">…and ${t.rows.length - 5} more rows</td></tr>` : ''}</tbody>
      </table></div>
      <button class="btn" data-usetable="${t._id}">Use these rows</button>
    </div>`).join('');

  const d = importBatch.drafts;
  $('#imp-review').hidden = !d.length;
  $('#imp-count').textContent = `${d.filter((x) => x._include).length} of ${d.length} selected`;
  $('#imp-rows').innerHTML = d.map((x) => {
    const dup = isDuplicate(x);
    return `
    <tr class="${x._include ? '' : 'off'}">
      <td><input type="checkbox" data-inc="${x._id}" ${x._include ? 'checked' : ''}></td>
      <td><input type="date" data-f="date" data-id="${x._id}" value="${esc(x.date)}"></td>
      <td><input data-f="number" data-id="${x._id}" value="${esc(x.number)}" class="w-invnum"></td>
      <td><input data-f="client" data-id="${x._id}" value="${esc(x.client)}" placeholder="add later"></td>
      <td><input type="number" step="any" data-f="hours" data-id="${x._id}" value="${esc(x.hours)}" class="w-num"></td>
      <td><input type="number" step="any" data-f="rate" data-id="${x._id}" value="${esc(x.rate)}" class="w-num"></td>
      <td><input type="number" step="any" data-f="amount" data-id="${x._id}" value="${esc(x.amount)}" class="w-num"></td>
      <td><select data-f="status" data-id="${x._id}"><option value="paid" ${x.status === 'paid' ? 'selected' : ''}>Paid</option><option value="pending" ${x.status !== 'paid' ? 'selected' : ''}>Pending</option></select>
        ${x.status === 'paid' ? `<label class="paidon">paid on <input type="date" data-f="paidDate" data-id="${x._id}" value="${esc(x.paidDate || x.date || '')}"></label>` : ''}</td>
      <td class="muted small">${esc(x.source)}${x.lines && x.lines.length ? `<div>${x.lines.filter((l) => l.date).length} days${x.location ? ' · ' + esc(x.location) : ''}</div>` : ''}${x.totalMismatch != null ? `<div class="warn-text">rows add to ${money(x.totalMismatch)}</div>` : ''}${dup ? '<div class="warn-text">possible duplicate</div>' : ''}${!x.amount ? '<div class="warn-text">no amount</div>' : ''}${!x.date ? '<div class="warn-text">no date</div>' : ''}</td>
    </tr>
    ${x.lines && x.lines.length && importBatch.showDays !== false ? `<tr class="review-days ${x._include ? '' : 'off'}"><td></td><td colspan="8">${linesTableHTML({ ...x, amountOverride: x.totalMismatch != null ? x.amount : '' })}</td></tr>` : ''}`;
  }).join('');
  const tg = $('#impToggleDays');
  tg.hidden = !d.some((x) => x.lines && x.lines.length);
  tg.textContent = importBatch.showDays === false ? 'Show every day' : 'Hide days';
}
const cellPreview = (c) => (c instanceof Date ? c.toISOString().slice(0, 10) : c == null ? '' : String(c)).slice(0, 40);

function isDuplicate(d) {
  return S.invoices.some((i) => (d.number && i.number && String(i.number) === String(d.number) && Math.abs(invAmount(i) - num(d.amount)) < 0.01)
    || (!d.number && i.date === d.date && i.client === d.client && Math.abs(invAmount(i) - num(d.amount)) < 0.01));
}

async function commitImport() {
  const chosen = importBatch.drafts.filter((d) => d._include && (num(d.amount) || (num(d.hours) && num(d.rate))));
  if (!chosen.length) return toast('Nothing selected with an amount.', true);
  const fileIdFor = new Map();
  for (const d of chosen) {
    let fileId = '';
    if (d._file) {
      if (!fileIdFor.has(d._file)) fileIdFor.set(d._file, await storeFile(d._file));
      fileId = fileIdFor.get(d._file);
    }
    const inv = {
      id: uid(), client: d.client || '', location: d.location || '', number: String(d.number || ''), date: d.date || '',
      description: d.description || '', hours: d.hours === '' ? '' : num(d.hours), rate: d.rate === '' ? '' : num(d.rate),
      amount: num(d.amount), status: d.status === 'paid' ? 'paid' : 'pending',
      paidDate: d.status === 'paid' ? (d.paidDate || d.date || '') : '', fileId, source: d.source,
    };
    if (d.lines && d.lines.length) {
      inv.lines = d.lines.map((l) => ({ ...l }));
      // keep the total that was actually billed when the rows add up differently
      inv.amountOverride = Math.abs(linesSum(inv.lines) - num(d.amount)) > 0.01 ? num(d.amount) : '';
    } else if (inv.hours !== '' && inv.rate !== '' && inv.amount && Math.abs(inv.hours * inv.rate - inv.amount) > 0.01) {
      inv.flat = true; // keep the imported total when hours × rate doesn't match it
    }
    if (!inv.amount) inv.amount = invAmount(inv);
    S.invoices.push(inv);
  }
  importBatch.drafts = importBatch.drafts.filter((d) => !chosen.includes(d));
  // Jump to the year most of the imported invoices are in
  const ys = chosen.map((d) => yearOf(d.date)).filter(Boolean);
  if (ys.length) {
    const counts = {}; ys.forEach((y) => (counts[y] = (counts[y] || 0) + 1));
    S.settings.year = Number(Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0]);
  }
  save();
  toast(`Imported ${chosen.length} invoice${chosen.length > 1 ? 's' : ''}`);
  renderImport();
  showTab('invoices');
}

// ============ backup ============
async function exportBackup() {
  const files = await DB.allFiles();
  const enc = await Promise.all(files.map(async (f) => ({ id: f.id, name: f.name, type: f.type, data: await blobToB64(f.blob) })));
  const blob = new Blob([JSON.stringify({ app: 'finances', version: 1, exported: new Date().toISOString(), state: S, files: enc })], { type: 'application/json' });
  download(blob, `finances-backup-${today()}.json`);
  S.settings.lastBackup = today();
  save();
  renderBackupNote();
}
async function restoreBackup(file) {
  try {
    const j = JSON.parse(await file.text());
    if (j.app === 'finances' && j.kind === 'writeoffs') return addWriteoffPack(j);
    if (j.app !== 'finances' || !j.state) throw new Error('This is not a backup from this tracker.');
    if (!confirm(`Replace everything here with the backup from ${prettyDate(j.exported.slice(0, 10))}? (${j.state.invoices.length} invoices, ${j.state.expenses.length} write-offs)`)) return;
    await DB.clearAll();
    for (const f of j.files || []) await DB.putFile(f.id, { id: f.id, name: f.name, type: f.type, blob: b64ToBlob(f.data, f.type) });
    S = { ...structuredClone(DEFAULT_STATE), ...j.state, settings: { ...DEFAULT_STATE.settings, ...j.state.settings } };
    await DB.set('state', S);
    toast('Backup restored');
    render();
  } catch (e) { toast('Restore failed: ' + e.message, true); }
}
function exportCSV(kind) {
  const q = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
  let rows;
  if (kind === 'invoices') {
    rows = [['Date', 'Invoice #', 'Client / event', 'Location', 'Description', 'Days', 'Hours', 'Rate', 'Amount', 'Status', 'Date paid'],
      ...invoicesInYear().sort((a, b) => (a.date || '').localeCompare(b.date || '')).map((i) => [i.date, i.number, i.client, i.location || '', i.description, (i.lines || []).filter((l) => l.date).length || '', round2(invHours(i)) || '', i.rate, invAmount(i).toFixed(2), i.status, i.paidDate])];
  } else if (kind === 'lines') {
    rows = [['Invoice #', 'Client / event', 'Location', ...LINE_COLS.map(([, h]) => h), 'Expense details', 'Invoice status'],
      ...invoicesInYear().sort((a, b) => (a.date || '').localeCompare(b.date || '')).flatMap((i) => (i.lines && i.lines.length ? i.lines : [{ date: i.date, job: i.description, hours: i.hours, rate: i.rate, total: invAmount(i) }])
        .map((l) => [i.number, i.client, i.location, ...LINE_COLS.map(([k]) => l[k] ?? ''), l.expNote || '', i.status]))];
  } else {
    rows = [['Date', 'Vendor', 'Category', 'Amount', 'Miles', 'Business %', 'Deductible', 'Notes', 'Receipts attached'],
      ...expensesInYear().sort((a, b) => (a.date || '').localeCompare(b.date || '')).map((e) => [e.date, e.vendor, e.category, e.amount, e.miles, e.businessPct, expDeductible(e).toFixed(2), e.notes, (e.fileIds || []).length])];
  }
  download(new Blob([rows.map((r) => r.map(q).join(',')).join('\n')], { type: 'text/csv' }), `${kind}-${year()}.csv`);
}
async function exportReceipts() {
  // Downloads each receipt file for the year, one after another.
  const ids = expensesInYear().flatMap((e) => e.fileIds || []);
  if (!ids.length) return toast('No receipt files for this year.', true);
  for (const id of ids) { const f = await DB.getFile(id); if (f) download(f.blob, f.name); await new Promise((r) => setTimeout(r, 250)); }
}
function download(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
const blobToB64 = (b) => new Promise((res) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.readAsDataURL(b); });
function b64ToBlob(b64, type) { const bin = atob(b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return new Blob([u], { type }); }
function renderBackupNote() {
  const lb = S.settings.lastBackup;
  $('#backup-note').innerHTML = lb ? `Last backup: ${prettyDate(lb)}.` : `<span class="warn-text">No backup yet.</span>`;
}

// ============ drag & drop ============
// The boxes are <label>s, so clicking them opens the file picker natively (works on iPhone/Safari too).
function makeDropZone(zone, input, onFiles) {
  zone.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
  input.addEventListener('change', () => { onFiles(input.files); input.value = ''; });
}

// Files can be dropped anywhere on the page: Taxes tab → receipts, any other tab → invoice import.
function setupPageDrop() {
  const overlay = $('#dropOverlay');
  let depth = 0;
  const target = () => (currentTab() === 'taxes'
    ? { text: 'Drop to add receipts as write-offs', run: addReceipts }
    : { text: 'Drop to import invoices', run: (f) => { if (currentTab() !== 'import') showTab('import'); handleImportFiles(f); } });
  const hasFiles = (e) => [...(e.dataTransfer?.types || [])].includes('Files');
  window.addEventListener('dragenter', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    depth++;
    $('#dropOverlayText').textContent = target().text;
    overlay.hidden = false;
  });
  window.addEventListener('dragover', (e) => { e.preventDefault(); if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy'; });
  window.addEventListener('dragleave', () => { depth = Math.max(0, depth - 1); if (!depth) overlay.hidden = true; });
  window.addEventListener('drop', async (e) => {
    e.preventDefault();
    depth = 0; overlay.hidden = true;
    const dt = e.dataTransfer;
    if (!dt) return;
    // A .numbers document saved as a package arrives as a folder, which browsers can't read
    const entries = [...(dt.items || [])].map((i) => i.webkitGetAsEntry?.()).filter(Boolean);
    const folders = entries.filter((en) => en.isDirectory).map((en) => en.name);
    const files = [...dt.files].filter((f) => !folders.includes(f.name));
    if (folders.length) toast(`Couldn't read ${folders.join(', ')} — it's a folder. In Numbers use File → Export To → PDF or CSV, then drop that file.`, true);
    if (files.length) target().run(files);
  });
}
const currentTab = () => ($('.tab.active') || {}).dataset?.tab || 'overview';

// ============ wire up ============
async function init() {
  try {
    const saved = await DB.get('state');
    if (saved) S = { ...structuredClone(DEFAULT_STATE), ...saved, settings: { ...DEFAULT_STATE.settings, ...saved.settings } };
  } catch (e) { toast('Storage unavailable: ' + e.message, true); }
  if (navigator.storage?.persist) navigator.storage.persist().catch(() => {});

  $('#expForm').category.innerHTML = CATEGORIES.map((c) => `<option>${c}</option>`).join('');

  $$('.tab').forEach((t) => t.addEventListener('click', () => showTab(t.dataset.tab)));
  $('#yearSelect').addEventListener('change', (e) => { S.settings.year = Number(e.target.value); save(); render(); });

  // Invoices
  const invForm = $('#invForm');
  invForm.addEventListener('submit', submitInvoice);
  invForm.status.addEventListener('change', () => { $('#inv-paiddate-wrap').hidden = invForm.status.value !== 'paid'; if (!invForm.paidDate.value) invForm.paidDate.value = today(); });
  invForm.client.addEventListener('change', () => {
    const last = [...S.invoices].reverse().find((i) => i.client === invForm.client.value && i.rate);
    if (last && !invForm.id.value && formLines.length === 1 && !formLines[0].in) {
      formLines[0].rate = last.rate; recalcLine(formLines[0], 'rate'); renderLines();
      if (last.location && !invForm.location.value) invForm.location.value = last.location;
    }
  });
  $('#invCancel').addEventListener('click', resetInvForm);
  wireLineEditor();
  $('#btnCsvLines').addEventListener('click', () => exportCSV('lines'));
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && document.body.classList.contains('printing')) closePrint(); });
  $('#invNextNum').addEventListener('click', () => { invForm.number.value = nextInvoiceNumber() || '1001'; });
  $$('[data-invfilter]').forEach((b) => b.addEventListener('click', () => {
    invFilter = b.dataset.invfilter;
    $$('[data-invfilter]').forEach((x) => x.classList.toggle('on', x === b));
    renderInvoices();
  }));
  $('#invSearch').addEventListener('input', (e) => { invSearch = e.target.value.toLowerCase().trim(); renderInvoices(); });

  // Taxes
  $('#taxSettings').addEventListener('input', onTaxSettingChange);
  $('#taxSettings').addEventListener('change', onTaxSettingChange);

  // Write-offs
  const expForm = $('#expForm');
  expForm.addEventListener('submit', submitExpense);
  expForm.addEventListener('input', expFormSync);
  $('#expCancel').addEventListener('click', resetExpForm);
  $('#expAttach').addEventListener('change', (e) => {
    pendingExpFiles.push(...e.target.files);
    $('#exp-attached').innerHTML = pendingExpFiles.map((f) => esc(f.name)).join(', ') + ' (saved when you add the write-off)';
    e.target.value = '';
  });
  makeDropZone($('#receiptDrop'), $('#receiptInput'), addReceipts);

  // Import
  makeDropZone($('#importDrop'), $('#importInput'), handleImportFiles);
  $('#impCommit').addEventListener('click', commitImport);
  $('#impAllPaid').addEventListener('click', () => { importBatch.drafts.forEach((d) => (d.status = 'paid')); renderImport(); });
  $('#impAllPending').addEventListener('click', () => { importBatch.drafts.forEach((d) => (d.status = 'pending')); renderImport(); });
  $('#impToggleDays').addEventListener('click', () => { importBatch.showDays = importBatch.showDays === false; renderImport(); });
  $('#impClear').addEventListener('click', () => { importBatch = { drafts: [], tables: [] }; renderImport(); });
  $('#impAll').addEventListener('change', (e) => { importBatch.drafts.forEach((d) => (d._include = e.target.checked)); renderImport(); });
  $('#panel-import').addEventListener('change', (e) => {
    const el = e.target;
    if (el.dataset.inc) { const d = importBatch.drafts.find((x) => x._id === el.dataset.inc); d._include = el.checked; renderImport(); }
    else if (el.dataset.f) {
      const d = importBatch.drafts.find((x) => x._id === el.dataset.id);
      d[el.dataset.f] = el.value;
      if ((el.dataset.f === 'hours' || el.dataset.f === 'rate') && d.hours !== '' && d.rate !== '') d.amount = round2(num(d.hours) * num(d.rate));
      renderImport();
    } else if (el.dataset.map) {
      const t = importBatch.tables.find((x) => x._id === el.dataset.map);
      t.mapping[Number(el.dataset.col)] = el.value;
    }
  });
  $('#panel-import').addEventListener('click', (e) => {
    const use = e.target.closest('[data-usetable]');
    const drop = e.target.closest('[data-droptable]');
    if (use) {
      const t = importBatch.tables.find((x) => x._id === use.dataset.usetable);
      const rows = Importers.tableToInvoices(t, `${t.file} › ${t.sheet}`);
      if (!rows.length) return toast('No rows with an amount — check the “Amount” or “Hours”/“Rate” columns.', true);
      const def = $('#impDefaultStatus').value;
      rows.forEach((r) => importBatch.drafts.push({ ...r, status: r.status || def, _id: uid(), _include: true, _file: null }));
      importBatch.tables = importBatch.tables.filter((x) => x !== t);
      renderImport();
      $('#imp-review').scrollIntoView({ behavior: 'smooth' });
    }
    if (drop) { importBatch.tables = importBatch.tables.filter((x) => x._id !== drop.dataset.droptable); renderImport(); }
  });

  // Backup
  $('#btnBackup').addEventListener('click', exportBackup);
  $('#restoreInput').addEventListener('change', (e) => { if (e.target.files[0]) restoreBackup(e.target.files[0]); e.target.value = ''; });
  $('#btnCsvInv').addEventListener('click', () => exportCSV('invoices'));
  $('#btnCsvExp').addEventListener('click', () => exportCSV('expenses'));
  $('#btnReceipts').addEventListener('click', exportReceipts);
  $('#btnWipe').addEventListener('click', async () => {
    if (!confirm('Delete ALL invoices, write-offs and receipt files from this browser? This cannot be undone.')) return;
    if (prompt('Type DELETE to confirm') !== 'DELETE') return;
    await DB.clearAll();
    S = structuredClone(DEFAULT_STATE);
    render(); renderBackupNote();
    toast('Everything deleted');
  });

  // Global delegated actions
  document.addEventListener('click', (e) => {
    const b = e.target.closest('[data-markpaid],[data-editinv],[data-delinv],[data-viewfile],[data-editexp],[data-delexp],[data-goto],[data-toggleinv],[data-printinv]');
    if (!b) return;
    if (b.dataset.markpaid) markPaid(b.dataset.markpaid);
    else if (b.dataset.editinv) editInvoice(b.dataset.editinv);
    else if (b.dataset.delinv) deleteInvoice(b.dataset.delinv);
    else if (b.dataset.viewfile) viewFile(b.dataset.viewfile);
    else if (b.dataset.editexp) editExpense(b.dataset.editexp);
    else if (b.dataset.delexp) deleteExpense(b.dataset.delexp);
    else if (b.dataset.goto) showTab(b.dataset.goto);
    else if (b.dataset.toggleinv) { const id = b.dataset.toggleinv; expanded.has(id) ? expanded.delete(id) : expanded.add(id); renderInvoices(); }
    else if (b.dataset.printinv) printInvoice(b.dataset.printinv);
  });

  setupPageDrop();

  resetInvForm();
  resetExpForm();
  renderBackupNote();
  const start = location.hash.slice(1);
  showTab(['overview', 'invoices', 'taxes', 'import', 'backup'].includes(start) ? start : 'overview');
}

init();
