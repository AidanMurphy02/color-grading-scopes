// Turns Numbers / Excel / CSV / PDF files into draft invoices and expenses.
// Everything runs in the browser: files are never uploaded anywhere.

const Importers = (() => {
  if (window.pdfjsLib) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
  }

  // ---------- small parsing helpers ----------
  const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

  function iso(y, m, d) {
    if (y < 100) y += 2000;
    if (m < 1 || m > 12 || d < 1 || d > 31) return '';
    return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  }

  function parseDate(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date && !isNaN(v)) return iso(v.getFullYear(), v.getMonth() + 1, v.getDate());
    if (typeof v === 'number') {
      // Spreadsheet serial date (days since 1899-12-30)
      if (v > 20000 && v < 80000) {
        const d = new Date(Date.UTC(1899, 11, 30) + v * 86400000);
        return iso(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
      }
      return '';
    }
    const s = String(v).trim();
    let m;
    if ((m = s.match(/(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/))) return iso(+m[1], +m[2], +m[3]);
    if ((m = s.match(/(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/))) return iso(+m[3], +m[1], +m[2]); // US M/D/Y
    if ((m = s.match(/([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})/))) {
      const mi = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase());
      if (mi >= 0) return iso(+m[3], mi + 1, +m[2]);
    }
    if ((m = s.match(/(\d{1,2})\s+([A-Za-z]{3,9})\.?,?\s+(\d{4})/))) {
      const mi = MONTHS.indexOf(m[2].slice(0, 3).toLowerCase());
      if (mi >= 0) return iso(+m[3], mi + 1, +m[1]);
    }
    return '';
  }

  function parseMoney(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    const s = String(v).replace(/[,$\s€£]/g, '').replace(/^\((.*)\)$/, '-$1');
    const m = s.match(/-?\d+(\.\d+)?/);
    return m ? parseFloat(m[0]) : null;
  }

  const round2 = (n) => Math.round(n * 100) / 100;

  // ---------- spreadsheet (table) mode ----------
  const FIELD_HINTS = {
    date:    [/^date$/, /invoice\s*date/, /date\s*(issued|sent|billed)/, /^issued/, /^date/],
    number:  [/invoice\s*(#|no|num|number)/, /^inv\s*#?/, /^#$/, /^number$/, /^no\.?$/],
    client:  [/client/, /customer/, /bill\s*to/, /company/, /^name$/, /production/, /project/],
    description: [/desc/, /service/, /item/, /work/, /notes?$/, /details/, /job/],
    hours:   [/hours?/, /^hrs?$/, /qty|quantity/, /time/],
    rate:    [/rate/, /price/, /\/\s*h(ou)?r/, /per\s*hour/],
    amount:  [/total/, /amount/, /^due/, /balance/, /subtotal/, /invoiced/, /^sum$/],
    status:  [/status/, /^paid\??$/, /state/],
    paidDate:[/paid\s*(on|date)/, /date\s*paid/, /payment\s*date/, /received/],
  };

  function guessField(header) {
    const h = String(header || '').toLowerCase().trim();
    if (!h) return '';
    // paidDate before date/status so "Date Paid" doesn't map to date
    for (const f of ['paidDate', 'number', 'date', 'hours', 'rate', 'amount', 'status', 'client', 'description']) {
      if (FIELD_HINTS[f].some((re) => re.test(h))) return f;
    }
    return '';
  }

  // Find the row that looks most like a header row.
  function findHeaderRow(rows) {
    let best = -1, bestScore = 1;
    for (let i = 0; i < Math.min(rows.length, 25); i++) {
      const fields = new Set(rows[i].map(guessField).filter(Boolean));
      const score = fields.size + (fields.has('amount') || fields.has('hours') ? 1 : 0);
      if (score > bestScore) { best = i; bestScore = score; }
    }
    return best;
  }

  function statusFrom(v) {
    if (v === true) return 'paid';
    if (v === false) return 'pending';
    const s = String(v || '').toLowerCase();
    if (!s) return '';
    if (/unpaid|pending|due|outstanding|open|sent|no|overdue|waiting/.test(s)) return 'pending';
    if (/paid|yes|received|done|complete|✓|✔|x/.test(s)) return 'paid';
    return '';
  }

  function rowsToTable(sheet) {
    return XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '', blankrows: false });
  }

  // Returns {mode:'table', headers, rows, mapping} or {mode:'document', text}
  function analyzeSheet(rows) {
    const hi = findHeaderRow(rows);
    if (hi >= 0) {
      const headers = rows[hi].map((h) => String(h ?? '').trim());
      const mapping = headers.map(guessField);
      // keep only the first column per field
      const seen = new Set();
      mapping.forEach((f, i) => { if (f && seen.has(f)) mapping[i] = ''; else if (f) seen.add(f); });
      const data = rows.slice(hi + 1).filter((r) => r.some((c) => c !== '' && c != null));
      const hasMoney = mapping.includes('amount') || (mapping.includes('hours') && mapping.includes('rate'));
      // A ledger has several rows with money in them; an invoice document usually has a line-item table + totals
      const moneyRows = data.filter((r) => {
        const a = mapping.indexOf('amount'); const h = mapping.indexOf('hours');
        return (a >= 0 && parseMoney(r[a]) > 0) || (h >= 0 && parseMoney(r[h]) > 0);
      });
      // A ledger has columns that identify each invoice (date, number, client, paid status).
      // A single invoice's line-item table only has description / hours / rate / amount.
      const identifies = ['date', 'number', 'client', 'status', 'paidDate'].some((f) => mapping.includes(f));
      if (hasMoney && identifies && moneyRows.length >= 1) {
        return { mode: 'table', headers, rows: data, mapping };
      }
    }
    return { mode: 'document', text: rows.map((r) => r.filter((c) => c !== '' && c != null).map(cellText).join('   ')).join('\n') };
  }

  function cellText(c) {
    if (c instanceof Date) return parseDate(c);
    if (typeof c === 'number' && c > 30000 && c < 80000 && Number.isInteger(c)) return parseDate(c) || String(c);
    return String(c);
  }

  function tableToInvoices(t, source) {
    const col = (f) => t.mapping.indexOf(f);
    const get = (r, f) => (col(f) >= 0 ? r[col(f)] : '');
    const out = [];
    for (const r of t.rows) {
      const hours = parseMoney(get(r, 'hours'));
      const rate = parseMoney(get(r, 'rate'));
      let amount = parseMoney(get(r, 'amount'));
      if (amount == null && hours != null && rate != null) amount = round2(hours * rate);
      if (amount == null || amount === 0) continue; // skip totals/blank rows without money
      const firstText = String(r.find((c) => typeof c === 'string' && c.trim()) || '').toLowerCase();
      if (/^(sub)?total|^sum|^grand/.test(firstText)) continue;
      const paidDate = parseDate(get(r, 'paidDate'));
      let status = statusFrom(get(r, 'status'));
      if (!status) status = paidDate ? 'paid' : '';
      out.push({
        date: parseDate(get(r, 'date')),
        number: String(get(r, 'number') ?? '').trim(),
        client: String(get(r, 'client') ?? '').trim(),
        description: String(get(r, 'description') ?? '').trim(),
        hours: hours ?? '', rate: rate ?? '', amount: round2(amount),
        status, paidDate, source,
      });
    }
    return out;
  }

  // ---------- document mode (one invoice per file: PDFs, invoice templates) ----------
  const MONEY_RE = /\$?\s?(-?\d{1,3}(?:,\d{3})*(?:\.\d{1,2})|-?\d+(?:\.\d{1,2})?)/g;

  function moneyIn(line) {
    const vals = [];
    for (const m of line.matchAll(MONEY_RE)) {
      const raw = m[0];
      const v = parseFloat(m[1].replace(/,/g, ''));
      // ignore things that look like years or zip codes without $ or decimals
      if (!raw.includes('$') && !raw.includes('.') && v >= 1900 && v <= 2100) continue;
      if (!isNaN(v)) vals.push(v);
    }
    return vals;
  }

  function parseInvoiceText(text) {
    const lines = text.split('\n').map((l) => l.trim()).filter(Boolean);
    const all = lines.join('\n');
    const r = { number: '', date: '', client: '', description: '', hours: '', rate: '', amount: '', status: '' };

    let m = all.match(/invoice\s*(?:#|no\.?|number|num\.?)\s*[:#]?\s*([A-Z0-9][A-Z0-9\-_/]*)/i)
         || all.match(/\binv[-\s#]*([0-9][A-Z0-9\-]*)/i)
         || all.match(/^#\s*([0-9][A-Z0-9\-]*)/im);
    if (m) r.number = m[1];

    // Date: prefer labelled "invoice date"/"date" lines, avoid "due date"
    const dateLine = lines.find((l) => /(invoice\s*date|date\s*(issued|of\s*issue)|^date\b|issued)/i.test(l) && !/due/i.test(l) && parseDate(l))
      || lines.find((l) => !/due/i.test(l) && parseDate(l));
    if (dateLine) r.date = parseDate(dateLine);

    // Client: the line after "Bill to"/"Billed to"/"Client"
    const bi = lines.findIndex((l) => /^(bill(ed)?\s*to|client|customer|to)\b\s*:?/i.test(l));
    if (bi >= 0) {
      const same = lines[bi].replace(/^(bill(ed)?\s*to|client|customer|to)\b\s*:?\s*/i, '').trim();
      r.client = same && same.length > 1 ? same : (lines[bi + 1] || '');
      r.client = r.client.split(/\s{3,}/)[0].slice(0, 80);
    }

    // Total: prefer amount due / balance due / total, take the last money value on that line
    const totalPatterns = [/(amount|balance|total)\s*due/i, /grand\s*total/i, /^total\b/i, /\btotal\b/i];
    for (const p of totalPatterns) {
      const cands = lines.filter((l) => p.test(l) && !/sub\s*-?total/i.test(l) && (moneyIn(l).length || /\d\s*$/.test(l)));
      if (cands.length) {
        const vals = cands.map((l) => { const v = moneyIn(l); return v[v.length - 1]; });
        // a bare number like 2050 on a total line is an amount, not a year
        cands.forEach((l) => { const n = l.match(/(\d[\d,]*(?:\.\d+)?)\s*$/); if (n) vals.push(parseFloat(n[1].replace(/,/g, ''))); });
        r.amount = Math.max(...vals);
        break;
      }
    }

    // Line items: a header row with Hours/Qty and Rate, then rows ending in "hours  rate  amount"
    const hi = lines.findIndex((l) => /\b(hours?|hrs|qty|quantity)\b/i.test(l) && /\b(rate|price)\b/i.test(l));
    if (hi >= 0) {
      let hSum = 0, rates = new Set(), found = 0;
      for (const l of lines.slice(hi + 1)) {
        if (/^\s*(sub\s*-?total|total|amount\s*due|balance)/i.test(l.split(/\s{3,}/).filter(Boolean)[0] || '')) break;
        const n = [...l.matchAll(/-?\d[\d,]*(?:\.\d+)?/g)].map((x) => parseFloat(x[0].replace(/,/g, '')));
        if (n.length < 3) continue;
        const [h, rt, a] = n.slice(-3);
        if (Math.abs(h * rt - a) < 1) { hSum += h; rates.add(rt); found++; }
      }
      if (found) {
        r.hours = round2(hSum);
        if (rates.size === 1) r.rate = [...rates][0];
      }
    }

    // Rate: "$75/hr", "75 per hour", "Rate: $75"
    m = all.match(/\$?\s?(\d+(?:\.\d{1,2})?)\s*(?:\/|per)\s*(?:hr|hour)/i)
     || all.match(/rate\s*:?\s*\$?\s?(\d+(?:\.\d{1,2})?)/i);
    if (m && r.rate === '') r.rate = parseFloat(m[1]);

    // Hours: "10 hrs", "Hours: 10", or a line-item table with an Hours/Qty column
    const hourMatches = [...all.matchAll(/(\d+(?:\.\d+)?)\s*(?:hrs?|hours)\b/gi)].map((x) => parseFloat(x[1]));
    m = all.match(/(?:total\s*)?hours\s*(?:worked)?\s*:?\s*(\d+(?:\.\d+)?)/i);
    if (r.hours === '') {
      if (m) r.hours = parseFloat(m[1]);
      else if (hourMatches.length) r.hours = hourMatches.reduce((a, b) => a + b, 0);
    }

    if (r.amount === '' && r.hours !== '' && r.rate !== '') r.amount = round2(r.hours * r.rate);
    if (r.hours === '' && r.rate && r.amount) r.hours = round2(r.amount / r.rate);
    if (r.rate === '' && r.hours && r.amount) r.rate = round2(r.amount / r.hours);
    if (/\bpaid\b(?!\s*by)/i.test(all) && !/unpaid|not\s*paid/i.test(all)) r.status = 'paid';

    const di = lines.findIndex((l) => /^(description|service|item|project)s?\b/i.test(l));
    if (di >= 0 && lines[di + 1]) r.description = lines[di + 1].split(/\s{3,}/)[0].slice(0, 120);
    return r;
  }

  // Receipts: vendor = first meaningful line, total = "total" line or largest amount.
  function parseReceiptText(text) {
    const lines = text.split('\n').map((l) => l.trim()).filter(Boolean);
    const r = { vendor: '', date: '', amount: '' };
    r.vendor = (lines.find((l) => /[A-Za-z]{3,}/.test(l) && !/receipt|invoice|order|page/i.test(l)) || '').split(/\s{3,}/)[0].slice(0, 60);
    const dl = lines.find((l) => parseDate(l));
    if (dl) r.date = parseDate(dl);
    const totalLine = [...lines].reverse().find((l) => /(total|amount\s*(paid|due|charged)|balance)/i.test(l) && !/sub\s*-?total/i.test(l) && moneyIn(l).length);
    if (totalLine) { const v = moneyIn(totalLine); r.amount = v[v.length - 1]; }
    else {
      const vals = lines.flatMap(moneyIn).filter((v) => v > 0);
      if (vals.length) r.amount = Math.max(...vals);
    }
    return r;
  }

// ---------- PDFs ----------
  // Reads every page into rows of positioned text pieces: [{rows:[{y, items:[{x, w, s}]}]}]
  async function pdfPages(file, maxPages = 200) {
    if (!window.pdfjsLib) throw new Error('PDF reader did not load');
    const doc = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
    const pages = [];
    for (let p = 1; p <= Math.min(doc.numPages, maxPages); p++) {
      const tc = await (await doc.getPage(p)).getTextContent();
      const rows = [];
      for (const it of tc.items) {
        if (!it.str || !it.str.trim()) continue;
        const y = it.transform[5], x = it.transform[4];
        let row = rows.find((r) => Math.abs(r.y - y) < 3);
        if (!row) { row = { y, items: [] }; rows.push(row); }
        row.items.push({ x, s: it.str, w: it.width || it.str.length * 5 });
      }
      rows.sort((a, b) => b.y - a.y);
      for (const r of rows) {
        r.items.sort((a, b) => a.x - b.x);
        // join pieces that touch (e.g. "Total" + "Hours", "12:30" + " PM")
        const merged = [];
        for (const it of r.items) {
          const last = merged[merged.length - 1];
          if (last && Math.abs(it.x - last.x) < 2 && it.s === last.s) continue; // same text printed twice on top of itself
          if (last && it.x - (last.x + last.w) < 6) {
            last.s += (it.x - (last.x + last.w) > 1 ? ' ' : '') + it.s;
            last.w = it.x + it.w - last.x;
          } else merged.push({ ...it });
        }
        r.items = merged;
        r.text = merged.map((i) => i.s).join('   ');
      }
      pages.push({ number: p, rows });
    }
    return pages;
  }

  const pagesToText = (pages) => pages.map((pg) => pg.rows.map((r) => r.text).join('\n')).join('\n');

  async function pdfText(file, maxPages = 10) {
    return pagesToText(await pdfPages(file, maxPages));
  }

  // Invoices made from a spreadsheet table (Numbers → PDF): one invoice per page with a header row
  // like "Date | Job Title | In | Out | Total Hours | OT | DT | Rate | Subtotal | Per diem | Expenses | Total"
  // and a totals row at the bottom. Every row is kept as a line item.
  const COLS = [
    ['date', /^date$/i],
    ['job', /job|title|descri|discri|service|task|role/i],
    ['in', /^(time\s*)?in$/i],
    ['out', /^(time\s*)?out$/i],
    ['hours', /^(total\s*)?h(ou)?rs?$/i],
    ['ot', /^ot$|overtime/i],
    ['dt', /^dt$|double/i],
    ['rate', /^rate$/i],
    ['subtotal', /sub\s*-?total/i],
    ['perDiem', /per\s*-?\s*di[ae]m/i],
    ['total', /^(grand\s*)?total$|amount\s*due|^amount$/i],
  ];
  const EXTRA_COL = /expense|flight|uber|lyft|hotel|cost|mileage|travel|parking|gas|bag/i;
  const isDateText = (s) => /\b\d{1,2}\/\d{1,2}\/\d{2,4}\b|\b\d{4}-\d{2}-\d{2}\b/.test(s);
  const numOf = (s) => { const m = String(s).replace(/[$,\s]/g, '').match(/^-?\d+(\.\d+)?$/); return m ? parseFloat(m[0]) : null; };
  const LINE_NUMS = ['hours', 'ot', 'dt', 'rate', 'subtotal', 'perDiem', 'expenses', 'total'];
  const lineHasNumbers = (l) => LINE_NUMS.some((k) => l[k] !== '' && l[k] != null);

  function parseTablePage(page, knownNames) {
    const rows = page.rows;
    const hi = rows.findIndex((r) => {
      const names = r.items.map((i) => i.s.trim());
      const hits = names.filter((n) => COLS.some(([, re]) => re.test(n)) || EXTRA_COL.test(n)).length;
      return hits >= 3 && names.some((n) => /rate|total|hours/i.test(n));
    });
    if (hi < 0) return null;
    const header = rows[hi].items;
    // column boundaries: each header starts a column; numbers are right-aligned so use their centre
    const cols = header.map((h, i) => {
      const name = h.s.trim();
      const key = (COLS.find(([, re]) => re.test(name)) || [])[0] || (EXTRA_COL.test(name) ? 'extra' : 'other');
      return { key, name, start: h.x - 4, end: i + 1 < header.length ? header[i + 1].x - 4 : Infinity };
    });
    // only the last "Total" column is the line total
    cols.filter((c) => c.key === 'total').slice(0, -1).forEach((c) => (c.key = 'other'));
    const firstStart = Math.min(...cols.map((c) => c.start));
    const colAt = (it) => {
      const cx = it.x + it.w / 2;
      if (cx < firstStart) return { key: 'date', name: '' }; // unlabeled first column (dates)
      return cols.find((c) => cx >= c.start && cx < c.end) || cols[cols.length - 1];
    };
    const cellsOf = (r) => {
      const c = {};
      for (const it of r.items) { const col = colAt(it); (c[col.key] ||= []).push({ ...it, col: col.name }); }
      return c;
    };
    const txt = (c, k) => (c[k] || []).map((i) => i.s.trim()).join(' ').trim();
    const nOf = (c, k) => { const v = (c[k] || []).map((i) => numOf(i.s)).filter((x) => x != null); return v.length ? v[v.length - 1] : ''; };

    function toLine(c) {
      const dateText = txt(c, 'date');
      const isDate = isDateText(dateText);
      const extras = (c.extra || []).map((i) => ({ name: i.col, v: numOf(i.s) })).filter((e) => e.v);
      const expenses = extras.reduce((a, e) => a + e.v, 0);
      const label = !isDate ? dateText : '';
      return {
        date: isDate ? parseDate(dateText) : '',
        job: [label, txt(c, 'job')].filter(Boolean).join(' '),
        in: txt(c, 'in'), out: txt(c, 'out'),
        hours: nOf(c, 'hours'), ot: nOf(c, 'ot'), dt: nOf(c, 'dt'), rate: nOf(c, 'rate'),
        subtotal: nOf(c, 'subtotal'), perDiem: nOf(c, 'perDiem'),
        expenses: expenses ? round2(expenses) : '',
        expNote: extras.map((e) => ({ ...e, name: e.name.replace(/^expenses?\s*/i, '') })).filter((e) => e.name).map((e) => `${e.name} ${e.v.toFixed(2)}`).join(', '),
        total: nOf(c, 'total'),
        _label: !!label,
      };
    }

    // Body rows: drop a trailing page number ("1", "2" alone near the bottom)
    let body = rows.slice(hi + 1);
    while (body.length && body[body.length - 1].items.length === 1 && /^\d{1,2}$/.test(body[body.length - 1].items[0].s.trim())) body = body.slice(0, -1);

    const lines = [];
    let totalsRow = null;
    body.forEach((r, idx) => {
      const c = cellsOf(r);
      const hasDateCol = !!txt(c, 'date');
      const hasNums = r.items.some((i) => numOf(i.s) != null);
      if (hasDateCol) {
        lines.push(toLine(c));
      } else if (hasNums) {
        // The last numeric row without a date is the totals row; any other one is an undated line
        const laterNumeric = body.slice(idx + 1).some((r2) => { const c2 = cellsOf(r2); return !txt(c2, 'date') && r2.items.some((i) => numOf(i.s) != null); });
        if (laterNumeric) lines.push(toLine(c)); else totalsRow = c;
      } else if (lines.length && c.job) {
        const prev = lines[lines.length - 1];
        prev.job = (prev.job + ' ' + txt(c, 'job')).trim(); // wrapped job title
      }
    });
    // drop all-blank template rows
    const kept = lines.filter((l) => l.date || l.job || lineHasNumbers(l) && LINE_NUMS.some((k) => num0(l[k])));
    if (!kept.some((l) => l.date)) return null;

    const totals = totalsRow ? {
      hours: nOf(totalsRow, 'hours'), ot: nOf(totalsRow, 'ot'), dt: nOf(totalsRow, 'dt'),
      subtotal: nOf(totalsRow, 'subtotal'), total: nOf(totalsRow, 'total'),
      last: (() => { const all = Object.values(totalsRow).flat().sort((a, b) => a.x - b.x).map((i) => numOf(i.s)).filter((x) => x != null); return all.length ? all[all.length - 1] : ''; })(),
    } : null;

    // Event / location / invoice number from the lines above the table
    const meta = rows.slice(0, hi).map((r) => r.text).join('   |   ');
    let number = '';
    const nm = meta.match(/invoice\s*(?:#|no\.?|number)\s*:?\s*([A-Z0-9][A-Z0-9-]*)/i);
    if (nm) number = nm[1];
    const segs = meta
      .replace(/invoice\s*(?:#|no\.?|number)\s*:?\s*([A-Z0-9][A-Z0-9-]*)?/ig, '|')
      .replace(/\btable\s*\d+\b/ig, '|')
      .split(/\s{3,}|\|/).map((s) => s.trim()).filter(Boolean)
      .filter((s) => !/^name\s*:/i.test(s) && !knownNames.has(s.toLowerCase()))
      .filter((s) => !/^(event|location)\s*:?$/i.test(s))
      .map((s) => s.replace(/^(event|location)\s*:\s*/i, ''));

    return {
      number, client: segs[0] || '', location: segs.slice(1).join(', '),
      lines: kept, totals, _pages: [page.number],
      _dates: kept.map((l) => l.date).filter(Boolean).join(','),
    };
  }
  const num0 = (v) => (v === '' || v == null ? 0 : Number(v));

  // A line's total: the invoice's own Total column, or subtotal + per diem + expenses
  const lineTotal = (l) => (l.total !== '' && l.total != null ? num0(l.total) : num0(l.subtotal) + num0(l.perDiem) + num0(l.expenses));

  function finishInvoice(d) {
    // merge wrapped labels like "Not sure but the" / "difference" / "between check" into one line
    const lines = [];
    for (const l of d.lines) {
      const prev = lines[lines.length - 1];
      if (prev && !l.date && !lineHasNumbers(l) && !prev.date && l.job) { prev.job = `${prev.job} ${l.job}`.trim(); continue; }
      lines.push(l);
    }
    lines.forEach((l) => { delete l._label; l.job = l.job.replace(/\s+/g, ' ').replace(/\s*\/\s*$/, '').trim(); });
    const dates = lines.map((l) => l.date).filter(Boolean).sort();
    const sum = round2(lines.reduce((a, l) => a + lineTotal(l), 0));
    const fromTotals = d.totals ? (d.totals.total !== '' ? d.totals.total : d.totals.subtotal !== '' ? d.totals.subtotal : d.totals.last) : '';
    const amount = fromTotals !== '' ? round2(fromTotals) : sum;
    const hours = round2(lines.reduce((a, l) => a + num0(l.hours), 0));
    const rates = lines.map((l) => l.rate).filter((x) => x);
    const counts = {}; rates.forEach((r) => (counts[r] = (counts[r] || 0) + 1));
    const seen = new Set();
    const jobs = lines.filter((l) => l.date).map((l) => l.job)
      .filter((j) => j && !/^travel( day)?$/i.test(j) && !seen.has(j.toLowerCase()) && seen.add(j.toLowerCase()));
    return {
      number: d.number, client: d.client, location: d.location,
      date: dates[dates.length - 1] || '', description: jobs.join(', '),
      hours: hours || '', rate: rates.length ? Number(Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0]) : '',
      amount, lines, status: '', _pages: d._pages,
      // the printed total wins if the rows don't add up to it
      totalMismatch: Math.abs(sum - amount) > 0.01 ? sum : null,
    };
  }

  function parseTablePdf(pages, text) {
    const knownNames = new Set([...text.matchAll(/name\s*:\s*([^|\n]+?)(?:\s{3,}|\||\n|$)/ig)].map((m) => m[1].trim().toLowerCase()).filter(Boolean));
    const out = [];
    for (const pg of pages) {
      const inv = parseTablePage(pg, knownNames);
      if (!inv) continue;
      const prev = out[out.length - 1];
      // A wide table split across two pages: same dates and rows; combine them column by column
      if (prev && prev._dates === inv._dates && prev.lines.length === inv.lines.length) {
        prev.lines.forEach((l, i) => {
          const o = inv.lines[i];
          for (const k of Object.keys(o)) if ((l[k] === '' || l[k] == null) && o[k] !== '' && o[k] != null) l[k] = o[k];
        });
        for (const k of ['number', 'client', 'location']) if (!prev[k] && inv[k]) prev[k] = inv[k];
        if (inv.totals) {
          prev.totals ||= {};
          for (const k of Object.keys(inv.totals)) if (inv.totals[k] !== '' && (prev.totals[k] === '' || prev.totals[k] == null || k === 'last' || k === 'total')) prev.totals[k] = inv.totals[k];
        }
        prev._pages.push(pg.number);
        continue;
      }
      out.push(inv);
    }
    return out.map(finishInvoice).filter((d) => d.amount || d.hours);
  }

  // ---------- public entry points ----------
  function kindOf(file) {
    const n = file.name.toLowerCase();
    if (n.endsWith('.pdf') || file.type === 'application/pdf') return 'pdf';
    if (/\.(numbers|xlsx|xlsm|xls|csv|tsv|ods)$/.test(n)) return 'sheet';
    if (file.type.startsWith('image/') || /\.(heic|heif|jpe?g|png|webp|gif)$/.test(n)) return 'image';
    return 'other';
  }

  /** Returns [{file, groups:[{name, analysis}], drafts:[...], error}] */
  async function readInvoiceFile(file) {
    const kind = kindOf(file);
    const result = { file, tables: [], drafts: [], error: '' };
    try {
      if (kind === 'pdf') {
        const pages = await pdfPages(file);
        const text = pagesToText(pages);
        if (!text.trim()) throw new Error('No text found — this PDF may be a scanned image. Add it by hand.');
        const table = parseTablePdf(pages, text);
        if (table.length) {
          const multi = pages.length > 1;
          for (const d of table) {
            const pg = d._pages.length > 1 ? `pages ${d._pages.join('–')}` : `page ${d._pages[0]}`;
            result.drafts.push({ ...d, source: multi ? `${file.name} › ${pg}` : file.name, attachFile: true });
          }
        } else {
          result.drafts.push({ ...parseInvoiceText(pagesToText(pages.slice(0, 10))), source: file.name, attachFile: true });
        }
      } else if (kind === 'sheet') {
        if (!window.XLSX) throw new Error('Spreadsheet reader did not load');
        const wb = XLSX.read(await file.arrayBuffer(), { cellDates: true });
        for (const name of wb.SheetNames) {
          const rows = rowsToTable(wb.Sheets[name]);
          if (!rows.length) continue;
          const a = analyzeSheet(rows);
          if (a.mode === 'table') result.tables.push({ sheet: name, ...a });
          else {
            const d = parseInvoiceText(a.text);
            if (d.amount || d.hours) result.drafts.push({ ...d, source: `${file.name} › ${name}`, attachFile: true });
          }
        }
        if (!result.tables.length && !result.drafts.length) throw new Error('Could not find invoice amounts in this file.');
      } else {
        throw new Error('Unsupported file type. Use .numbers, .xlsx, .csv or .pdf.');
      }
    } catch (e) {
      console.error(e);
      result.error = /password|encrypt/i.test(e.message)
        ? 'This file is password-protected. Remove the password in Numbers and try again.'
        : e.message || String(e);
    }
    return result;
  }

  async function readReceiptFile(file) {
    if (kindOf(file) !== 'pdf') return {};
    try { return parseReceiptText(await pdfText(file)); } catch (e) { console.warn(e); return {}; }
  }

  return { lineTotal, readInvoiceFile, readReceiptFile, tableToInvoices, parseDate, parseMoney, guessField, parseInvoiceText, parseReceiptText, kindOf };
})();
