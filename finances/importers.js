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

  async function pdfText(file) {
    if (!window.pdfjsLib) throw new Error('PDF reader did not load');
    const doc = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
    const out = [];
    for (let p = 1; p <= Math.min(doc.numPages, 10); p++) {
      const page = await doc.getPage(p);
      const tc = await page.getTextContent();
      // Group text items into lines by their y position, then sort each line left→right
      const rows = [];
      for (const it of tc.items) {
        if (!it.str || !it.str.trim()) continue;
        const y = it.transform[5], x = it.transform[4];
        let row = rows.find((r) => Math.abs(r.y - y) < 3);
        if (!row) { row = { y, items: [] }; rows.push(row); }
        row.items.push({ x, s: it.str, w: it.width || 0 });
      }
      rows.sort((a, b) => b.y - a.y);
      for (const r of rows) {
        r.items.sort((a, b) => a.x - b.x);
        let line = '', lastEnd = null;
        for (const it of r.items) {
          if (lastEnd != null) line += it.x - lastEnd > 12 ? '   ' : (it.x - lastEnd > 1 ? ' ' : '');
          line += it.s; lastEnd = it.x + it.w;
        }
        out.push(line);
      }
    }
    return out.join('\n');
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
        const text = await pdfText(file);
        if (!text.trim()) throw new Error('No text found — this PDF may be a scanned image. Add it by hand.');
        result.drafts.push({ ...parseInvoiceText(text), source: file.name, attachFile: true });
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

  return { readInvoiceFile, readReceiptFile, tableToInvoices, parseDate, parseMoney, guessField, parseInvoiceText, parseReceiptText, kindOf };
})();
