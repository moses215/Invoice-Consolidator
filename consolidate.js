/*
 * Invoice consolidation engine.
 *
 * Works directly on an ExcelJS workbook: line-item rows that share the same
 * consolidation key are folded into the first row of their group and the
 * other rows are deleted from the sheet. Everything else in the workbook
 * (header block, totals, footer, styles, merges, images, formulas) is kept,
 * with row references shifted the same way Excel shifts them on row deletion.
 */
(function (global) {
  'use strict';

  // ---------------------------------------------------------------- roles --

  const ROLES = {
    hts:          { label: 'HTS number', group: 'key', locked: true },
    origin:       { label: 'Country of origin', group: 'key', locked: true },
    currency:     { label: 'Currency', group: 'key', locked: true },
    fda:          { label: 'FDA product code', group: 'key', strictable: true },
    manufacturer: { label: 'Manufacturer', group: 'key', strictable: true },
    uom:          { label: 'Unit of measure', group: 'key', strictable: true },
    qty:          { label: 'Quantity', group: 'value' },
    amount:       { label: 'Amount / line value', group: 'value' },
    unitPrice:    { label: 'Unit price', group: 'value' },
    lineNo:       { label: 'Line number', group: 'value' },
    description:  { label: 'Description', group: 'value' },
  };
  const UNIQUE_ROLES = Object.keys(ROLES);

  // Treatments for the remaining columns.
  const TREATMENTS = {
    key: 'Must match',
    sum: 'Sum',
    price: 'Price (recalculated from its amount column)',
    combine: 'Combine distinct text',
    first: "Keep first line's value",
  };

  // Header patterns, checked in this order so that e.g. "Unit Price" is
  // claimed by unitPrice before amount/qty get a chance.
  // English first, then German / French / Spanish / Italian equivalents.
  const ROLE_PATTERNS = [
    ['lineNo', [/^(s|sr|sl)\.?\s*(no|#)\.?$/, /^item\s*(no\.?|#)$/, /^line\s*(no\.?|#)?$/, /^no\.?$/, /^#$/, /^seq/,
      /^lfd\.?\s*nr\.?$/, /^pos(ition)?\.?$/, /^nr\.?$/, /^n[°º]$/]],
    ['hts', [/\bhts/, /h\.\s*t\.\s*s/, /\bhs[\s-]*(code|no|#|number|nr)/, /h\.\s*s\.\s*(code|no)/, /tariff/, /harmoni[sz]ed/, /^hs$/,
      /warentarif/, /zolltarif/, /\btaric\b/, /nomenclature/, /c[oó]digo\s*(arancelario|hs)/, /arancel/]],
    ['origin', [/origin/, /\bc\.?\s*o\.?\s*o\b/, /made\s*in/, /ursprung/, /herkunft/, /origine/, /origen/]],
    ['currency', [/currency/, /^curr\.?$/, /^ccy$/, /^cur\.?$/, /w(ä|ae)hrung/, /^devise$/, /^moneda$/, /^valuta$/]],
    ['fda', [/\bfda\b/]],
    ['manufacturer', [/manufactur(er|ed\s*by)?\b(?!.*(addr|address|country|city))/, /\bmfr\b/, /\bmfg\b/, /\bmid\b/, /^maker/, /^producer/,
      /^hersteller$/, /^fabricant$/, /^fabricante$/, /^produttore$/]],
    ['uom', [/\bu\.?\s*o\.?\s*m\b/, /unit\s*of\s*meas/, /^units?$/, /^unit\s*type/, /mengeneinheit/, /^einheit$/, /^unit[ée]$/, /^unidad$/]],
    ['unitPrice', [/unit\s*(price|value|cost|rate)/, /^price/, /^rate/, /price\s*(\/|per)\s*(unit|pc|pcs|piece)/, /^u\.?\s*p\.?$/, /fob\s*price/,
      /preis\s*\/\s*(stk|st|st(ü|ue)ck|einheit|unit)/, /einzelpreis/, /st(ü|ue)ckpreis/, /prix\s*unit/, /precio\s*unit/, /prezzo\s*unit/]],
    ['qty', [/\bqty\b/, /quantity/, /^pcs$/, /^pieces$/, /^no\.?\s*of\s*(pcs|pieces|units)/,
      /^menge\b/, /st(ü|ue)ckzahl/, /^anzahl$/, /quantit[ée]/, /cantidad/, /quantit[aà]/]],
    ['amount', [/amount/, /line\s*total/, /total\s*(value|price|amount)/, /ext(ended|\.)?\s*(value|price|amount)/, /invoice\s*value/,
      /^(product|goods|fob|cif|line|item)?\s*value\b/, /^total$/, /^total\s*\(?\s*(usd|eur|gbp|inr|cny|rmb|\$)/,
      /\b(taxable|assessable|customs|fob|cif|cfr|c&f|declared|transaction)\s*value\b/, /\bvalue\s*\(?\s*(usd|eur|gbp|inr|cny|rmb|\$|€|£|₹)/,
      /gesamt\s*(betrag|preis|wert)/, /^betrag/, /warenwert/, /montant/, /^importe/, /valeur\s*totale/, /^importo/]],
    ['description', [/descr/, /goods/, /commodity/, /particulars/, /produktname/, /bezeichnung/, /beschreibung/, /^artikel$/,
      /d[ée]signation/, /descripci[oó]n/]],
  ];
  const PATTERNS_BY_ROLE = Object.fromEntries(ROLE_PATTERNS);
  const CURRENCY_TOKEN = /\b(usd|eur|gbp|inr|cny|rmb|jpy|cad|aud|hkd|sgd|aed|chf)\b|[$€£¥₹]/i;

  const SUM_HINT = /weight|\bwt\b|\bkgs?\b|\blbs?\b|carton|\bctns?\b|package|\bpkgs?\b|\bcbm\b|volume|\bm3\b|boxes|\bbox\b|pallet|karton|kolli|paket|gewicht|colis|bultos/;

  // --------------------------------------------------------- cell helpers --

  function rawValue(cell) {
    let v = cell.value;
    if (v && typeof v === 'object' && !(v instanceof Date)) {
      if ('result' in v || 'formula' in v || 'sharedFormula' in v) v = v.result;
      else if (Array.isArray(v.richText)) v = v.richText.map(t => t.text).join('');
      else if ('text' in v) v = v.text;
      else if ('error' in v) v = v.error;
    }
    if (v && typeof v === 'object' && !(v instanceof Date)) {
      if (Array.isArray(v.richText)) v = v.richText.map(t => t.text).join('');
      else if ('error' in v) v = v.error;
    }
    return v === undefined ? null : v;
  }

  function cellText(cell) {
    const v = rawValue(cell);
    if (v === null) return '';
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    return String(v).replace(/\s+/g, ' ').trim();
  }

  function parseNum(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (v instanceof Date) return null;
    let s = String(v).trim();
    if (!s) return null;
    const neg = /^\(.*\)$/.test(s) || /^-/.test(s.replace(/^[^\d-]+/, ''));
    s = s.replace(/[^\d.,]/g, '').replace(/,/g, '');
    if (!s || !/\d/.test(s)) return null;
    const n = parseFloat(s);
    return isFinite(n) ? (neg ? -Math.abs(n) : n) : null;
  }

  function cellNum(cell) {
    return parseNum(rawValue(cell));
  }

  /**
   * The last row that actually holds something: a value, a border/fill shortly
   * after the last value (e.g. an empty signature box), or a merge. Some files
   * declare formatted empty rows down to Excel's last row (1,048,576); walking
   * those row by row freezes the browser, so everything below this row is left alone.
   */
  // Sheet size is costly to work out on files that declare a million rows, so it is
  // computed once per sheet and recomputed only after rows or columns change.
  const sizeCache = new WeakMap();
  function sheetSize(ws) {
    let s = sizeCache.get(ws);
    if (!s) { s = { lastRow: computeLastUsedRow(ws), cols: Math.max(ws.columnCount, 1) }; sizeCache.set(ws, s); }
    return s;
  }
  function lastUsedRow(ws) { return sheetSize(ws).lastRow; }
  function colCount(ws) { return sheetSize(ws).cols; }
  function invalidateSize(ws) { sizeCache.delete(ws); }

  function computeLastUsedRow(ws) {
    let last = 0;
    ws.eachRow({ includeEmpty: false }, (row, n) => { last = n; });
    for (const m of mergesOf(ws)) if (m.bottom > last && m.bottom <= last + 200) last = m.bottom;
    const rows = ws._rows || [];
    const limit = Math.min(rows.length, last + 200);
    for (let r = last + 1; r <= limit; r++) {
      const row = rows[r - 1];
      if (!row) continue;
      let styled = false;
      row.eachCell({ includeEmpty: true }, c => {
        const s = c.style || {};
        const border = s.border && Object.values(s.border).some(b => b && b.style);
        const fill = s.fill && s.fill.type === 'pattern' && s.fill.pattern && s.fill.pattern !== 'none';
        if (border || fill) styled = true;
      });
      if (styled) last = r;
    }
    return last;
  }

  /** A cell covered by a merge whose value lives in another cell. */
  function isMergeSlave(cell) {
    return !!(cell.isMerged && cell.master && cell.master.address !== cell.address);
  }

  /**
   * Number for adding up: a value merged over several rows (e.g. one quantity
   * for a mixed carton) is counted once, on the merge's first cell.
   */
  function ownNum(cell) {
    return isMergeSlave(cell) ? null : cellNum(cell);
  }

  function isFormulaCell(cell) {
    const v = cell.value;
    return !!(v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v));
  }

  function normalizeHts(cell) {
    const v = rawValue(cell);
    if (v === null || v === '') return null;
    let digits;
    if (typeof v === 'number') {
      digits = String(Math.round(v));
      // A numeric HTS loses its leading zero (chapters 01-09).
      if (digits.length === 9 || digits.length === 7 || digits.length === 5 || digits.length === 3) digits = '0' + digits;
    } else {
      const s = String(v).trim();
      if (/[a-z]/i.test(s.replace(/^(hts|hs)[\s:#.]*/i, ''))) return { raw: s, digits: null };
      digits = s.replace(/[^\d]/g, '');
    }
    return { raw: String(v).trim(), digits };
  }

  /**
   * The table's total row: a cell reading just "TOTAL" / "GRAND TOTAL" (optionally
   * "TOTAL:" or "TOTAL (USD)"). Item descriptions that merely start with "Total" don't count.
   */
  function isTotalRow(row, maxCol) {
    for (let c = 1; c <= maxCol; c++) {
      const t = cellText(row.getCell(c));
      if (t && t.length <= 30 && /^(grand\s*)?total\s*[:.]?\s*(\(.*\))?$/i.test(t)) return true;
    }
    return false;
  }

  /** A 4-digit heading or 6/8-digit HS code that still needs a 10-digit US HTS number. */
  function isShortHs(digits) {
    return digits.length === 4 || digits.length === 6 || digits.length === 8;
  }

  /**
   * Country of origin stated once in the invoice header block
   * ("Country of Origin: INDIA"), for invoices without an origin column.
   */
  function detectInvoiceOrigin(ws, headerRow) {
    const maxCol = colCount(ws);
    for (let r = 1; r < headerRow; r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= maxCol; c++) {
        const t = cellText(row.getCell(c));
        if (!/country\s*of\s*origin|origin\s*of\s*goods|^c\.?\s*o\.?\s*o\.?\s*:?$|^made\s*in\s*:?$/i.test(t)) continue;
        if (/destination/i.test(t)) continue;
        // Value in the same cell ("Country of Origin: INDIA") or the next filled cell to the right.
        const inline = t.split(/:\s*/).slice(1).join(':').trim();
        if (inline) return inline;
        for (let c2 = c + 1; c2 <= maxCol; c2++) {
          const cell = row.getCell(c2);
          if (cell.isMerged && cell.master.address !== cell.address) continue;
          const v = cellText(cell);
          if (v) return v.replace(/^:\s*/, '');
        }
      }
    }
    return '';
  }

  function formatHts(d) {
    return d && d.length === 10 ? `${d.slice(0, 4)}.${d.slice(4, 6)}.${d.slice(6)}` : d;
  }

  function normText(s) {
    return String(s || '').replace(/\s+/g, ' ').trim().toUpperCase();
  }

  function currencyFromNumFmt(fmt) {
    if (!fmt) return '';
    const bracket = fmt.match(/\[\$([^\]-]*)/);
    if (bracket && bracket[1]) return bracket[1].trim();
    const code = fmt.match(/"\s*(USD|EUR|GBP|CNY|RMB|JPY|INR|CAD|AUD|HKD|SGD|AED)\s*"/i);
    if (code) return code[1].toUpperCase();
    const sym = fmt.replace(/"[^"]*"/g, '').match(/[$€£¥₹]/);
    if (sym) return sym[0];
    return '';
  }

  function colLetter(n) {
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function colNumber(letters) {
    let n = 0;
    for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }

  function round(n, dp) {
    const f = Math.pow(10, dp);
    return Math.round(n * f) / f;
  }

  function clone(v) {
    if (v === null || v === undefined || typeof v !== 'object') return v;
    if (v instanceof Date) return new Date(v.getTime());
    try { return structuredClone(v); } catch (e) { return JSON.parse(JSON.stringify(v)); }
  }

  // --------------------------------------------------- header detection --

  function headerTextAt(ws, row, col) {
    return cellText(ws.getRow(row).getCell(col)).toLowerCase();
  }

  function matchRole(text) {
    for (const [role, pats] of ROLE_PATTERNS) {
      if (pats.some(p => p.test(text))) return role;
    }
    return null;
  }

  function detectHeaderRow(ws) {
    const maxRow = Math.min(ws.rowCount, 100);
    const maxCol = colCount(ws);
    let best = null, bestNoHts = null;
    for (let r = 1; r <= maxRow; r++) {
      let score = 0;
      const found = new Set();
      for (let c = 1; c <= maxCol; c++) {
        const t = headerTextAt(ws, r, c);
        if (!t || t.length > 60) continue;
        const role = matchRole(t);
        if (role) { score++; found.add(role); }
      }
      if (found.has('hts') && (!best || score > best.score)) best = { row: r, score };
      // No HTS column: a header with a description and a quantity or amount column.
      if (!found.has('hts') && found.has('description') && (found.has('qty') || found.has('amount')) && score >= 3 &&
          (!bestNoHts || score > bestNoHts.score)) bestNoHts = { row: r, score };
    }
    return best ? best.row : bestNoHts ? bestNoHts.row : null;
  }

  /**
   * Describe the columns under a header row and propose a role/treatment
   * for each one.
   */
  function describeColumns(ws, headerRow) {
    const maxCol = colCount(ws);
    const hRow = ws.getRow(headerRow);
    const cols = [];
    const htsColGuess = (() => {
      for (let c = 1; c <= maxCol; c++) if (matchRole(headerTextAt(ws, headerRow, c)) === 'hts') return c;
      return 0;
    })();
    const sampleRows = [];
    const lastR = lastUsedRow(ws);
    if (htsColGuess) {
      for (let r = headerRow + 1; r <= lastR && sampleRows.length < 400; r++) {
        const h = normalizeHts(ws.getRow(r).getCell(htsColGuess));
        if (h && h.digits && h.digits.length >= 4) sampleRows.push(r);
      }
    }
    if (!sampleRows.length) {
      // No HTS column (or no codes in it): item rows have a description and a number
      // under a quantity or amount header.
      const roleCol = role => { for (let c = 1; c <= maxCol; c++) if (matchRole(headerTextAt(ws, headerRow, c)) === role) return c; return 0; };
      const descCol = roleCol('description'), numCols = [roleCol('qty'), roleCol('amount')].filter(Boolean);
      if (descCol && numCols.length) {
        for (let r = headerRow + 1; r <= lastR && sampleRows.length < 400; r++) {
          const row = ws.getRow(r);
          if (isTotalRow(row, maxCol)) break;
          if (cellText(row.getCell(descCol)) && numCols.some(c => cellNum(row.getCell(c)) !== null)) sampleRows.push(r);
        }
      }
    }

    // Two-line headers: titles may sit one row above the row with the HTS header.
    let aboveIsHeader = false;
    if (headerRow > 1) {
      let hits = 0;
      for (let c = 1; c <= maxCol; c++) {
        const t = headerTextAt(ws, headerRow - 1, c);
        if (t && t.length <= 40 && matchRole(t)) hits++;
      }
      aboveIsHeader = hits >= 3;
    }

    for (let c = 1; c <= maxCol; c++) {
      const hc = hRow.getCell(c);
      let header = cellText(hc);
      // Only a merge from another column makes this a continuation column;
      // a header merged down from the row above is still this column's own header.
      const isSlave = isMergeSlave(hc) && hc.master.col !== hc.col;
      if (aboveIsHeader) {
        const above = cellText(ws.getRow(headerRow - 1).getCell(c));
        if (above && !header) header = above;
      }
      // Second header line (e.g. "Amount" / "(USD)") – append if present.
      const below = headerRow + 1 <= ws.rowCount ? ws.getRow(headerRow + 1).getCell(c) : null;
      const belowText = below ? cellText(below) : '';
      const belowIsLine = sampleRows.includes(headerRow + 1);

      const samples = [];
      let hasOwnData = false, numeric = 0, nonEmpty = 0;
      for (const r of sampleRows) {
        const cell = ws.getRow(r).getCell(c);
        const isCellSlave = cell.isMerged && cell.master && cell.master.address !== cell.address;
        if (isCellSlave) continue;
        const t = cellText(cell);
        if (t) {
          hasOwnData = true; nonEmpty++;
          // A number, or text that is only a number ("27", "1,200.50") — not "1 TO 27".
          const rv = rawValue(cell);
          if (typeof rv === 'number' || /^\s*-?[\d,]+(\.\d+)?\s*$/.test(String(rv))) numeric++;
          if (samples.length < 3 && !samples.includes(t)) samples.push(t);
        }
      }
      if (isSlave && !hasOwnData) continue;
      if (!header && !hasOwnData) continue;
      if (isSlave) header = header + ' (cont.)';
      if (!belowIsLine && belowText && belowText.length < 30 && !header.toLowerCase().includes(belowText.toLowerCase())) {
        header = header ? header + ' ' + belowText : belowText;
      }
      cols.push({ col: c, letter: colLetter(c), header: header || `(no header)`, samples, numeric: nonEmpty > 0 && numeric === nonEmpty, isSlave });
    }

    // Propose roles.
    const taken = new Set();
    for (const [role, pats] of ROLE_PATTERNS) {
      outer: for (const p of pats) {
        for (const col of cols) {
          if (col.role || col.isSlave) continue;
          if (p.test(col.header.toLowerCase())) { col.role = role; taken.add(role); break outer; }
        }
      }
    }
    // "Units" holding numbers (336, 96…) is a quantity, not a unit of measure.
    const uomCol = cols.find(c => c.role === 'uom');
    if (uomCol && uomCol.numeric && !cols.some(c => c.role === 'qty')) uomCol.role = 'qty';

    for (const col of cols) {
      if (col.role) continue;
      const h = col.header.toLowerCase();
      // "Set per box", "pcs per carton" etc. are ratios, not quantities to add up.
      // Box/carton numbers ("CARTON NO.", "MARKS & NOS") identify boxes; they are not counts.
      // ("NO. OF BOXES" / "TOTAL No. OF BOXES" are counts and do get added up.)
      const isIdColumn = /marks|(carton|ctn|box|pkg|package|case)\s*(no|#|number)|serial|\bid\b/.test(h);
      // A second amount / unit-price column (e.g. the USD columns next to EUR ones).
      if (PATTERNS_BY_ROLE.amount.some(p => p.test(h)) && col.numeric !== false) { col.role = 'sum'; continue; }
      if (PATTERNS_BY_ROLE.unitPrice.some(p => p.test(h)) && col.numeric !== false) { col.role = 'price'; continue; }
      if (SUM_HINT.test(h) && !/\bper\b|\/\s*(box|ctn|carton|ktn|karton)/.test(h) && !isIdColumn && col.numeric !== false) col.role = 'sum';
      else col.role = 'combine'; // includes ratios like "set per box": list distinct values, never drop them
    }
    return cols;
  }

  // ------------------------------------------------------------ analysis --

  /**
   * config = {
   *   headerRow,
   *   columns: [{col, header, role}],    role = one of ROLES keys or TREATMENTS keys
   *   strict: {fda, manufacturer, uom},  require match (default true)
   *   singleOrigin: bool,                user confirms one origin for the whole invoice
   * }
   */
  function roleMap(config) {
    const m = {};
    for (const c of config.columns) if (ROLES[c.role]) m[c.role] = c.col;
    return m;
  }

  function keyColumns(config) {
    const roles = roleMap(config);
    const keys = [];
    for (const r of ['hts', 'origin', 'currency']) if (roles[r]) keys.push({ col: roles[r], role: r });
    for (const r of ['fda', 'manufacturer', 'uom']) {
      if (roles[r] && config.strict[r] !== false) keys.push({ col: roles[r], role: r });
    }
    for (const c of config.columns) if (c.role === 'key') keys.push({ col: c.col, role: 'key' });
    return keys;
  }

  function analyze(ws, config) {
    const roles = roleMap(config);
    const warnings = [];
    const errors = [];
    // Without an HTS column, item rows are found by their description and quantity/amount,
    // and every line is classified from its description.
    if (!roles.hts && !roles.description) errors.push('Map the HTS number column, or the description column so the products can be classified.');
    if (!roles.origin && !config.singleOrigin) {
      errors.push('No country-of-origin column is mapped. Map it, or confirm the whole invoice has a single country of origin.');
    }
    const keys = keyColumns(config);
    const lines = [];
    const skipped = [];
    const unclassified = [];   // rows with a 6- or 8-digit HS code and no HTS chosen yet
    const overrides = config.htsOverrides || {};

    if (roles.hts || roles.description) {
      const maxCol = colCount(ws);
      const lastR = lastUsedRow(ws);
      // An item row has a description and a quantity or amount (a total row or a
      // description continuation row does not).
      const looksLikeItem = row => {
        const d = roles.description ? row.getCell(roles.description) : null;
        const desc = d && !isMergeSlave(d) ? cellText(d) : '';
        if (!desc || /^(grand\s*|sub\s*-?\s*)?total\b/i.test(desc)) return false;
        const num = c => c && ownNum(row.getCell(c)) !== null;
        return num(roles.qty) || num(roles.amount);
      };
      for (let r = config.headerRow + 1; r <= lastR; r++) {
        const row = ws.getRow(r);
        // The line items end at the TOTAL row; numbers below it (bank account, IEC…) are not items.
        if ((lines.length || skipped.length) && isTotalRow(row, maxCol)) break;
        // A value merged into the code column from another column (e.g. "Total Units | 856"
        // in the footer) is not a code.
        const codeCell = roles.hts ? row.getCell(roles.hts) : null;
        let h = codeCell && !isMergeSlave(codeCell) ? normalizeHts(codeCell) : null;
        if (h && h.digits === null) continue; // text in the code column (a repeated header etc.)
        // A short code needs a product beside it; otherwise it is some other number.
        if (h && h.digits && isShortHs(h.digits) && roles.description) {
          const d = row.getCell(roles.description);
          if (isMergeSlave(d) || !cellText(d)) continue;
        }
        if (!h || !h.digits) {
          // No code at all: classify from the description.
          if (!looksLikeItem(row)) continue;
          if (overrides[r]) {
            h = { raw: '', digits: overrides[r], classifiedFrom: 'description' };
          } else {
            unclassified.push({ row: r, code: '', raw: '' });
            skipped.push({ row: r, reason: 'No HS/HTS code: it needs a 10-digit HTS number, found from the description.', needsHts: true });
            continue;
          }
        } else if (isShortHs(h.digits)) {
          if (overrides[r]) {
            h = { raw: h.raw, digits: overrides[r], classifiedFrom: h.digits };
          } else {
            unclassified.push({ row: r, code: h.digits, raw: h.raw });
            skipped.push({ row: r, hts: h.raw, reason: `HS code "${h.raw}" needs a 10-digit HTS number before it can be combined.`, needsHts: true });
            continue;
          }
        }
        if (!h.digits || h.digits.length < 6) continue; // not a line-item row (text, totals, etc.)
        if (h.digits.length !== 10) {
          skipped.push({ row: r, hts: h.raw, reason: `HTS "${h.raw}" is not a 10-digit number — left as is.` });
          continue;
        }
        if (!h.classifiedFrom && typeof config.htsExists === 'function' && !config.htsExists(h.digits)) {
          warnings.push(`Row ${r}: HTS "${h.raw}" is not in the current US HTS schedule. Check the number.`);
        }
        const line = { row: r, hts: h.digits, htsRaw: h.raw, classifiedFrom: h.classifiedFrom || null, keyParts: {}, display: {} };
        // FDA product code chosen in the tool (overrides what the invoice says).
        const fdaCodes = config.fdaCodes || {};
        line.fdaCode = fdaCodes[r] || (roles.fda ? cellText(row.getCell(roles.fda)) : '');
        for (const k of keys) {
          const cell = row.getCell(k.col);
          const t = k.role === 'hts' ? h.digits
            : (k.role === 'fda' && fdaCodes[r]) ? normText(fdaCodes[r])
            : normText(cellText(cell));
          line.keyParts[k.col] = t;
        }
        // Currency carried by number format when there is no currency column.
        if (!roles.currency) {
          const amtCell = roles.amount ? row.getCell(roles.amount) : null;
          line.implicitCurrency = amtCell ? currencyFromNumFmt(amtCell.numFmt) : '';
        }
        for (const r2 of ['origin', 'currency', 'fda', 'manufacturer', 'uom', 'description']) {
          line.display[r2] = roles[r2] ? cellText(row.getCell(roles[r2])) : '';
        }
        if (fdaCodes[r]) line.display.fda = fdaCodes[r];
        line.qty = roles.qty ? ownNum(row.getCell(roles.qty)) : null;
        line.amount = roles.amount ? ownNum(row.getCell(roles.amount)) : null;
        if (roles.amount && isFormulaCell(row.getCell(roles.amount)) && rawValue(row.getCell(roles.amount)) === null) {
          warnings.push(`Row ${r}: the amount is a formula without a saved result. Open and save the file in Excel first.`);
        }
        if (roles.origin && !line.display.origin) warnings.push(`Row ${r}: country of origin is blank; it will only combine with other blank-origin lines.`);
        lines.push(line);
      }
    }

    const groupsByKey = new Map();
    for (const line of lines) {
      // The HTS number always leads the key (there may be no HTS column to read it from).
      const parts = [line.hts, ...keys.map(k => line.keyParts[k.col])];
      // No FDA column on the invoice: codes chosen in the tool still have to match.
      if (!roles.fda && config.strict && config.strict.fda !== false) parts.push('fda:' + normText(line.fdaCode));
      if (!roles.currency) parts.push('fmt:' + line.implicitCurrency);
      const key = parts.join('␟');
      if (!groupsByKey.has(key)) groupsByKey.set(key, { key, lines: [] });
      groupsByKey.get(key).lines.push(line);
    }
    const groups = [...groupsByKey.values()];
    for (const g of groups) {
      const first = g.lines[0];
      g.hts = first.hts;
      g.htsRaw = first.htsRaw;
      g.display = first.display;
      g.currency = roles.currency ? first.display.currency : (first.implicitCurrency || '');
      g.qty = sumOf(g.lines.map(l => l.qty));
      g.amount = sumOf(g.lines.map(l => l.amount));
    }

    const totals = totalsBy(lines, roles);

    return { lines, groups, skipped, unclassified, warnings: dedupe(warnings), errors, roles, totals };
  }

  function sumOf(arr) {
    let s = 0, any = false;
    for (const v of arr) if (v !== null && v !== undefined) { s += v; any = true; }
    return any ? round(s, 8) : null;
  }

  function totalsBy(lines, roles) {
    const t = {};
    for (const l of lines) {
      const cur = roles.currency ? normText(l.display.currency) : (l.implicitCurrency || '');
      if (!t[cur]) t[cur] = { qty: 0, amount: 0, lines: 0 };
      t[cur].qty += l.qty || 0;
      t[cur].amount += l.amount || 0;
      t[cur].lines++;
    }
    for (const k in t) { t[k].qty = round(t[k].qty, 6); t[k].amount = round(t[k].amount, 6); }
    return t;
  }

  function dedupe(a) { return [...new Set(a)]; }

  // ------------------------------------------------- reference shifting --

  // Cell reference or range, optionally sheet-qualified.
  const REF_RE = /(?<![A-Za-z0-9_.$])((?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(!])/g;

  function shiftRow(r, d1, d2, count, edge) {
    if (r < d1) return r;
    if (r > d2) return r - count;
    if (edge === 'start') return d1;
    if (edge === 'end') return d1 - 1;
    return null;
  }

  function shiftRangeRows(top, bottom, d1, d2, count) {
    const nt = shiftRow(top, d1, d2, count, 'start');
    const nb = shiftRow(bottom, d1, d2, count, 'end');
    if (nb < nt) return null;
    return [nt, nb];
  }

  function unquoteSheet(prefix) {
    let s = prefix.slice(0, -1);
    if (s.startsWith("'")) s = s.slice(1, -1).replace(/''/g, "'");
    return s;
  }

  function shiftFormula(formula, targetSheet, contextSheet, d1, count) {
    const d2 = d1 + count - 1;
    const target = targetSheet.toLowerCase();
    // Leave string literals alone.
    return formula.split(/("(?:[^"]|"")*")/).map((part, i) => {
      if (i % 2 === 1) return part;
      return part.replace(REF_RE, (m, prefix, c1a, c1, r1a, r1, c2a, c2, r2a, r2) => {
        const sheet = prefix ? unquoteSheet(prefix) : contextSheet;
        if (!sheet || sheet.toLowerCase() !== target) return m;
        if (colNumber(c1) > 16384) return m;
        const p = prefix || '';
        if (r2 === undefined) {
          const nr = shiftRow(+r1, d1, d2, count, null);
          if (nr === null) return p + '#REF!';
          return `${p}${c1a}${c1}${r1a}${nr}`;
        }
        const res = shiftRangeRows(+r1, +r2, d1, d2, count);
        if (!res) return p + '#REF!';
        return `${p}${c1a}${c1}${r1a}${res[0]}:${c2a}${c2}${r2a}${res[1]}`;
      });
    }).join('');
  }

  function shiftAreaList(ref, d1, count) {
    // "A1:B5 C7:D9" style lists (conditional formats, print areas).
    const d2 = d1 + count - 1;
    return ref.split(/\s+/).map(part => {
      const m = part.match(/^(\$?[A-Z]+)(\$?)(\d+)(?::(\$?[A-Z]+)(\$?)(\d+))?$/i);
      if (!m) return part;
      if (m[4] === undefined) {
        const nr = shiftRow(+m[3], d1, d2, count, null);
        return nr === null ? null : `${m[1]}${m[2]}${nr}`;
      }
      const res = shiftRangeRows(+m[3], +m[6], d1, d2, count);
      return res ? `${m[1]}${m[2]}${res[0]}:${m[4]}${m[5]}${res[1]}` : null;
    }).filter(Boolean).join(' ');
  }

  // ----------------------------------------------------- formula hygiene --

  /** Turn shared formulas into ordinary ones so rows can be moved safely. */
  function unshareFormulas(wb) {
    wb.eachSheet(ws => {
      const updates = [];
      ws.eachRow({ includeEmpty: false }, row => {
        row.eachCell({ includeEmpty: false }, cell => {
          if (isMergeSlave(cell)) return;
          const v = cell.value;
          if (!v || typeof v !== 'object') return;
          if ('sharedFormula' in v || v.shareType === 'shared') {
            let f;
            try { f = cell.formula; } catch (e) { f = v.formula; }
            if (f) updates.push([cell, { formula: f, result: v.result }]);
          }
        });
      });
      for (const [cell, val] of updates) cell.value = val;
    });
  }

  // --------------------------------------------------------- row deletion --

  function mergesOf(ws) {
    const out = [];
    const m = ws._merges || {};
    for (const k of Object.keys(m)) {
      const r = m[k];
      const model = r.model || r;
      out.push({ top: model.top, left: model.left, bottom: model.bottom, right: model.right });
    }
    return out;
  }

  /**
   * Delete `count` rows starting at `start`, shifting the rest of the sheet up
   * and fixing formulas, merges, images, conditional formats and print area.
   */
  function deleteRows(wb, ws, start, count) {
    if (count <= 0) return;
    const d1 = start, d2 = start + count - 1;
    invalidateSize(ws);
    const lastRow = Math.max(lastUsedRow(ws), d2); // not ws.rowCount: see lastUsedRow
    const maxCol = colCount(ws);

    // 1. Lift merges that touch the moving area; re-apply them shifted later.
    const affected = mergesOf(ws).filter(m => m.bottom >= d1);
    for (const m of affected) {
      try { ws.unMergeCells(m.top, m.left, m.bottom, m.right); } catch (e) { /* ignore */ }
    }

    // 2. Move rows up.
    for (let r = d1; r + count <= lastRow; r++) {
      const src = ws.getRow(r + count);
      const dst = ws.getRow(r);
      for (let c = 1; c <= maxCol; c++) {
        const s = src.getCell(c);
        const d = dst.getCell(c);
        d.value = clone(s.value);
        d.style = clone(s.style) || {};
        // Move cell comments without creating empty ones (assigning note = undefined
        // would add a blank comment to every cell).
        try {
          if (s.note) d.note = clone(s.note);
          else if (d._comment) d._comment = undefined;
        } catch (e) { /* ignore */ }
        try { if (s.dataValidation) d.dataValidation = clone(s.dataValidation); } catch (e) { /* ignore */ }
      }
      dst.height = src.height;
      dst.hidden = src.hidden;
      if (src.outlineLevel) dst.outlineLevel = src.outlineLevel;
    }
    // 3. Clear the vacated rows at the bottom.
    for (let r = Math.max(lastRow - count + 1, d1); r <= lastRow; r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= maxCol; c++) {
        const cell = row.getCell(c);
        cell.value = null;
        cell.style = {};
        if (cell._comment) cell._comment = undefined;
      }
      row.height = undefined;
      row.hidden = false;
    }

    // 4. Re-apply merges.
    for (const m of affected) {
      const res = shiftRangeRows(m.top, m.bottom, d1, d2, count);
      if (!res) continue;
      if (res[0] === res[1] && m.left === m.right) continue;
      try { ws.mergeCells(res[0], m.left, res[1], m.right); } catch (e) { /* ignore */ }
    }

    // 5. Formulas in every sheet that point at this sheet.
    wb.eachSheet(sheet => {
      sheet.eachRow({ includeEmpty: false }, row => {
        row.eachCell({ includeEmpty: false }, cell => {
          // A merged cell's other cells report (and write to) the first cell's formula:
          // adjust it only once.
          if (isMergeSlave(cell)) return;
          const v = cell.value;
          if (!v || typeof v !== 'object' || typeof v.formula !== 'string') return;
          const nf = shiftFormula(v.formula, ws.name, sheet.name, d1, count);
          if (nf !== v.formula) {
            const nv = Object.assign({}, v, { formula: nf });
            if (nv.ref) nv.ref = shiftAreaList(nv.ref, d1, count) || nv.ref;
            cell.value = nv;
          }
        });
      });
    });

    // 6. Images / drawings anchored below the deleted rows.
    try {
      for (const img of ws._media || []) {
        const range = img.range;
        if (!range) continue;
        for (const edge of ['tl', 'br']) {
          const a = range[edge];
          if (!a || typeof a.nativeRow !== 'number') continue;
          const r1 = a.nativeRow + 1;
          if (r1 > d2) a.nativeRow -= count;
          else if (r1 >= d1) a.nativeRow = d1 - 1;
        }
      }
    } catch (e) { /* ignore */ }

    // 7. Conditional formatting.
    try {
      if (Array.isArray(ws.conditionalFormattings)) {
        ws.conditionalFormattings = ws.conditionalFormattings
          .map(cf => Object.assign({}, cf, { ref: shiftAreaList(cf.ref, d1, count) }))
          .filter(cf => cf.ref);
      }
    } catch (e) { /* ignore */ }

    // 8. Print area & defined names.
    try {
      if (ws.pageSetup && ws.pageSetup.printArea) {
        ws.pageSetup.printArea = ws.pageSetup.printArea
          .split(',')
          .map(a => shiftFormula(a, ws.name, ws.name, d1, count))
          .filter(a => !/#REF!/.test(a))
          .join(',');
      }
    } catch (e) { /* ignore */ }
    try {
      const dn = wb.definedNames;
      if (dn && dn.model) {
        const model = dn.model.map(n => Object.assign({}, n, {
          ranges: (n.ranges || []).map(r => shiftFormula(r, ws.name, '', d1, count)).filter(r => !/#REF!/.test(r)),
        })).filter(n => n.ranges.length);
        dn.model = model;
      }
    } catch (e) { /* ignore */ }
    invalidateSize(ws);
  }

  // ---------------------------------------------------------- consolidate --

  /**
   * Fold every group into its first row and delete the other rows.
   * Mutates the workbook. Returns a report.
   */
  function consolidate(wb, ws, config) {
    unshareFormulas(wb);

    // Write chosen 10-digit HTS numbers into the HS-code cells of classified lines.
    const htsCol = roleMap(config).hts;
    const overrides = config.htsOverrides || {};
    if (htsCol) {
      for (const r of Object.keys(overrides)) {
        const cell = ws.getRow(+r).getCell(htsCol);
        const h = normalizeHts(cell);
        // A short HS code is replaced; an empty code cell is filled in.
        if (((h && h.digits && isShortHs(h.digits)) || !h) && /^\d{10}$/.test(overrides[r])) {
          cell.value = formatHts(overrides[r]);
        }
      }
    }
    // FDA product codes chosen in the tool go into the invoice's FDA column, if it has one.
    const fdaCol = roleMap(config).fda;
    const fdaCodes = config.fdaCodes || {};
    if (fdaCol) {
      for (const r of Object.keys(fdaCodes)) {
        if (fdaCodes[r]) ws.getRow(+r).getCell(fdaCol).value = String(fdaCodes[r]).toUpperCase();
      }
    }
    // With an HTS column the numbers are now in the cells; without one they stay in the
    // config, and an HTS CODE column is added after consolidation.
    const analysis = analyze(ws, htsCol ? Object.assign({}, config, { htsOverrides: {} }) : config);
    if (analysis.errors.length) throw new Error(analysis.errors.join('\n'));
    const roles = analysis.roles;
    const keyCols = new Set(keyColumns(config).map(k => k.col));

    // Column treatment for non-key columns.
    const treat = {};
    for (const c of config.columns) {
      if (keyCols.has(c.col)) continue;
      switch (c.role) {
        case 'qty': case 'amount': case 'sum': treat[c.col] = 'sum'; break;
        case 'unitPrice': case 'price': treat[c.col] = 'unitPrice'; break;
        case 'lineNo': treat[c.col] = 'lineNo'; break;
        case 'first': treat[c.col] = 'first'; break;
        default: treat[c.col] = 'combine'; // description, combine, relaxed fda/mfr/uom
      }
    }

    // Price columns and the amount column each one is recalculated from.
    const headerOf = col => ((config.columns.find(c => c.col === col) || {}).header || '');
    const curOf = col => { const m = headerOf(col).match(CURRENCY_TOKEN); return m ? m[0].toLowerCase().replace('$', 'usd').replace('€', 'eur').replace('£', 'gbp') : ''; };
    const priceCols = Object.keys(treat).map(Number).filter(c => treat[c] === 'unitPrice');
    const amountCols = [roles.amount, ...config.columns.filter(c => c.role === 'sum' &&
      PATTERNS_BY_ROLE.amount.some(p => p.test(c.header.toLowerCase()))).map(c => c.col)].filter(Boolean);
    function amountColFor(priceCol) {
      const cur = curOf(priceCol);
      if (cur) { const same = amountCols.find(a => curOf(a) === cur); if (same) return same; }
      return priceCol === roles.unitPrice || !cur ? roles.amount : null;
    }

    const notes = [];

    // Rows right below an item that only continue its description (no HTS,
    // quantity or amount), e.g. "(1 Flat Sheet, 1 Fitted Sheet & 2 Pillow Cases)".
    const itemRowSet = new Set([...analysis.lines.map(l => l.row), ...analysis.skipped.map(s => s.row)]);
    const sheetMaxCol = colCount(ws);
    const contCache = {};
    const sheetLastRow = lastUsedRow(ws);
    function contRows(itemRow) {
      if (contCache[itemRow]) return contCache[itemRow];
      const out = [];
      if (roles.description) {
        for (let r = itemRow + 1; r <= sheetLastRow && !itemRowSet.has(r); r++) {
          const row = ws.getRow(r);
          if (isTotalRow(row, sheetMaxCol)) break;
          const d = row.getCell(roles.description);
          const own = !isMergeSlave(d) && cellText(d) !== '';
          const empty = c => !c || (cellText(row.getCell(c)) === '' || isMergeSlave(row.getCell(c)));
          if (!own || !empty(roles.hts) || !empty(roles.qty) || !empty(roles.amount)) break;
          out.push(r);
        }
      }
      return (contCache[itemRow] = out);
    }
    const toDelete = [];
    let merged = 0;

    for (const g of analysis.groups) {
      if (g.lines.length < 2) continue;
      merged++;
      const repRow = ws.getRow(g.lines[0].row);
      const memberRows = g.lines.map(l => ws.getRow(l.row));
      const sums = {};

      for (const colStr of Object.keys(treat)) {
        const col = +colStr;
        const t = treat[col];
        const cells = memberRows.map(r => r.getCell(col));
        const target = repRow.getCell(col);
        if (target.isMerged && target.master && target.master.address !== target.address) continue;

        if (t === 'sum') {
          const nums = cells.map(ownNum);
          const texts = cells.map(c => (isMergeSlave(c) ? '' : cellText(c)));
          const bad = texts.some((tx, i) => tx !== '' && nums[i] === null);
          if (bad) {
            notes.push(`Rows ${g.lines.map(l => l.row).join(', ')}: column ${colLetter(col)} has non-numeric values, so they were combined as text instead of summed.`);
            writeCombined(target, cells);
            continue;
          }
          const s = sumOf(nums);
          if (s === null) continue;
          sums[col] = s;
          target.value = round(s, 6);
        } else if (t === 'combine') {
          writeCombined(target, cells);
        }
      }

      // Unit price = total amount / total quantity, for every price column, each
      // using the amount column in the same currency (EUR price ← EUR amount, USD ← USD).
      for (const priceCol of priceCols) {
        const target = repRow.getCell(priceCol);
        const prices = memberRows.map(r => ownNum(r.getCell(priceCol))).filter(p => p !== null);
        const allSame = prices.every(p => p === prices[0]);
        const qty = roles.qty ? sums[roles.qty] : null;
        const amtCol = amountColFor(priceCol);
        const amt = amtCol ? sums[amtCol] : null;
        if (qty && amt !== null && amt !== undefined) {
          const p = round(amt / qty, 6);
          if (!(allSame && Math.abs(p - prices[0]) < 1e-6)) target.value = p;
          else if (isFormulaCell(target)) target.value = prices[0];
        } else if (!allSame) {
          writeCombined(target, memberRows.map(r => r.getCell(priceCol)));
          notes.push(`Rows ${g.lines.map(l => l.row).join(', ')}: unit prices in column ${colLetter(priceCol)} differ and no matching quantity/amount was found, so prices were listed instead of averaged.`);
        }
      }

      for (const l of g.lines.slice(1)) toDelete.push(l.row);

      // Description continuation rows belong to their item: remove them with it,
      // keeping their text on the combined line.
      if (roles.description) {
        const repCont = contRows(g.lines[0].row);
        const target = repCont.length ? ws.getRow(repCont[0]).getCell(roles.description)
                                      : repRow.getCell(roles.description);
        const have = new Set(repCont.map(r => normText(cellText(ws.getRow(r).getCell(roles.description)))));
        const extra = [];
        for (const l of g.lines.slice(1)) {
          for (const r of contRows(l.row)) {
            const t = cellText(ws.getRow(r).getCell(roles.description));
            if (t && !have.has(normText(t))) { have.add(normText(t)); extra.push(t); }
            toDelete.push(r);
          }
        }
        if (extra.length) {
          const cur = cellText(target);
          target.value = [cur, ...extra].filter(Boolean).join('; ');
        }
      }
    }

    // Delete from the bottom up, in contiguous runs.
    toDelete.sort((a, b) => b - a);
    const runs = [];
    for (const r of toDelete) {
      const last = runs[runs.length - 1];
      if (last && last.start - 1 === r) { last.start = r; last.count++; }
      else runs.push({ start: r, count: 1 });
    }
    for (const run of runs) deleteRows(wb, ws, run.start, run.count);

    // Renumber the line-number column, if it was a plain 1..n style sequence.
    const sortedDeleted = [...toDelete].sort((a, b) => a - b);
    const newRowOf = r => r - countLess(sortedDeleted, r);
    // Item rows = consolidated lines plus item rows left as is (e.g. bad HTS).
    const deletedSet = new Set(toDelete);
    const keptLines = [...analysis.lines.map(l => l.row), ...analysis.skipped.map(s => s.row)]
      .filter(r => !deletedSet.has(r))
      .sort((x, y) => x - y)
      .map(newRowOf);
    if (roles.lineNo && treat[roles.lineNo] === 'lineNo') {
      const cells = keptLines.map(r => ws.getRow(r).getCell(roles.lineNo));
      const anyFormula = cells.some(isFormulaCell);
      const nums = cells.map(cellNum);
      if (cells.length && !anyFormula && nums.every(n => n !== null && Number.isInteger(n))) {
        const startAt = nums[0];
        cells.forEach((cell, i) => {
          const isText = typeof rawValue(cell) === 'string';
          cell.value = isText ? String(startAt + i) : startAt + i;
        });
      } else if (!anyFormula && nums.some(n => n !== null)) {
        notes.push('Line numbers are not plain whole numbers, so they were left unchanged.');
      }
    }

    // New columns after the table: HTS CODE (when the invoice has no code column and
    // lines were classified from their descriptions), then NET / GROSS WEIGHT.
    const extraSpecs = [];
    let htsReport = null;
    if (!htsCol && Object.keys(overrides).length) {
      const values = {};
      for (const g of analysis.groups) values[newRowOf(g.lines[0].row)] = formatHts(g.hts);
      extraSpecs.push({ key: 'hts', label: 'HTS CODE', values });
      htsReport = { lines: analysis.groups.length };
    }
    let fdaReport = null;
    if (!fdaCol && Object.values(fdaCodes).some(Boolean)) {
      const values = {};
      for (const g of analysis.groups) {
        // Lines combine only with the same code (unless that rule is switched off,
        // in which case the distinct codes are listed).
        const codes = [...new Set(g.lines.map(l => String(l.fdaCode || '').toUpperCase()).filter(Boolean))];
        if (codes.length) values[newRowOf(g.lines[0].row)] = codes.join('; ');
      }
      extraSpecs.push({ key: 'fda', label: 'FDA PRODUCT CODE', values });
      fdaReport = { lines: Object.keys(values).length };
    }
    let weightReport = null;
    if (config.weights && Object.keys(config.weights).length) {
      const w = config.weights;
      const byNewRow = {};
      const add = (target, rows) => {
        let net = null, gross = null, missing = 0;
        for (const r of rows) {
          const x = w[r];
          if (!x) { missing++; continue; }
          if (x.net !== null && x.net !== undefined) net = (net || 0) + x.net;
          if (x.gross !== null && x.gross !== undefined) gross = (gross || 0) + x.gross;
        }
        byNewRow[target] = { net, gross, missing };
      };
      for (const g of analysis.groups) add(newRowOf(g.lines[0].row), g.lines.map(l => l.row));
      for (const s of analysis.skipped) if (!deletedSet.has(s.row)) add(newRowOf(s.row), [s.row]);
      const unit = config.weightUnit || 'KG';
      const pick = k => Object.fromEntries(Object.entries(byNewRow).map(([r, x]) => [r, x[k]]));
      extraSpecs.push({ key: 'net', label: `NET WEIGHT (${unit})`, values: pick('net'), numeric: true, total: true });
      extraSpecs.push({ key: 'gross', label: `GROSS WEIGHT (${unit})`, values: pick('gross'), numeric: true, total: true });
      weightReport = { unit };
      const partial = Object.values(byNewRow).filter(x => x.missing && (x.net !== null || x.gross !== null)).length;
      if (partial) notes.push(`${partial} combined line${partial === 1 ? '' : 's'} had a packing-list weight for only some of their lines.`);
    }
    if (extraSpecs.length) {
      const res = writeExtraColumns(ws, config, keptLines, extraSpecs);
      if (htsReport) htsReport.col = res.cols.hts;
      if (fdaReport) fdaReport.col = res.cols.fda;
      if (weightReport) Object.assign(weightReport, {
        netCol: res.cols.net, grossCol: res.cols.gross, totalRow: res.totalRow,
        net: res.totals.net, gross: res.totals.gross,
      });
    }

    // Make Excel recalculate totals on open.
    wb.calcProperties = Object.assign({}, wb.calcProperties, { fullCalcOnLoad: true });
    const prep = prepareForSave(wb);
    if (prep.droppedConditionalFormats) {
      notes.push(`${prep.droppedConditionalFormats} conditional-formatting rule${prep.droppedConditionalFormats === 1 ? '' : 's'} ` +
        `(such as "highlight duplicate values") could not be kept and were removed; cell values and other formatting are unchanged.`);
    }

    return {
      weightReport,
      htsReport,
      fdaReport,
      analysis,
      mergedGroups: merged,
      rowsRemoved: toDelete.length,
      linesBefore: analysis.lines.length,
      // Only item rows count as lines (description continuation rows are not lines).
      linesAfter: analysis.lines.length - toDelete.filter(r => itemRowSet.has(r)).length,
      notes: dedupe(notes),
      newRowOf,
    };
  }

  /**
   * Excel's hidden "_xlnm._FilterDatabase" name (autofilter bookkeeping) must be
   * sheet-local, but the spreadsheet library re-saves it as workbook-wide, which
   * makes Excel refuse to open the file. It is not part of the invoice's content
   * and Excel recreates it from the sheet's filter, so it is dropped.
   */
  function prepareForSave(wb) {
    try {
      const dn = wb.definedNames;
      if (dn && dn.model) dn.model = dn.model.filter(n => !/^_xlnm\._FilterDatabase$/i.test(n.name));
    } catch (e) { /* ignore */ }
    // Conditional-format rule types the spreadsheet library cannot write (e.g. "highlight
    // duplicate values") come out as empty entries, which Excel rejects. Drop only those.
    const SUPPORTED = new Set(['expression', 'cellIs', 'top10', 'aboveAverage', 'colorScale', 'iconSet', 'containsText', 'timePeriod', 'dataBar']);
    let dropped = 0;
    wb.eachSheet(ws => {
      // With "fit to page" printing, the library writes <pageSetUpPr> before <outlinePr>,
      // an order Excel rejects. Outline settings equal to Excel's defaults (summary rows
      // below / right) mean nothing extra, so they are dropped in that case.
      const op = ws.properties && ws.properties.outlineProperties;
      if (op && op.summaryBelow !== false && op.summaryRight !== false) delete ws.properties.outlineProperties;
    });
    wb.eachSheet(ws => {
      if (!Array.isArray(ws.conditionalFormattings)) return;
      ws.conditionalFormattings = ws.conditionalFormattings.map(cf => {
        const rules = (cf.rules || []).filter(r => r && SUPPORTED.has(r.type));
        dropped += (cf.rules || []).length - rules.length || (rules.length ? 0 : 1);
        return Object.assign({}, cf, { rules });
      }).filter(cf => cf.rules.length);
    });
    return { droppedConditionalFormats: dropped };
  }

  function mergeContaining(ws, row, col) {
    for (const m of mergesOf(ws)) {
      if (row >= m.top && row <= m.bottom && col >= m.left && col <= m.right) return m;
    }
    return null;
  }

  /**
   * Add columns to the right of the line-item table, e.g.
   *   [{label:'HTS CODE', values:{row:'6109.10.0012'}},
   *    {label:'NET WEIGHT (KG)', values:{row:12.5}, numeric:true, total:true}]
   * Uses the first run of columns after the table that are empty from the header row
   * down to the total row, so nothing on the invoice is moved or overwritten.
   */
  function writeExtraColumns(ws, config, itemRows, specs) {
    const n = specs.length;
    const headerRow = config.headerRow;
    let lastCol = Math.max(...config.columns.map(c => c.col));
    const hm = mergeContaining(ws, headerRow, lastCol);
    if (hm) lastCol = Math.max(lastCol, hm.right);
    const hdrTop = hm ? hm.top : headerRow;
    const hdrBottom = hm ? hm.bottom : headerRow;
    const lastItem = itemRows.length ? Math.max(...itemRows) : headerRow;

    // The TOTAL row may sit below a run of blank table rows.
    let totalRow = null;
    for (let r = lastItem + 1; r <= Math.min(ws.rowCount, lastItem + 40) && !totalRow; r++) {
      if (isTotalRow(ws.getRow(r), lastCol)) totalRow = r;
    }
    const endRow = totalRow || lastItem;

    const free = col => {
      // Hidden (or zero-width) columns in the template would hide the new data.
      const c = ws.getColumn(col);
      if (c.hidden || c.width === 0) return false;
      for (let r = hdrTop; r <= endRow; r++) {
        const cell = ws.getRow(r).getCell(col);
        if (cell.isMerged || cellText(cell) !== '') return false;
      }
      return true;
    };
    let start = lastCol + 1;
    const allFree = s => { for (let i = 0; i < n; i++) if (!free(s + i)) return false; return true; };
    while (start < lastCol + 30 && !allFree(start)) start++;
    if (start >= lastCol + 30) throw new Error('No empty columns found next to the line-item table for the new columns.');

    const styleOf = (r, c) => {
      const cell = ws.getRow(r).getCell(c);
      const src = cell.isMerged && cell.master ? cell.master : cell;
      return clone(src.style) || {};
    };
    const NUM_FMT = '#,##0.00';
    const firstLine = hdrBottom + 1;
    const out = { cols: {}, totals: {}, totalRow };

    specs.forEach((spec, i) => {
      const col = start + i;
      let total = 0;
      // Header (same style, and the same vertical merge as the table's header).
      const h = ws.getRow(hdrTop).getCell(col);
      h.value = spec.label;
      h.style = styleOf(hdrTop, lastCol);
      if (hdrBottom > hdrTop) {
        for (let r = hdrTop + 1; r <= hdrBottom; r++) ws.getRow(r).getCell(col).style = styleOf(r, lastCol);
        try { ws.mergeCells(hdrTop, col, hdrBottom, col); } catch (e) { /* ignore */ }
      }
      // Line rows (and blank rows inside the table, for consistent borders).
      for (let r = firstLine; r < (totalRow || endRow + 1); r++) {
        const cell = ws.getRow(r).getCell(col);
        const st = styleOf(r, lastCol);
        st.numFmt = spec.numeric ? NUM_FMT : '@';
        cell.style = st;
        const v = spec.values[r];
        if (v !== null && v !== undefined && v !== '') {
          cell.value = spec.numeric ? round(v, 3) : String(v);
          if (spec.numeric) total += v;
        }
      }
      // Total row.
      if (totalRow) {
        const cell = ws.getRow(totalRow).getCell(col);
        const st = styleOf(totalRow, lastCol);
        if (spec.numeric) st.numFmt = NUM_FMT;
        cell.style = st;
        if (spec.total) {
          const L = colLetter(col);
          cell.value = { formula: `SUM(${L}${firstLine}:${L}${totalRow - 1})`, result: round(total, 3) };
        }
      }
      const w = ws.getColumn(lastCol).width;
      ws.getColumn(col).width = Math.max(w || 10, spec.numeric ? 14 : 16);
      out.cols[spec.key || spec.label] = colLetter(col);
      out.totals[spec.key || spec.label] = round(total, 3);
    });
    const lastNew = start + n - 1;

    // Widen the print area if it ended at the table's last column.
    try {
      if (ws.pageSetup && ws.pageSetup.printArea) {
        ws.pageSetup.printArea = ws.pageSetup.printArea.split(',').map(a => {
          const m = a.match(/^(.*?\$?[A-Z]+\$?\d+:)(\$?)([A-Z]+)(\$?\d+)$/i);
          if (!m) return a;
          const right = colNumber(m[3]);
          return right >= lastCol && right < lastNew ? `${m[1]}${m[2]}${colLetter(lastNew)}${m[4]}` : a;
        }).join(',');
      }
    } catch (e) { /* ignore */ }
    invalidateSize(ws);
    return out;
  }

  function countLess(sortedArr, v) {
    let lo = 0, hi = sortedArr.length;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (sortedArr[mid] < v) lo = mid + 1; else hi = mid; }
    return lo;
  }

  function writeCombined(target, cells) {
    const seen = [];
    const seenNorm = new Set();
    for (const c of cells) {
      const t = cellText(c);
      if (!t) continue;
      const n = normText(t);
      if (seenNorm.has(n)) continue;
      seenNorm.add(n);
      seen.push(t);
    }
    if (seen.length <= 1) {
      // All the same (or blank): keep the first row's cell untouched unless it is blank.
      if (!cellText(target) && seen.length === 1) target.value = seen[0];
      return;
    }
    target.value = seen.join('; ');
  }

  global.InvoiceConsolidator = {
    ROLES, UNIQUE_ROLES, TREATMENTS,
    detectHeaderRow, describeColumns, analyze, consolidate, formatHts, detectInvoiceOrigin, isTotalRow, prepareForSave, lastUsedRow, colCount,
    // exposed for tests
    _internal: { shiftFormula, shiftAreaList, deleteRows, normalizeHts, parseNum, cellText, cellNum, colLetter, currencyFromNumFmt },
  };
})(typeof window !== 'undefined' ? window : globalThis);
