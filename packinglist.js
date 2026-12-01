/*
 * Packing list support: find the packing-list table, read net/gross weight per
 * line, and link packing-list lines to commercial-invoice lines.
 */
(function (global) {
  'use strict';
  const IC = global.InvoiceConsolidator;
  const { cellText, cellNum } = IC._internal;

  // "Net Weight", "Weight Net", "N.W.", "Netto(gewicht)", "Poids net", "Peso neto" (and gross equivalents).
  const NET = /\bnet\s*\.?\s*(wt|weight|wgt|wght)|\b(wt|weight)\s*\.?\s*net\b|\bn\.?\s*w\.?\b|netto|poids\s*net|peso\s*neto/i;
  const GROSS = /\bgross\s*\.?\s*(wt|weight|wgt|wght)|\b(wt|weight)\s*\.?\s*gross\b|\bg\.?\s*w\.?\b|brutto|poids\s*brut|peso\s*bruto/i;
  const WEIGHT_ONLY = /^(total\s*)?(wt|weight|gewicht)\b(?!.*(unit|per|\/))/i;
  const SKU = /\bsku\b|art(ikel)?[\s.-]*nr|item\s*code|part\s*(no|number)|\basin\b|\bfnsku\b/i;
  const IS_NUMBER = v => typeof v === 'number' || /^\s*-?[\d,]*\.?\d+\s*(kgs?|lbs?)?\.?\s*$/i.test(String(v || ''));

  function lc(s) { return String(s || '').toLowerCase(); }

  /** Find the packing-list header row and its columns, or null. */
  function locate(ws) {
    const maxRow = Math.min(IC.lastUsedRow(ws), 300);
    const maxCol = IC.colCount(ws);
    const raw = cell => { const v = cell.value; return v && typeof v === 'object' && 'result' in v ? v.result : (v && typeof v === 'object' && 'richText' in v ? cellText(cell) : v); };
    for (let r = 1; r <= maxRow; r++) {
      const row = ws.getRow(r);
      const texts = [];
      for (let c = 1; c <= maxCol; c++) {
        const cell = row.getCell(c);
        if (cell.isMerged && cell.master.address !== cell.address) { texts.push(''); continue; }
        texts.push(cellText(cell));
      }
      const filled = texts.filter(Boolean).length;
      if (filled < 3) continue;
      // When a weight appears in several columns, prefer the line total over a per-box
      // figure ("Net wt (KG)" with "Total" vs "Per Box" on the header's second line),
      // and KG over LB.
      const below = c => (r + 1 <= maxRow ? cellText(ws.getRow(r + 1).getCell(c)) : '');
      const rank = c => {
        const t = (texts[c - 1] + ' ' + below(c)).toLowerCase();
        let s = 0;
        if (/\btotal\b/.test(t)) s += 2;
        if (/per\s*(box|carton|ctn|unit|pc|piece|pkg|package)/.test(t)) s -= 2;
        if (/\(\s*(lb|lbs)\b|pound/.test(t)) s -= 1;
        return s;
      };
      const find = re => {
        const hits = texts.map((t, i) => (t && t.length < 60 && re.test(t) && !/:\s*$/.test(t) ? i + 1 : 0)).filter(Boolean);
        return hits.sort((a, b) => rank(b) - rank(a) || a - b)[0] || 0;
      };
      let net = find(NET);
      const gross = find(GROSS);
      if (!net && !gross) {
        const w = find(WEIGHT_ONLY);
        if (w) net = w;
      }
      if (!net && !gross) continue;
      // A summary label ("Gesamtgewicht Netto (KG)" | 912.69) has its value right beside it;
      // a table header has a column title or nothing there.
      const valueBeside = c => {
        if (!c) return false;
        const nb = row.getCell(c + 1);
        const v = nb.value;
        return (v && typeof v === 'object' && 'formula' in v) || (IS_NUMBER(raw(nb)) && cellText(nb) !== '');
      };
      if (valueBeside(net) || valueBeside(gross)) continue;
      // A real table header has numbers under it.
      let numericBelow = 0;
      for (let r2 = r + 1; r2 <= Math.min(r + 3, IC.lastUsedRow(ws)); r2++) {
        const below = ws.getRow(r2);
        if ([net, gross].some(c => c && IS_NUMBER(raw(below.getCell(c))) && cellText(below.getCell(c)) !== '')) numericBelow++;
      }
      if (!numericBelow) continue;
      const header = texts.map(lc);
      const pick = (...res) => {
        for (const re of res) { const i = header.findIndex(t => t && re.test(t)); if (i >= 0) return i + 1; }
        return 0;
      };
      const unitText = lc(texts[(net || gross) - 1]);
      return {
        headerRow: r,
        cols: {
          net, gross,
          desc: pick(/descr/, /goods/, /particular/, /item\s*name/, /produktname/, /bezeichnung/, /beschreibung/, /d[ée]signation/, /product/),
          qty: pick(/total\s*qty/, /total\s*units?\b/, /\bqty\b(?!.*per)/, /quantity/, /^menge\b/, /quantit[ée]/, /cantidad/, /\bpcs\b/),
          hts: pick(/\bhts/, /\bhs[\s-]*(code|no|nr)/, /warentarif/, /zolltarif/, /tariff/),
          marks: pick(/marks/, /marking/, /carton\s*no/, /\bctn\s*no/, /box\s*no/, /package/),
          sku: pick(SKU),
          lineNo: pick(/^(s|sr|sl)\.?\s*no/, /^item\s*no/, /^line/, /^lfd\.?\s*nr/, /^pos(ition)?\.?$/),
        },
        unit: /\blb|lbs|pound/.test(unitText) ? 'LB' : 'KG',
      };
    }
    return null;
  }

  /** The sheet in a workbook that holds a packing list (not the given invoice sheet). */
  function findSheet(wb, exclude) {
    let best = null;
    wb.eachSheet(ws => {
      if (ws === exclude || ws.state === 'hidden' || ws.state === 'veryHidden') return;
      const loc = locate(ws);
      if (!loc) return;
      const named = /pack|\bpl\b|weight/i.test(ws.name) ? 1 : 0;
      const score = named * 10 + (loc.cols.net ? 2 : 0) + (loc.cols.gross ? 2 : 0) + (loc.cols.desc ? 1 : 0);
      if (!best || score > best.score) best = { ws, score };
    });
    return best ? best.ws : null;
  }

  /** Read a packing-list sheet. */
  function read(ws) {
    const loc = locate(ws);
    if (!loc) return null;
    const { cols } = loc;
    const lines = [];
    let totals = null;
    const maxCol = IC.colCount(ws);
    const isSlave = cell => cell.isMerged && cell.master && cell.master.address !== cell.address;
    const lastR = IC.lastUsedRow(ws);
    for (let r = loc.headerRow + 1; r <= lastR; r++) {
      const row = ws.getRow(r);
      // A merged cell reports its value on every row it covers: count it once, on its first row.
      const netCell = cols.net ? row.getCell(cols.net) : null;
      const grossCell = cols.gross ? row.getCell(cols.gross) : null;
      // Only real numbers count as weights ("12.5", 12.5, "378 Kgs"); text such as an
      // address that happens to contain digits does not.
      const weightOf = cell => {
        if (!cell || isSlave(cell)) return null;
        const v = cell.value;
        const rv = v && typeof v === 'object' && 'result' in v ? v.result : v;
        return IS_NUMBER(rv) ? cellNum(cell) : null;
      };
      const net = weightOf(netCell);
      // A gross weight merged down its own column covers a shared carton; a cell merged in
      // from another column (an address or signature block) is not a weight at all.
      const grossBoxOf = grossCell && isSlave(grossCell) && grossCell.master.col === grossCell.col ? grossCell.master.address : null;
      const gross = grossBoxOf ? null : weightOf(grossCell);
      // A "Total" before any item is part of a two-line header ("Per Box" / "Total").
      if (lines.length && IC.isTotalRow(row, maxCol)) {
        totals = { row: r, net, gross };
        break;
      }
      if (net === null && gross === null && !grossBoxOf) continue;
      const get = c => (c ? cellText(row.getCell(c)) : '');
      const marksCell = cols.marks ? row.getCell(cols.marks) : null;
      const line = {
        row: r, net, gross,
        grossBox: grossBoxOf || (gross !== null ? grossCell.address : null),
        ownMarks: !!(marksCell && !isSlave(marksCell) && cellText(marksCell)),
        desc: get(cols.desc), marks: get(cols.marks), sku: get(cols.sku), hts: get(cols.hts).replace(/\D/g, ''),
        qty: cols.qty ? cellNum(row.getCell(cols.qty)) : null,
        lineNo: get(cols.lineNo),
      };
      // An unlabelled totals row (just quantity and weight) is not an item.
      if (!line.desc && !line.marks && !line.hts && !line.sku) {
        if (!totals) totals = { row: r, net, gross, unlabelled: true };
        continue;
      }
      lines.push(line);
    }

    // Totals written below the table ("Total Gross Weight: 6124.7 kg").
    const footer = { net: null, gross: null };
    const lastRow = lines.length ? lines[lines.length - 1].row : loc.headerRow;
    for (let r = lastRow + 1; r <= Math.min(ws.rowCount, lastRow + 30); r++) {
      const row = ws.getRow(r);
      for (let c = 1; c <= maxCol; c++) {
        const t = cellText(row.getCell(c));
        if (!t || t.length > 40) continue;
        const key = /gross\s*\.?\s*(wt|weight)/i.test(t) ? 'gross' : /net\s*\.?\s*(wt|weight)/i.test(t) ? 'net' : null;
        if (!key || footer[key] !== null) continue;
        const inline = parseNumLabel(t);
        if (inline !== null) { footer[key] = inline; continue; }
        for (let c2 = c + 1; c2 <= maxCol; c2++) {
          const v = cellNum(row.getCell(c2));
          if (v !== null) { footer[key] = v; break; }
        }
      }
    }

    // No gross weight per line, only a total: spread it over the lines by net weight.
    let grossFromTotal = null;
    if (!cols.gross && footer.gross !== null && lines.some(l => l.net)) {
      const netSum = lines.reduce((s, l) => s + (l.net || 0), 0);
      if (netSum > 0) {
        for (const l of lines) l.gross = footer.gross * (l.net || 0) / netSum;
        grossFromTotal = footer.gross;
      }
    }

    // Mixed boxes: the box's gross weight is given once (on its first line, or in a
    // cell merged over the box's lines). Split it across the box's items by net
    // weight so every line has one and the total stays the same.
    let allocated = 0;
    if (cols.gross) {
      let box = null;
      for (const l of lines) {
        if (l.gross !== null) { box = { key: l.grossBox, head: l, members: [l] }; l._box = box; continue; }
        if (!box) continue;
        const sameMergedBox = l.grossBox && l.grossBox === box.key;
        const unlabelledFollower = !l.grossBox && !l.ownMarks && l.net !== null;
        if (sameMergedBox || unlabelledFollower) { box.members.push(l); l._box = box; }
      }
      const boxes = new Set(lines.map(l => l._box).filter(b => b && b.members.length > 1));
      for (const b of boxes) {
        const netSum = b.members.reduce((s, m) => s + (m.net || 0), 0);
        if (!netSum) continue;
        const boxGross = b.head.gross;
        for (const m of b.members) { m.gross = boxGross * (m.net || 0) / netSum; m.grossSplit = true; }
        allocated += b.members.length;
      }
      lines.forEach(l => { delete l._box; delete l.grossBox; delete l.ownMarks; });
    }

    const hasGross = !!cols.gross || grossFromTotal !== null;
    return {
      sheetName: ws.name, headerRow: loc.headerRow, cols, unit: loc.unit, lines, totals, footer,
      splitLines: allocated, grossFromTotal, hasGross,
      sum: {
        net: round(lines.reduce((s, l) => s + (l.net || 0), 0)),
        gross: hasGross ? round(lines.reduce((s, l) => s + (l.gross || 0), 0)) : null,
      },
    };
  }

  /** "Net Weight: 200 KG" → 200 */
  function parseNumLabel(t) {
    const m = String(t).split(/:\s*/).slice(1).join(':').match(/-?\d[\d,]*\.?\d*/);
    return m ? parseFloat(m[0].replace(/,/g, '')) : null;
  }

  function round(n) { return Math.round(n * 1000) / 1000; }

  // ------------------------------------------------------------- matching --

  function norm(s) { return lc(s).replace(/[^a-z0-9]+/g, ' ').trim(); }
  function descSim(a, b) {
    a = norm(a); b = norm(b);
    if (!a || !b) return 0;
    if (a === b) return 1;
    const ta = new Set(a.split(' ')), tb = new Set(b.split(' '));
    let inter = 0;
    for (const t of ta) if (tb.has(t)) inter++;
    return inter / (ta.size + tb.size - inter);
  }
  function sameMarks(a, b) { return !!a && !!b && norm(a) === norm(b); }
  function sameQty(a, b) { return a !== null && b !== null && Math.abs(a - b) < 1e-9; }
  function htsAgree(a, b) {
    if (!a || !b) return false;
    const n = Math.min(a.length, b.length, 6);
    return n >= 4 && a.slice(0, n) === b.slice(0, n);
  }

  /**
   * Describe the invoice's item rows for matching.
   * itemRows: sorted row numbers; columns: [{col, role}]
   */
  function invoiceItems(ws, itemRows, columns) {
    const col = role => (columns.find(c => c.role === role) || {}).col;
    const marksCol = (columns.find(c => /marks|carton\s*no|box\s*no|ctn\s*no|package/i.test(c.header || '')) || {}).col;
    const skuCol = (columns.find(c => SKU.test(c.header || '')) || {}).col;
    return itemRows.map(r => {
      const row = ws.getRow(r);
      return {
        row: r,
        sku: skuCol ? cellText(row.getCell(skuCol)) : '',
        desc: col('description') ? cellText(row.getCell(col('description'))) : '',
        qty: col('qty') ? cellNum(row.getCell(col('qty'))) : null,
        hts: col('hts') ? cellText(row.getCell(col('hts'))).replace(/\D/g, '') : '',
        marks: marksCol ? cellText(row.getCell(marksCol)) : '',
      };
    });
  }

  /**
   * Link packing-list lines to invoice lines.
   * Returns { weights: {ciRow: {net, gross}}, method, unmatchedPl: [plRow], missingCi: [ciRow] }
   */
  function match(ciItems, pl) {
    const plLines = pl.lines;
    const pairs = new Map(); // plLine -> ciItem
    let method = 'content';

    // 1. Same number of lines, in the same order, and the content agrees.
    if (ciItems.length === plLines.length && ciItems.length) {
      let agree = 0;
      ciItems.forEach((ci, i) => {
        const p = plLines[i];
        if (descSim(ci.desc, p.desc) >= 0.5 || sameMarks(ci.marks, p.marks) || sameMarks(ci.sku, p.sku) ||
            (sameQty(ci.qty, p.qty) && (!ci.desc || !p.desc || descSim(ci.desc, p.desc) > 0))) agree++;
      });
      if (agree >= Math.ceil(ciItems.length * 0.8)) {
        method = 'order';
        ciItems.forEach((ci, i) => pairs.set(plLines[i], ci));
      }
    }

    // 2. Otherwise match on content, preferring the next invoice line in sequence.
    if (method === 'content') {
      let cursor = 0;
      const used = new Set();
      for (const p of plLines) {
        let best = null;
        ciItems.forEach((ci, i) => {
          let s = 4 * descSim(ci.desc, p.desc);
          if (sameMarks(ci.marks, p.marks)) s += 3;
          if (sameMarks(ci.sku, p.sku)) s += 4;
          if (sameQty(ci.qty, p.qty)) s += 2;
          if (htsAgree(ci.hts, p.hts)) s += 1;
          if (i === cursor) s += 0.75;
          if (used.has(ci) && plLines.length <= ciItems.length) s -= 1.5;
          if (!best || s > best.s) best = { ci, s, i };
        });
        if (best && best.s >= 2.5) {
          pairs.set(p, best.ci);
          used.add(best.ci);
          cursor = best.i + 1;
        }
      }
    }

    const weights = {};
    for (const [p, ci] of pairs) {
      const w = weights[ci.row] || (weights[ci.row] = { net: null, gross: null });
      if (p.net !== null) w.net = (w.net || 0) + p.net;
      if (p.gross !== null) w.gross = (w.gross || 0) + p.gross;
    }
    return {
      weights,
      method,
      unmatchedPl: plLines.filter(p => !pairs.has(p)).map(p => p.row),
      missingCi: ciItems.filter(ci => !weights[ci.row]).map(ci => ci.row),
    };
  }

  /** Does this workbook look like a packing list only (no invoice values)? */
  function isPackingListOnly(wb) {
    let pl = false, invoice = false;
    wb.eachSheet(ws => {
      if (locate(ws)) pl = true;
      const hr = IC.detectHeaderRow(ws);
      if (hr) {
        const cols = IC.describeColumns(ws, hr);
        if (cols.some(c => c.role === 'amount' || c.role === 'unitPrice')) invoice = true;
      }
    });
    return pl && !invoice;
  }

  global.PackingList = { locate, findSheet, read, match, invoiceItems, isPackingListOnly };
})(typeof window !== 'undefined' ? window : globalThis);
