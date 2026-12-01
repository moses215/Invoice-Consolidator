(function () {
  'use strict';
  const IC = window.InvoiceConsolidator;
  const HC = window.HtsClassifier;
  const PL = window.PackingList;
  const $ = sel => document.querySelector(sel);

  const ROLE_OPTIONS = [
    ['hts', 'HTS number'],
    ['origin', 'Country of origin'],
    ['currency', 'Currency'],
    ['fda', 'FDA product code'],
    ['manufacturer', 'Manufacturer'],
    ['uom', 'Unit of measure'],
    ['qty', 'Quantity (added up)'],
    ['amount', 'Amount (added up)'],
    ['unitPrice', 'Unit price (recalculated)'],
    ['lineNo', 'Line number (renumbered)'],
    ['description', 'Description (text joined)'],
    ['key', 'Other – must be the same'],
    ['sum', 'Other – add up'],
    ['price', 'Other – unit price (recalculated)'],
    ['combine', 'Other – join text'],
    ['first', 'Other – keep first'],
  ];
  const UNIQUE = new Set(IC.UNIQUE_ROLES);

  const state = {
    fileName: '',
    buffer: null,
    wb: null,
    sheetName: '',
    headerRow: 1,
    columns: [],
    strict: { fda: true, manufacturer: true, uom: true },
    singleOrigin: false,
    headerFound: true,
    htsReady: false,
    overrides: {},     // row → chosen 10-digit HTS for lines with a 6/8-digit HS code
    classMeta: {},     // row → {source, ranked, note, reason, text}
    classConfirmed: false,
    plFile: null,      // {name, wb} when the packing list is a separate file
    pl: null,          // parsed packing list (PackingList.read)
    plSource: '',      // description of where it came from
    plMatch: null,     // PackingList.match result
    plAdd: true,
  };

  // Load the US HTS schedule in the background straight away.
  const htsLoading = HC.load().then(() => { state.htsReady = true; }).catch(err => {
    console.error(err);
    state.htsLoadError = err.message;
  });

  // ------------------------------------------------------------- upload --

  const drop = $('#drop');
  const fileInput = $('#file');
  drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('over'));
  drop.addEventListener('drop', e => {
    e.preventDefault(); drop.classList.remove('over');
    if (e.dataTransfer.files.length) loadFiles(e.dataTransfer.files);
  });
  drop.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); } });
  fileInput.addEventListener('change', () => { if (fileInput.files.length) loadFiles(fileInput.files); });

  $('#reset').addEventListener('click', () => {
    fileInput.value = '';
    $('#step-preview').hidden = true;
    $('#step-upload').hidden = false;
    $('#file-info').hidden = true;
  });

  const XLSX_HELP = 'Please choose Excel .xlsx files. For .xls or .csv, open the file in Excel and use Save As → Excel Workbook (.xlsx) first.';

  async function readWorkbook(file) {
    const buffer = await file.arrayBuffer();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer.slice(0));
    return { name: file.name, buffer, wb };
  }

  /** One or two files: the commercial invoice, and optionally its packing list. */
  async function loadFiles(fileList) {
    const info = $('#file-info');
    info.hidden = true;
    const files = [...fileList];
    if (files.some(f => !/\.xlsx$/i.test(f.name))) { info.hidden = false; info.textContent = XLSX_HELP; return; }
    if (files.length > 2) { info.hidden = false; info.textContent = 'Choose the commercial invoice, and optionally its packing list (two files at most).'; return; }
    let entries;
    try { entries = await Promise.all(files.map(readWorkbook)); } catch (err) {
      info.hidden = false; info.textContent = 'A file could not be read: ' + err.message; return;
    }
    let invoice = entries[0], packing = null;
    if (entries.length === 2) {
      const plOnly = entries.map(e => PL.isPackingListOnly(e.wb));
      const plName = entries.map(e => /pack|(^|[^a-z])pl([^a-z]|$)/i.test(e.name));
      let iPl = plOnly[0] !== plOnly[1] ? plOnly.indexOf(true) : (plName[0] !== plName[1] ? plName.indexOf(true) : 1);
      packing = entries[iPl];
      invoice = entries[1 - iPl];
    } else if (PL.isPackingListOnly(invoice.wb) && state.wb) {
      // A packing list dropped on its own while an invoice is already open.
      setPackingFile(invoice);
      return;
    }
    await loadInvoice(invoice);
    if (packing) setPackingFile(packing);
  }

  async function loadInvoice(entry) {
    state.fileName = entry.name;
    state.buffer = entry.buffer;
    state.wb = entry.wb;
    state.plFile = null;
    await htsLoading;
    const sheets = state.wb.worksheets.filter(ws => ws.state !== 'hidden' && ws.state !== 'veryHidden');
    const isPlSheet = ws => /pack|(^|[^a-z])pl([^a-z]|$)|weights?/i.test(ws.name.trim());
    let pick = sheets[0];
    const withHeader = sheets.filter(ws => IC.detectHeaderRow(ws));
    if (withHeader.length) pick = withHeader.find(ws => !isPlSheet(ws)) || withHeader[0];
    $('#sheet').innerHTML = sheets.map(ws => `<option ${ws === pick ? 'selected' : ''}>${esc(ws.name)}</option>`).join('');
    $('#fname').textContent = entry.name;
    $('#settings').open = false;
    $('#step-upload').hidden = true;
    $('#step-preview').hidden = false;
    selectSheet(pick.name);
  }

  // ----------------------------------------------------------- settings --

  $('#sheet').addEventListener('change', e => selectSheet(e.target.value));
  $('#header-row').addEventListener('change', e => {
    const n = parseInt(e.target.value, 10);
    if (n >= 1) { state.headerRow = n; buildColumns(); }
  });
  for (const k of ['fda', 'manufacturer', 'uom']) {
    $('#strict-' + k).addEventListener('change', e => { state.strict[k] = e.target.checked; refresh(); });
  }
  $('#single-origin').addEventListener('change', e => { state.singleOrigin = e.target.checked; refresh(); });

  function sheet() { return state.wb.getWorksheet(state.sheetName); }

  function selectSheet(name) {
    state.sheetName = name;
    const hr = IC.detectHeaderRow(sheet());
    state.headerFound = !!hr;
    state.headerRow = hr || 1;
    $('#header-row').value = state.headerRow;
    buildColumns();
  }

  function buildColumns() {
    state.columns = IC.describeColumns(sheet(), state.headerRow);
    state.singleOrigin = false;
    $('#single-origin').checked = false;
    state.overrides = {};
    state.classMeta = {};
    state.classConfirmed = false;
    $('#class-confirm').checked = false;
    state.fdaCodes = {};
    state.fdaNeeded = {};
    state.fdaBuilder = null;
    autoPackingSheet();
    renderColumns();
    refresh();
  }

  function renderColumns() {
    const tb = $('#columns tbody');
    tb.innerHTML = state.columns.map((c, i) => `
      <tr>
        <td><b>${esc(c.header)}</b><span class="sub">Column ${c.letter}</span></td>
        <td class="samples" title="${esc(c.samples.join(' | '))}">${esc(c.samples[0] || '—')}</td>
        <td><select data-i="${i}">${ROLE_OPTIONS.map(([v, l]) =>
          `<option value="${v}" ${v === c.role ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select></td>
      </tr>`).join('');
    tb.querySelectorAll('select').forEach(s => s.addEventListener('change', e => {
      const i = +e.target.dataset.i;
      const role = e.target.value;
      if (UNIQUE.has(role)) {
        state.columns.forEach((c, j) => { if (j !== i && c.role === role) c.role = 'combine'; });
      }
      state.columns[i].role = role;
      renderColumns();
      refresh();
    }));
  }

  function config() {
    return {
      headerRow: state.headerRow,
      columns: state.columns.map(c => ({ col: c.col, header: c.header, role: c.role })),
      strict: Object.assign({}, state.strict),
      singleOrigin: state.singleOrigin || !!headerOrigin(),
      htsOverrides: Object.assign({}, state.overrides),
      htsExists: state.htsReady ? HC.exists : undefined,
      weights: weightsActive() ? state.plMatch.weights : null,
      fdaCodes: activeFdaCodes(),
      weightUnit: state.pl ? state.pl.unit : 'KG',
    };
  }

  // ------------------------------------------------- FDA connection (Settings) --

  const FDA = window.FdaPcb;
  state.fda = { available: false, configured: false };

  async function refreshFdaStatus() {
    const s = await FDA.status();
    state.fda = s;
    const st = $('#fda-conn-status');
    $('#fda-conn-form').hidden = !s.available;
    if (!s.available) {
      st.innerHTML = s.reason === 'file'
        ? 'This page was opened as a file, so it cannot reach FDA. Open <a href="http://localhost:8765/">http://localhost:8765</a> instead ' +
          '(start it with "Start Invoice Consolidator.bat" in the tool folder if that link does not load).'
        : 'The local helper is not running. Double-click "Start Invoice Consolidator.bat" in the tool folder, then reload this page.';
    } else {
      st.textContent = s.configured
        ? `Connected (API user ${s.user}). Enter new details below to change them.`
        : 'Enter your FDA API user and key once. They are stored on this computer only, in your Windows profile.';
    }
  }
  $('#fda-save').addEventListener('click', async () => {
    const user = $('#fda-user').value.trim(), key = $('#fda-key').value.trim();
    const msg = $('#fda-conn-msg');
    if (!user || !key) { msg.textContent = 'Enter both the API user and the API key.'; return; }
    msg.textContent = 'Testing with FDA…';
    const r = await FDA.saveCredentials(user, key);
    msg.textContent = r.message;
    if (r.ok) { $('#fda-key').value = ''; }
    await refreshFdaStatus();
  });
  refreshFdaStatus();

  // ---------------------------------------------------- FDA product codes --

  state.fdaCodes = {};      // row → FDA product code chosen in the tool
  state.fdaNeeded = {};     // product key → true/false (user's choice; default from HTS)
  state.fdaCheck = {};      // code → {valid, message}
  state.fdaGroups = [];     // [{key, rows, desc, hts, hint, existing}]
  state.fdaBuilder = null;  // {key, ...} while the builder is open

  function fdaKey(hts, desc) { return hts + '|' + normKey(desc); }

  function groupFdaRows(a, roles) {
    const map = new Map();
    for (const l of a.lines) {
      const desc = l.display.description || '';
      const k = fdaKey(l.hts, desc);
      if (!map.has(k)) map.set(k, { key: k, rows: [], desc, hts: l.hts, hint: FDA.fdaHint(l.hts), existing: new Set() });
      const g = map.get(k);
      g.rows.push(l.row);
      const invoiceCode = roles.fda ? IC._internal.cellText(sheet().getRow(l.row).getCell(roles.fda)) : '';
      if (invoiceCode) g.existing.add(invoiceCode.toUpperCase());
    }
    return [...map.values()];
  }

  const fdaNeeded = g => (g.key in state.fdaNeeded ? state.fdaNeeded[g.key] : !!(g.hint || g.existing.size));
  const fdaCodeOf = g => state.fdaCodes[g.rows[0]] || (g.existing.size === 1 ? [...g.existing][0] : '');

  /** Codes chosen in the tool, for products that need one. */
  function activeFdaCodes() {
    const out = {};
    for (const g of state.fdaGroups) {
      if (!fdaNeeded(g)) continue;
      const c = state.fdaCodes[g.rows[0]];
      if (c) for (const r of g.rows) out[r] = c;
    }
    return out;
  }

  async function checkCode(code) {
    code = String(code || '').toUpperCase();
    if (!code || state.fdaCheck[code] || !state.fda.configured) return;
    state.fdaCheck[code] = { pending: true };
    try { state.fdaCheck[code] = await FDA.validate(code); }
    catch (e) { state.fdaCheck[code] = { valid: false, message: e.message }; }
    renderFda();
  }

  function renderFda(roles) {
    const box = $('#fda-box');
    const groups = state.fdaGroups;
    const relevant = groups.filter(g => fdaNeeded(g) || g.hint || g.existing.size);
    box.hidden = !relevant.length;
    if (!relevant.length) return;
    const connected = state.fda.available && state.fda.configured;
    const needed = groups.filter(fdaNeeded);
    const missing = needed.filter(g => !fdaCodeOf(g)).length;
    $('#fda-intro').innerHTML =
      `${needed.length} product${needed.length === 1 ? '' : 's'} look${needed.length === 1 ? 's' : ''} FDA-regulated (by HTS number or an FDA code on the invoice). ` +
      `Tick or untick the FDA box to change that. Lines combine only when their FDA codes match.` +
      (missing ? ` <b>${missing} still need${missing === 1 ? 's' : ''} a code.</b>` : '') +
      (connected ? '' : ' <span class="warn-text">To search and validate codes, connect the FDA API in Settings' +
        (state.fda.available ? '' : ' (open the tool at <a href="http://localhost:8765/">http://localhost:8765</a>)') + '.</span>');

    $('#fda-table tbody').innerHTML = relevant.map((g, i) => {
      const need = fdaNeeded(g);
      const code = fdaCodeOf(g);
      const chk = code ? state.fdaCheck[code] : null;
      const verdict = !code ? '' : !chk ? '' : chk.pending ? '<span class="muted">checking…</span>'
        : chk.valid ? '<span class="ok-text">✓ valid</span>' : `<span class="warn-text">✗ ${esc(chk.message || 'invalid')}</span>`;
      const fromInvoice = code && !state.fdaCodes[g.rows[0]] ? '<span class="path">from the invoice</span>' : '';
      const conflict = g.existing.size > 1 ? `<span class="path warn-text">The invoice has different codes for this product: ${esc([...g.existing].join(', '))}</span>` : '';
      return `<tr>
        <td class="product">${esc(trim(g.desc, 90))}<span class="path">row${g.rows.length > 1 ? 's' : ''} ${g.rows.slice(0, 6).join(', ')}${g.rows.length > 6 ? '…' : ''}</span></td>
        <td>${esc(IC.formatHts(g.hts))}${g.hint ? `<span class="path">${esc(g.hint)}</span>` : ''}</td>
        <td><input type="checkbox" data-fda-need="${i}" ${need ? 'checked' : ''} title="FDA-regulated"></td>
        <td>${need ? `
          <input class="fda-code-input" data-fda-code="${i}" value="${esc(code)}" maxlength="7" placeholder="e.g. 52AYE26">
          <button class="secondary" data-fda-find="${i}" ${connected ? '' : 'disabled'}>Find code</button>
          ${verdict}${fromInvoice}${conflict}` : '<span class="muted">not FDA-regulated</span>'}</td>
      </tr>`;
    }).join('');

    const tb = $('#fda-table tbody');
    tb.querySelectorAll('[data-fda-need]').forEach(el => el.addEventListener('change', e => {
      const g = relevant[+e.target.dataset.fdaNeed];
      state.fdaNeeded[g.key] = e.target.checked;
      refresh();
    }));
    tb.querySelectorAll('[data-fda-code]').forEach(el => el.addEventListener('change', e => {
      const g = relevant[+e.target.dataset.fdaCode];
      const v = e.target.value.trim().toUpperCase();
      for (const r of g.rows) { if (v) state.fdaCodes[r] = v; else delete state.fdaCodes[r]; }
      if (v) checkCode(v);
      refresh();
    }));
    tb.querySelectorAll('[data-fda-find]').forEach(el => el.addEventListener('click', e => {
      openFdaBuilder(relevant[+e.target.dataset.fdaFind]);
    }));
    // Check codes already on the invoice / chosen earlier.
    if (connected) for (const g of relevant) if (fdaNeeded(g) && fdaCodeOf(g)) checkCode(fdaCodeOf(g));
    renderFdaBuilder();
  }

  async function openFdaBuilder(g) {
    state.fdaBuilder = { key: g.key, hts: g.hts, hint: g.hint, rows: g.rows, desc: g.desc, query: g.desc, results: null, product: null, opts: null, sub: '', pic: '', busy: true, error: '' };
    renderFdaBuilder();
    await runFdaSearch();
  }

  async function runFdaSearch() {
    const b = state.fdaBuilder;
    b.busy = true; b.error = ''; b.results = null; b.product = null; b.opts = null;
    renderFdaBuilder();
    try {
      const inds = await FDA.industries();
      b.results = await FDA.searchProducts(b.query, inds, b.hint);
    } catch (e) { b.error = e.message; }
    b.busy = false;
    renderFdaBuilder();
  }

  async function pickFdaProduct(i) {
    const b = state.fdaBuilder;
    b.product = b.results[i];
    b.opts = null; b.busy = true; b.error = '';
    renderFdaBuilder();
    try {
      b.opts = await FDA.buildOptions(b.product);
      // Default to "Not Elsewhere Classified" / no PIC when available.
      b.sub = (b.opts.subclasses.find(s => s.code === 'Y') || b.opts.subclasses[0] || {}).code || '';
      b.pic = (b.opts.pics.find(p => p.code === '-') || b.opts.pics[0] || {}).code || '';
    } catch (e) { b.error = e.message; }
    b.busy = false;
    renderFdaBuilder();
  }

  function builtCode(b) {
    if (!b || !b.product || !b.opts) return '';
    const c = `${b.product.INDID}${b.product.CLASSCODE}${b.sub}${b.pic}${b.product.GROUPCODE}`.toUpperCase();
    return c.length === 7 ? c : '';
  }

  function renderFdaBuilder() {
    const el = $('#fda-builder');
    const b = state.fdaBuilder;
    el.hidden = !b;
    if (!b) { el.innerHTML = ''; return; }
    const code = builtCode(b);
    const inList = code && b.opts && b.opts.codes.includes(code);
    const subs = b.opts ? b.opts.subclasses.filter(s => b.opts.codes.some(c => c[3] === s.code && (!b.pic || c[4] === b.pic))) : [];
    const pics = b.opts ? b.opts.pics.filter(p => b.opts.codes.some(c => c[4] === p.code && (!b.sub || c[3] === b.sub))) : [];
    el.innerHTML = `
      <h4>Find the FDA product code for: ${esc(trim(b.desc, 80))}</h4>
      <div class="row"><input type="text" id="fda-q" value="${esc(b.query)}" placeholder="Words describing the product">
        <button class="secondary" id="fda-search">Search FDA</button>
        <button class="link" id="fda-close">Close</button></div>
      ${b.error ? `<div class="warn-text small">${esc(b.error)}</div>` : ''}
      ${b.busy ? '<div class="muted small">Asking FDA…</div>' : ''}
      ${b.results && !b.product ? (b.results.length
        ? `<div class="muted small">Pick the FDA product that matches:</div><div class="fda-results">${b.results.map((p, i) =>
            `<label><input type="radio" name="fdaprod" data-i="${i}"><span><b>${esc(p.PRODDESC)}</b><span class="path">Industry ${esc(p.INDID)} ${esc(p.industry)} · class ${esc(p.CLASSCODE)} · product ${esc(p.GROUPCODE)}</span></span></label>`).join('')}</div>`
        : '<div class="muted small">FDA found no products for these words. Try other or fewer words (e.g. just "mug" or "lotion").</div>') : ''}
      ${b.product && b.opts ? `
        <div class="small"><b>${esc(b.product.PRODDESC)}</b> · Industry ${esc(b.product.INDID)} ${esc(b.product.industry)} · Class ${esc(b.product.CLASSCODE)} ${esc(b.opts.classLabel)}
          <button class="link" id="fda-back">choose another product</button></div>
        <div class="row">
          <label>Subclass <select id="fda-sub">${subs.map(s => `<option value="${esc(s.code)}" ${s.code === b.sub ? 'selected' : ''}>${esc(s.code)} · ${esc(s.label)}</option>`).join('')}</select></label>
          <label>Process indicator <select id="fda-pic">${pics.map(p => `<option value="${esc(p.code)}" ${p.code === b.pic ? 'selected' : ''}>${esc(p.code)} · ${esc(p.label)}</option>`).join('')}</select></label>
        </div>
        <div class="row">Code: <span class="fda-code">${esc(code || '—')}</span>
          ${code ? (inList ? '<span class="ok-text">✓ a valid FDA combination</span>' : '<span class="warn-text">not a valid combination; change the subclass or process indicator</span>') : ''}
          <button class="primary" id="fda-use" ${inList ? '' : 'disabled'} style="padding:7px 16px;font-size:14px">Use this code</button></div>` : ''}`;
    const q = $('#fda-q');
    $('#fda-search').onclick = () => { b.query = q.value; runFdaSearch(); };
    q.onkeydown = e => { if (e.key === 'Enter') { b.query = q.value; runFdaSearch(); } };
    $('#fda-close').onclick = () => { state.fdaBuilder = null; renderFdaBuilder(); };
    el.querySelectorAll('input[name=fdaprod]').forEach(r => r.onchange = () => pickFdaProduct(+r.dataset.i));
    if ($('#fda-back')) $('#fda-back').onclick = () => { b.product = null; b.opts = null; renderFdaBuilder(); };
    if ($('#fda-sub')) $('#fda-sub').onchange = e => { b.sub = e.target.value; fixCombo(b, 'pic'); renderFdaBuilder(); };
    if ($('#fda-pic')) $('#fda-pic').onchange = e => { b.pic = e.target.value; fixCombo(b, 'sub'); renderFdaBuilder(); };
    if ($('#fda-use')) $('#fda-use').onclick = () => {
      for (const r of b.rows) state.fdaCodes[r] = code;
      // Other FDA products with the same HTS and no code yet get the same code
      // (so they can still combine); each can be changed in the table.
      for (const g of state.fdaGroups) {
        if (g.key !== b.key && g.hts === b.hts && fdaNeeded(g) && !fdaCodeOf(g)) {
          for (const r of g.rows) state.fdaCodes[r] = code;
        }
      }
      state.fdaCheck[code] = { valid: true, message: 'Valid product code' }; // it is in FDA's own list
      state.fdaBuilder = null;
      refresh();
      checkCode(code);
    };
  }

  /** After changing one part, keep the other part on a combination that exists. */
  function fixCombo(b, other) {
    const ok = c => c[3] === b.sub && c[4] === b.pic;
    if (b.opts.codes.some(ok)) return;
    const c = b.opts.codes.find(x => (other === 'pic' ? x[3] === b.sub : x[4] === b.pic));
    if (c) { if (other === 'pic') b.pic = c[4]; else b.sub = c[3]; }
  }

  // ------------------------------------------------------- packing list --

  $('#pl-file').addEventListener('change', async e => {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    if (!/\.xlsx$/i.test(f.name)) { state.plError = XLSX_HELP; renderPackingList(); return; }
    try { setPackingFile(await readWorkbook(f)); } catch (err) {
      state.plError = 'The packing list could not be read: ' + err.message; renderPackingList();
    }
  });
  $('#pl-add').addEventListener('change', e => { state.plAdd = e.target.checked; refresh(); });

  function setPackingFile(entry) {
    state.plError = '';
    const ws = PL.findSheet(entry.wb, null);
    if (!ws) {
      state.plError = `No net or gross weight columns were found in ${entry.name}.`;
      renderPackingList();
      return;
    }
    state.plFile = entry;
    state.pl = PL.read(ws);
    state.plSource = entry.wb.worksheets.length > 1 ? `${entry.name} (sheet "${ws.name.trim()}")` : entry.name;
    state.plAdd = true;
    $('#pl-add').checked = true;
    refresh();
  }

  /** A packing list on another sheet of the invoice workbook, if no separate file was given. */
  function autoPackingSheet() {
    if (state.plFile) return;
    state.plError = '';
    const ws = PL.findSheet(state.wb, sheet());
    state.pl = ws ? PL.read(ws) : null;
    state.plSource = ws ? `sheet "${ws.name.trim()}" in this workbook` : '';
  }

  function invoiceHasWeights() {
    const h = state.columns.map(c => c.header.toLowerCase());
    return h.some(t => /net\s*\.?\s*(wt|weight)/.test(t)) && h.some(t => /gross\s*\.?\s*(wt|weight)/.test(t));
  }

  function updatePackingMatch(cfg) {
    state.plMatch = null;
    if (!state.pl || !state.columns.some(c => c.role === 'hts' || c.role === 'description')) return;
    const a0 = IC.analyze(sheet(), Object.assign({}, cfg, { htsOverrides: {}, weights: null }));
    const rows = [...a0.lines.map(l => l.row), ...a0.skipped.map(s => s.row)].sort((a, b) => a - b);
    state.plMatch = PL.match(PL.invoiceItems(sheet(), rows, state.columns), state.pl);
    state.plMatch.ciCount = rows.length;
  }

  function weightsActive() {
    return !!(state.pl && state.plMatch && state.plAdd && !invoiceHasWeights() &&
      Object.keys(state.plMatch.weights).length);
  }

  function renderPackingList() {
    const status = $('#pl-status');
    const issues = [];
    const pl = state.pl, m = state.plMatch;
    $('#pl-btn-label').textContent = pl ? 'Use a different packing list' : 'Add packing list';
    $('#pl-add-wrap').hidden = !pl || invoiceHasWeights() || !m || !Object.keys(m.weights).length;
    if (!pl) {
      status.textContent = 'Optional. Add it to put net and gross weight columns on the invoice.';
      if (state.plError) issues.push(state.plError);
    } else {
      const u = pl.unit;
      const matched = m ? m.ciCount - m.missingCi.length : 0;
      status.innerHTML = `<span class="pl-ok">✓</span> ${esc(state.plSource)}: ${pl.lines.length} line${pl.lines.length === 1 ? '' : 's'}, ` +
        `net ${fmt(pl.sum.net)} ${u}` + (pl.sum.gross !== null ? `, gross ${fmt(pl.sum.gross)} ${u}` : '') +
        (m ? `. Matched to ${matched} of ${m.ciCount} invoice lines ${m.method === 'order' ? '(same order)' : '(by description, marks and quantity)'}.` : '.');
      if (invoiceHasWeights()) issues.push('The invoice already has net and gross weight columns, so no new columns are added.');
      if (pl.grossFromTotal !== null) issues.push(`The packing list gives gross weight only as a total (${fmt(pl.grossFromTotal)} ${u}), so it was split across the lines in proportion to their net weight.`);
      else if (!pl.hasGross) issues.push('The packing list has no gross weight, so the Gross Weight column will be empty.');
      if (m && m.missingCi.length) issues.push(`No packing-list line found for invoice row${m.missingCi.length === 1 ? '' : 's'} ${m.missingCi.join(', ')}: their weight cells are left empty.`);
      if (m && m.unmatchedPl.length) issues.push(`Packing-list row${m.unmatchedPl.length === 1 ? '' : 's'} ${m.unmatchedPl.join(', ')} did not match any invoice line, so their weight is not included.`);
      if (pl.totals) {
        const off = (a, b) => a !== null && b !== null && Math.abs(a - b) > 0.01;
        if (off(pl.totals.net, pl.sum.net)) issues.push(`The packing list's total net weight (${fmt(pl.totals.net)}) differs from the sum of its lines (${fmt(pl.sum.net)}).`);
        if (off(pl.totals.gross, pl.sum.gross)) issues.push(`The packing list's total gross weight (${fmt(pl.totals.gross)}) differs from the sum of its lines (${fmt(pl.sum.gross)}).`);
      }
      if (pl.splitLines) issues.push(`${pl.splitLines} lines share boxes with other items; each box's gross weight was split across its items by net weight.`);
    }
    const el = $('#pl-issues');
    el.hidden = !issues.length;
    el.innerHTML = issues.length ? '<ul>' + issues.map(i => `<li>${esc(i)}</li>`).join('') + '</ul>' : '';
  }

  /** Origin stated once in the invoice header, used when there is no origin column. */
  function headerOrigin() {
    if (state.columns.some(c => c.role === 'origin')) return '';
    return IC.detectInvoiceOrigin(sheet(), state.headerRow);
  }

  // ----------------------------------------------------- classification --

  const normKey = t => String(t || '').toLowerCase().replace(/[^a-z0-9%]+/g, ' ').trim();

  /** Lines with the same HS code and the same product text are classified together. */
  function classGroups(rows) {
    const map = new Map();
    for (const r of rows) {
      const m = state.classMeta[r];
      const k = m.code + '|' + normKey(m.text);
      if (!map.has(k)) map.set(k, []);
      map.get(k).push(r);
    }
    return [...map.values()];
  }

  /** Text describing an invoice line: description first, then other text columns. */
  function lineText(row) {
    const ws = sheet();
    const r = ws.getRow(row);
    const parts = [];
    const desc = state.columns.find(c => c.role === 'description');
    if (desc) parts.push(IC._internal.cellText(r.getCell(desc.col)));
    for (const c of state.columns) {
      if (c === desc || c.numeric) continue;
      if (['hts', 'qty', 'amount', 'unitPrice', 'lineNo', 'sum', 'currency'].includes(c.role)) continue;
      const t = IC._internal.cellText(r.getCell(c.col));
      if (t && !/^[\d.,\s$€£¥-]+$/.test(t)) parts.push(`${c.header}: ${t}`);
    }
    return parts.filter(Boolean).join(' | ');
  }

  /** Unit value of a line: the unit-price column, or amount ÷ quantity. */
  function lineUnitValue(row) {
    const r = sheet().getRow(row);
    const col = role => (state.columns.find(c => c.role === role) || {}).col;
    const num = c => (c ? IC._internal.cellNum(r.getCell(c)) : null);
    const price = num(col('unitPrice'));
    if (price !== null) return price;
    const qty = num(col('qty')), amt = num(col('amount'));
    return qty && amt !== null ? amt / qty : null;
  }

  /**
   * Make sure every line without a 10-digit HTS has a suggestion: from the lines under
   * its HS code, or — with no code at all — from a search of the whole schedule.
   */
  function ensureSuggestions(unclassified) {
    for (const u of unclassified) {
      if (state.classMeta[u.row]) continue;
      const text = lineText(u.row);
      const unitValue = lineUnitValue(u.row);
      const s = u.code ? HC.suggest(u.code, text, { unitValue }) : HC.searchByText(text, { unitValue });
      state.classMeta[u.row] = {
        code: u.code, raw: u.raw, text, unitValue, ranked: s.ranked, note: s.note,
        source: s.fromText ? 'text' : s.confidence, reason: '', fromText: !!s.fromText,
      };
      if (s.pick) state.overrides[u.row] = s.pick;
    }
  }

  /** Short label for a tariff line in a dropdown. */
  function optionLabel(e, m) {
    if (m.fromText) {
      // Lines come from anywhere in the schedule: show the heading, then the line itself.
      const head = trim(e.path[0] || '', 45);
      const rest = e.path.slice(1).join(' › ');
      return `${IC.formatHts(e.code)} · ${head}${rest ? ' › ' + trim(rest, 60) : ''}`;
    }
    return `${IC.formatHts(e.code)} · ${trim(e.path.slice(m.code.length === 4 ? 1 : 2).join(' › ') || e.leaf, 80)}`;
  }

  function renderClassify(rows) {
    const box = $('#classify');
    box.hidden = !rows.length;
    if (!rows.length) return;
    const needsReview = rows.filter(r => state.classMeta[r].ranked.length > 1).length;
    const groups = classGroups(rows);
    const noCode = rows.filter(r => !state.classMeta[r].code).length;
    const withCode = rows.length - noCode;
    const parts = [];
    if (withCode) parts.push(`${withCode} line${withCode === 1 ? ' has' : 's have'} a 4-, 6- or 8-digit HS code`);
    if (noCode) parts.push(`${noCode} line${noCode === 1 ? ' has' : 's have'} no HS/HTS code and ${noCode === 1 ? 'is' : 'are'} classified from the description`);
    $('#classify-intro').textContent =
      `${parts.join('; ')} (${groups.length} different product${groups.length === 1 ? '' : 's'}). ` +
      `US entries need the 10-digit HTS number, so pick one for each product. ` +
      (needsReview ? 'The best match is pre-selected' + (noCode ? '; for lines without a code, "Suggest with AI" is strongly recommended.' : '.') : '');
    $('#ai-row').hidden = !needsReview;
    document.querySelector('.ai-note').hidden = !needsReview;
    $('#class-confirm-wrap').hidden = !needsReview;

    const BADGE = {
      only: ['only', 'Only option'],
      suggested: ['suggested', 'Best match: please check'],
      review: ['review', 'Unsure: please choose'],
      text: ['review', 'Found from description: please check'],
      none: ['none', 'No match found: type the HTS number'],
      manual: ['manual', 'Chosen by you'],
      'ai-high': ['ai-high', 'AI: high confidence'],
      'ai-medium': ['ai-medium', 'AI: medium confidence'],
      'ai-low': ['ai-low', 'AI: low confidence'],
    };
    $('#classify-table tbody').innerHTML = groups.map(groupRows => {
      const row = groupRows[0];
      const m = state.classMeta[row];
      const chosen = state.overrides[row];
      const entry = chosen ? HC.get(chosen) : null;
      const [cls, label] = BADGE[m.source] || BADGE.review;
      const select = m.ranked.length
        ? `<select data-rows="${groupRows.join(',')}">${m.ranked.map(({ entry: e }) =>
            `<option value="${e.code}" ${e.code === chosen ? 'selected' : ''}>${esc(optionLabel(e, m))}</option>`).join('')}</select>`
        : '<span class="muted">No matching US HTS lines</span>';
      // Any 10-digit US HTS number can also be typed in.
      const manual = `<div class="hts-manual"><input class="hts-input" data-hts-rows="${groupRows.join(',')}" maxlength="14"
          placeholder="or type HTS (10 digits)" value="${m.typed ? esc(m.typed) : ''}">
          ${m.inputError ? `<span class="warn-text small">${esc(m.inputError)}</span>` : ''}</div>`;
      const extra = [m.reason, m.note].filter(Boolean).join(' ');
      const rowList = groupRows.length > 6 ? groupRows.slice(0, 6).join(', ') + ` +${groupRows.length - 6}` : groupRows.join(', ');
      return `<tr>
        <td>${rowList}${groupRows.length > 1 ? `<span class="path">${groupRows.length} lines</span>` : ''}</td>
        <td class="product">${esc(trim(m.text, 140)) || '<span class="muted">no description</span>'}</td>
        <td>${m.raw ? esc(m.raw) : '<span class="muted">none</span>'}</td>
        <td>${select}${manual}
          ${entry ? `<span class="path clamp" title="${esc(entry.path.join(' › '))}">${esc((m.fromText ? entry.path : entry.path.slice(1)).join(' › ') || entry.leaf)}</span>` : ''}
          <span class="badge ${cls}">${label}</span>
          ${extra ? `<span class="path">${esc(extra)}</span>` : ''}</td>
      </tr>`;
    }).join('');
    $('#classify-table tbody').querySelectorAll('.hts-input').forEach(inp => inp.addEventListener('change', e => {
      const rowsOf = e.target.dataset.htsRows.split(',').map(Number);
      const typed = e.target.value.trim();
      const digits = typed.replace(/\D/g, '');
      const metaFirst = state.classMeta[rowsOf[0]];
      if (!digits) {
        for (const r of rowsOf) Object.assign(state.classMeta[r], { typed: '', inputError: '' });
        renderClassify(rows);
        return;
      }
      const entry = digits.length === 10 ? HC.get(digits) : null;
      if (!entry) {
        const msg = digits.length !== 10 ? 'Enter all 10 digits.' : `${IC.formatHts(digits)} is not in the current US HTS schedule.`;
        for (const r of rowsOf) Object.assign(state.classMeta[r], { typed, inputError: msg });
        renderClassify(rows);
        return;
      }
      // Valid: use it, and add it to the dropdown so it shows as the choice.
      const ranked = [{ entry, score: 0 }, ...metaFirst.ranked.filter(x => x.entry.code !== digits)];
      for (const r of rowsOf) {
        state.overrides[r] = digits;
        Object.assign(state.classMeta[r], { ranked, source: 'manual', reason: '', typed: '', inputError: '' });
      }
      refresh();
    }));
    $('#classify-table tbody').querySelectorAll('select').forEach(s => s.addEventListener('change', e => {
      for (const row of e.target.dataset.rows.split(',').map(Number)) {
        state.overrides[row] = e.target.value;
        state.classMeta[row].source = 'manual';
        state.classMeta[row].reason = '';
      }
      refresh();
    }));
  }

  $('#class-confirm').addEventListener('change', e => { state.classConfirmed = e.target.checked; refresh(); });

  $('#ai-btn').addEventListener('click', async () => {
    const key = $('#api-key').value.trim();
    const status = $('#ai-status');
    if (!key) { status.textContent = 'Enter an Anthropic API key first.'; $('#api-key').focus(); return; }
    const rows = Object.keys(state.classMeta).map(Number).filter(r => state.classMeta[r].ranked.length > 1);
    // One request item per distinct (HS code, product text).
    const items = new Map();
    for (const r of rows) {
      const m = state.classMeta[r];
      const id = m.code + '|' + normKey(m.text);
      if (!items.has(id)) items.set(id, { id: 'L' + items.size, key: id, code: m.code, text: m.text, unitValue: m.unitValue, candidates: m.ranked.map(x => x.entry), rows: [] });
      items.get(id).rows.push(r);
    }
    const list = [...items.values()];
    const btn = $('#ai-btn');
    btn.disabled = true;
    try {
      const res = await HC.aiSuggest(key, list, (done, total, msg) => {
        status.textContent = msg || `Asking Claude… ${Math.min(done, total)}/${total} products`;
      });
      let applied = 0;
      for (const it of list) {
        const r = res.get(it.id);
        if (!r) continue;
        // For lines without a code the candidate list grew; show it, Claude's choice first.
        const pickEntry = it.candidates.find(e => e.code === r.hts);
        const ranked = [pickEntry, ...it.candidates.filter(e => e !== pickEntry)].map(e => ({ entry: e, score: 0 }));
        for (const row of it.rows) {
          state.classMeta[row].ranked = ranked;
          state.overrides[row] = r.hts;
          Object.assign(state.classMeta[row], { source: 'ai-' + r.confidence, reason: r.reason });
          applied++;
        }
      }
      status.textContent = `Claude suggested HTS numbers for ${applied} line${applied === 1 ? '' : 's'}. Please check them.`;
      state.classConfirmed = false;
      $('#class-confirm').checked = false;
      refresh();
    } catch (err) {
      status.textContent = err.message || String(err);
    } finally {
      btn.disabled = false;
    }
  });

  // ------------------------------------------------------------ preview --

  function refresh() {
    const cfg = config();
    const roles = {};
    cfg.columns.forEach(c => { if (UNIQUE.has(c.role)) roles[c.role] = c.col; });

    const hdrOrigin = headerOrigin();
    $('#origin-note').hidden = !hdrOrigin;
    $('#origin-note').innerHTML = hdrOrigin
      ? `Country of origin: <b>${esc(hdrOrigin)}</b> (from the invoice header). It applies to every line.` : '';
    $('#origin-confirm').hidden = !!roles.origin || !!hdrOrigin;

    // Lines with 6/8-digit HS codes need a 10-digit HTS first.
    let classRows = [];
    let needsConfirm = false;
    if (state.htsReady && (roles.hts || roles.description)) {
      const base = IC.analyze(sheet(), Object.assign({}, cfg, { htsOverrides: {} }));
      ensureSuggestions(base.unclassified);
      classRows = base.unclassified.map(u => u.row);
      for (const r of Object.keys(state.overrides)) if (!classRows.includes(+r)) delete state.overrides[r];
      cfg.htsOverrides = Object.assign({}, state.overrides);
      needsConfirm = classRows.some(r => state.classMeta[r].ranked.length > 1) && !state.classConfirmed;
    }
    renderClassify(classRows);

    updatePackingMatch(cfg);
    cfg.weights = weightsActive() ? state.plMatch.weights : null;
    renderPackingList();

    let a = IC.analyze(sheet(), cfg);
    // FDA products are grouped by their (final) HTS number and description; the codes
    // chosen for them then take part in the "must match" rule.
    state.fdaGroups = groupFdaRows(a, roles);
    cfg.fdaCodes = activeFdaCodes();
    a = IC.analyze(sheet(), cfg);
    renderFda(roles);

    // Errors other than the origin one (which has its own tick box).
    const errs = a.errors.filter(e => !/country-of-origin/.test(e));
    if (!state.headerFound && !roles.hts && !roles.description) {
      errs.unshift('The line-item table was not found on this sheet. Open Settings below and pick the header row, then the HTS or description column.');
    } else if ((roles.hts || roles.description) && a.lines.length === 0 && !classRows.length) {
      errs.push('No line items were found under the header row. Check the header row and the description, quantity and amount columns in Settings.');
    }
    if (state.htsLoadError) errs.push('The US HTS schedule could not be loaded, so 6-digit HS codes cannot be classified: ' + state.htsLoadError);
    showErrors(errs);
    if (errs.length && !state.htsLoadError) $('#settings').open = true;

    // Currency note, shown in settings.
    const curNote = $('#currency-note');
    curNote.hidden = !!roles.currency;
    if (!roles.currency) {
      const curs = Object.keys(a.totals);
      curNote.textContent = curs.length > 1
        ? `No currency column found. Amounts use different currency formats (${curs.map(c => c || 'none').join(', ')}), so they are kept apart.`
        : `No currency column found, so the whole invoice is treated as one currency${detectInvoiceCurrency() ? ' (' + detectInvoiceCurrency() + ')' : ''}.`;
    }

    renderHeadline(a, (errs.length > 0 && !state.htsLoadError) || a.errors.length > 0 || needsConfirm, !!cfg.weights);
    renderGroups(a, roles, cfg.weights);
    renderWarnings(a);
    $('#verify').hidden = true;
    $('#run-status').textContent = needsConfirm ? 'Check the HTS numbers above and tick the box to continue.' : '';
  }

  function detectInvoiceCurrency() {
    const ws = sheet();
    const re = /\b(USD|EUR|GBP|CNY|RMB|JPY|INR|CAD|AUD|HKD|SGD|AED|VND|THB|KRW|TWD|MXN)\b/;
    for (let r = 1; r <= Math.min(ws.rowCount, 200); r++) {
      const row = ws.getRow(r);
      for (let c = 1, n = IC.colCount(ws); c <= n; c++) {
        const m = IC._internal.cellText(row.getCell(c)).toUpperCase().match(re);
        if (m) return m[1];
      }
    }
    return '';
  }

  function showErrors(errs) {
    const el = $('#errors');
    el.hidden = !errs.length;
    el.innerHTML = errs.map(e => `<div>${esc(e)}</div>`).join('');
  }

  function renderHeadline(a, blocked, addingWeights) {
    const merging = a.groups.filter(g => g.lines.length > 1);
    const removed = a.lines.length - a.groups.length;
    const el = $('#stats');
    const btn = $('#run');
    const weightsNote = addingWeights ? ' · net and gross weight columns added' : '';
    if (!a.lines.length) {
      el.innerHTML = '';
      btn.disabled = true;
      return;
    }
    if (!merging.length) {
      el.innerHTML = `<div class="big">Nothing to combine</div>
        <div class="lbl">All ${a.lines.length} lines already have a different HTS number, origin or other required detail.${addingWeights ? '<br>The weight columns can still be added.' : ''}</div>`;
      btn.disabled = blocked || !addingWeights;
      return;
    }
    el.innerHTML = `<div class="big">${a.lines.length}<span class="arrow">→</span>${a.groups.length}</div>
      <div class="lbl">invoice lines · ${merging.length} group${merging.length === 1 ? '' : 's'} combined, ${removed} row${removed === 1 ? '' : 's'} removed${weightsNote}</div>`;
    btn.disabled = blocked;
  }

  function groupWeight(g, weights, key) {
    let s = null;
    for (const l of g.lines) {
      const w = weights[l.row];
      if (w && w[key] !== null && w[key] !== undefined) s = (s || 0) + w[key];
    }
    return s;
  }

  function renderGroups(a, roles, weights) {
    const merging = a.groups.filter(g => g.lines.length > 1);
    $('#groups-wrap').hidden = !merging.length;
    if (!merging.length) return;
    const u = state.pl ? state.pl.unit.toLowerCase() : '';
    const head = [['HTS number'], roles.origin && ['Origin'], ['Invoice rows'],
      roles.qty && ['Total qty', true], roles.amount && ['Total amount', true],
      weights && [`Net (${u})`, true], weights && [`Gross (${u})`, true]].filter(Boolean);
    $('#groups thead').innerHTML = '<tr>' + head.map(([h, right]) =>
      `<th${right ? ' style="text-align:right"' : ''}>${h}</th>`).join('') + '</tr>';
    $('#groups tbody').innerHTML = merging.map(g => {
      const cur = roles.currency ? g.display.currency : g.currency;
      const extra = [g.display.uom, g.display.manufacturer].filter(Boolean).join(' · ');
      return `<tr>
        <td><b>${esc(formatHts(g.hts))}</b>${extra ? `<span class="sub">${esc(extra)}</span>` : ''}</td>
        ${roles.origin ? `<td>${esc(g.display.origin) || '<span class="muted">blank</span>'}</td>` : ''}
        <td>${g.lines.map(l => l.row).join(', ')}<span class="sub">${g.lines.length} lines → 1</span></td>
        ${roles.qty ? `<td class="num-cell">${fmt(g.qty)}</td>` : ''}
        ${roles.amount ? `<td class="num-cell">${fmt(g.amount)}${cur ? ' ' + esc(cur) : ''}</td>` : ''}
        ${weights ? `<td class="num-cell">${fmt(round2(groupWeight(g, weights, 'net')))}</td><td class="num-cell">${fmt(round2(groupWeight(g, weights, 'gross')))}</td>` : ''}
      </tr>`;
    }).join('');
  }

  function renderWarnings(a) {
    // Rows waiting for an HTS number are already listed in the classification table.
    const skipped = a.skipped.filter(s => !(s.needsHts && state.htsReady));
    const items = [...skipped.map(s => `Row ${s.row}: ${s.reason}`), ...a.warnings];
    const el = $('#warnings');
    el.hidden = !items.length;
    if (!items.length) { el.innerHTML = ''; return; }
    el.innerHTML = `<details><summary>${items.length} row${items.length === 1 ? '' : 's'} to check</summary>
      <ul>${items.slice(0, 50).map(i => `<li>${esc(i)}</li>`).join('')}</ul>
      ${items.length > 50 ? `<div>…and ${items.length - 50} more</div>` : ''}</details>`;
  }

  // ---------------------------------------------------------------- run --

  $('#run').addEventListener('click', async () => {
    const btn = $('#run');
    const status = $('#run-status');
    btn.disabled = true;
    status.textContent = 'Working…';
    try {
      const cfg = config();
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(state.buffer.slice(0));
      const ws = wb.getWorksheet(state.sheetName);
      const report = IC.consolidate(wb, ws, cfg);
      const out = await wb.xlsx.writeBuffer();

      // Read the written file back and check that the totals still match.
      const check = new ExcelJS.Workbook();
      await check.xlsx.load(out.slice ? out.slice(0) : out);
      // Re-read the result. Classified HTS numbers are now in the file (in the code
      // column, or in the new HTS CODE column), so no overrides apply.
      const cfgAfter = Object.assign({}, cfg, { htsOverrides: {} });
      if (report.htsReport && report.htsReport.col) {
        cfgAfter.columns = cfg.columns.concat([{ col: colNumberOf(report.htsReport.col), header: 'HTS CODE', role: 'hts' }]);
      }
      const after = IC.analyze(check.getWorksheet(state.sheetName), cfgAfter);
      renderVerification(report, after, cfg);

      const name = state.fileName.replace(/\.xlsx$/i, '') + '_consolidated.xlsx';
      download(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
      status.textContent = `Saved as ${name}`;
    } catch (err) {
      console.error(err);
      status.textContent = '';
      showErrors([err.message || String(err)]);
    } finally {
      btn.disabled = false;
    }
  });

  function renderVerification(report, after, cfg) {
    const before = report.analysis.totals;
    let ok = after.lines.length === report.linesAfter && after.groups.length === after.lines.length;
    for (const c of new Set([...Object.keys(before), ...Object.keys(after.totals)])) {
      const b = before[c] || { qty: 0, amount: 0 };
      const x = after.totals[c] || { qty: 0, amount: 0 };
      if (Math.abs(b.qty - x.qty) > 1e-6 || Math.abs(b.amount - x.amount) > 1e-6) ok = false;
    }
    // Weights written must equal the packing-list weights of the matched lines.
    let weightLine = '';
    const wr = report.weightReport;
    if (wr && cfg.weights) {
      const expect = { net: 0, gross: 0 };
      for (const w of Object.values(cfg.weights)) { expect.net += w.net || 0; expect.gross += w.gross || 0; }
      const wOk = Math.abs(expect.net - wr.net) < 0.01 && Math.abs(expect.gross - wr.gross) < 0.01;
      if (!wOk) ok = false;
      weightLine = `<div>${wOk ? '✓' : '✗'} Added NET WEIGHT (column ${wr.netCol}) and GROSS WEIGHT (column ${wr.grossCol}): ` +
        `net ${fmt(wr.net)} ${wr.unit}, gross ${fmt(wr.gross)} ${wr.unit}` +
        (wOk ? ', matching the packing list.' : `, but the packing list gives net ${fmt(round2(expect.net))} and gross ${fmt(round2(expect.gross))}.`) + '</div>';
    }
    const hr = report.htsReport;
    const htsLine = (hr && hr.col ? `<div>✓ Added an HTS CODE column (column ${hr.col}) with the classified numbers.</div>` : '') +
      (report.fdaReport && report.fdaReport.col ? `<div>✓ Added an FDA PRODUCT CODE column (column ${report.fdaReport.col}).</div>` : '');
    const el = $('#verify');
    el.hidden = false;
    el.innerHTML = `<div class="callout ${ok ? 'ok' : 'error'}">
      ${ok
        ? `<div>✓ Done. Quantity and amount totals match the original invoice.</div>`
        : `<div>The consolidated file doesn't reconcile with the original. Please review it before using it.</div>`}
      ${htsLine}${weightLine}
      ${report.notes.length ? '<ul>' + report.notes.map(n => `<li>${esc(n)}</li>`).join('') + '</ul>' : ''}
    </div>`;
  }

  function download(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  // ------------------------------------------------------------ helpers --

  function esc(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function fmt(n) {
    if (n === null || n === undefined) return '';
    return Number(n).toLocaleString(undefined, { maximumFractionDigits: 4 });
  }
  function formatHts(d) { return IC.formatHts(d); }
  function colNumberOf(letters) { let n = 0; for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
  function round2(n) { return n === null || n === undefined ? n : Math.round(n * 100) / 100; }
  function trim(s, n) { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; }
})();
