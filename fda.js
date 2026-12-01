/*
 * FDA Product Code Builder client. Calls go through the local helper (server.py),
 * which adds the FDA API credentials; FDA's server cannot be called from a web page.
 */
(function (global) {
  'use strict';

  const HEADERS = { 'X-Invoice-Tool': '1' };
  const servedLocally = () => /^https?:$/.test(location.protocol);

  async function call(path, opts = {}) {
    const res = await fetch(path, { ...opts, headers: { ...HEADERS, ...(opts.headers || {}) } });
    let body = null;
    try { body = await res.json(); } catch (e) { /* not JSON */ }
    return { status: res.status, body };
  }

  /** {available: bool, configured: bool, user, reason} */
  async function status() {
    if (!servedLocally()) return { available: false, reason: 'file' };
    try {
      const r = await call('/api/fda-status');
      if (r.status !== 200 || !r.body) return { available: false, reason: 'server' };
      return { available: true, configured: !!r.body.configured, user: r.body.user || '' };
    } catch (e) {
      return { available: false, reason: 'server' };
    }
  }

  async function saveCredentials(user, key) {
    const r = await call('/api/fda-credentials', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ user, key }),
    });
    return { ok: r.status === 200, message: (r.body && r.body.MESSAGE) || `HTTP ${r.status}` };
  }

  /** Raw FDA call, e.g. get('industry') or get('partialcode', {industry: 9}). */
  async function get(path, query) {
    const qs = query ? '?' + new URLSearchParams(query).toString() : '';
    const r = await call('/api/fda/' + path.split('/').map(encodeURIComponent).join('/') + qs);
    return r;
  }

  /** FDA returns ColdFusion-style {COLUMNS:[…], DATA:[[…]]}; turn it into objects. */
  function rows(body) {
    const res = body && body.RESULT;
    if (!res || !Array.isArray(res.COLUMNS) || !Array.isArray(res.DATA)) return [];
    return res.DATA.map(r => Object.fromEntries(res.COLUMNS.map((c, i) => [c, r[i]])));
  }

  // ------------------------------------------------ which lines need a code --

  // HTS areas FDA usually regulates (food, drinks, tobacco, drugs, cosmetics, medical
  // devices, radiation-emitting electronics, food-contact ware). A hint only: every
  // line can be switched on or off in the tool.
  const FDA_AREAS = [
    [/^(0[3-9]|1[0-9]|2[0-2])/, 'Food or beverage'],
    [/^2309/, 'Animal / pet food'],
    [/^24/, 'Tobacco product'],
    [/^8543400/, 'Electronic nicotine delivery system'],
    [/^(2936|2937|2941|300[1-6])/, 'Drug or vitamin'],
    [/^(3303|3304|3305|3306|3307|340111|340120|340130)/, 'Cosmetic'],
    [/^(3301|3302)/, 'Essential oil / flavouring (food or cosmetic use)'],
    [/^(3005|401511|401512|630790|611510|9018|9019|9020|9021|9022|902511|9402|8713)/, 'Medical device'],
    [/^(9004|900130)/, 'Medical device (eyewear / lenses)'],
    [/^(851650|8528|853949|854370|901320)/, 'Radiation-emitting electronic product'],
    [/^(3924|4419|6911|6912|7013|7323|7418|7615|8215|482369|392310|392330)/, 'Food-contact article'],
  ];

  /** Why an HTS number is likely FDA-regulated, or '' if not. */
  function fdaHint(hts) {
    const d = String(hts || '').replace(/\D/g, '');
    for (const [re, why] of FDA_AREAS) if (re.test(d)) return why;
    return '';
  }

  // FDA industries that fit each kind of product (used to rank search results).
  const range = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => String(a + i).padStart(2, '0'));
  const INDUSTRIES_FOR = {
    'Food or beverage': range(2, 47).concat(['50', '52']),
    'Animal / pet food': ['67', '69', '70', '71', '72'],
    'Tobacco product': ['98'],
    'Electronic nicotine delivery system': ['98'],
    'Drug or vitamin': range(54, 66),
    'Cosmetic': ['53', '50'],
    'Essential oil / flavouring (food or cosmetic use)': ['28', '45', '46', '53'],
    'Medical device': range(73, 92).concat(['68']),
    'Medical device (eyewear / lenses)': ['86'],
    'Radiation-emitting electronic product': ['94', '95', '96', '97', '90'],
    'Food-contact article': ['52', '51'],
  };

  // --------------------------------------------------------- find / build --

  const STOP = new Set('with without from for and the of in on to set pcs piece pieces pack size inch inches cm mm ml kg new hazet'.split(' '));

  /**
   * Search FDA products by the words of a description (FDA matches single words best).
   * `hint` (from fdaHint) ranks products from fitting industries first.
   */
  async function searchProducts(description, industries, hint) {
    const preferred = new Set(INDUSTRIES_FOR[hint] || []);
    const words = String(description || '').toLowerCase().replace(/[^a-z\s-]/g, ' ').split(/\s+/)
      .filter(w => w.length >= 3 && !STOP.has(w));
    const tries = [];
    if (words.length > 1) tries.push(words.slice(0, 3).join(' '));
    for (const w of words) tries.push(w);
    const seen = new Map();
    for (const q of [...new Set(tries)].slice(0, 6)) {
      const r = await get('product/name/' + q);
      if (r.status === 428) throw new Error('Connect the FDA API first (Settings › FDA Product Code Builder).');
      if (r.status === 401 || r.status === 410 || r.status === 411) throw new Error((r.body && r.body.MESSAGE) || 'FDA did not accept the API credentials.');
      for (const p of rows(r.body)) {
        const k = p.INDID + '|' + p.CLASSCODE + '|' + p.GROUPCODE + '|' + p.PRODID;
        if (!seen.has(k)) {
          // Rank: products matching more of the description's words first.
          const desc = String(p.PRODDESC || '').toLowerCase();
          const score = words.filter(w => desc.includes(w)).length + (q.includes(' ') ? 1 : 0) +
            (preferred.has(String(p.INDID).padStart(2, '0')) ? 3 : 0);
          seen.set(k, { ...p, industry: (industries && industries[p.INDID]) || '', score });
        }
      }
      if (seen.size >= 40) break;
    }
    return [...seen.values()].sort((a, b) => b.score - a.score).slice(0, 40);
  }

  const listCache = {};
  async function cached(path) {
    if (!listCache[path]) {
      const r = await get(path);
      listCache[path] = rows(r.body);
    }
    return listCache[path];
  }

  async function industries() {
    const m = {};
    for (const r of await cached('industry')) m[r.INDID] = r.INDDESC;
    return m;
  }

  /**
   * For a chosen FDA product: every valid full code, with the subclass and process
   * indicator (PIC) choices that appear in them, labelled.
   */
  async function buildOptions(product) {
    const ind = String(product.INDID), cls = String(product.CLASSCODE), grp = String(product.GROUPCODE);
    const r = await get('partialcode', { industry: ind, class: cls, group: grp });
    const codes = rows(r.body).map(x => String(x.PRODUCTCODE)).filter(c => c.length === 7);
    const subDesc = {}, picDesc = {}, classDesc = {};
    for (const s of await cached('industrysubclass/' + ind)) subDesc[s.SUBCLASSCODE] = s.SUBCLASSDESC;
    for (const p of await cached('industrypic/' + ind)) picDesc[p.PICCODE] = p.PICDESC;
    for (const c of await cached('industryclass/' + ind)) classDesc[c.CLASSID] = c.CLASSDESC;
    const subclasses = [...new Set(codes.map(c => c[3]))].sort().map(k => ({ code: k, label: k === '-' ? 'None' : (subDesc[k] || k) }));
    const pics = [...new Set(codes.map(c => c[4]))].sort().map(k => ({ code: k, label: k === '-' ? 'None' : (picDesc[k] || k) }));
    return { codes, subclasses, pics, classLabel: classDesc[cls] || cls };
  }

  /** {valid: bool, message} */
  async function validate(code) {
    const r = await get('productcode/' + String(code).toUpperCase());
    const rc = r.body && r.body.APIRETURNCODE;
    return { valid: rc === 403, message: (r.body && r.body.MESSAGE) || `HTTP ${r.status}` };
  }

  global.FdaPcb = { status, saveCredentials, get, rows, servedLocally, fdaHint, searchProducts, industries, buildOptions, validate };
})(typeof window !== 'undefined' ? window : globalThis);
