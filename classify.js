/*
 * HS → US HTS classification helpers.
 *
 * - HtsIndex: the US tariff schedule (vendor/hts-data.js) indexed by 10-digit number,
 *   each with its full description path (heading › subheading › … › statistical line).
 * - suggest(): ranks the 10-digit lines under a 6/8-digit HS code against the
 *   invoice description with simple keyword matching.
 * - aiSuggest(): optional; asks Claude to pick among the same candidates.
 */
(function (global) {
  'use strict';

  // ------------------------------------------------------------ the index --

  const index = { codes: new Map(), byPrefix6: new Map(), byPrefix4: new Map(), downloaded: '', ready: false };

  function load() {
    if (index.ready) return Promise.resolve(index);
    return new Promise((resolve, reject) => {
      const build = () => { try { buildIndex(global.HTS_DATA); resolve(index); } catch (e) { reject(e); } };
      if (global.HTS_DATA) return build();
      const s = document.createElement('script');
      s.src = 'vendor/hts-data.js?v=9';
      s.onload = build;
      s.onerror = () => reject(new Error('Could not load vendor/hts-data.js (the US HTS schedule).'));
      document.head.appendChild(s);
    });
  }

  function cleanDesc(d) {
    return String(d || '').replace(/\s*:\s*$/, '').replace(/\s+/g, ' ').trim();
  }

  function buildIndex(data) {
    if (!data || !Array.isArray(data.rows)) throw new Error('HTS data is missing or invalid.');
    index.downloaded = data.downloaded || '';
    const stack = [];
    const eight = new Map();      // 8-digit code → path
    const has10Under8 = new Set();
    for (const [code, indent, desc] of data.rows) {
      stack.length = indent;
      stack[indent] = cleanDesc(desc);
      const path = stack.filter(Boolean);
      if (code.length === 10) {
        add(code, path);
        has10Under8.add(code.slice(0, 8));
      } else if (code.length === 8) {
        eight.set(code, path);
      }
    }
    // 8-digit lines with no statistical breakout are reported with suffix 00.
    for (const [c8, path] of eight) if (!has10Under8.has(c8)) add(c8 + '00', path);
    index.ready = true;
  }

  function add(code, path) {
    if (index.codes.has(code)) return;
    const entry = { code, path, leaf: path[path.length - 1] || '' };
    index.codes.set(code, entry);
    const p6 = code.slice(0, 6);
    if (!index.byPrefix6.has(p6)) index.byPrefix6.set(p6, []);
    index.byPrefix6.get(p6).push(entry);
    const p4 = code.slice(0, 4);
    if (!index.byPrefix4.has(p4)) index.byPrefix4.set(p4, []);
    index.byPrefix4.get(p4).push(entry);
  }

  function exists(code10) { return index.codes.has(code10); }
  function get(code10) { return index.codes.get(code10) || null; }

  /** All 10-digit lines under a 4-digit heading or a 6/8-digit code. */
  function candidates(code) {
    if (code.length === 4) return { list: index.byPrefix4.get(code) || [], note: '' };
    const p6 = code.slice(0, 6);
    const all = index.byPrefix6.get(p6) || [];
    if (!all.length) {
      // The subheading no longer exists in the US schedule (e.g. 4421.90 was split into
      // 4421.91 / 4421.99): offer every US line under the 4-digit heading instead.
      const p4 = code.slice(0, 4);
      const heading = index.byPrefix4.get(p4) || [];
      if (heading.length) {
        return {
          list: heading,
          note: `${p6.slice(0, 4)}.${p6.slice(4)} is not a current US subheading (it may have been split or renumbered), so all US lines under heading ${p4} are listed.`,
        };
      }
    }
    if (code.length === 8 && all.length > 1) {
      // Only the first 6 digits are international. Digits 7-8 are national: the same
      // 8 digits can mean different goods in the EU (or India, China…) and the US
      // (EU 8207.90.30 = screwdriver bits; US 8207.90.30 = chromium cutting tools).
      // So every US line under the 6 digits stays available; matching ones rank first.
      const same = all.filter(e => e.code.startsWith(code)).length;
      return {
        list: all,
        prefer: code,
        note: same
          ? `Digits 7-8 of ${code} come from the seller's tariff and may not mean the same in the US, so all US lines under ${p6} are listed (those starting ${code} first). Check the wording.`
          : `${code} is not a US subheading (it is likely another country's tariff number), so all US lines under ${p6} are listed.`,
      };
    }
    return { list: all, note: '' };
  }

  // ------------------------------------------------------ keyword ranking --

  const STOP = new Set(('a an and or of for with without in on to the other not nesoi than more less ' +
    'by from as at be is are its it this that which whether parts thereof articles similar ' +
    'kg cm mm g pcs pc set sets').split(' '));

  function tokens(text) {
    return String(text || '').toLowerCase()
      .replace(/['’]s\b/g, '')
      .split(/[^a-z0-9]+/)
      .filter(t => t.length > 1 && !STOP.has(t) && !/^\d+$/.test(t))
      .map(t => (t.length > 4 && t.endsWith('es') && !t.endsWith('ses')) ? t.slice(0, -2)
        : (t.length > 3 && t.endsWith('s') && !t.endsWith('ss')) ? t.slice(0, -1) : t);
  }

  /**
   * Rank candidates for one invoice line. Returns
   * { ranked: [{entry, score}], pick, confidence: 'only'|'suggested'|'review'|'none', note }
   */
  function suggest(code, text, opts = {}) {
    const { list, note, prefer } = candidates(code);
    if (!list.length) {
      // Not even the heading exists in the US: search the whole schedule by description.
      const s = searchByText(text, opts);
      if (s.ranked.length) {
        return Object.assign(s, { note: `No US HTS lines start with ${code.slice(0, 4)}, so these were found by searching the US tariff for the description. Check carefully.` });
      }
      return { ranked: [], pick: null, confidence: 'none', note: `No US HTS lines start with ${code}.` };
    }
    if (list.length === 1) return { ranked: [{ entry: list[0], score: 1 }], pick: list[0].code, confidence: 'only', note };

    // Words the heading already covers ("wood" under "Other articles of wood", "leather"
    // and "bag" under heading 4202) say nothing about which line inside it fits.
    const headingWords = new Set(tokens((list[0].path || [])[0] || ''));
    const allWant = [...new Set(tokens(text))];
    const want = allWant.filter(q => ![...headingWords].some(t => match(q, t) > 0));
    // The heading level is shared by every candidate, so only the levels below it are compared.
    const skip = 1;
    const cands = list.map(entry => {
      const levels = entry.path.slice(skip).map(p => [...new Set(tokens(p))]);
      return { entry, levels, all: [...new Set(levels.flat())] };
    });
    // Words found under most candidates (e.g. "leather" in heading 4202) say little.
    const idf = {};
    for (const q of want) {
      const df = cands.filter(c => c.all.some(t => match(q, t) > 0)).length;
      idf[q] = df ? Math.log((cands.length + 1) / (df + 0.5)) : 0;
    }
    const ranked = cands.map(c => {
      let score = 0;
      for (const q of want) {
        let best = 0;
        c.levels.forEach((lvl, i) => {
          const m = Math.max(0, ...lvl.map(t => match(q, t)));
          const w = i === c.levels.length - 1 ? 1.5 : 1; // the line's own wording counts most
          best = Math.max(best, m * w);
        });
        score += best * idf[q];
      }
      // A specific line ("Of reptile leather") needs the invoice to say so: penalise
      // words in the line's own wording that the invoice does not mention.
      let leafTokens = c.levels[c.levels.length - 1] || [];
      // Value splits ("Valued not over $20 each") are decided by the line's unit value.
      const vm = c.entry.leaf.match(/valued\s+(not\s+)?over\s+\$\s?([\d,.]+)\s*each/i);
      if (vm) {
        leafTokens = leafTokens.filter(t => !['valued', 'over', 'each'].includes(t));
        if (typeof opts.unitValue === 'number' && isFinite(opts.unitValue)) {
          const limit = parseFloat(vm[2].replace(/,/g, ''));
          const fits = vm[1] ? opts.unitValue <= limit : opts.unitValue > limit;
          score += fits ? 1 : -3;
        }
      }
      // (Support is judged against everything the description says, heading words included.)
      const unmatched = leafTokens.filter(t => !allWant.some(q => match(q, t) > 0)).length;
      // Words in the levels above the line ("Of bamboo", "Wood blinds, shutters…") that
      // the description does not support count against it too.
      const upper = [...new Set(c.levels.slice(0, -1).flat())].filter(t => !allWant.some(q => match(q, t) > 0)).length;
      score -= Math.min(1, 0.25 * unmatched) + Math.min(1, 0.1 * upper);
      // Lines matching the invoice's full 8 digits are likelier, not certain.
      if (prefer && c.entry.code.startsWith(prefer)) score += 0.75;
      // With nothing to go on, the residual "Other" line is the safer default.
      if (/^other\b/i.test(c.entry.leaf)) score += 0.05;
      return { entry: c.entry, score };
    }).sort((a, b) => b.score - a.score || a.entry.code.localeCompare(b.entry.code));

    const top = ranked[0], second = ranked[1];
    const confidence = top.score >= 1 && top.score - second.score >= 0.5 ? 'suggested' : 'review';
    return { ranked, pick: top.entry.code, confidence, note };
  }

  // ------------------------------------------- search by description only --

  // Everyday invoice words → the wording the tariff uses for them.
  const TRADE_TERMS = [
    [/\b(laptops?|notebook\s*(pc|computers?)|netbooks?|chromebooks?)\b/, 'portable automatic data processing machines'],
    [/\b(desktop\s*pc|computers?|\bpcs?\b(?=\s*(desktop|tower)))\b/, 'automatic data processing machines'],
    [/\b(smart\s*phones?|mobile\s*phones?|cell\s*phones?|iphones?)\b/, 'telephones cellular networks'],
    [/\b(t[\s-]?shirts?|tees?)\b/, 't-shirts singlets'],
    [/\b(hoodies?|sweatshirts?|jumpers?)\b/, 'sweatshirts pullovers'],
    [/\b(polyester|nylon|acrylic|polyamide|spandex|elastane|lycra)\b/, 'synthetic man-made fibers'],
    [/\b(viscose|rayon|modal|lyocell)\b/, 'artificial man-made fibers'],
    [/\blinen\b/, 'flax'],
    [/\b(jackets?|parkas?|windbreakers?)\b/, 'anoraks wind-cheaters jackets'],
    [/\b(journals?|diar(y|ies)|planners?|notebooks?)\b/, 'diaries notebooks bound'],
    [/\b(incense|agarbatti|dhoop|joss)\b/, 'agarbatti odoriferous preparations burning'],
    [/\b(scrubs?|lotions?|creams?|serums?|moisturi[sz]ers?|face\s*masks?|skin\s*care|cosmetics?)\b/, 'beauty skin care preparations'],
    [/\b(lipsticks?|lip\s*gloss)\b/, 'lip make-up preparations'],
    [/\b(mortar|pestle|utensils?|cookware|kitchen\s*tools?)\b/, 'kitchenware household articles'],
    [/\b(wallets?|purses?|card\s*holders?|pouches?)\b/, 'articles carried in the pocket or handbag'],
    [/\b(earrings?|necklaces?|bracelets?|pendants?|bangles?)\b/, 'imitation jewelry'],
    [/\b(shoes?|sneakers?|boots?|sandals?|slippers?)\b/, 'footwear'],
    [/\b(sofas?|couch(es)?|chairs?|tables?\b(?!ware)|cabinets?|shelves|shelf)\b/, 'furniture seats'],
    [/\b(toys?|plush|dolls?|puzzles?)\b/, 'toys'],
    [/\b(sunglasses|goggles)\b/, 'sunglasses spectacles'],
    [/\b(chargers?|power\s*adapters?)\b/, 'static converters'],
    [/\b(usb\s*cables?|charging\s*cables?)\b/, 'insulated electric conductors fitted with connectors'],
    [/\b(headphones?|earphones?|earbuds?)\b/, 'headphones earphones'],
    [/\b(pillows?|cushions?)\b/, 'pillows cushions bedding'],
    [/\b(bed\s*sheets?|duvet\s*covers?|pillow\s*cases?)\b/, 'bed linen'],
    [/\b(mugs?|cups?)\b/, 'tableware kitchenware'],
    [/\bglass(es)?\b/, 'glassware drinking glasses'],
    [/\bwood(en)?\b/, 'articles of wood'],
    [/\b(decor|decorative|ornaments?|figurines?|statues?)\b/, 'ornamental articles statuettes'],
    [/\b(candles?)\b/, 'candles tapers'],
  ];

  function expandTerms(text) {
    const t = String(text || '').toLowerCase();
    const extra = [];
    for (const [re, words] of TRADE_TERMS) if (re.test(t)) extra.push(words);
    return extra.join(' ');
  }

  // Built on first use: every 10-digit line's words, which words are in its own
  // (most specific) wording, and how many lines use each word.
  let textIndex = null;
  function buildTextIndex() {
    const tokCache = new Map();
    const tok = s => { if (!tokCache.has(s)) tokCache.set(s, [...new Set(tokens(s))]); return tokCache.get(s); };
    const entries = [...index.codes.values()];
    const df = new Map();
    const docs = entries.map(entry => {
      const leaf = new Set(tok(entry.leaf));
      const heading = new Set(tok(entry.path[0] || ''));
      const all = new Set();
      for (const level of entry.path) for (const t of tok(level)) all.add(t);
      for (const t of all) df.set(t, (df.get(t) || 0) + 1);
      return { entry, leaf, heading, all };
    });
    const postings = new Map();
    docs.forEach((d, i) => { for (const t of d.all) { if (!postings.has(t)) postings.set(t, []); postings.get(t).push(i); } });
    textIndex = { docs, df, postings, vocab: [...postings.keys()], N: docs.length };
  }

  /**
   * Classify from the product description alone (no HS code on the invoice):
   * search the whole US schedule and rank the best-matching 10-digit lines.
   * Returns the same shape as suggest(), always with confidence 'review' or 'none'.
   */
  function searchByText(text, opts = {}) {
    if (!textIndex) buildTextIndex();
    const { docs, df, postings, vocab, N } = textIndex;
    const usable = q => q.length >= 3 || postings.has(q);
    const want = [...new Set(tokens(text))].filter(usable);
    // Tariff wording for everyday terms counts a little less than the invoice's own words.
    const extra = [...new Set(tokens(expandTerms(text)))].filter(q => usable(q) && !want.includes(q));
    if (!want.length && !extra.length) return { ranked: [], pick: null, confidence: 'none', note: 'The description has no words to search the tariff with.' };

    const scores = new Map(); // doc index → { score, hit:Set }
    for (const q of [...want, ...extra]) {
      const qWeight = want.includes(q) ? 1 : 0.8;
      // Same word, or one containing the other ("bag" ~ "handbag").
      const variants = [];
      if (postings.has(q)) variants.push([q, 1]);
      if (q.length >= 4) {
        for (const v of vocab) {
          if (v === q || v.length < 4) continue;
          if (v.startsWith(q) || q.startsWith(v) || (q.length >= 5 && v.includes(q))) variants.push([v, 0.6]);
        }
      }
      const best = new Map();
      for (const [v, strength] of variants) {
        const idf = Math.log((N + 1) / ((df.get(v) || 0) + 1));
        for (const i of postings.get(v)) {
          // The heading names the kind of goods; the line's own wording narrows it down.
          const place = docs[i].leaf.has(v) ? 1.5 : docs[i].heading.has(v) ? 1.4 : 1;
          const w = qWeight * strength * idf * place;
          if (w > (best.get(i) || 0)) best.set(i, w);
        }
      }
      for (const [i, w] of best) {
        const s = scores.get(i) || { score: 0, hit: new Set() };
        s.score += w;
        if (want.includes(q)) s.hit.add(q); else s.hitExtra = (s.hitExtra || 0) + 1;
        scores.set(i, s);
      }
    }
    if (!scores.size) return { ranked: [], pick: null, confidence: 'none', note: 'No tariff wording matched the description.' };

    const ranked = [];
    for (const [i, s] of scores) {
      const d = docs[i];
      let score = s.score;
      // Lines that match more of the description's words rank higher.
      const covered = (s.hit.size + Math.min(1, s.hitExtra || 0)) / (want.length + (extra.length ? 1 : 0));
      score *= 0.5 + 0.5 * Math.min(1, covered);
      // Specific wording the description does not mention makes a line less likely.
      let leafTokens = [...d.leaf];
      const vm = d.entry.leaf.match(/valued\s+(not\s+)?over\s+\$\s?([\d,.]+)\s*each/i);
      if (vm) {
        leafTokens = leafTokens.filter(t => !['valued', 'over', 'each'].includes(t));
        if (typeof opts.unitValue === 'number' && isFinite(opts.unitValue)) {
          const limit = parseFloat(vm[2].replace(/,/g, ''));
          score += (vm[1] ? opts.unitValue <= limit : opts.unitValue > limit) ? 1 : -3;
        }
      }
      const unmatched = leafTokens.filter(t => ![...want, ...extra].some(q => match(q, t) > 0)).length;
      score -= Math.min(1.5, 0.3 * unmatched);
      if (/^other\b/i.test(d.entry.leaf)) score += 0.05;
      ranked.push({ entry: d.entry, score });
    }
    ranked.sort((a, b) => b.score - a.score || a.entry.code.localeCompare(b.entry.code));
    const top = ranked.slice(0, opts.limit || 40);
    return {
      ranked: top,
      pick: top[0].entry.code,
      confidence: 'review',
      fromText: true,
      note: 'No HS code on the invoice: these lines were found by searching the US tariff for the description. Check carefully.',
    };
  }

  /**
   * 1 for the same word; 0.6 for a close relative: a shared start ("wood"/"wooden"),
   * or a word ending a longer one ("bag"/"handbag", "case"/"briefcase"); else 0.
   * Not a word buried inside another ("men" in "garments" or "women").
   */
  function match(q, t) {
    if (q === t) return 1;
    if (q.length < 3 || t.length < 3) return 0;
    const [s, l] = q.length <= t.length ? [q, t] : [t, q];
    if (s.length >= 4 && l.startsWith(s)) return 0.6;
    if (l.endsWith(s) && l.length - s.length >= 3) return 0.6;
    return 0;
  }

  // ---------------------------------------------------------- AI (Claude) --

  const AI_MODEL = 'claude-opus-5-5';

  const AI_SCHEMA = {
    type: 'object',
    properties: {
      results: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            id: { type: 'string' },
            hts: { type: 'string', description: 'One of the candidate 10-digit numbers, digits only' },
            confidence: { type: 'string', enum: ['high', 'medium', 'low'] },
            reason: { type: 'string', description: 'One short sentence; if low, say which product detail is missing' },
          },
          required: ['id', 'hts', 'confidence', 'reason'],
          additionalProperties: false,
        },
      },
    },
    required: ['results'],
    additionalProperties: false,
  };

  const AI_SYSTEM = [
    'You classify commercial-invoice lines into the US Harmonized Tariff Schedule (HTSUS).',
    'Each line comes with candidate US 10-digit statistical lines, with their full description paths: every line under the seller\'s HS code, or, when the invoice has no code, the lines under the likeliest subheadings plus a text search of the schedule.',
    'For each line, choose exactly one hts value from that line\'s candidates, using the product description, the unit value and other details on the invoice line.',
    'Where candidates are split by value (for example "valued not over $20 each"), decide using unit_value.',
    'Apply the General Rules of Interpretation and the wording of the descriptions. Do not invent numbers that are not in the candidate list.',
    'Only the first 6 digits of the invoice code are international; any further digits come from the seller\'s national tariff (often the EU) and can mean different goods in the US, so treat them as a hint only.',
    'If the invoice does not give a detail the choice depends on (for example gender, fibre content, material, or use), choose the most likely line, set confidence to low, and name the missing detail in the reason.',
  ].join(' ');

  /**
   * items: [{id, code, text, candidates: [{code, path}]}]
   * returns Map id → {hts, confidence, reason}
   */
  /** One Messages API call with a JSON-schema answer; returns the parsed JSON. */
  async function callClaude(apiKey, system, userText, schema) {
    const res = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: {
        'content-type': 'application/json',
        'x-api-key': apiKey,
        'anthropic-version': '2026-10-21',
        'anthropic-beta': 'server-side-fallback-2026-07-01',
        'anthropic-dangerous-direct-browser-access': 'true',
      },
      body: JSON.stringify({
        model: AI_MODEL,
        max_tokens: 16000,
        system,
        fallbacks: 'default',
        output_config: { effort: 'medium', format: { type: 'json_schema', schema } },
        messages: [{ role: 'user', content: userText }],
      }),
    });
    let body;
    try { body = await res.json(); } catch (e) { body = null; }
    if (!res.ok) {
      const msg = body && body.error && body.error.message ? body.error.message : `HTTP ${res.status}`;
      if (res.status === 401) throw new Error('The API key was not accepted. Check it and try again.');
      throw new Error('Claude API error: ' + msg);
    }
    if (body.stop_reason === 'refusal') throw new Error('Claude declined to classify these lines.');
    if (body.stop_reason === 'max_tokens') throw new Error('Claude\'s answer was cut off. Try again with fewer lines.');
    const text = (body.content || []).filter(b => b.type === 'text').map(b => b.text).join('');
    try { return JSON.parse(text); } catch (e) { throw new Error('Claude returned an answer that could not be read.'); }
  }

  const HEADING_SCHEMA = {
    type: 'object',
    properties: {
      results: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            id: { type: 'string' },
            subheadings: { type: 'array', items: { type: 'string', description: '6-digit HS subheading, digits only' } },
          },
          required: ['id', 'subheadings'],
          additionalProperties: false,
        },
      },
    },
    required: ['results'],
    additionalProperties: false,
  };

  /**
   * Stage 1 for lines with no code: ask Claude for the likeliest 6-digit subheadings
   * (up to 3 per line). Returns Map id → [6-digit codes that exist in the US schedule].
   */
  async function aiSubheadings(apiKey, items) {
    const out = new Map();
    const system = 'You are a customs classification assistant for the US Harmonized Tariff Schedule. ' +
      'For each product, give the 6-digit HS subheadings it most likely falls under (most likely first, up to 3), ' +
      'applying the General Rules of Interpretation to the description, material and use. Digits only.';
    for (let i = 0; i < items.length; i += 25) {
      const chunk = items.slice(i, i + 25);
      const payload = chunk.map(it => ({ id: it.id, invoice_line: it.text, unit_value: it.unitValue === null || it.unitValue === undefined ? 'unknown' : it.unitValue }));
      const parsed = await callClaude(apiKey, system, 'Products:\n' + JSON.stringify(payload, null, 1), HEADING_SCHEMA);
      for (const r of parsed.results || []) {
        const ok = (r.subheadings || []).map(s => String(s).replace(/\D/g, '').slice(0, 6)).filter(s => s.length === 6 && index.byPrefix6.has(s));
        if (ok.length) out.set(r.id, [...new Set(ok)].slice(0, 3));
      }
    }
    return out;
  }

  async function aiSuggest(apiKey, items, onProgress) {
    const out = new Map();
    // Lines without a code: first find their subheadings, then choose the 10-digit line
    // among every US line under them (plus the text-search results).
    const noCode = items.filter(it => !it.code);
    if (noCode.length) {
      if (onProgress) onProgress(0, items.length, 'Finding subheadings for lines without a code…');
      const subs = await aiSubheadings(apiKey, noCode);
      for (const it of noCode) {
        const extra = (subs.get(it.id) || []).flatMap(s => index.byPrefix6.get(s) || []);
        const seen = new Set();
        it.candidates = [...extra, ...it.candidates].filter(e => !seen.has(e.code) && seen.add(e.code)).slice(0, 150);
      }
    }
    const CHUNK = 15;
    for (let i = 0; i < items.length; i += CHUNK) {
      const chunk = items.slice(i, i + CHUNK);
      if (onProgress) onProgress(i, items.length);
      const payload = chunk.map(it => ({
        id: it.id,
        hs_code_on_invoice: it.code || 'none',
        invoice_line: it.text,
        unit_value: it.unitValue === null || it.unitValue === undefined ? 'unknown' : it.unitValue + (it.currency ? ' ' + it.currency : ''),
        candidates: it.candidates.map(c => ({ hts: c.code, description: c.path.join(' > ') })),
      }));
      const parsed = await callClaude(apiKey, AI_SYSTEM, 'Classify these invoice lines:\n' + JSON.stringify(payload, null, 1), AI_SCHEMA);
      for (const r of parsed.results || []) {
        const item = chunk.find(c => c.id === r.id);
        const hts = String(r.hts || '').replace(/\D/g, '');
        // Only accept numbers from the candidate list.
        if (item && item.candidates.some(c => c.code === hts)) {
          out.set(r.id, { hts, confidence: r.confidence, reason: r.reason });
        }
      }
    }
    if (onProgress) onProgress(items.length, items.length);
    return out;
  }

  global.HtsClassifier = { load, exists, get, candidates, suggest, searchByText, aiSuggest, index, _tokens: tokens };
})(typeof window !== 'undefined' ? window : globalThis);
