/*
 * Scout 0.6 - recipe engine (pure logic, no Excel or network calls).
 * A recipe is plain JSON that says which columns hold what, when a row is ready,
 * and which rules decide Claim / Manual / Skip / Wait. Editing the recipe never
 * needs a rebuild: Scout reloads it at every check.
 * Shared by the task pane and the Node tests.
 */
(function (root) {
  'use strict';

  const AFP_HOSTS = ['afp.com', 'afpforum.com', 'afpforum.fr', 'afp.fr', 'afp.net'];

  /** The starting recipe for the event shift. Saved to the queue repo on first use. */
  const DEFAULT_RECIPE = {
    schema: 3,
    name: 'Event shift',
    slug: 'event-shift',
    version: 1,
    sheet: 'EVENTS',
    fields: {
      analyst:  { label: 'Analyst',  cols: ['A'], read: 'text' },
      source:   { label: 'Source',   cols: ['B'], read: 'text' },
      date:     { label: 'Date',     cols: ['C'], read: 'text' },
      country:  { label: 'Country',  cols: ['D'], read: 'text' },
      region:   { label: 'Region',   cols: ['E'], read: 'text' },
      type:     { label: 'Type',     cols: ['G'], read: 'text' },
      headline: { label: 'Headline', cols: ['H'], read: 'text' },
      links:    { label: 'Links',    cols: ['I', 'J', 'K', 'Q', 'R', 'S', 'T'], read: 'link' },
      mainLinks: { label: 'Links I–K', cols: ['I', 'J', 'K'], read: 'link' },
      label:    { label: 'Label',    cols: ['L'], read: 'text' },
      drafter:  { label: 'Drafter',  cols: ['M'], read: 'text' },
      done:     { label: 'Done',     cols: ['N'], read: 'text' },
      colour:   { label: 'Row colour', cols: ['A', 'C', 'H'], read: 'colour' },
      agencyText: { label: 'Agency text (DPA)', cols: ['H', 'I', 'J', 'K'], read: 'agency' },
    },
    // Fully posted = A-D, G, H, L filled and a link in I-K. Claimed at the next check.
    // DPA rows often have no link: the article text in the sheet counts instead.
    ready: { filled: ['analyst', 'source', 'date', 'country', 'type', 'headline', 'label', 'mainLinks'], orText: { field: 'mainLinks', or: 'agencyText' }, needLink: false, settleMinutes: 1 },
    rules: [
      { on: true, field: 'drafter', test: 'otherName', values: [], result: 'others', note: 'Someone else has it' },
      { on: true, field: 'done', test: 'is', values: ['Yes'], result: 'done', note: 'Completed' },
      { on: true, field: 'colour', test: 'colourIs', values: ['red'], result: 'skip', note: 'Red: not covered' },
      { on: true, field: 'type', test: 'isNot', values: ['New'], result: 'manual', note: 'Update' },
      { on: false, field: 'source', test: 'anyWord', values: ['AFP', 'DPA'], result: 'manual', note: 'Agency source (Dock 0.8 reads AFP and DPA itself)' },
      { on: false, field: 'links', test: 'hostIn', values: AFP_HOSTS.slice(), result: 'manual', note: 'AFP link (Dock 0.8 reads AFP itself)' },
      { on: true, field: 'colour', test: 'colourIs', values: ['yellow'], result: 'wait', note: 'Yellow: needs sources' },
    ],
    claim: { writeField: 'drafter', send: ['label', 'country', 'region', 'headline', 'links', 'source', 'agencyText'] },
    session: { everyMinutes: 1, sound: true },
    alerts: [
      { on: true, result: 'manual', field: 'label', values: ['PRIORITY', 'HIGH PRIORITY'] },
    ],
  };

  const TESTS = {
    is: 'is', isNot: 'is not', anyWord: 'has word', contains: 'contains',
    isEmpty: 'is empty', notEmpty: 'is filled', hostIn: 'goes to site',
    colourIs: 'colour is', otherName: 'is someone else',
  };
  const RESULTS = { claim: 'Claim', manual: 'Manual', skip: 'Skip', wait: 'Wait', others: 'Others', done: 'Done' };
  const NO_VALUES = ['isEmpty', 'notEmpty', 'otherName'];

  const clean = v => String(v ?? '').replace(/\s+/g, ' ').trim();
  const lower = v => clean(v).toLowerCase();
  const colIndex = letter => {
    let n = 0;
    for (const ch of String(letter).toUpperCase().trim()) {
      if (ch < 'A' || ch > 'Z') return -1;
      n = n * 26 + (ch.charCodeAt(0) - 64);
    }
    return n - 1;
  };
  const colLetter = i => { let s = ''; i += 1; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };

  /** Name a fill colour: red, yellow, none or other. Excel gives '' or '#FFFFFF' for no fill. */
  function colourKind(hex) {
    const m = /^#?([0-9a-f]{6})$/i.exec(String(hex ?? '').trim());
    if (!m) return hex ? 'other' : 'none';
    const n = parseInt(m[1], 16);
    const r = n >> 16, g = (n >> 8) & 255, b = n & 255;
    if (r > 240 && g > 240 && b > 240) return 'none';
    if (r >= 180 && g <= 90 && b <= 90) return 'red';
    if (r >= 200 && g >= 190 && b <= 120) return 'yellow';
    // Purple comes in many shades: a future event (the draft gets a TASK line).
    const max = Math.max(r, g, b), d = max - Math.min(r, g, b);
    if (d >= 60 && max !== g) { const h = ((max === r ? (g - b) / d : (r - g) / d + 4) * 60 + 360) % 360; if (h >= 265 && h < 330) return 'purple'; if (max === b && h >= 185 && h < 240) return 'blue'; }   // blue: the first row of a new shift
    return 'other';
  }

  /** The whole row is purple: every colour column is. */
  function isPurple(v, recipe) {
    const cs = Object.keys(recipe.fields).filter(k => recipe.fields[k].read === 'colour').flatMap(k => [].concat(v[k] || []));
    return cs.length > 0 && cs.every(c => c === 'purple');
  }

  const urlsIn = text => String(text ?? '').match(/https?:\/\/[^\s"'<>]+/gi) || [];
  function hostOf(url) { try { return new URL(url).hostname.toLowerCase(); } catch { return ''; } }
  function hostIn(url, sites) {
    const host = hostOf(url);
    return !!host && sites.some(s => { const d = lower(s).replace(/^www\./, ''); return d && (host === d || host.endsWith('.' + d)); });
  }

  /** The highest column any field uses: Scout reads A through this column. */
  function width(recipe) {
    let max = 0;
    for (const f of Object.values(recipe.fields)) for (const c of f.cols) max = Math.max(max, colIndex(c));
    return max + 1;
  }

  /**
   * Turn raw cells into named values.
   * cells[i] = { text, link, fill } for column i (A = 0).
   */
  function view(cells, recipe) {
    const out = {};
    for (const [name, f] of Object.entries(recipe.fields)) {
      const list = f.cols.map(colIndex).map(i => cells[i] || {});
      if (f.read === 'link') {
        const seen = new Set();
        out[name] = [];
        for (const c of list) for (const u of (c.link ? [c.link] : urlsIn(c.text))) if (!seen.has(u)) { seen.add(u); out[name].push(u); }
      } else if (f.read === 'agency') {
        // DPA rows: the whole article sits in one cell (H or I, sometimes later). Take the cell with "(dpa)",
        // else the longest long text that is not just a link. Line breaks are kept.
        const texts = list.map(c => String(c.text || '').trim()).filter(t => t && !/^https?:\/\/\S+$/.test(t));
        out[name] = texts.find(t => /\(dpa\)/i.test(t)) || texts.filter(t => t.length > 250).sort((a, b) => b.length - a.length)[0] || '';
      } else if (f.read === 'colour') {
        out[name] = list.map(c => colourKind(c.fill));
      } else {
        out[name] = clean(list.map(c => c.text).filter(Boolean).join(' '));
      }
    }
    // A long headline next to a real link (an X post, a long monitor note) is not agency text: only "(dpa)" text, a
    // DPA source, or a row without any link counts as agency text.
    if (out.agencyText && !/\(dpa\)/i.test(out.agencyText) && !/\bdpa\b/i.test(String(out.source || '')) && (out.mainLinks || []).length) out.agencyText = '';
    return out;
  }

  function isReady(v, recipe) {
    const r = recipe.ready;
    const has = f => { const x = v[f]; return Array.isArray(x) ? x.length > 0 : !!clean(x); };
    for (const f of r.filled) if (!has(f) && !(r.orText && r.orText.field === f && has(r.orText.or))) return false;
    if (r.needLink && !(v.links && v.links.length)) return false;
    return true;
  }

  function test(rule, v, me) {
    const val = v[rule.field];
    const vals = (rule.values || []).map(lower);
    switch (rule.test) {
      case 'is': return vals.includes(lower(val));
      case 'isNot': return !vals.includes(lower(val));
      case 'contains': return vals.some(x => x && lower(val).includes(x));
      case 'anyWord': return vals.some(x => x && new RegExp('(^|[^\\p{L}\\p{N}])' + x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '($|[^\\p{L}\\p{N}])', 'iu').test(clean(val)));
      case 'isEmpty': return Array.isArray(val) ? val.length === 0 : !clean(val);
      case 'notEmpty': return Array.isArray(val) ? val.length > 0 : !!clean(val);
      case 'hostIn': return (Array.isArray(val) ? val : urlsIn(val)).some(u => hostIn(u, rule.values || []));
      // A row counts as red/yellow only when EVERY colour column is (so a red Priority cell alone is not a red row).
      case 'colourIs': { const list = Array.isArray(val) ? val : [val]; return vals.some(c => list.length > 0 && list.every(k => k === c)); }
      case 'otherName': return !!clean(val) && lower(val) !== lower(me);
      default: return false;
    }
  }

  /**
   * Decide one row. Returns { result, reason, rule }.
   * result: notready | claim | mine | manual | skip | wait | others | done
   */
  function evaluate(v, recipe, me) {
    if (!isReady(v, recipe)) {
      const r = recipe.ready, has = f => { const x = v[f]; return Array.isArray(x) ? x.length > 0 : !!clean(x); };
      const miss = r.filled.filter(f => !has(f) && !(r.orText && r.orText.field === f && has(r.orText.or))).join(', ') || 'a link';
      // Someone already took it by hand (row 596: drafted by hand while a cell was still empty): not "waiting" any more.
      if (clean(v.drafter)) {
        if (lower(v.drafter) !== lower(me)) return { result: 'others', reason: 'Taken by someone else', rule: -1 };
        return lower(v.done) === 'yes' ? { result: 'done', reason: 'Yours, finished by hand', rule: -1 } : { result: 'manual', reason: 'Yours by hand (empty: ' + miss + ')', rule: -1 };
      }
      return { result: 'notready', reason: 'Waiting for: ' + miss, rule: -1 };
    }
    for (const [i, rule] of recipe.rules.entries()) {
      if (rule.on === false) continue;
      if (test(rule, v, me)) return { result: rule.result, reason: rule.note || describe(rule), rule: i };
    }
    if (clean(v.drafter) && lower(v.drafter) === lower(me)) return { result: 'mine', reason: 'Already has your name', rule: -1 };
    return { result: 'claim', reason: 'Eligible', rule: -1 };
  }

  function describe(rule) {
    const f = rule.field, t = TESTS[rule.test] || rule.test;
    const vals = NO_VALUES.includes(rule.test) ? '' : ' ' + (rule.values || []).join(', ');
    return f + ' ' + t + vals + ' → ' + (RESULTS[rule.result] || rule.result);
  }

  /** The event sent to the queue: only the fields the recipe lists. Never names. */
  function packet(v, row, recipe, extra = {}) {
    const data = { row };
    for (const f of recipe.claim.send) data[f] = v[f];
    if (isPurple(v, recipe)) data.task = true;
    return { v: 1, ...data, recipe: recipe.slug + '@' + recipe.version, ...extra };
  }

  function wantsAlert(outcome, v, recipe) {
    return (recipe.alerts || []).some(a => a.on !== false && a.result === outcome.result &&
      (a.values || []).map(lower).includes(lower(v[a.field])));
  }

  /** Bring a recipe saved by an older Scout up to date. Returns { recipe, changed }. */
  function migrate(r) {
    if (!r || (Number(r.schema) || 1) >= 3) return { recipe: r, changed: false };
    const x = JSON.parse(JSON.stringify(r));
    if ((Number(x.schema) || 1) >= 2) return to3(x);
    if (!x.fields.date) x.fields.date = { label: 'Date', cols: ['C'], read: 'text' };
    if (!x.fields.mainLinks) x.fields.mainLinks = { label: 'Links I–K', cols: ['I', 'J', 'K'], read: 'link' };
    if (x.fields.colour && x.fields.colour.cols.join() === 'A,H') x.fields.colour.cols = ['A', 'C', 'H'];
    for (const f of ['analyst', 'source', 'date', 'country', 'type', 'headline', 'label', 'mainLinks'])
      if (x.fields[f] && !x.ready.filled.includes(f)) x.ready.filled.push(f);
    x.ready.needLink = false;
    if (Number(x.ready.settleMinutes) === 4) x.ready.settleMinutes = 1;
    x.schema = 2; x.version = (Number(x.version) || 0) + 1;
    return to3(x);
  }
  /** Schema 3: Dock reads AFP links and DPA text itself, so those rows are claimed and sent, not left manual. */
  function to3(x) {
    if (!x.fields.agencyText) x.fields.agencyText = { label: 'Agency text (DPA)', cols: ['H', 'I', 'J', 'K'], read: 'agency' };
    x.ready.orText = { field: 'mainLinks', or: 'agencyText' };
    for (const rule of x.rules || []) if (/^(Agency source|AFP link)/.test(rule.note || '') && rule.result === 'manual') { rule.on = false; rule.note = rule.note.replace(/ \(Dock.*\)$/, '') + ' (Dock 0.8 reads AFP and DPA itself)'; }
    for (const f of ['source', 'agencyText']) if (!x.claim.send.includes(f)) x.claim.send.push(f);
    x.schema = 3; x.version = (Number(x.version) || 0) + 1;
    return { recipe: x, changed: true };
  }

  /** Check a recipe before saving or using it. Returns a list of problems (empty = fine). */
  function validate(r) {
    const errs = [];
    if (!r || typeof r !== 'object') return ['Recipe is not readable.'];
    if (!clean(r.name)) errs.push('Recipe needs a name.');
    if (!clean(r.sheet)) errs.push('Recipe needs a sheet name.');
    if (!r.fields || typeof r.fields !== 'object') return errs.concat('Recipe has no fields.');
    for (const [n, f] of Object.entries(r.fields)) {
      if (!Array.isArray(f.cols) || !f.cols.length) errs.push(n + ' needs at least one column.');
      else for (const c of f.cols) if (colIndex(c) < 0 || colIndex(c) > 51) errs.push(n + ': "' + c + '" is not a column (A to AZ).');
      if (!['text', 'link', 'colour', 'agency'].includes(f.read)) errs.push(n + ': unknown read type.');
    }
    for (const need of ['drafter', 'links', 'headline']) if (!r.fields[need]) errs.push('Field "' + need + '" is required.');
    if (r.fields.drafter && r.fields.drafter.cols.length !== 1) errs.push('Drafter must be exactly one column (Scout writes there).');
    for (const f of (r.ready && r.ready.filled) || []) if (!r.fields[f]) errs.push('Ready-when uses unknown field "' + f + '".');
    const s = Number(r.ready && r.ready.settleMinutes);
    if (!(s >= 0 && s <= 60)) errs.push('Settle time must be 0 to 60 minutes.');
    for (const [i, rule] of (r.rules || []).entries()) {
      if (!r.fields[rule.field]) errs.push('Rule ' + (i + 1) + ': unknown field "' + rule.field + '".');
      if (!TESTS[rule.test]) errs.push('Rule ' + (i + 1) + ': unknown test.');
      if (!RESULTS[rule.result] || rule.result === 'claim') errs.push('Rule ' + (i + 1) + ': result must be Manual, Skip, Wait, Others or Done.');
      if (!NO_VALUES.includes(rule.test) && !(rule.values || []).length) errs.push('Rule ' + (i + 1) + ': add at least one value.');
    }
    for (const f of (r.claim && r.claim.send) || []) if (!r.fields[f]) errs.push('Send list uses unknown field "' + f + '".');
    if (['analyst', 'drafter'].some(f => ((r.claim && r.claim.send) || []).includes(f))) errs.push('People\'s names are never sent.');
    const every = Number(r.session && r.session.everyMinutes);
    if (!(every >= 0.5 && every <= 30)) errs.push('Check interval must be 0.5 to 30 minutes.');
    return errs;
  }

  const api = { DEFAULT_RECIPE, TESTS, RESULTS, NO_VALUES, AFP_HOSTS, clean, colIndex, colLetter, colourKind, isPurple, urlsIn,
    hostIn, width, view, isReady, test, evaluate, describe, packet, wantsAlert, validate, migrate };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ScoutRecipe = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
