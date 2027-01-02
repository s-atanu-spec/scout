/*
 * Scout 0.6 - the shift engine. Every check:
 *   1 reload the recipe   2 read rows from the start row   3 decide each row
 *   4 claim + send eligible rows   5 post alerts   6 read Dock's heartbeat
 * Everything it needs (sheet, queue, clock, storage, sound) is passed in,
 * so the same engine runs in Excel and in the tests.
 */
(function (root) {
  'use strict';
  const R = root.ScoutRecipe || (typeof require !== 'undefined' ? require('./recipe.js') : null);

  const FINAL = new Set(['sent', 'others', 'done', 'skip']);

  function createEngine({ sheet, queue, store, now = () => Date.now(), sound = () => {}, onChange = () => {}, book = 'workbook', onSessionLost = null }) {
    const key = 'scout:shift:' + book;
    let shift = store.get(key);            // { startRow, me, startedAt, paused, rows: { [n]: state } }
    let recipe = R.migrate(store.get('scout:recipe') || JSON.parse(JSON.stringify(R.DEFAULT_RECIPE))).recipe;
    let recipeSha = store.get('scout:recipeSha') || '';
    const log = [];
    const problems = new Map();           // key -> message (sound plays once per new key)
    let sessFails = 0, typing = false;
    let busy = false, busySince = 0, lastCheck = 0, lastError = '', dock = null, timer = null, settleTimer = null, posted = 0, last = 0;
    // Counts survive closing the pane: they are kept with the saved shift.
    if (shift) { posted = shift.posted || 0; last = shift.last || 0; }

    const save = () => { if (shift) store.set(key, shift); };
    const say = (text, kind = 'info') => {
      log.unshift({ at: now(), text, kind });
      if (log.length > 300) log.length = 300;
    };
    function problem(id, text) {
      if (!problems.has(id)) { problems.set(id, text); say(text, 'problem'); try { sound(); } catch { /* ignore */ } }
    }
    const solved = id => problems.delete(id);

    /** Reload the shared recipe from the queue repo; create it there on first use. */
    async function refreshRecipe() {
      const q = queue(); if (!q) return;
      const r = await q.read('recipes/' + recipe.slug + '.json');
      if (r.error) return problem('recipe', 'Could not load the recipe: ' + r.error + ' Using the last copy.');
      solved('recipe');
      if (!r.found) {
        const c = await q.create('recipes/' + recipe.slug + '.json', recipe, 'Scout: first copy of recipe ' + recipe.name);
        if (c.created) { recipeSha = c.sha || ''; store.set('scout:recipeSha', recipeSha); say('Recipe saved to the queue repo.'); }
        return;
      }
      if (r.sha === recipeSha) return;
      // A recipe saved by an older Scout is upgraded once and saved back for Dock.
      const up = R.migrate(r.data);
      if (up.changed) {
        const s = await q.save('recipes/' + recipe.slug + '.json', up.recipe, r.sha, 'Scout: recipe upgraded to v' + up.recipe.version);
        if (s.saved) { r.data = up.recipe; r.sha = s.sha || r.sha; say('Recipe upgraded to v' + up.recipe.version + ' (AFP and DPA rows now go to Dock).'); }
        else r.data = up.recipe;
      }
      const errs = R.validate(r.data);
      if (errs.length) return problem('recipe-bad', 'The saved recipe has problems, so the last good copy is used: ' + errs[0]);
      solved('recipe-bad');
      recipe = r.data; recipeSha = r.sha;
      store.set('scout:recipe', recipe); store.set('scout:recipeSha', recipeSha);
      say('Recipe loaded: ' + recipe.name + ' v' + recipe.version + '.');
    }

    const extras = () => (shift && shift.extra) || [];

    /**
     * A row already sent, but the drafter cell now holds another name (or is empty): it is no longer yours. Two checks in a row
     * must agree, so a half-typed cell changes nothing. Dock takes it off the queue. If your name comes back, so does the row.
     */
    async function watchDrafter(n, st, v) {
      st.away = st.mine ? 0 : (st.away || 0) + 1;
      const given = st.away >= 2;
      if (given === !!st.given || (st.away === 1 && !st.given)) return;
      const q = queue(); if (!q) return;
      const r = await q.create('notices/' + book + '/' + n + '-drafter-' + now() + '.json', { v: 1, row: n, kind: given ? 'reassigned' : 'back', taken: !!R.clean(v.drafter), at: new Date(now()).toISOString() }, 'Scout: row ' + n + (given ? ' is no longer yours' : ' is yours again'));
      if (r.error) return;
      st.given = given;
      say('Row ' + n + (given ? (R.clean(v.drafter) ? ' now has another drafter' : ' no longer has your name') + ': taken out of your count, told Dock.' : ' has your name again: counted, told Dock.'), 'info');
    }

    async function send(n, st, v) {
      const q = queue();
      if (!q) { st.status = 'held'; return problem('nokey', 'No GitHub key: claimed rows wait here until you add one.'); }
      const data = R.packet(v, n, recipe, { book, sheet: recipe.sheet, claimedAt: new Date(now()).toISOString(), ...(st.extra ? { extra: true } : {}), ...(st.force ? { reread: true } : {}), ...(isUpdate(v) ? { kind: 'update', eventId: eventIdOf(v) } : {}) });
      const path = 'events/' + book + '/' + n + '.json';
      let r = await q.create(path, data, 'Scout: row ' + n);
      if (r.exists) {
        // A file for this row is already there. Same row content and recent: it really is ours.
        // Different content or older than 18 h: a leftover from an earlier test or day - replace it.
        const cur = await q.read(path);
        const old = cur.found ? cur.data || {} : null;
        const age = old && old.claimedAt ? now() - new Date(old.claimedAt).getTime() : Infinity;
        const differs = old && (String(old.headline || '') !== String(data.headline || '') || JSON.stringify(old.links || []) !== JSON.stringify(data.links || []) || String(old.country || '') !== String(data.country || '') || String(old.kind || '') !== String(data.kind || '') || String(old.eventId || '') !== String(data.eventId || ''));
        if (cur.found && (differs || st.force || st.extra || age > 18 * 3600000)) {
          const sv = await q.save(path, data, cur.sha, 'Scout: row ' + n + ' (replaces an old copy)');
          r = sv.error ? { error: sv.error } : { created: true, replaced: true };
        }
      }
      if (r.error) { st.status = 'held'; st.reason = 'Claimed, not sent yet (' + r.error + ')'; return problem('send', 'Row ' + n + ' is claimed but not sent: ' + r.error + ' Retrying every check.'); }
      solved('send'); solved('nokey');
      delete st.force; st.status = 'sent'; st.sentAt = now(); st.reason = r.exists ? 'Already in the queue' : r.replaced ? 'Sent to Dock (replaced an old copy)' : 'Sent to Dock'; st.verified = true; st.sentLinks = (v.links || []).slice(); st.sentHead = v.headline; st.sentCells = Object.fromEntries(['headline', 'label', 'country', 'region', 'type'].map(f => [f, R.clean(v[f])]));
      say((isUpdate(v) ? 'Update, row ' : 'Row ') + n + ' sent' + (r.exists ? ' (was already in the queue)' : '') + '.', 'sent');
    }

    /** A row we sent was deleted or emptied in the sheet: tell Dock so it leaves the queue. */
    async function removed(n, st) {
      const q = queue(); if (!q) return;
      const r = await q.create('notices/' + book + '/' + n + '-removed-' + now() + '.json', { v: 1, row: n, kind: 'removed', at: new Date(now()).toISOString() }, 'Scout: row ' + n + ' removed from the sheet');
      if (r.error) return;
      st.status = 'gone'; st.reason = 'Removed from the sheet'; st.mine = false;
      say('Row ' + n + ' was removed from the sheet: told Dock.', 'info');
    }

    /**
     * A row already sent that turns red (not required) or yellow (on hold / handover), or loses its colour again.
     * Dock takes a red row off the queue and marks a yellow one on hold.
     */
    async function watchColour(n, st, v) {
      const cs = Object.keys(recipe.fields).filter(k => recipe.fields[k].read === 'colour').flatMap(k => [].concat(v[k] || []));
      if (!cs.length) return;
      const now1 = cs.every(c => c === 'red') ? 'red' : cs.every(c => c === 'yellow') ? 'yellow' : R.isPurple(v, recipe) ? 'purple' : 'none';
      if (st.colour === undefined) { st.colour = now1; if (now1 === 'none') return; }
      else if (st.colour === now1) return;
      const q = queue(); if (!q) return;
      const r = await q.create('notices/' + book + '/' + n + '-colour-' + now() + '.json', { v: 1, row: n, kind: 'colour', colour: now1, at: new Date(now()).toISOString() }, 'Scout: row ' + n + ' is ' + now1 + ' in the sheet');
      if (r.error) return;
      st.colour = now1;
      say('Row ' + n + (now1 === 'red' ? ' turned red (not required): told Dock.' : now1 === 'yellow' ? ' turned yellow (on hold): told Dock.' : now1 === 'purple' ? ' is purple (future event, TASK): told Dock.' : ' lost its colour: told Dock.'), 'info');
    }

    /**
     * Dock's "Re-read from sheet" button leaves requests/<book>/<row>-<time>.json. The name says it all, so nothing is opened.
     * Returns the rows asked for since the last look (at most 30 minutes old).
     */
    async function requests() {
      const q = queue(); if (!q || !shift) return [];
      const r = await q.list('requests/' + book); if (r.error) return [];
      const done = shift.asked = shift.asked || {}, out = [];
      for (const f of r.items) {
        const m = /^(\d+)-(\d{13})\.json$/.exec(f.name); if (!m || done[f.name] || now() - Number(m[2]) > 30 * 60000) continue;
        out.push({ name: f.name, row: Number(m[1]) });
      }
      return out;
    }
    /** What came of it, in one word for Dock. No names. */
    async function answer(a, result) {
      const r = await queue().create('notices/' + book + '/' + a.name.replace('.json', '-reread.json'), { v: 1, row: a.row, kind: 'reread', result, at: new Date(now()).toISOString() }, 'Scout: row ' + a.row + ' read again');
      if (!r.error) { shift.asked[a.name] = 1; say('Row ' + a.row + ' read again for Dock (' + result + ').', 'info'); }
    }

    /**
     * An update row holds the event ID (or another word) where a new event says "New". A Dock from 1.1.39 on opens it as an update
     * card, so it is claimed and sent like a new event. An older Dock would draft it as a new event: for that one it stays a notice.
     */
    const isUpdate = v => !!R.clean(v.type) && !/^new$/i.test(R.clean(v.type));
    const eventIdOf = v => ((/[A-Z]{2,4}-\d{8}-\d{1,6}-[A-Z]{2}/i.exec(R.clean(v.type)) || [''])[0]).toUpperCase();
    const newer = (a, b, c) => { const x = String(dock && dock.version || '').split('.').map(Number); return x[0] > a || (x[0] === a && (x[1] > b || (x[1] === b && x[2] >= c))); };
    const updateRule = x => x.field === 'type' && x.test === 'isNot' && x.result === 'manual' && (x.values || []).some(w => R.clean(w).toLowerCase() === 'new');
    function decide(v, st) {
      if (!isUpdate(v) || st.noticed || !newer(1, 1, 39)) return R.evaluate(v, recipe, shift.me);
      return R.evaluate(v, { ...recipe, rules: recipe.rules.map(x => updateRule(x) ? { ...x, on: false } : x) }, shift.me);
    }

    /** Tell Dock about a row you draft yourself: an update, or a row with AFP/DPA. */
    async function notice(n, st, v) {
      const q = queue(); if (!q || st.noticed) return;
      const update = !/^\s*new\s*$/i.test(String(v.type || ''));
      const r = await q.create('notices/' + book + '/' + n + '-' + (update ? 'update' : 'manual') + '.json',
        { v: 1, row: n, label: v.label, kind: update ? 'update' : 'manual', reason: update ? 'Update' : st.reason, headline: String(v.headline || '').slice(0, 300), country: v.country || '', region: v.region || '', eventId: update ? String(v.type || '').trim().slice(0, 60) : '', links: (v.links || []).slice(0, 8), mine: R.clean(v.drafter).toLowerCase() === R.clean(shift.me).toLowerCase(), loud: R.wantsAlert({ result: 'manual' }, v, recipe), at: new Date(now()).toISOString() }, 'Scout: notice row ' + n);
      if (!r.error) { st.noticed = true; say('Row ' + n + ': told Dock (' + (update ? 'update' : 'manual: ' + st.reason) + ').', 'alert'); }
    }

    /**
     * The monitor cleared a row and typed a different event into it. Then every link we sent is gone and the headline is another
     * one. Two checks in a row must agree. Returns 'wait', 'swap' or ''.
     */
    const bag = t => new Set(R.clean(t).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').split(/[^\p{L}\p{N}]+/u).filter(w => w.length > 3));
    async function swapped(n, st, v) {
      const links = (v.links || []).filter(Boolean), was = (st.sentLinks || []).filter(Boolean);
      if (was.length ? !links.length || links.includes(was[0]) : !st.sentHead || st.sentHead === v.headline) { st.swap = 0; return ''; }
      const q = queue(); if (!q) return '';
      const p = await q.read('events/' + book + '/' + n + '.json'); if (p.error || !p.found) return '';
      const d = p.data || {}, a = bag(d.headline), b = bag(v.headline); let both = 0; for (const w of a) if (b.has(w)) both++;
      if ((d.links || []).some(l => links.includes(l)) || both >= 0.5 * Math.min(a.size, b.size)) { st.swap = 0; return ''; }
      st.swap = (st.swap || 0) + 1;
      return st.swap >= 2 ? 'swap' : 'wait';
    }

    /** A link added to a row already sent: tell Dock, once per link. */
    async function watchLinks(n, st, v) {
      const links = (v.links || []).filter(Boolean);
      if (!st.sentLinks) { st.sentLinks = links.slice(); return; }
      const fresh = links.filter(l => !st.sentLinks.includes(l));
      if (!fresh.length) return;
      const q = queue(); if (!q) return;
      for (const link of fresh) {
        const h = Array.from(link).reduce((a, c) => (a * 31 + c.charCodeAt(0)) >>> 0, 7).toString(36);
        const r = await q.create('notices/' + book + '/' + n + '-link-' + h + '.json', { v: 1, row: n, label: v.label, kind: 'newlink', link, at: new Date(now()).toISOString() }, 'Scout: new link on row ' + n);
        if (!r.error) { st.sentLinks.push(link); say('Row ' + n + ': new link sent to Dock.', 'alert'); }
      }
    }

    /**
     * The event, label, country, region or "New" cell of a row already sent was changed. Two checks in a row must agree, so a
     * half-typed cell tells nobody anything. Dock gets the old and the new text; no names.
     */
    const knowsEdits = () => { const x = String(dock && dock.version || '').split('.').map(Number); return x[0] > 1 || (x[0] === 1 && (x[1] > 1 || (x[1] === 1 && x[2] >= 32))); };
    const WATCH = ['headline', 'label', 'country', 'region', 'type'];
    async function watchEdits(n, st, v) {
      const cur = Object.fromEntries(WATCH.map(f => [f, R.clean(v[f])]));
      if (!st.sentCells) { st.sentCells = cur; return; }
      if (!cur.headline || !cur.country) { st.editSeen = ''; return; }                      // being typed
      const diff = WATCH.filter(f => cur[f] !== st.sentCells[f]); if (!diff.length) { st.editSeen = ''; return; }
      const key = JSON.stringify(cur); if (st.editSeen !== key) { st.editSeen = key; return; }
      const q = queue(); if (!q || !knowsEdits()) return;                                      // an older Dock would not understand it
      const r = await q.create('notices/' + book + '/' + n + '-edited-' + now() + '.json', { v: 1, row: n, label: v.label, kind: 'edited', changes: diff.map(f => ({ field: f, from: st.sentCells[f].slice(0, 300), to: cur[f].slice(0, 300) })), at: new Date(now()).toISOString() }, 'Scout: row ' + n + ' changed in the sheet');
      if (r.error) return;
      st.sentCells = cur; st.editSeen = '';
      say('Row ' + n + ' changed in the sheet (' + diff.join(', ') + '): told Dock.', 'info');
    }

    /** Scribe pasted a draft into the shift doc: write "Yes" in the done column. */
    async function markPasted(fields) {
      const q = queue(); if (!q || !fields.done || !sheet.markDone || shift.readOnly) return;
      const top = await q.list('pasted'); if (top.error) return;
      shift.pasted = shift.pasted || {};
      const dirs = top.items.filter(x => x.type === 'dir').map(x => x.name).sort().slice(-2);
      for (const d of dirs) {
        const files = await q.list('pasted/' + d); if (files.error) continue;
        for (const f of files.items) {
          const key = d + '/' + f.name;
          if (shift.pasted[key]) continue;
          const r = await q.read('pasted/' + key); if (r.error || !r.found) continue;
          const p = r.data || {};
          const row = Number(p.row);
          if (!row || (p.book && p.book !== book) || (row < shift.startRow && !extras().includes(row))) { shift.pasted[key] = 'not this sheet'; continue; }
          const m = await sheet.markDone(recipe.sheet, row, fields.done.cols[0], fields.drafter.cols[0], shift.me);
          shift.pasted[key] = m.ok ? 'yes' : m.reason;
          if (m.ok && !m.already) say('Row ' + row + ': pasted into the doc, "Yes" written in ' + fields.done.cols[0] + '.', 'sent');
          else if (!m.ok) say(m.reason, 'info');
          const st = shift.rows[row]; if (st && m.ok) st.finished = true;
        }
      }
    }

    /**
     * The shift's timeline for the handover report: for every row, when it first appeared, when its draft was marked done, and
     * its colour. [seen, done, colour, yours] in seconds, 0 = it was there before Scout looked; yours: 1 drafted, 2 entered, 3 both. No names.
     */
    const secs = t => Math.round(t / 1000);
    function timeline(r, v, t) {
      if (!R.clean(v.headline) || !R.clean(v.country)) return;
      // Earlier rows you added by number: kept apart, they are not events of this shift.
      const T = r.extra ? (shift.time2 = shift.time2 || {}) : (shift.time = shift.time || {}), x = T[r.row] = T[r.row] || [shift.checked && !r.extra ? secs(t) : 0, 0, '', 0];
      const me = f => R.clean(v[f]).toLowerCase() === shift.me.toLowerCase();
      x[3] = (me('drafter') ? 1 : 0) + (me('analyst') ? 2 : 0);
      const cs = Object.keys(recipe.fields).filter(k => recipe.fields[k].read === 'colour').flatMap(k => [].concat(v[k] || [])).filter(Boolean);
      const known = r.cells.some(c => c && c.fill !== undefined);
      if (known && cs.length) x[2] = cs.every(c => c === 'red') ? 'r' : cs.every(c => c === 'yellow') ? 'y' : R.isPurple(v, recipe) ? 'p' : cs.every(c => c === 'blue') ? 'b' : '';
      if (!x[1] && recipe.fields.done && R.clean(v.done).toLowerCase() === 'yes') x[1] = shift.checked ? secs(t) : 1;   // 1 = done before Scout looked
    }

    /**
     * Which event stands in which row, for everyone's rows. An event that leaves the sheet is kept with two times: when it entered and
     * when it was deleted. Usually another event is written over it. A row deleted in Excel moves the rows below it up: those keep their times.
     * Nothing is believed before the next check says the same, so a cell being typed in does not count.
     */
    const words = s => new Set(R.clean(s).toLowerCase().split(/[^\p{L}\p{N}]+/u).filter(w => w.length > 2));
    const alike = (a, b) => { const x = words(a), y = words(b); if (!x.size || !y.size) return R.clean(a) === R.clean(b); let n = 0; for (const w of x) if (y.has(w)) n++; return n / Math.max(x.size, y.size) >= 0.6; };
    const sameEvent = (a, b) => (a.l && a.l === b.l) || alike(a.h, b.h);
    function track(rows, t) {
      const W = shift.who = shift.who || {}, T = shift.time = shift.time || {}, cur = {}, gone = shift.gone = shift.gone || [], cols = recipe.fields.links.cols.map(R.colIndex);
      for (const r of rows) { if (r.extra) continue; const v = R.view(r.cells, recipe), h = R.clean(v.headline); if (h && R.clean(v.country)) cur[r.row] = { h: h.slice(0, 160), l: cols.map(i => R.clean((r.cells[i] || {}).text)).find(x => /^https?:/i.test(x)) || '' }; }
      const lost = [], put = {}, moved = new Set();
      for (const n of Object.keys(W)) {
        const w = W[n], c = cur[n]; if (c && (sameEvent(w, c) || (!w.l && t - w.t < 600000))) { w.h = c.h; w.l = c.l || w.l; delete w.miss; continue; }
        if (!w.miss) { w.miss = t; continue; } lost.push(n);
      }
      for (const n of lost) {
        const w = W[n], m = Object.keys(cur).find(k => k !== n && !moved.has(k) && ((w.l && cur[k].l === w.l) || (!w.l && cur[k].h === w.h)) && (!W[k] || lost.includes(k)));
        if (m) { moved.add(m); put[m] = { w: { h: cur[m].h, l: cur[m].l, t: w.t }, x: T[n] }; }
        else gone.push({ row: +n, h: w.h, in: (T[n] || [0])[0], out: secs(w.miss), by: cur[n] ? 'replaced' : 'removed', ...(cur[n] ? { now: cur[n].h } : {}) });
      }
      for (const g of gone) if (g.by === 'replaced' && lost.includes(String(g.row)) && put[g.row] && g.now === put[g.row].w.h) { g.by = 'removed'; delete g.now; }   // the row below moved up: nothing was written over it
      for (const n of lost) { const miss = W[n].miss; delete W[n]; delete T[n]; if (cur[n] && !put[n]) { W[n] = { ...cur[n], t: miss }; T[n] = [secs(miss), 0, '', 0]; } }
      for (const m of Object.keys(put)) { W[m] = put[m].w; if (put[m].x) T[m] = put[m].x; }
      for (const n of Object.keys(cur)) if (!W[n]) W[n] = { ...cur[n], t };
      if (gone.length > 80) gone.splice(0, gone.length - 80);
    }

    /**
     * Events you approved on Dock's Monitoring page: addrows/<time>-<id>.json. Only while the switch in Scout is on, only for 10 minutes,
     * each one once. The answer goes back as <same name>-done.json. No names in either file: Scout knows yours.
     */
    const ADDS = 'scout:addRows', adds = () => store.get(ADDS) === true;
    const serial = iso => { const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(String(iso || '')); return m ? Math.round(Date.UTC(+m[1], +m[2] - 1, +m[3]) / 864e5) + 25569 : 0; };
    const today = () => { const d = new Date(now()); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
    async function addRows() {
      const q = queue(); if (!q || !shift || !adds() || !sheet.addRow) return 0;
      const l = await q.list('addrows'); if (l.error) return 0;
      const names = new Set(l.items.map(x => x.name)), A = shift.added = shift.added || {}; let n = 0;
      for (const f of [...names].sort()) {
        const m = /^(\d{13})-[\w]+\.json$/.exec(f); if (!m || names.has(f.replace('.json', '-done.json'))) continue;
        let out = A[f] && A[f].out;
        if (!out) {
          if (now() - Number(m[1]) > 10 * 60000) out = { ok: false, reason: 'late' };
          else {
            const r = await q.read('addrows/' + f); if (r.error || !r.found) continue;
            const d = r.data || {}, F = recipe.fields, one = k => F[k].cols[0], text = k => R.clean(d[k]).slice(0, 400), links = (Array.isArray(d.links) ? d.links : []).map(u => String(u).trim()).filter(u => /^https?:\/\/\S+$/i.test(u)).slice(0, 12), type = text('type'), C = { analyst: one('analyst'), source: one('source'), date: one('date'), country: one('country'), region: one('region'), eventDate: F.eventdate ? one('eventdate') : 'F', type: one('type'), headline: one('headline'), links: F.mainLinks.cols.slice(0, 3), label: one('label'), drafter: one('drafter'), done: one('done') };
            if (d.kind === 'link') {                                          // new links for a row that is there already
              if (!(Number.isInteger(d.row) && d.row > 1) || !text('headline') || !links.length) out = { ok: false, reason: 'Something is missing in this link.' };
              else try { out = await sheet.addLinks(recipe.sheet, shift.startRow, { cols: C, row: d.row, headline: d.headline, links }); } catch (e) { const t = e && e.message || String(e); if (/cell[- ]?edit|edit mode|editing mode/i.test(t + ' ' + (e && e.code || ''))) return n; out = { ok: false, reason: 'Excel: ' + t.slice(0, 160) }; }
              if (out.ok) out.link = true;
            }
            else if (!text('country') || !text('headline') || !links.length || !(type === 'New' || /^[A-Z]{2,4}-\d{8}-\d{1,6}-[A-Z]{2}$/.test(type)) || !/^(NORMAL|MODERATE|PRIORITY|HIGH PRIORITY)$/.test(text('label'))) out = { ok: false, reason: 'Something is missing in this event.' };
            else {
              const cols = C;
              A[f] = { at: now() }; save();                                   // started: never a second time, whatever happens now
              try { out = await sheet.addRow(recipe.sheet, shift.startRow, { cols, name: shift.me, links, force: d.force === true, values: { source: text('source') || 'Meltwater', date: serial(today()), country: text('country'), region: text('region'), eventDate: serial(d.eventDate) || serial(today()), type, headline: text('headline'), label: text('label') } }); }
              catch (e) { const t = e && e.message || String(e); if (/cell[- ]?edit|edit mode|editing mode/i.test(t + ' ' + (e && e.code || ''))) { delete A[f]; save(); return n; } out = { ok: false, reason: 'Excel: ' + t.slice(0, 160) }; }
            }
          }
          A[f] = { at: now(), out, head: out.ok && !out.link ? R.clean((await q.read('addrows/' + f)).data?.headline) : '' }; save();
        }
        const c = await q.create('addrows/' + f.replace('.json', '-done.json'), { v: 1, ...out, at: new Date(now()).toISOString() }, 'Scout: ' + (out.ok ? 'row ' + out.row + (out.link ? ' has a new link' : ' written') : 'row not written'));
        if (c.error) continue; n++; say(out.ok && out.link ? 'New link in row ' + out.row + ', green.' : out.ok ? 'Row ' + out.row + ' written from Dock\'s Monitoring page.' : out.reason === 'exists' ? 'Not written: the link is already in row ' + out.row + '.' : 'Not written from Dock: ' + out.reason, out.ok ? 'sent' : 'info');
      }
      for (const k of Object.keys(A)) if (now() - A[k].at > 24 * 36e5) delete A[k];
      return n;
    }
    /** A minute later: does the row still hold that event? Someone typing in the same row at the same second would have written over it. */
    async function stillThere(rows) {
      for (const [f, a] of Object.entries(shift.added || {})) {
        if (!a.out || !a.out.ok || a.seen || !a.head) continue; const H = R.colIndex(recipe.fields.headline.cols[0]), has = r => R.clean((r.cells[H] || {}).text) === a.head;
        const at = rows.find(r => r.row === a.out.row); if (at && has(at)) { a.seen = 1; continue; } if (rows.some(has)) { a.seen = 1; continue; }
        const r = await queue().create('addrows/' + f.replace('.json', '-lost.json'), { v: 1, row: a.out.row, at: new Date(now()).toISOString() }, 'Scout: row ' + a.out.row + ' was written over'); if (!r.error) { a.seen = 1; problem('lost' + a.out.row, 'Row ' + a.out.row + ' from Dock is not in the sheet any more. Add it again in Dock.'); }
      }
    }

    /** Counts for Dock's top strip. Numbers only, no names. */
    let statusSha = '', statusLast = '';
    let statusAt = 0;
    /**
     * Dock's switch Monitoring / Drafting / Both. Only monitoring: no claiming. Only a CHANGE of the switch does something, so your own press
     * on Pause or Resume in Scout stands, and Dock never resumes what you paused yourself.
     */
    function followDock() {
      if (!dock || !dock.mode || !(now() - Date.parse(dock.at) < 15 * 60000) || shift.dockMode === dock.mode) return;
      const was = shift.dockMode; shift.dockMode = dock.mode;
      if (dock.mode === 'mon' && !shift.paused) { shift.paused = true; shift.byDock = true; say('Dock is set to Monitoring: claiming is paused.'); }
      else if (dock.mode !== 'mon' && was === 'mon' && shift.paused && shift.byDock) { shift.paused = false; shift.byDock = false; say('Dock drafts again: claiming goes on.'); }
      save();
    }
    /** What stands in the sheet, for Dock's "in the sheet?" on the alert mails: row, headline, country, links. No names. Written only when it changed. */
    let listAt = 0, listLast = '', listSha = null, older = [], olderAt = 0;
    const short = u => String(u || '').trim().replace(/^https?:\/\/(www\.|m\.|amp\.)?/i, '').replace(/#(?!\/).*$/, '').replace(/[?&](utm_[^&]*|fbclid=[^&]*|gclid=[^&]*)/gi, '').replace(/[/?&]+$/, '').toLowerCase().slice(0, 300);
    async function writeRows(rows, width) {
      try {
        const F = recipe.fields, H = R.colIndex(F.headline.cols[0]), C = R.colIndex(F.country.cols[0]), K = F.links.cols.map(R.colIndex), N = F.drafter && R.colIndex(F.drafter.cols[0]), Y = F.done && R.colIndex(F.done.cols[0]), t = (cells, i) => R.clean((cells[i] || {}).text);
        const line = r => { const L = K.map(i => (r.cells[i] || {}).link || t(r.cells, i)).filter(u => /^https?:/i.test(u)).slice(0, 4).map(short); return [r.row, t(r.cells, H).slice(0, 160), t(r.cells, C).slice(0, 60), L, F.done && /^(yes|y|done)\b/i.test(t(r.cells, Y)) ? 2 : F.drafter && t(r.cells, N) ? 1 : 0]; };   // last one: 0 nobody has it, 1 somebody drafts it, 2 "Yes" stands there. No names
        if (!olderAt || now() - olderAt > 15 * 60000) { const a = Math.max(2, shift.startRow - 150), b = shift.startRow - 1; older = b >= a ? (await sheet.readText(recipe.sheet, a, b, width)).map((cells, i) => line({ row: a + i, cells })).filter(x => x[1]) : []; olderAt = now(); }
        const list = [...older, ...rows.filter(r => !r.extra).map(line).filter(x => x[1])].slice(-450), text = JSON.stringify(list); if (text === listLast) return;
        const q = queue(); if (listSha === null) { const r = await q.read('status/rows.json'); listSha = r.found ? r.sha : ''; }
        const r = await q.save('status/rows.json', { v: 1, at: new Date(now()).toISOString(), rows: list }, listSha || undefined, 'Scout: rows in the sheet'); if (r.saved || !r.error) { listSha = r.sha || null; listLast = text; listAt = now(); } else listSha = null;
      } catch { listSha = null; /* the next check tries again; the shift goes on without it */ }
    }
    async function writeStatus() {
      const q = queue(); if (!q || !q.save) return;
      const c = counts();
      const data = { posted: c.posted, mine: c.mineTotal, done: c.finished, working: Math.max(0, c.mineTotal - c.finished),
        scout: c.scout, manual: c.manual, others: c.others, open: c.open, range: 'rows ' + shift.startRow + '–' + Math.max(last, shift.startRow) + (extras().length ? ' and ' + extras().join(', ') : ''),
        problem: lastError ? 'Check failed: ' + lastError : '', from: secs(shift.startedAt), rows: shift.time || {}, extra: shift.time2 || {}, gone: shift.gone || [], adds: adds(), links: 1, paused: !!(shift.paused || shift.readOnly), readOnly: !!shift.readOnly, list: listAt };
      const text = JSON.stringify(data);
      // Write when something changed, and at least every 5 minutes as a sign of life for Dock.
      if (text === statusLast && now() - statusAt < 5 * 60000) return;
      data.beat = new Date(now()).toISOString(); statusAt = now();
      if (!statusSha) { const r = await q.read('status/scout.json'); if (r.found) statusSha = r.sha; }
      const r = await q.save('status/scout.json', { ...data, at: new Date(now()).toISOString() }, statusSha, 'Scout: counts');
      if (r.saved) { statusSha = r.sha || ''; statusLast = text; }
      else { statusSha = ''; }
    }

    /** One full check. Safe to call any time; overlapping calls are skipped. */
    async function check() {
      if (!shift) return;
      if (busy) {
        // A call that never answers must not freeze the shift: give up on it after 2 minutes.
        if (now() - busySince < 120000) return;
        say('The last check did not finish in 2 minutes; starting a fresh one.', 'problem');
      }
      busy = true; busySince = now();
      const mine = busySince;
      try {
        await refreshRecipe();
        { const q0 = queue(), d0 = q0 && await q0.read('status/dock.json'); if (d0 && d0.found) dock = d0.data; }   // which Dock is running decides what it can take; read before anything is claimed
        followDock();
        const fields = recipe.fields;
        const width = R.width(recipe);
        last = await sheet.lastRow(recipe.sheet, fields.headline.cols[0], shift.startRow);
        solved('excel'); lastError = ''; sessFails = 0; typing = false;
        const start = shift.startRow;
        const texts = last >= start ? await sheet.readText(recipe.sheet, start, last, width) : [];
        const rows = texts.map((cells, i) => ({ row: start + i, cells }));
        // Rows from an earlier shift that you added by number. They do not move your start row.
        for (const n of extras()) if (n < start) { const c = await sheet.readText(recipe.sheet, n, n, width); if (c[0]) rows.push({ row: n, cells: c[0], extra: true }); }
        // Links and colours are read for rows that still need a decision, and links
        // also for rows already sent (to spot a link added later).
        const asks = await requests(), asked = new Set(asks.map(a => a.row));
        const open = rows.filter(r => asked.has(r.row) || !FINAL.has((shift.rows[r.row] || {}).status));
        const detailed = new Set(open.map(r => r.row));
        const linkCols = fields.links.cols.map(R.colIndex);
        const colourCols = Object.values(fields).filter(f => f.read === 'colour').flatMap(f => f.cols.map(R.colIndex));
        await sheet.readDetails(recipe.sheet, open, linkCols, colourCols);
        const sentRows = rows.filter(r => !asked.has(r.row) && (shift.rows[r.row] || {}).status === 'sent');
        await sheet.readDetails(recipe.sheet, sentRows, linkCols, colourCols);   // colours too: a sent row can turn red or yellow

        // Everyone's rows: colour only, every third check, so red and yellow are counted for the whole shift.
        shift.round = (shift.round || 0) + 1;
        if (shift.round % 3 === 1) { const had = new Set([...detailed, ...sentRows.map(r => r.row)]); const rest = rows.filter(r => !had.has(r.row) && !r.extra && R.clean((r.cells[R.colIndex(fields.headline.cols[0])] || {}).text)); if (rest.length) await sheet.readDetails(recipe.sheet, rest, [], colourCols); }

        // Rows we sent that are now below the last filled row were deleted from the sheet.
        for (const [n, st] of Object.entries(shift.rows)) if (st.status === 'sent' && Number(n) > last) await removed(Number(n), st);
        posted = 0;
        const t = now();
        shift.last = last;
        track(rows, t); if (queue()) await stillThere(rows);
        for (const n of Object.keys(shift.time || {})) if (Number(n) > last && !(shift.who || {})[n]) delete shift.time[n];
        for (const r of rows) {
          const v = R.view(r.cells, recipe);
          if (!r.extra && R.clean(v.headline) && R.clean(v.country)) posted++;   // a real event: half-filled rows (someone typing below) do not count
          timeline(r, v, t);
          const st = shift.rows[r.row] = shift.rows[r.row] || {};
          st.headline = v.headline; st.label = v.label; st.mine = R.clean(v.drafter).toLowerCase() === shift.me.toLowerCase();
          st.free = !R.clean(v.drafter); if (r.extra) st.extra = true;
          st.finished = st.mine && R.clean(v.done).toLowerCase() === 'yes';
          if (asked.has(r.row) && R.clean(v.headline)) {
            // Asked for by you: forget what was sent and decide the row again from what the sheet says now.
            for (const k of Object.keys(st)) if (!['headline', 'label', 'mine', 'free', 'finished', 'extra'].includes(k)) delete st[k];
            st.firstSeen = 1; st.force = true;
          }
          if (st.status === 'sent' && !R.clean(v.headline)) { await removed(r.row, st); continue; } // row emptied in the sheet
          if (st.status === 'sent' && st.reason === 'Already in the queue' && !st.verified) { await send(r.row, st, v); continue; } // older Scout: check that copy once
          if (st.status === 'sent') {
            const sw = await swapped(r.row, st, v);
            if (sw === 'wait') continue;
            if (sw === 'swap') {
              const o = decide(v, {});
              if (o.result !== 'claim' && o.result !== 'mine') await removed(r.row, st);          // not one for Dock any more: take the old one off
              for (const k of Object.keys(st)) if (!['headline', 'label', 'mine', 'free', 'finished', 'extra'].includes(k)) delete st[k];
              st.swapAt = t; if (shift.time && shift.time[r.row] && !(shift.who || {})[r.row]) shift.time[r.row] = [secs(t), 0, '', shift.time[r.row][3]];
              say('Row ' + r.row + ' now holds a different event: starting it afresh.', 'alert');
            }
          }
          if (st.status === 'sent') { await watchDrafter(r.row, st, v); if (st.given) continue; await watchColour(r.row, st, v); await watchEdits(r.row, st, v); await watchLinks(r.row, st, v); continue; } // ours: watch colour and new links
          if (st.status === 'skip') continue;                      // red: off the watch list for good
          const outcome = decide(v, st);
          st.reason = outcome.reason;
          if (outcome.result === 'notready') { st.status = 'notready'; continue; }
          const settle = (Number(recipe.ready.settleMinutes) || 0) * 60000;
          // Rows already posted when the shift starts are claimed at once; only new rows wait.
          if (!st.firstSeen) st.firstSeen = shift.checked && !r.extra ? t : t - settle;
          const left = st.firstSeen + settle - t;
          if (left > 0 && (outcome.result === 'claim' || outcome.result === 'mine')) { st.status = 'settling'; st.left = left; continue; }
          if (outcome.result === 'claim' || outcome.result === 'mine') {
            // A row that was someone else's a minute ago: read its colour and links before claiming.
            if (!detailed.has(r.row)) { st.status = 'open'; st.reason = 'Changed; checking again'; continue; }
            if (shift.paused || shift.readOnly) { st.status = 'paused'; st.reason = shift.readOnly ? 'Only reading: not claimed' : 'Paused: not claiming'; continue; }
            if (outcome.result === 'claim') {
              const c = await sheet.claim(recipe.sheet, r.row, fields.drafter.cols[0], fields.headline.cols[0], v.headline, shift.me);
              if (!c.ok) { st.status = c.taken ? 'others' : 'open'; st.reason = c.reason; say('Row ' + r.row + ': ' + c.reason, c.taken ? 'info' : 'problem'); continue; }
              st.mine = true;
              say('Row ' + r.row + ': your name written in ' + fields.drafter.cols[0] + '.');
            }
            await send(r.row, st, v);
            continue;
          }
          st.status = outcome.result;                              // manual | skip | wait | others | done
          if (outcome.result === 'manual') st.wasManual = true;
          if (outcome.result === 'manual') await notice(r.row, st, v);
        }
        for (const a of asks) {
          const r = rows.find(x => x.row === a.row), st = shift.rows[a.row] || {};
          await answer(a, !r ? 'outside' : !R.clean(st.headline) ? 'empty' : st.status || 'open');
          if (st.status !== 'sent' && st.status !== 'held') delete st.force;
        }
        shift.checked = true;
        await markPasted(fields);
        if (queue()) await writeRows(rows, width);
        await writeStatus();
        // Check again the moment the next waiting row finishes settling (not a minute later).
        clearTimeout(settleTimer);
        const lefts = Object.values(shift.rows).filter(x => x.status === 'settling')
          .map(x => x.firstSeen + (Number(recipe.ready.settleMinutes) || 0) * 60000 - now());
        const every = Math.max(0.5, Number(recipe.session.everyMinutes) || 1) * 60000;
        if (lefts.length && timer) { const soon = Math.max(1000, Math.min(...lefts) + 1500); if (soon < every) settleTimer = setTimeout(check, soon); }
        lastError = ''; sessFails = 0;
      } catch (e) {
        const msg = e && e.message || String(e);
        // Someone is typing in a cell: Excel refuses add-in calls until the cell is left. Not a problem:
        // wait quietly and try again in 10 seconds.
        if (/cell[- ]?edit|edit mode|CellEditMode|editing mode/i.test(msg + ' ' + (e && e.code || ''))) {
          typing = true;
          clearTimeout(settleTimer); if (timer) settleTimer = setTimeout(check, 10000);
          return;
        }
        lastError = msg;
        problem('excel', 'Check failed: ' + lastError + ' Retrying next minute.');
        // Excel's "session has expired" (Office error 5012): tell the page, so it can reload itself, and tell Dock.
        const lost = /session has expired|session.*invalid|InvalidOrTimedOutSession|5012/i.test(lastError);
        sessFails = lost ? sessFails + 1 : 0;
        try { await writeStatus(); } catch { /* the queue may be down too */ }
        if (lost && onSessionLost) try { onSessionLost(sessFails); } catch { /* ignore */ }
      } finally {
        if (busySince === mine) { lastCheck = now(); busy = false; }
        shift.posted = posted; save();
        onChange();
      }
    }

    /** Between checks: did Dock ask for a row? Then check now. */
    let askTimer = null;
    async function listen() {
      if (busy || !shift) return;
      if (adds()) { busy = true; const mine = busySince = now(); let n = 0; try { n = await addRows(); } catch { /* the next look tries again */ } finally { if (busySince === mine) busy = false; } if (n) onChange(); }
      try { if ((await requests()).length) await check(); } catch { /* the next check tries again */ }
    }

    function counts() {
      const c = { posted, scout: 0, manual: 0, others: 0, open: 0, settling: 0, held: 0, finished: 0, mineTotal: 0, skipped: 0 };
      if (!shift) return c;
      let added = 0;
      for (const st of Object.values(shift.rows)) {
        const before = c.scout + c.manual + c.others + c.skipped;
        if (st.given) { if (!st.free) c.others++; }                                   // was yours, now someone else's (or nobody's: open)
        else if (st.status === 'sent' || st.status === 'held') c.scout++;
        else if ((st.status === 'manual' || st.status === 'done') && st.mine) c.manual++;   // an update nobody has taken yet is open, not yours
        else if (st.status === 'others' || st.status === 'done') { if (!st.extra) c.others++; }
        else if (st.status === 'skip') c.skipped++;
        if (st.extra) added += c.scout + c.manual + c.others + c.skipped - before;
        if (st.status === 'settling') c.settling++;
        if (st.status === 'held') c.held++;
        if (st.mine) c.mineTotal++;
        if (st.finished) c.finished++;
      }
      c.open = Math.max(0, c.posted - (c.scout + c.manual + c.others + c.skipped - added));
      return c;
    }

    function summary() {
      if (!shift) return '';
      const c = counts();
      // Same rule as the counts: manual = rows Scout handed to you, plus your rows Scout did not send (done straight in the sheet).
      const list = s => Object.entries(shift.rows).filter(([, st]) => !st.given && (s === 'manual' ? st.mine && ['manual', 'done'].includes(st.status) : st.status === s)).map(([n]) => n).join(', ') || '-';
      return [
        'Scout shift summary',
        'Started ' + new Date(shift.startedAt).toLocaleString() + ' · rows ' + shift.startRow + '–' + Math.max(last, shift.startRow) + (extras().length ? ' and earlier rows ' + extras().join(', ') : ''),
        'Events posted: ' + c.posted,
        'Mine by Scout: ' + c.scout + ' (' + list('sent') + ')',
        'Mine manual: ' + c.manual + ' (' + list('manual') + ')',
        'Done by others: ' + c.others,
        'Still open: ' + c.open,
        'My drafts finished (N = Yes): ' + c.finished + ' of ' + c.mineTotal,
        c.held ? 'Claimed but not sent: ' + list('held') : '',
      ].filter(Boolean).join('\n');
    }

    return {
      get shift() { return shift; }, get recipe() { return recipe; }, get recipeSha() { return recipeSha; },
      get log() { return log; }, get problems() { return problems; }, get lastCheck() { return lastCheck; },
      get dock() { return dock; }, get busy() { return busy; }, get lastRow() { return last; },
      counts, summary, check, refreshRecipe,
      start(startRow, me, opts) {
        shift = { startRow, me, startedAt: now(), paused: false, readOnly: !!(opts && opts.readOnly), rows: {} };
        posted = 0; last = 0; save(); say('Shift started at row ' + startRow + ' as ' + me + '.' + (shift.readOnly ? ' Only reading: no row is claimed.' : ''));
        this.resume();
      },
      resume() {
        clearInterval(timer);
        const every = Math.max(0.5, Number(recipe.session.everyMinutes) || 1) * 60000;
        timer = setInterval(check, every);
        clearInterval(askTimer); askTimer = setInterval(listen, 15000);
        check();
      },
      /** Count (and draft) a row from an earlier shift, without moving the start row. Returns an error text or ''. */
      addRow(n) {
        if (!shift) return 'Start your shift first.';
        if (!(Number.isInteger(n) && n >= 2)) return 'Type a row number.';
        if (n >= shift.startRow) return 'Row ' + n + ' is already in this shift (from row ' + shift.startRow + ').';
        if (extras().includes(n)) return 'Row ' + n + ' is already added.';
        shift.extra = [...extras(), n].sort((a, b) => a - b); save(); say('Row ' + n + ' from an earlier shift added.'); onChange(); check();
        return '';
      },
      dropRow(n) { if (!shift) return; shift.extra = extras().filter(x => x !== n); delete shift.rows[n]; if (shift.time2) delete shift.time2[n]; save(); say('Row ' + n + ' is no longer counted.'); onChange(); },
      get adds() { return adds(); }, setAdds(on) { store.set(ADDS, !!on); say(on ? 'Writes events approved in Dock into the sheet.' : 'No longer writes events from Dock.'); onChange(); if (on) listen(); },
      /** Chosen by hand, for monitoring: no name and no "Yes" is written. Dock's switch does not undo it. */
      setReadOnly(on) { if (!shift || !!shift.readOnly === !!on) return; shift.readOnly = !!on; if (!on) { shift.paused = false; shift.byDock = false; } save(); say(on ? 'Only reading from now on: no row is claimed.' : 'Claiming rows again.'); onChange(); check(); },
      pause(on) { if (shift) { shift.paused = on; shift.byDock = false; save(); say(on ? 'Paused: Scout keeps counting but does not claim.' : 'Resumed claiming.'); onChange(); } },
      end() {
        const text = summary();
        clearInterval(askTimer); clearInterval(timer); timer = null; clearTimeout(settleTimer);
        if (shift) { store.set('scout:lastSummary', text); store.remove(key); }
        shift = null; say('Shift ended.'); onChange();
        return text;
      },
      setRecipe(r, sha) {
        const before = Number(recipe.session.everyMinutes);
        recipe = r; recipeSha = sha; store.set('scout:recipe', r); store.set('scout:recipeSha', sha);
        // A new check interval takes effect at once, without stopping the shift.
        if (timer && Number(r.session.everyMinutes) !== before) { clearInterval(timer); timer = setInterval(check, Math.max(0.5, Number(r.session.everyMinutes) || 1) * 60000); }
      },
      listen, stopTimer() { clearInterval(askTimer); clearInterval(timer); timer = null; clearTimeout(settleTimer); },
    };
  }

  const api = { createEngine };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ScoutEngine = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
