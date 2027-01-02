/*
 * Scribe 0.3 - core. Pastes drafts Atanu approved in Dock into the shift doc,
 * in the order he approved them, then leaves a "pasted" mark in the queue so
 * Dock moves the row to History and Scout writes "Yes" in the sheet.
 * The document adapter and the queue are passed in, so this runs in tests too.
 */
(function (root) {
  'use strict';
  /** Only the draft lines go into the doc: label, #row, Title, Description, links. */
  function clean(block) {
    const lines = String(block || '').replace(/\r/g, '').split('\n').filter(l => !/^\s*(```|Notes:)/i.test(l));
    while (lines.length && !lines[0].trim()) lines.shift();
    while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
    return lines.join('\n');
  }
  const shiftLabel = id => {
    const m = /^(\d{4})(\d{2})(\d{2})-(\d{2})(\d{2})$/.exec(id || '');
    if (!m) return id || '';
    const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]));
    return d.toLocaleString('en-GB', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit', hour12: false });
  };

  /**
   * What an uploader's comment means. In the shift docs (Oct–Nov 2026: 2,867 comments) uploaders write "Done" and its
   * typos (dne, ne, dene, donew…), drafters write "Ready", a shift hands over with "Handover"; anything else is a
   * question or note for the drafter. Names after @ are left out (no names leave the doc).
   */
  function markOf(text) {
    const raw = String(text || '').replace(/\s+/g, ' ').trim();
    const t = raw.toLowerCase().replace(/[^a-z0-9@ ]+/g, ' ').replace(/\s+/g, ' ').trim();
    if (!t) return null;
    const w = t.split(' ')[0];
    if (/^(ready|rdy|rerady|redy)$/.test(w)) return null;
    if (/^(done|dne|ne|dene|dnme|dsne|ndone|donew|dobe|doen|uploaded|upload(ed)? done)$/.test(t) || /^(done|dne|uploaded)\b/.test(t)) return { state: 'done' };
    const l = t.replace(/[^a-z]/g, '');
    if (l.length <= 6 && l.includes('n') && (l.includes('d') || l.endsWith('ne'))) return { state: 'done' };     // dnr, edne, Do ne, Domne, dnw, dDone
    if (/^[a-z]{2,4} ?\d{8} ?\d{3,6} ?[a-z]{2}$/.test(t)) return { state: 'done', note: raw };                    // the event's ID (SR-20261117-6472-DO)
    if (/^(merged|extended? (the )?colou?r)/.test(t)) return { state: 'done', note: raw };
    if (/^hand ?over/.test(t)) return { state: 'handover' };
    if (/^(uploading|added to t)/.test(t)) return null;
    const note = raw.replace(/@[\w.-]+( [A-Za-z][\w.-]*)?/g, '').replace(/\s+/g, ' ').trim().slice(0, 140);
    return note ? { state: 'note', note } : null;
  }
  /** Word's highlight on a draft's lines: red wins over yellow; nothing else counts. */
  function colourOf(list) {
    const k = (list || []).map(h => String(h || '').toLowerCase());
    if (k.some(h => /^(red|#ff0000|darkred|#800000)$/.test(h))) return 'red';
    if (k.some(h => /^(yellow|#ffff00|darkyellow|#808000)$/.test(h))) return 'yellow';
    return '';
  }
  /** Which draft a comment sits on: the #row and title in or around the commented lines. */
  function blockOf(c) {
    const ps = c.paras || [], at = c.at || 0, n = c.count || 1;
    const rowIn = i => { const m = /^#\s?(\d+)\b/.exec((ps[i] || '').trim()); return m ? m[1] : null; };
    const isTitle = i => /^Title:/.test((ps[i] || '').trim());
    let row = null, title = '';
    for (let i = at; i < at + n && !row; i++) row = rowIn(i);
    if (!row) for (let i = at + n; i < Math.min(ps.length, at + n + 2) && !row; i++) row = rowIn(i);    // comment on the label line
    if (!row) for (let i = at - 1; i >= Math.max(0, at - 4); i--) { if (/^https?:/.test((ps[i] || '').trim())) break; row = rowIn(i); if (row) break; }
    for (let i = Math.max(0, at - 4); i < Math.min(ps.length, at + n + 3); i++) if (isTitle(i)) { title = ps[i].replace(/^Title:\s*/, '').trim(); if (i >= at - 3) break; }
    return { row, title };
  }

  const bareUrl = u => String(u || '').trim().replace(/^https?:\/\/(www\.)?/i, '').replace(/[?#]?(utm_[^&]*&?)+$/i, '').replace(/\/+$/, '').toLowerCase();
  /**
   * Where a late link goes: the line of the last link of that #row. lines = the text of every paragraph.
   * { at, have } or { reason }. Anything unclear is a reason, never a guess.
   */
  function spotFor(lines, row) {
    const t = lines.map(x => String(x || '').trim()), num = s => (/^#\s?(\d+)\b/.exec(s) || [])[1], heads = t.map((x, i) => num(x) === String(row) ? i : -1).filter(i => i >= 0);
    if (!heads.length) return { reason: 'Row ' + row + ' is not in this document.' };
    if (heads.length > 1) return { reason: 'Row ' + row + ' stands ' + heads.length + ' times in the document. Please paste the link yourself.' };
    const link = s => /^https?:\/\/\S/i.test(s) || s === 'DPA', have = []; let at = -1, desc = false;
    for (let i = heads[0] + 1; i < t.length; i++) {
      const s = t[i]; if (num(s)) break; if (/^Description:/i.test(s)) desc = true;
      if (link(s)) { at = i; have.push(...s.split(/\s+/).map(bareUrl)); } else if (at >= 0 && s) break; else if (desc && /^(Title|Update No|Previous Title):/i.test(s)) break;
    }
    return at < 0 ? { reason: 'No link was found under row ' + row + '. Please paste it yourself.' } : { at, have };
  }

  function createScribe({ doc, queue, now = () => Date.now(), onChange = () => {} }) {
    let running = false, readOnly = false, shift = null, busy = false, lastCheck = 0, problem = '';
    let waiting = 0, live = '';
    const log = [];
    const say = (text, kind = 'info') => { log.unshift({ at: now(), text, kind }); if (log.length > 200) log.length = 200; };

    async function shifts() {
      const q = queue(); if (!q) return { error: 'Add the GitHub key first.' };
      const r = await q.list('approved');
      if (r.error) return { error: r.error };
      // The shift running in Dock comes first, also before its first draft is approved.
      const set = new Set(r.items.filter(x => x.type === 'dir').map(x => x.name)), d = await q.read('status/dock.json');
      live = d.found && d.data && /^\d{8}-\d{4}$/.test(d.data.shift || '') && now() - Date.parse(d.data.at) < 20 * 60000 ? d.data.shift : '';
      if (live) set.add(live);
      return { list: [...set].sort().reverse(), live };
    }

    // A sign of life for Dock's pre-shift check: status/scribe.json, at most every 5 minutes
    // (and at once when pasting starts, pauses or ends). No names: only times, the shift and the doc name.
    let lastBeat = 0, beatSha = null;
    async function beat(force) {
      const q = queue(); if (!q) return;
      if (!force && now() - lastBeat < 5 * 60000) return;
      lastBeat = now();
      try {
        if (beatSha === null) { const r = await q.read('status/scribe.json'); beatSha = r.found ? r.sha : undefined; }
        const data = { v: 1, at: new Date(now()).toISOString(), running, readOnly, links: !!doc.putLinks, shift: shift || null, waiting, doc: doc.name() };
        let r = await q.save('status/scribe.json', data, beatSha, 'Scribe: alive');
        if (r.error) { const c = await q.read('status/scribe.json'); beatSha = c.found ? c.sha : undefined; r = await q.save('status/scribe.json', data, beatSha, 'Scribe: alive'); }
        if (!r.error) beatSha = r.sha || beatSha;
      } catch { /* a missed heartbeat is harmless */ }
    }

    // The uploader's comments on the rows Scribe pasted → status/uploads.json for Dock (done, handover, or a question).
    let lastMarks = '', marksAt = 0, marksSha = null;
    // Every numbered draft in the document, for the handover report: [first seen in the doc, uploaded at, colour, state, title], times in seconds. No names.
    let all = null, allFor = '', gone = {};   // gone: drafts that were in the document and were deleted from it, as they last were, with the time
    const secs = t => Math.round(t / 1000);
    function whole(list, hs) {
      const first = !all || allFor !== doc.name(); if (first) { all = {}; gone = {}; allFor = doc.name(); }   // one document, one table: picking another shift keeps its times
      const here = new Set();
      for (const h of hs) { if (!h.row) continue; here.add(h.row); if (gone[h.row]) { if (!all[h.row]) all[h.row] = gone[h.row].slice(0, 5); delete gone[h.row]; } const x = all[h.row] = all[h.row] || [first ? 0 : secs(now()), 0, '', '']; x[2] = h.colour === 'red' ? 'r' : h.colour === 'yellow' ? 'y' : ''; x[3] = ''; x[4] = String(h.title || '').slice(0, 180) || x[4] || ''; }
      if (here.size || Object.keys(all).length < 2) for (const n of Object.keys(all)) if (!here.has(n)) { const x = all[n]; gone[n] = [x[0], x[1], x[2], x[3], x[4] || '', secs(now())]; delete all[n]; }   // nothing at all readable is a failed reading, not an empty document
      const rank = { handover: 1, done: 2 };
      for (const c of list) {
        const m = markOf(c.text), b = blockOf(c), x = b.row && all[b.row]; if (!m || !x || !rank[m.state]) continue;
        if (m.state === 'done') { const at = c.at0 ? secs(c.at0) : 0; x[1] = at ? (x[1] > 1 ? Math.min(x[1], at) : at) : x[1] || (first ? 1 : secs(now())); }
        if (!x[3] || rank[m.state] > rank[x[3]]) x[3] = m.state;
      }
      return all;
    }
    /** The whole document, whoever pasted the drafts. */
    function totals() {
      const v = Object.entries(all && allFor === doc.name() ? all : {}), red = v.filter(([, x]) => x[2] === 'r'), up = v.filter(([, x]) => x[2] !== 'r' && x[1]), hold = v.filter(([, x]) => x[2] !== 'r' && !x[1] && (x[2] === 'y' || x[3] === 'handover'));
      return { all: v.length, up: up.length, red: red.length, hold: hold.length, rows: v.map(([row, x]) => ({ row, state: x[2] === 'r' ? 'not required' : x[1] ? 'uploaded' : x[2] === 'y' || x[3] === 'handover' ? 'on hold' : 'waiting' })) };
    }
    async function watchUploads(force) {
      if (!shift || !doc.comments || (!force && now() - marksAt < 60000)) return;
      marksAt = now();
      const list = await doc.comments();
      if (!list) return;                                   // this Word cannot read comments
      const info = await doc.pastedInfo();
      const rows = {}, rank = { note: 1, handover: 2, hold: 3, done: 4, notneeded: 5 };   // red means not uploaded, even with a "done" comment (dealt with)
      for (const c of list) {
        const m = markOf(c.text); if (!m) continue;
        const b = blockOf(c);
        const mine = Object.entries(info).filter(([, x]) => x.shift === shift && ((b.row && String(x.row) === b.row) || (!b.row && b.title && x.title === b.title)));
        const pick = mine.length > 1 && b.title ? mine.filter(([, x]) => x.title === b.title) : mine;
        for (const [name, x] of (pick.length ? pick : mine)) {
          const cur = rows[name];
          if (!cur || rank[m.state] > rank[cur.state]) rows[name] = { row: x.row || null, state: m.state, note: (m.state === 'note' ? m.note : (cur && cur.note) || m.note) || '', at: new Date(now()).toISOString() };
          else if (m.state === 'note' && !cur.note) cur.note = m.note;
        }
      }
      // Highlight colours set by the uploader: yellow = on hold / handover, red = not required.
      let hs = [];
      if (doc.highlights) {
        hs = await doc.highlights().catch(() => []) || [];
        for (const h of hs || []) {
          if (!h.colour) continue;
          const st = h.colour === 'red' ? 'notneeded' : 'hold';
          const mine = Object.entries(info).filter(([, x]) => x.shift === shift && String(x.row) === h.row);
          const pick = mine.length > 1 && h.title ? mine.filter(([, x]) => x.title === h.title) : mine;
          for (const [name, x] of (pick.length ? pick : mine)) {
            const cur = rows[name];
            if (!cur || rank[st] > rank[cur.state]) rows[name] = { row: x.row || null, state: st, note: (cur && cur.note) || '', at: new Date(now()).toISOString() };
          }
        }
      }
      const q = queue(); if (!q) return;
      if (marksSha === null) {
        const r = await q.read('status/uploads.json'); marksSha = r.found ? r.sha : undefined;
        if (r.found && r.data && r.data.all && (r.data.doc ? r.data.doc === doc.name() : r.data.shift === shift)) { all = r.data.all; gone = r.data.gone || {}; allFor = doc.name(); }     // Scribe was reopened: keep the times it had
      }
      const table = whole(list, hs);
      const key = JSON.stringify([shift, Object.entries(rows).map(([k, v]) => [k, v.state, v.note]).sort(), table, Object.keys(gone)]);
      if (key === lastMarks) return;
      const data = { v: 1, shift, at: new Date(now()).toISOString(), doc: doc.name(), rows, all: table, gone };
      let r = await q.save('status/uploads.json', data, marksSha, 'Scribe: uploader marks');
      if (r.error) { const c = await q.read('status/uploads.json'); marksSha = c.found ? c.sha : undefined; r = await q.save('status/uploads.json', data, marksSha, 'Scribe: uploader marks'); }
      if (!r.error) {
        marksSha = r.sha || marksSha; lastMarks = key;
        const n = Object.values(rows), c = s => n.filter(x => x.state === s).length, a = c('note'), T = totals();
        say('In this document: ' + T.all + ' draft' + (T.all === 1 ? '' : 's') + ', ' + T.up + ' uploaded' + (T.hold ? ', ' + T.hold + ' on hold' : '') + (T.red ? ', ' + T.red + ' not required' : '') + (a ? ', ' + a + ' question' + (a > 1 ? 's' : '') + ' for you' : '') + '.', a ? 'problem' : 'info');
      }
      return rows;
    }

    /**
     * Late links you approved in Dock for a draft that stands in the document: addrows/<time>-d-<id>.json. Each goes right under the last link
     * of that row, also in "Only read", because you approved this one link. Nothing else is touched. Asked twice it changes nothing: the link is there.
     */
    async function lateLinks(q) {
      if (!doc.putLinks) return 0;
      const l = await q.list('addrows'); if (l.error) return 0;
      const names = new Set(l.items.map(x => x.name)); let n = 0;
      for (const f of [...names].sort()) {
        const m = /^(\d{13})-d-\w+\.json$/.exec(f); if (!m || !running || names.has(f.replace('.json', '-done.json'))) continue;
        let out;
        if (now() - Number(m[1]) > 10 * 60000) out = { ok: false, reason: 'late' };
        else {
          const r = await q.read('addrows/' + f); if (r.error || !r.found) continue;
          const d = r.data || {}, links = (Array.isArray(d.links) ? d.links : []).map(u => String(u).trim()).filter(u => /^https?:\/\/\S+$/i.test(u)).slice(0, 8), x = allFor === doc.name() && all && all[d.row];
          if (d.shift && d.shift !== shift) continue;                                     // another document of yours has that shift
          if (!(Number.isInteger(d.row) && d.row > 0) || !links.length) out = { ok: false, reason: 'Something is missing in this link.' };
          else if (x && x[1]) out = { ok: false, reason: 'The draft of row ' + d.row + ' is uploaded already, so this link is an update.' };
          else if (x && x[2] === 'r') out = { ok: false, reason: 'Row ' + d.row + ' is marked red in the document: not required.' };
          else try { out = await doc.putLinks(String(d.row), links); } catch (e) { out = { ok: false, reason: 'Word: ' + String(e && e.message || e).slice(0, 160) }; }
          out.row = d.row || 0;
        }
        const c = await q.create('addrows/' + f.replace('.json', '-done.json'), { v: 1, ...out, at: new Date(now()).toISOString() }, 'Scribe: ' + (out.ok ? 'link in row ' + out.row : 'link not added'));
        if (c.error) continue; n++;
        say(out.ok ? (out.added ? 'New link put under row ' + out.row + ', green.' : 'Row ' + out.row + ' has this link already.') : 'Link not added: ' + (out.reason === 'late' ? 'it came too late.' : out.reason), out.ok ? 'pasted' : 'problem');
      }
      return n;
    }

    async function check() {
      if (!running || !shift || busy) return;
      busy = true;
      try {
        const q = queue(); if (!q) { problem = 'No GitHub key.'; return; }
        await lateLinks(q);
        const a = await q.list('approved/' + shift);
        if (a.error) { problem = 'Queue: ' + a.error; return; }
        const p = await q.list('pasted/' + shift);
        if (p.error) { problem = 'Queue: ' + p.error; return; }
        const done = new Set([...p.items.map(x => x.name), ...(await doc.pastedNames())]);
        const todo = a.items.filter(x => x.name.endsWith('.json') && !done.has(x.name)).map(x => x.name).sort();
        waiting = todo.length;
        for (const name of todo) {
          if (!running || readOnly) break;                // reading only: nothing is written into the document, approved drafts wait
          const r = await q.read('approved/' + shift + '/' + name);
          if (r.error || !r.found) { problem = 'Could not read ' + name + ': ' + (r.error || 'missing'); break; }
          const d = r.data || {};
          const text = clean(d.block);
          if (!text) { say('Skipped an empty draft (' + name + ').', 'problem'); continue; }
          await doc.append(text);                       // 1. into the document
          await doc.remember(name, { row: d.row, label: d.label, title: (text.match(/^(?:Title|Previous Title):\s*(.*)$/m) || [])[1] || '', at: now(), shift }); // 2. remembered inside the doc
          const m = await q.create('pasted/' + shift + '/' + name, { v: 1, row: d.row || null, book: d.book || null, label: d.label || 'Normal', pastedAt: new Date(now()).toISOString(), doc: doc.name() }, 'Scribe: pasted row ' + (d.row || 'manual'));
          if (m.error) say('Pasted row ' + (d.row || '') + ', but the queue mark failed (' + m.error + '). It will be marked on the next check.', 'problem');
          else say('Pasted row ' + (d.row || 'manual') + (d.label && !/^normal$/i.test(d.label) ? ' (' + d.label + ')' : '') + '.', 'pasted');
          waiting = Math.max(0, waiting - 1);
          onChange();
        }
        // Marks that failed earlier: the doc remembers the paste, the queue does not yet.
        const mine = await doc.pastedNames();
        for (const name of mine) {
          if (p.items.some(x => x.name === name) || !a.items.some(x => x.name === name)) continue;
          const info = (await doc.pastedInfo())[name] || {};
          const r = await q.read('approved/' + shift + '/' + name);
          const d = (r && r.data) || {};
          await q.create('pasted/' + shift + '/' + name, { v: 1, row: d.row || info.row || null, book: d.book || null, label: d.label || info.label || 'Normal', pastedAt: new Date(info.at || now()).toISOString(), doc: doc.name() }, 'Scribe: pasted mark');
        }
        problem = '';
      } catch (e) {
        problem = 'Paste failed: ' + (e && e.message || e) + '. Trying again shortly.';
        say(problem, 'problem');
      } finally {
        busy = false; lastCheck = now(); onChange();
        beat(false);
        watchUploads(false).then(() => onChange()).catch(() => {});
      }
    }

    return {
      shifts, check, clean, watchUploads, totals,
      start(id, opts) { setTimeout(() => beat(true), 0); shift = id; running = true; readOnly = !!(opts && opts.readOnly); say(readOnly ? 'Only reading this document for the shift of ' + shiftLabel(id) + '. No draft is pasted.' : 'Pasting drafts from the shift of ' + shiftLabel(id) + ' into this document.'); onChange(); return check(); },
      /** Switch between pasting and only reading without stopping. */
      setReadOnly(on) { if (!running || readOnly === !!on) return; readOnly = !!on; setTimeout(() => beat(true), 0); say(readOnly ? 'Only reading from now on. Approved drafts wait.' : 'Pasting again.'); onChange(); return check(); },
      stop() { running = false; setTimeout(() => beat(true), 0); say('Stopped. Nothing more is pasted until you start again.'); onChange(); },
      end() { setTimeout(() => beat(true), 0); running = false; const was = shift; shift = null; waiting = 0; problem = ''; log.length = 0; if (was) say('Shift of ' + shiftLabel(was) + ' ended. Pick the next shift when it starts.'); onChange(); },
      get running() { return running; }, get readOnly() { return readOnly; }, get shift() { return shift; }, get log() { return log; },
      get waiting() { return waiting; }, get problem() { return problem; }, get lastCheck() { return lastCheck; },
    };
  }

  const api = { createScribe, spotFor, bareUrl, clean, shiftLabel, markOf, blockOf, colourOf };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ScribeCore = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
