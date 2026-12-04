/*
 * Scribe 0.1 - core. Pastes drafts Atanu approved in Dock into the shift doc,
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

  function createScribe({ doc, queue, now = () => Date.now(), onChange = () => {} }) {
    let running = false, shift = null, busy = false, lastCheck = 0, problem = '';
    let waiting = 0;
    const log = [];
    const say = (text, kind = 'info') => { log.unshift({ at: now(), text, kind }); if (log.length > 200) log.length = 200; };

    async function shifts() {
      const q = queue(); if (!q) return { error: 'Add the GitHub key first.' };
      const r = await q.list('approved');
      if (r.error) return { error: r.error };
      return { list: r.items.filter(x => x.type === 'dir').map(x => x.name).sort().reverse() };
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
        const data = { v: 1, at: new Date(now()).toISOString(), running, shift: shift || null, waiting, doc: doc.name() };
        let r = await q.save('status/scribe.json', data, beatSha, 'Scribe: alive');
        if (r.error) { const c = await q.read('status/scribe.json'); beatSha = c.found ? c.sha : undefined; r = await q.save('status/scribe.json', data, beatSha, 'Scribe: alive'); }
        if (!r.error) beatSha = r.sha || beatSha;
      } catch { /* a missed heartbeat is harmless */ }
    }

    async function check() {
      if (!running || !shift || busy) return;
      busy = true;
      try {
        const q = queue(); if (!q) { problem = 'No GitHub key.'; return; }
        const a = await q.list('approved/' + shift);
        if (a.error) { problem = 'Queue: ' + a.error; return; }
        const p = await q.list('pasted/' + shift);
        if (p.error) { problem = 'Queue: ' + p.error; return; }
        const done = new Set([...p.items.map(x => x.name), ...(await doc.pastedNames())]);
        const todo = a.items.filter(x => x.name.endsWith('.json') && !done.has(x.name)).map(x => x.name).sort();
        waiting = todo.length;
        for (const name of todo) {
          if (!running) break;
          const r = await q.read('approved/' + shift + '/' + name);
          if (r.error || !r.found) { problem = 'Could not read ' + name + ': ' + (r.error || 'missing'); break; }
          const d = r.data || {};
          const text = clean(d.block);
          if (!text) { say('Skipped an empty draft (' + name + ').', 'problem'); continue; }
          await doc.append(text);                       // 1. into the document
          await doc.remember(name, { row: d.row, label: d.label, title: (text.match(/^Title:\s*(.*)$/m) || [])[1] || '', at: now(), shift }); // 2. remembered inside the doc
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
      }
    }

    return {
      shifts, check, clean,
      start(id) { setTimeout(() => beat(true), 0); shift = id; running = true; say('Pasting drafts from the shift of ' + shiftLabel(id) + ' into this document.'); onChange(); return check(); },
      stop() { running = false; setTimeout(() => beat(true), 0); say('Stopped. Nothing more is pasted until you start again.'); onChange(); },
      end() { setTimeout(() => beat(true), 0); running = false; const was = shift; shift = null; waiting = 0; problem = ''; log.length = 0; if (was) say('Shift of ' + shiftLabel(was) + ' ended. Pick the next shift when it starts.'); onChange(); },
      get running() { return running; }, get shift() { return shift; }, get log() { return log; },
      get waiting() { return waiting; }, get problem() { return problem; }, get lastCheck() { return lastCheck; },
    };
  }

  const api = { createScribe, clean, shiftLabel };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ScribeCore = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
