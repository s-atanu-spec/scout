/* Scribe 0.1 - Word pane. Talks to Word (append at the end) and to the GitHub queue. */
(function () {
  'use strict';
  const VERSION = '0.5.9';
  const Q = window.ScoutQueue, C = window.ScribeCore;
  const $ = id => document.getElementById(id);
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  let ls = null; try { localStorage.setItem('scribe:t', '1'); localStorage.removeItem('scribe:t'); ls = localStorage; } catch { ls = null; }
  const mem = {};
  const store = { get: k => { try { const v = ls ? ls.getItem(k) : mem[k]; return v ? JSON.parse(v) : null; } catch { return null; } }, set: (k, v) => { const t = JSON.stringify(v); if (ls) ls.setItem(k, t); else mem[k] = t; } };
  let conn = store.get('scribe:conn') || store.get('scout:conn') || { repo: 's-atanu-spec/scout-queue', token: '' };
  // Word add-ins cannot show confirm() boxes (they silently say "no"). Ask in the button instead:
// the first click arms it for 5 seconds, the second click does it. Kept outside the button, so a redraw
// of the panel in between does not lose it.
let armedAct = '', armedAt = 0;
const armed = (btn, text) => {
  const act = btn.dataset.act;
  if (armedAct === act && Date.now() - armedAt < 5000) { armedAct = ''; return true; }
  armedAct = act; armedAt = Date.now();
  const old = btn.textContent; btn.textContent = text; btn.classList.add('armed');
  setTimeout(() => { if (btn.isConnected && btn.classList.contains('armed')) { btn.textContent = old; btn.classList.remove('armed'); } }, 5000);
  return false;
};
  let queueObj = null, editConn = !conn.token, shifts = [], scribe = null, timer = null, listTab = null;
  // Shift ids are the UTC start time: 20261204-0840 → 4 Dec 08:40 UTC.
  const shiftStart = id => { const m = /^(\d{4})(\d{2})(\d{2})-(\d{2})(\d{2})$/.exec(id || ''); return m ? Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]) : 0; };
  const queue = () => (conn.token ? (queueObj = queueObj || Q.createQueue(conn)) : null);
  function toast(t) { const el = $('toast'); el.textContent = t; el.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => { el.hidden = true; }, 3000); }

  // ---- Word document adapter -------------------------------------------
  const settings = () => Office.context.document.settings;
  const docAdapter = {
    name() { const u = Office.context.document.url || ''; return decodeURIComponent(u.split('/').pop().split('?')[0] || 'this document'); },
    async pastedNames() { return Object.keys(settings().get('scribe:pasted') || {}); },
    async pastedInfo() { return settings().get('scribe:pasted') || {}; },
    /**
     * Every comment with the lines around it (WordApi 1.4: Word on the web and current Word). Only the text is read;
     * authors stay in Word. Returns null when this Word cannot read comments.
     */
    async comments() {
      if (!Office.context.requirements.isSetSupported('WordApi', '1.4')) return null;
      return Word.run(async ctx => {
        const cs = ctx.document.body.getComments();
        cs.load('items/content,items/creationDate');
        await ctx.sync();
        const got = cs.items.map(c => {
          const ps = c.getRange().paragraphs; ps.load('items/text');
          const first = ps.getFirst(), last = ps.getLast();
          const before = [], after = [];
          let p = first; for (let i = 0; i < 4; i++) { p = p.getPreviousOrNullObject(); p.load('text'); before.unshift(p); }
          p = last; for (let i = 0; i < 2; i++) { p = p.getNextOrNullObject(); p.load('text'); after.push(p); }
          c.replies.load('items/content,items/creationDate');
          return { c, ps, before, after };
        });
        await ctx.sync();
        const out = [];
        for (const g of got) {
          const b = g.before.map(x => x.isNullObject ? '' : x.text), mid = g.ps.items.map(x => x.text), a = g.after.map(x => x.isNullObject ? '' : x.text);
          const ctxt = { paras: [...b, ...mid, ...a], at: b.length, count: Math.max(1, mid.length) };
          const when = c => { const t = c.creationDate ? new Date(c.creationDate).getTime() : 0; return t > 0 ? t : 0; };
          out.push({ text: g.c.content, at0: when(g.c), ...ctxt });
          for (const r of (g.c.replies && g.c.replies.items) || []) out.push({ text: r.content, at0: when(r), ...ctxt });
        }
        return out;
      });
    },
    /** Highlight colour of each draft's #row, Title and Description lines (yellow = on hold / handover, red = not required). */
    async highlights() {
      return Word.run(async ctx => {
        const ps = ctx.document.body.paragraphs; ps.load('items/text,items/font/highlightColor');
        await ctx.sync();
        const out = []; let cur = null;
        for (const p of ps.items) {
          const t = (p.text || '').trim(), h = p.font.highlightColor || '';
          const m = /^#\s?(\d+)\b/.exec(t);
          if (m) { cur = { row: m[1], title: '', colours: [h] }; out.push(cur); continue; }
          if (!cur) continue;
          if (/^(Previous |Updated? )?Title:/i.test(t)) { cur.title = cur.title || t.replace(/^.*?Title:\s*/i, ''); cur.colours.push(h); }
          else if (/^Description:/.test(t)) cur.colours.push(h);
        }
        return out.map(x => ({ row: x.row, title: x.title, colour: ScribeCore.colourOf(x.colours) }));
      });
    },
    /** One new line for each link, right under the last link of that #row, green. Read back before it counts as done. */
    async putLinks(row, links) {
      return Word.run(async ctx => {
        const read = async () => { const ps = ctx.document.body.paragraphs; ps.load('items/text'); await ctx.sync(); return ps.items; };
        const items = await read(), s = C.spotFor(items.map(p => p.text), row); if (s.reason) return { ok: false, reason: s.reason };
        const L = links.filter((u, i) => !s.have.includes(C.bareUrl(u)) && links.indexOf(u) === i); if (!L.length) return { ok: true, added: 0 };
        let p = items[s.at];
        for (const u of L) { p = p.insertParagraph(u, 'After'); p.font.bold = true; p.spaceAfter = 0; p.spaceBefore = 0; p.font.highlightColor = '#00FF00'; }
        await ctx.sync();
        try { let k = items[s.at]; for (const u of L) { k = k.getNext(); const r = k.getRange('Content'); r.hyperlink = u; r.font.bold = true; r.font.highlightColor = '#00FF00'; } await ctx.sync(); } catch { /* the address stands there as text */ }
        const z = C.spotFor((await read()).map(x => x.text), row); return !z.reason && L.every(u => z.have.includes(C.bareUrl(u))) ? { ok: true, added: L.length } : { ok: false, reason: 'Row ' + row + ' does not show the link. Please look at it.' };
      });
    },
    async remember(name, info) {
      const all = settings().get('scribe:pasted') || {}; all[name] = info; settings().set('scribe:pasted', all);
      await new Promise(res => settings().saveAsync(() => res()));
    },
    /**
     * Paste one draft in the shift doc's own format:
     * label (bold, red highlight) · #row (bold) · TASK (future events) · "Title:" bold + title · blank line ·
     * "Description:" bold + text · "DPA" and/or links right under it · "Suggested Category:", "Suggested Level:", "Location:" and "WKT:" only when the draft
     * has them (each after a blank line; none in the update format) · one blank line before the next draft.
     */
    async append(text) {
      const lines = text.split('\n').map(l => l.trim());
      const label = lines[0] && !/^(#\d|TASK$|Title:|Description:|https?:|Update No:|Previous Title:|DPA$|Location:|WKT:|(?:Suggested )?(?:[Cc]ategory|[Tt]ype|[Ll]evel):)/.test(lines[0]) ? lines[0] : '';
      const row = lines.find(l => /^#\d+/.test(l)) || '';
      const title = (lines.find(l => /^Title:/.test(l)) || '').replace(/^Title:\s*/, '');
      // The description may run over several lines: everything up to the links, Location, WKT or another field.
      const d0 = lines.findIndex(l => /^Description:/.test(l));
      let d1 = d0 + 1;
      while (d0 >= 0 && d1 < lines.length && !/^(https?:\/\/|DPA$|Location:|WKT:|(?:Suggested )?(?:[Cc]ategory|[Tt]ype|[Ll]evel):|Title:|Update No:|Previous Title:|Updated? Title:|#\d+$)/.test(lines[d1])) d1++;
      while (d1 > d0 + 1 && !lines[d1 - 1]) d1--;
      const desc = d0 < 0 ? '' : lines[d0].replace(/^Description:\s*/, '');
      const more = d0 < 0 ? [] : lines.slice(d0 + 1, d1);
      const links = lines.filter(l => /^https?:\/\/\S+$/.test(l) || l === 'DPA');
      const extra = k => (lines.find(l => l.startsWith(k + ':')) || '').slice(k.length + 1).trim();
      const any = (...n) => n.map(extra).find(Boolean) || '';
      const location = extra('Location'), wkt = extra('WKT'), type = any('Suggested Category', 'Suggested category', 'Category', 'Suggested type', 'Suggested Type', 'Type'), level = any('Suggested Level', 'Suggested level', 'Level');
      await Word.run(async ctx => {
        const body = ctx.document.body;
        const last = body.paragraphs.getLastOrNullObject();
        last.load('text');
        await ctx.sync();
        const plain = p => { try { p.styleBuiltIn = Word.BuiltInStyleName.normal; } catch { /* older Word */ } p.font.bold = false; p.font.highlightColor = null; p.spaceAfter = 0; p.spaceBefore = 0; return p; };
        const para = t => plain(body.insertParagraph(t, 'End'));
        const labelled = (name, rest) => {
          const p = para(name);
          p.font.bold = true;
          if (rest) { const r = p.getRange('End').insertText(' ' + rest, 'After'); r.font.bold = false; r.font.highlightColor = null; }
          return p;
        };
        if (!last.isNullObject && last.text.trim()) para('');
        if (label) { const p = para(label); p.font.bold = true; p.font.highlightColor = '#FF0000'; }
        if (row) { const p = para(row); p.font.bold = true; }
        if (lines.includes('TASK')) { const p = para('TASK'); p.font.bold = true; }   // future event (purple row)
        const upd = lines.filter(l => /^(Update No|Previous Title|Updated? Title):/.test(l));
        if (upd.length) {
          // House update format: no blank lines.
          for (const l of upd) { const m = /^([^:]+:)\s*(.*)$/.exec(l); labelled(m[1], m[2]); }
          labelled('Description:', desc);
          for (const l of more) para(l);
          for (const url of links) { const p = para(url); if (/^https?:/.test(url)) try { p.getRange('Content').hyperlink = url; } catch { /* plain text is fine */ } }
          if (type) labelled('Suggested Category:', type);
          if (level) labelled('Suggested Level:', level);
          if (location) labelled('Location:', location);
          if (wkt) labelled('WKT:', wkt);
          await ctx.sync();
          return;
        }
        labelled('Title:', title);
        para('');
        labelled('Description:', desc);
        for (const l of more) para(l);
        for (const url of links) {
          const p = para(url);
          if (/^https?:/.test(url)) try { p.getRange('Content').hyperlink = url; } catch { /* plain text is fine */ }
        }
        if (type || level) { para(''); if (type) labelled('Suggested Category:', type); if (level) labelled('Suggested Level:', level); }
        if (location) { para(''); labelled('Location:', location); }
        if (wkt) { para(''); labelled('WKT:', wkt); }
        await ctx.sync();
      });
    },
  };

  // ---- view ------------------------------------------------------------
  function render() {
    const s = scribe;
    const st = $('status');
    if (s && s.problem) { st.className = 'pill bad'; st.textContent = '● Problem'; }
    else if (s && s.running) { st.className = 'pill on'; st.textContent = s.readOnly ? '● Only reading' : '● Pasting'; }
    else { st.className = 'pill'; st.textContent = 'Stopped'; }
    const info = s ? (settings().get('scribe:pasted') || {}) : {};
    const pastedHere = Object.entries(info).sort((a, b) => (b[1].at || 0) - (a[1].at || 0));
    const cur = s && s.shift;
    const inCur = x => cur && (x.shift === cur || (!x.shift && x.at >= shiftStart(cur)));   // older pastes carry no shift: use the time
    const thisShift = pastedHere.filter(([, x]) => inCur(x));
    const earlier = pastedHere.filter(([, x]) => !inCur(x));
    let h = '';
    if (s && s.problem) h += '<section class="card problem"><b>' + esc(s.problem) + '</b></section>';
    h += '<section class="card"><div class="small muted">This document</div><div class="docname">' + esc(docAdapter.name()) + '</div>' +
      '<div class="stat2"><div style="background:#eef7f0"><b style="color:#1a7f37">' + (cur ? thisShift.length : pastedHere.length) + '</b><span class="small muted">' + (cur ? 'Pasted by Scribe' : 'Pasted here') + '</span></div><div style="background:#eef3fc"><b style="color:#2457c5">' + (s ? s.waiting : 0) + '</b><span class="small muted">Approved, coming</span></div></div>';
    { const T = s && s.totals(); if (T && T.all) h += '<div class="small" style="margin:8px 0"><b>Whole document, everyone: ' + T.all + ' draft' + (T.all === 1 ? '' : 's') + ', ' + T.up + ' uploaded' + (T.hold ? ', ' + T.hold + ' on hold' : '') + (T.red ? ', ' + T.red + ' not required' : '') + '</b><br><span class="muted">' + T.rows.map(r => '#' + esc(r.row) + ' ' + r.state).join(' · ') + '</span></div>'; }
    if (!conn.token) h += '<p class="small">Add the GitHub key below first.</p>';
    else if (s && s.running) {
      const newer = shifts.find(x => x > s.shift);
      if (newer) h += '<div class="newer"><b>This document is set to an older shift. Newer one: ' + esc(C.shiftLabel(shifts[0])) + '.</b><br><span class="small">If that is the shift you are working now, open its document, then switch there.</span><div class="row" style="margin-top:8px"><button class="primary grow" data-act="switch" data-id="' + esc(shifts[0]) + '">Switch this document to it</button></div></div>';
      if (s.readOnly) h += (s.waiting ? '<div class="newer"><b>' + s.waiting + (s.waiting === 1 ? ' approved draft waits.' : ' approved drafts wait.') + '</b><br><span class="small">Scribe only reads now. Press Start pasting to put ' + (s.waiting === 1 ? 'it' : 'them') + ' into this document.</span></div>' : '') +
        '<p class="small muted">Only reading for the shift of <b>' + esc(C.shiftLabel(s.shift)) + '</b>. Dock gets the drafts, the upload times, colours and questions of this document. No draft is pasted. Only a late link you approve in Dock is put under its row, in green.</p>' +
        '<div class="row"><button class="grow" data-act="now">↻ Check now</button><button class="grow" data-act="paste">Start pasting</button></div>' +
        '<div class="row" style="margin-top:6px"><button class="grow" data-act="end">End shift in Scribe</button></div>';
      else h += '<p class="small muted">Pasting drafts from the shift of <b>' + esc(C.shiftLabel(s.shift)) + '</b>. Each approved draft goes to the end of this document, one blank line apart, in the order you approved them. Checks every 20 seconds.</p>' +
        '<div class="row"><button class="primary grow" data-act="now">↻ Check now</button><button data-act="readonly">Only read</button><button class="danger" data-act="stop">❚❚ Pause</button></div>' +
        '<div class="row" style="margin-top:6px"><button class="grow" data-act="end">End shift in Scribe</button></div>';
    } else {
      h += '<label class="field">Shift (from Dock)<select id="shiftSel">' + (shifts.length ? shifts.map(x => '<option value="' + esc(x) + '">' + esc(C.shiftLabel(x)) + (x === shifts[0] ? ' · newest' : '') + '</option>').join('') : '<option value="">No approved drafts yet</option>') + '</select></label>' +
        '<div class="row"><button class="primary big grow" data-act="start"' + (shifts.length ? '' : ' disabled') + '>Start pasting into this document</button></div>' +
        '<div class="row" style="margin-top:6px"><button class="grow" data-act="startread"' + (shifts.length ? '' : ' disabled') + '>Only read, for monitoring</button><button data-act="refresh" title="Look for shifts again">↻</button></div>' +
        (shifts.length ? '' : '<p class="small">Both buttons are grey until there is a shift. Start the shift in Dock, then press ↻.</p>') +
        (s && s.shift ? '<div class="row" style="margin-top:6px"><button class="grow" data-act="end">End shift in Scribe</button></div>' : '') +
        '<p class="small muted">Open the shift\'s own document first. Scribe adds drafts at the end, and a late link you approve right under the last link of its row. It never changes what is already there.</p>';
    }
    h += '</section>';
    const item = ([, x]) => '<div class="item"><span class="dot" style="background:#1a7f37"></span><span class="num">' + esc(x.row || '–') + '</span><div class="grow small" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + esc(x.title || '') + '</div><span class="small faint" style="white-space:nowrap">' + new Date(x.at).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', hour12: false }) + '</span></div>';
    const tab = cur ? (listTab || 'now') : 'earlier';
    h += '<section class="card"><div class="row"><h2 class="grow">Pasted</h2>' + (cur ? '<div class="tabs2"><button data-act="ptab" data-v="now" class="' + (tab === 'now' ? 'on' : '') + '">This shift ' + thisShift.length + '</button><button data-act="ptab" data-v="earlier" class="' + (tab === 'earlier' ? 'on' : '') + '">Earlier ' + earlier.length + '</button></div>' : '') + '</div><div class="list">';
    if (tab === 'now') h += thisShift.length ? thisShift.map(item).join('') : '<div class="item small muted">Nothing pasted in this shift yet.</div>';
    else {
      // Earlier pastes in this document, grouped by shift (older Scribe versions did not record the shift: grouped by day).
      const groups = new Map();
      for (const e of earlier) { const k = e[1].shift ? C.shiftLabel(e[1].shift) : new Date(e[1].at).toLocaleDateString([], { day: 'numeric', month: 'short' }); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(e); }
      if (groups.size) h += '<div class="row" style="justify-content:flex-end;margin:4px 0"><button class="link small" data-act="clearlist">Clear this list</button></div>';
      h += groups.size ? [...groups].slice(0, 8).map(([k, list]) => '<div class="grp small muted">Shift of ' + esc(k) + ' · ' + list.length + '</div>' + list.slice(0, 30).map(item).join('')).join('') : '<div class="item small muted">Nothing from earlier shifts.</div>';
    }
    h += '</div></section>';
    const locked = conn.token && !editConn;
    // Connected: one quiet line (open it to change the key). Not connected: the form, open.
    h += '<details class="fold"' + (locked ? '' : ' open') + '><summary><span class="n">⚙</span><span class="t"><b>Queue connection</b><span>' + (locked ? '<span style="color:var(--sent)">●</span> Connected · ' + esc(conn.repo) : 'Add the GitHub key to start') + '</span></span></summary><div class="body">' +
      '<label class="field">Queue repo<input id="repo" value="' + esc(conn.repo) + '"' + (locked ? ' disabled' : '') + '></label>' +
      '<label class="field">GitHub key<input id="token" type="password" autocomplete="off"' + (locked ? ' disabled value="••••••••••••••••"' : ' placeholder="github_pat_… (Contents: read and write)"') + '></label>' +
      (locked ? '<div class="row"><button class="link" data-act="edit">Change key</button></div>' : '<div class="row"><button class="primary" data-act="save">Save</button></div>') + '</div></details>';
    if (s && s.log.length) h += '<section class="card"><h2>Log</h2><div class="small" style="max-height:180px;overflow:auto;display:flex;flex-direction:column;gap:3px">' + s.log.slice(0, 40).map(l => '<div' + (l.kind === 'problem' ? ' style="color:#c42b1c"' : '') + '><span class="faint">' + new Date(l.at).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', hour12: false }) + '</span> ' + esc(l.text) + '</div>').join('') + '</div></section>';
    $('view').innerHTML = h;
  }

  async function loadShifts() {
    if (!scribe || !queue()) return;
    const r = await scribe.shifts();
    if (r.error) toast(r.error); else shifts = r.list;
    render();
  }

  document.addEventListener('click', async e => {
    const b = e.target.closest('[data-act]'); if (!b) return;
    const act = b.dataset.act;
    if (act === 'start' || act === 'startread') {
      const id = $('shiftSel').value; if (!id) return;
      store.set('scribe:shift:' + docAdapter.name(), id);
      clearInterval(timer); timer = setInterval(() => scribe.check(), 20000);
      const ro = act === 'startread'; store.set('scribe:read:' + docAdapter.name(), ro);
      await scribe.start(id, { readOnly: ro }); toast(ro ? 'Only reading this document' : 'Pasting into this document');
    } else if (act === 'stop') { scribe.stop(); clearInterval(timer); }
    else if (act === 'readonly' || act === 'paste') { const ro = act === 'readonly'; store.set('scribe:read:' + docAdapter.name(), ro); scribe.setReadOnly(ro); toast(ro ? 'Only reading now' : 'Pasting into this document'); }
    else if (act === 'now') { scribe.check(); loadShifts(); }
    else if (act === 'switch') {
      const id = b.dataset.id; if (!id) return;
      const ro = scribe.readOnly; scribe.stop(); store.set('scribe:shift:' + docAdapter.name(), id);
      clearInterval(timer); timer = setInterval(() => scribe.check(), 20000);
      await scribe.start(id, { readOnly: ro }); toast((ro ? 'Now reading for the shift of ' : 'Now pasting the shift of ') + C.shiftLabel(id));
    }
    else if (act === 'refresh') loadShifts();
    else if (act === 'ptab') { listTab = b.dataset.v; render(); }
    else if (act === 'end') {
      if (!armed(b, 'Click again to end the shift')) return;
      clearInterval(timer); scribe.end(); store.remove ? store.remove('scribe:shift:' + docAdapter.name()) : store.set('scribe:shift:' + docAdapter.name(), ''); listTab = null; loadShifts();
    } else if (act === 'clearlist') {
      if (!armed(b, 'Click again to clear the list (the document text stays)')) return;
      const info = settings().get('scribe:pasted') || {}; const keep = {};
      for (const [k, x] of Object.entries(info)) if (scribe && scribe.shift && (x.shift === scribe.shift || (!x.shift && x.at >= shiftStart(scribe.shift)))) keep[k] = x;
      settings().set('scribe:pasted', keep); await new Promise(res => settings().saveAsync(() => res())); render();
    }
    else if (act === 'edit') { editConn = true; render(); }
    else if (act === 'save') {
      const repo = $('repo').value.trim(), token = $('token').value.trim();
      if (!/^[\w.-]+\/[\w.-]+$/.test(repo)) return toast('Repo must look like owner/name');
      if (!token && !conn.token) return toast('Paste the GitHub key');
      conn = { repo, token: token || conn.token }; queueObj = null; store.set('scribe:conn', conn); editConn = false;
      const t = await queue().test(); toast(t.ok ? 'Connected' : (t.error || 'Could not connect'));
      loadShifts();
    }
  });

  Office.onReady(info => {
    $('ver').textContent = VERSION;
    if (info.host !== Office.HostType.Word) { $('view').innerHTML = '<section class="card problem">Scribe runs in Word. Open it from a Word document.</section>'; return; }
    scribe = C.createScribe({ doc: docAdapter, queue, onChange: render });
    render();
    setInterval(() => { if (scribe && scribe.running) loadShifts(); }, 120000);   // spot a newer shift
    loadShifts().then(() => {
      // Reopened in the same document during a shift: carry on where it stopped.
      const saved = store.get('scribe:shift:' + docAdapter.name());
      if (saved && shifts[0] === saved) { timer = setInterval(() => scribe.check(), 20000); scribe.start(saved, { readOnly: store.get('scribe:read:' + docAdapter.name()) === true }); }
    });
  });
})();
