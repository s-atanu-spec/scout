/*
 * Scout 0.6 - task pane screens: Shift, Recipe (admin) and Log.
 * Plain JavaScript, no frameworks. All Excel work goes through sheet.js,
 * all GitHub work through queue.js, all decisions through recipe.js.
 */
(function () {
  'use strict';
  const R = window.ScoutRecipe, Q = window.ScoutQueue, S = window.ScoutSheet, E = window.ScoutEngine;
  const VERSION = '1.1.20';
  const $ = id => document.getElementById(id);
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
  const clone = o => JSON.parse(JSON.stringify(o));
  const time = t => t ? new Date(t).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', hour12: false }) : '–';
  const NAME_FIELDS = ['analyst', 'drafter'];

  // ---------- storage (falls back to memory if the browser blocks it) ----------
  let ls = null;   // shared with the reload after a dropped Excel session, further down
  const store = (() => {
    const mem = {};
    try { localStorage.setItem('scout:t', '1'); localStorage.removeItem('scout:t'); ls = localStorage; } catch { ls = null; }
    return {
      get(k) { try { const v = ls ? ls.getItem(k) : mem[k]; return v ? JSON.parse(v) : null; } catch { return null; } },
      set(k, v) { const s = JSON.stringify(v); if (ls) { try { ls.setItem(k, s); } catch { mem[k] = s; } } else mem[k] = s; },
      remove(k) { if (ls) ls.removeItem(k); delete mem[k]; },
    };
  })();

  // ---------- connection ----------
  let conn = store.get('scout:conn') || { repo: 's-atanu-spec/scout-queue', token: '' };
  let queueObj = null;
  const queue = () => (conn.token ? (queueObj = queueObj || Q.createQueue(conn)) : null);
  let connState = conn.token ? 'checking' : 'none', connMsg = '', connAt = 0, editConn = !conn.token;
  function connStateHtml() {
    const label = { none: 'Not connected · add your GitHub key', checking: 'Connecting…',
      ok: 'Connected · checked ' + time(connAt), fail: 'Failed · ' + connMsg }[connState];
    return `<div class="state ${connState}" role="status"><span class="dot"></span><span>${esc(label)}</span></div>`;
  }
  /** Test the key and repo; the result shows in every connection box. */
  async function checkConn() {
    if (!conn.token) { connState = 'none'; return paintConn(); }
    connState = 'checking'; paintConn();
    const t = await queue().test();
    connState = t.ok ? 'ok' : 'fail'; connMsg = t.ok ? '' : t.error; connAt = Date.now();
    paintConn();
  }
  function paintConn() {
    document.querySelectorAll('.connstate').forEach(el => { el.innerHTML = connStateHtml(); });
    const tb = document.querySelector('[data-act="conn-test"]');
    if (tb) { tb.disabled = connState === 'checking'; tb.textContent = connState === 'checking' ? 'Testing…' : 'Test'; }
  }

  // ---------- sound: two short beeps, once per new problem ----------
  let audio = null;
  function unlockAudio() {
    try { audio = audio || new (window.AudioContext || window.webkitAudioContext)(); if (audio.state === 'suspended') audio.resume(); } catch { audio = null; }
  }
  function beep() {
    if (!audio || !engine || engine.recipe.session.sound === false) return;
    const t = audio.currentTime;
    [0, 0.28].forEach(d => {
      const o = audio.createOscillator(), g = audio.createGain();
      o.frequency.value = 880; o.connect(g); g.connect(audio.destination);
      g.gain.setValueAtTime(0.0001, t + d); g.gain.exponentialRampToValueAtTime(0.3, t + d + 0.02);
      g.gain.exponentialRampToValueAtTime(0.0001, t + d + 0.2); o.start(t + d); o.stop(t + d + 0.22);
    });
  }

  // ---------- small helpers ----------
  function toast(text) {
    const t = $('toast'); t.textContent = text; t.hidden = false;
    clearTimeout(toast.timer); toast.timer = setTimeout(() => { t.hidden = true; }, 3500);
  }
  async function copyText(text) {
    try { await navigator.clipboard.writeText(text); return toast('Copied.'); } catch { /* fall back below */ }
    const ta = document.createElement('textarea'); ta.value = text; document.body.appendChild(ta); ta.select();
    let ok = false; try { ok = document.execCommand('copy'); } catch { ok = false; }
    ta.remove(); toast(ok ? 'Copied.' : 'Select the text and press Ctrl+C.');
  }
  /** Workbook id for the queue folder: the file name, else SharePoint's document id. */
  function bookId() {
    let u = ''; try { u = Office.context.document.url || ''; } catch { u = ''; }
    let name = '';
    try {
      const url = new URL(u);
      name = url.searchParams.get('file') || url.searchParams.get('sourcedoc') || decodeURIComponent(url.pathname.split('/').pop() || '');
      if (/\.aspx$/i.test(name)) name = '';
    } catch { name = ''; }
    name = name.replace(/[{}]/g, '').replace(/\.(xlsx|xlsm|xlsb|xls)$/i, '');
    return name.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60) || 'workbook';
  }

  let engine, sheet, book = 'workbook';
  let tab = 'shift', filter = 'mine', running = false, endArmed = false;
  let draft = null, dirty = false, openFolds = new Set(['rules']);
  let suggestRow = '', lastSummary = store.get('scout:lastSummary') || '', showSummary = false;

  // ---------- header status ----------
  function setStatus() {
    const s = $('status');
    if (!engine) return;
    if (engine.problems.size) { s.className = 'pill bad'; s.textContent = '● Needs attention'; return; }
    if (!engine.shift) { s.className = 'pill'; s.textContent = 'Off shift'; return; }
    if (!running) { s.className = 'pill paused'; s.textContent = 'Shift saved'; return; }
    if (engine.shift.readOnly || engine.shift.byDock) { s.className = 'pill on'; s.textContent = '● Only reading'; return; }
    if (engine.shift.paused) { s.className = 'pill paused'; s.textContent = 'Paused'; return; }
    s.className = 'pill on'; s.textContent = '● On shift · row ' + engine.shift.startRow + '+';
  }

  // ---------- SHIFT ----------
  const STATUS = {
    sent: ['#1a7f37', 'Scout · sent'], held: ['#c42b1c', 'Claimed · not sent yet'],
    settling: ['#b26b00', 'Waiting'], wait: ['#e0b400', 'Yellow · checking each minute'],
    manual: ['#2457c5', 'Manual'], others: ['#9aa1ab', 'Others'], done: ['#9aa1ab', 'Done'],
    skip: ['#9aa1ab', 'Skipped'], paused: ['#b26b00', 'Paused'], open: ['#b26b00', 'Open'], notready: ['#c9ced6', 'Not ready'],
  };
  const showLabel = l => l && R.clean(l).toLowerCase() !== 'normal' ? ' · ' + esc(l) : '';

  // One chip per status, in Desk's colours.
  const CHIP = { sent: ['sent', 'Sent'], held: ['bad', 'Not sent yet'], settling: ['wait', 'Waiting'], wait: ['wait', 'Yellow'], manual: ['manual', 'Manual'],
    others: ['grey', 'Others'], done: ['grey', 'Done'], skip: ['grey', 'Skipped'], paused: ['wait', 'Paused'], open: ['wait', 'Open'], notready: ['grey', 'Not ready'], gone: ['grey', 'Removed'] };
  function itemHtml(n, st) {
    const [colour, head] = STATUS[st.status] || ['#9aa1ab', st.status];
    const [ck, cl] = CHIP[st.status] || ['grey', st.status];
    const lab = st.label && R.clean(st.label).toLowerCase() !== 'normal' ? '<span class="lbl">' + esc(st.label) + '</span>' : '';
    let extra = '', sub = esc(st.headline || '');
    if (st.status === 'settling') { const left = Math.max(0, (st.firstSeen || 0) + (Number(engine.recipe.ready.settleMinutes) || 0) * 60000 - Date.now()); extra = Math.floor(left / 60000) + ':' + String(Math.floor(left / 1000) % 60).padStart(2, '0'); }
    else if (st.status === 'manual') { extra = esc(st.reason); if (st.noticed) sub = 'Dock told · ' + sub; }
    else if (st.status === 'done' && st.mine) extra = 'by you';
    else if (['skip', 'open', 'held', 'paused'].includes(st.status)) extra = esc(st.reason);
    else if (st.status === 'sent') extra = 'by Scout';
    return `<div class="item${st.status === 'manual' ? ' manual' : ''}"><span class="dot" style="background:${colour}"></span><span class="num">${n}</span>
      <div class="grow"><div class="head"><span class="st ${ck}">${cl}</span>${lab}${extra ? '<span class="faint" style="font-weight:500">' + extra + '</span>' : ''}</div><div class="sub">${sub}</div></div>${st.sentAt ? `<span class="when">${time(st.sentAt)}</span>` : ''}</div>`;
  }
  function itemHtmlOld(n, st) {
    const [colour, head] = STATUS[st.status] || ['#9aa1ab', st.status];
    let title = head, sub = esc(st.headline || '');
    if (st.status === 'settling') {
      const left = Math.max(0, (st.firstSeen || 0) + (Number(engine.recipe.ready.settleMinutes) || 0) * 60000 - Date.now());
      title += ' · ' + Math.floor(left / 60000) + ':' + String(Math.floor(left / 1000) % 60).padStart(2, '0');
    } else if (st.status === 'sent') title += showLabel(st.label);
    else if (st.status === 'manual') { title += ' · ' + esc(st.reason) + showLabel(st.label); if (st.noticed) sub = 'Dock told · ' + sub; }
    else if (st.status === 'done' && st.mine) title = 'Done by you';
    else if (['skip', 'open', 'held', 'paused'].includes(st.status)) title += ' · ' + esc(st.reason);
    return `<div class="item${st.status === 'manual' ? ' manual' : ''}"><span class="dot" style="background:${colour}"></span><span class="num">${n}</span>
      <div class="grow"><div class="head">${title}</div><div class="sub">${sub}</div></div>${st.sentAt ? `<span class="small faint">${time(st.sentAt)}</span>` : ''}</div>`;
  }

  let earlier = '';
  function shiftView() {
    if (!engine.shift) return offShiftView();
    const c = engine.counts(), sh = engine.shift;
    const pct = v => (c.posted ? (100 * v / c.posted).toFixed(1) : 0) + '%';
    const rows = Object.entries(sh.rows).map(([n, st]) => [Number(n), st]).filter(([, st]) => st.headline).sort((a, b) => b[0] - a[0]);
    const pick = {
      mine: st => !st.given && (['sent', 'held'].includes(st.status) || st.mine),
      manual: st => st.mine && ['manual', 'done'].includes(st.status),
      open: st => ['settling', 'wait', 'paused', 'open', 'held', 'notready'].includes(st.status) || (st.status === 'manual' && !st.mine) || (st.given && st.free),
      all: () => true,
    };
    const shown = rows.filter(([, st]) => pick[filter](st));
    const n = k => rows.filter(([, st]) => pick[k](st)).length;
    let dockLine = 'Dock not seen yet';
    if (engine.dock && engine.dock.lastPickup) dockLine = 'Dock picked up ' + time(engine.dock.lastPickup);
    const oldestUnpicked = rows.map(([, st]) => st).filter(st => st.status === 'sent' && st.sentAt &&
      (!engine.dock || !engine.dock.lastPickup || st.sentAt > Date.parse(engine.dock.lastPickup))).map(st => st.sentAt).sort()[0];
    const dockLate = engine.dock && oldestUnpicked && Date.now() - oldestUnpicked > 10 * 60000;   // only once Dock exists
    const problems = [...engine.problems.values()];
    return `
      ${problems.length ? `<section class="card problem"><h2 style="color:#a4262c">Needs attention</h2>
        ${problems.map(p => `<p>${esc(p)}</p>`).join('')}
        <div class="row"><button class="primary" data-act="retry">Retry now</button><button data-act="copy-diag">Copy details</button></div></section>` : ''}
      ${!running ? `<section class="card notice"><h2>Your shift is saved</h2><p>Started at row ${sh.startRow} as ${esc(sh.me)}.</p>
        <button class="primary big" data-act="resume">Continue shift from row ${sh.startRow}</button></section>` : ''}
      <section class="card">
        <div class="hero"><span class="big-number">${c.posted}</span><span class="grow"><b>events posted</b><br><span class="muted small">since row ${sh.startRow} · ${c.mineTotal} mine</span></span></div>
        <div class="bar" aria-hidden="true"><div style="width:${pct(c.scout)};background:var(--brand)"></div><div style="width:${pct(c.manual)};background:var(--manual)"></div><div style="width:${pct(c.others)};background:var(--grey)"></div><div style="width:${pct(c.open)};background:#d99a00"></div></div>
        <div class="tiles">
          <div class="tile t-scout"><b>${c.scout}</b><span>Mine · by Scout</span></div>
          <div class="tile t-manual"><b>${c.manual}</b><span>Mine · manual</span></div>
          <div class="tile t-others"><b>${c.others}</b><span>Done by others</span></div>
          <div class="tile t-open"><b>${c.open}</b><span>Open${c.settling ? ` · ${c.settling} waiting` : ''}</span></div>
        </div>
        <div class="fin"><div class="row"><span class="grow">My drafts finished <span class="faint">(N = Yes)</span></span><b>${c.finished} of ${c.mineTotal}</b></div>
          <div class="minibar"><div style="width:${c.mineTotal ? Math.round(100 * c.finished / c.mineTotal) : 0}%"></div></div></div>
        <div class="row statchips"><span class="schip ${engine.busy ? 'busy' : 'ok'}"><i></i>${engine.busy ? 'Checking…' : 'Checked ' + time(engine.lastCheck)}</span><span class="schip ${engine.dock && engine.dock.lastPickup ? (dockLate ? 'bad' : 'ok') : 'none'}"><i></i>${dockLine}</span></div>
        ${dockLate ? '<div class="warn">Dock has not picked up for over 10 minutes. Is Dock open in your drafting profile?</div>' : ''}
        <label class="row small" style="cursor:pointer"><input type="checkbox" data-act="adds"${engine.adds ? ' checked' : ''}> <span class="grow">Write events approved in Dock into the sheet</span></label>
        <div class="row earlier" style="flex-wrap:nowrap"><label class="grow small muted" for="earlier">Row from an earlier shift</label><input id="earlier" type="number" min="2" placeholder="Row" value="${esc(earlier)}" style="width:78px;flex:none"><button data-act="add-row" style="flex:none">Add</button></div>
        ${(sh.extra || []).length ? `<div class="row">${sh.extra.map(n3 => `<button data-act="drop-row" data-v="${n3}" title="Stop counting row ${n3}">Row ${n3} ×</button>`).join('')}</div>` : ''}
      </section>
      <section class="card">
        <div class="chips" role="group" aria-label="Filter">
          ${[['mine', 'Mine'], ['manual', 'Manual'], ['open', 'Open'], ['all', 'All']].map(([k, l]) =>
            `<button class="chip" data-act="filter" data-v="${k}" aria-pressed="${filter === k}">${l} ${n(k)}</button>`).join('')}
        </div>
        <div class="list">${shown.length ? shown.slice(0, 80).map(([n2, st]) => itemHtml(n2, st)).join('') : '<p class="item muted">Nothing here yet.</p>'}</div>
      </section>
      ${sh.readOnly ? '<div class="soft">Only reading. Scout takes no row for you. Events you approve in Dock are ' + (engine.adds ? 'still written into the sheet.' : 'not written, that switch is off.') + '</div>' : sh.byDock ? '<div class="soft">Only reading, because Dock is set to Monitoring. Scout takes no row for you.</div>' : ''}
      <div class="actbar"><div class="row">
        ${sh.readOnly ? '<button class="grow primary" data-act="readonly">Start claiming rows</button>' : `<button class="grow" data-act="readonly">Only read</button>        <button class="grow primary" data-act="pause">${sh.paused ? '<svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true" style="vertical-align:-1px"><path d="M3 1.8v8.4L10 6z" fill="currentColor"/></svg> Resume claiming' : '<svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true" style="vertical-align:-1px"><rect x="2" y="1.5" width="2.6" height="9" rx="1" fill="currentColor"/><rect x="7.4" y="1.5" width="2.6" height="9" rx="1" fill="currentColor"/></svg> Pause (break)'}</button>`}
        <button class="grow danger" data-act="end">${endArmed ? 'Tap again to end' : 'End shift'}</button>
      </div>
      <p class="small faint" style="text-align:center">Keep this pane and the Excel tab open. Other windows can be in front.</p></div>`;
  }

  function recipeLines(r) {
    const words = r.rules.filter(x => x.on !== false && x.result === 'manual' && x.test !== 'hostIn').map(x =>
      x.test === 'isNot' ? 'not ' + x.values.join('/') : x.values.join(', ')).join(' · ');
    const alerts = (r.alerts || []).filter(a => a.on !== false).map(a => a.values.join(' or ')).join('; ');
    return `<div>Claims fully posted rows ${Number(r.ready.settleMinutes) <= 1 ? 'at the <b>next check</b>' : 'after <b>' + esc(r.ready.settleMinutes) + ' min</b>'} · writes your name in column ${esc(r.fields.drafter.cols[0])}</div>
      <div>Manual: <b>${esc(words || 'none')}</b></div><div>Alerts: ${esc(alerts || 'none')}</div>`;
  }

  function offShiftView() {
    const me = store.get('scout:me') || '';
    return `
      ${showSummary && lastSummary ? `<section class="card notice"><h2>Shift summary</h2><textarea class="summary" rows="9" readonly>${esc(lastSummary)}</textarea>
        <div class="row"><button class="primary" data-act="copy-summary">Copy summary</button><button data-act="hide-summary">Close</button></div></section>` : ''}
      <section class="card">
        <div><h2 style="font-size:16px">Ready for your shift?</h2><p class="muted">Scout starts at your row and never looks above it.</p></div>
        <div class="grid2">
          <label class="field">Start row<input class="big" id="startRow" type="number" min="2" value="${esc(suggestRow)}"></label>
          <label class="field">Your name (column ${esc(engine.recipe.fields.drafter.cols[0])})<input class="big" id="me" value="${esc(me)}" autocomplete="off"></label>
        </div>
        ${suggestRow ? `<div class="soft">Last filled row is <b>${suggestRow - 1}</b>, so ${suggestRow} is the next new one.</div>` : ''}
        <button class="primary big" data-act="start">Start shift</button>
        <button data-act="startread">Only read, for monitoring</button>
        <p class="small muted">Only read: Dock sees the rows, Scout takes none for you. Events you approve in Dock are still written if that switch is on.</p>
      </section>
      <section class="card">
        <div class="row"><h2 class="grow">Recipe: ${esc(engine.recipe.name)} <span class="faint small">v${esc(engine.recipe.version)}</span></h2><button class="link" data-act="tab" data-v="recipe">Edit</button></div>
        <div class="small" style="display:flex;flex-direction:column;gap:4px">${recipeLines(engine.recipe)}</div>
      </section>
      <section class="card"><div class="row"><h2 class="grow">Queue</h2><button class="link" data-act="open-conn">${conn.token ? 'Settings' : 'Add key'}</button></div>
        <div class="connstate">${connStateHtml()}</div>
        <p class="small muted">${esc(conn.repo)} · workbook "${esc(book)}"</p>
      </section>
      ${lastSummary && !showSummary ? '<button class="link" data-act="show-summary">Show last shift summary</button>' : ''}`;
  }

  // ---------- RECIPE (admin) ----------
  const fieldNames = r => Object.keys(r.fields);
  const opt = (v, cur, label) => `<option value="${esc(v)}"${String(v) === String(cur) ? ' selected' : ''}>${esc(label ?? v)}</option>`;
  function fold(id, n, title, summary, body) {
    return `<details class="fold" data-fold="${id}"${openFolds.has(id) ? ' open' : ''}><summary><span class="n">${n}</span><span class="t"><b>${title}</b><span>${summary}</span></span></summary><div class="body">${body}</div></details>`;
  }
  function recipeView() {
    if (!draft) { draft = clone(engine.recipe); dirty = false; }
    const r = draft, names = fieldNames(r);
    const fieldsBody = `<p class="small muted">Name each column once. Separate several columns with commas.</p>
      <div class="tbl"><b class="muted">Name</b><b class="muted">Columns</b><b class="muted">Read as</b>
      ${names.map(f => `<span>${esc(r.fields[f].label || f)} <span class="faint">(${esc(f)})</span></span>
        <input aria-label="${esc(f)} columns" data-bind="fields.${f}.cols" data-kind="cols" value="${esc(r.fields[f].cols.join(', '))}">
        <select aria-label="${esc(f)} read as" data-bind="fields.${f}.read">${['text', 'link', 'colour', 'agency'].map(x => opt(x, r.fields[f].read)).join('')}</select>`).join('')}
      </div>
      <div class="row"><input id="newField" class="grow" placeholder="New field name, e.g. eventdate"><input id="newFieldCol" style="width:60px" placeholder="F"><button class="add" data-act="add-field">Add</button></div>`;
    const readyBody = `<p class="small muted">A row is looked at only when these are filled.</p>
      <div class="chips">${names.filter(f => r.fields[f].read !== 'colour').map(f =>
        `<button class="chip" data-act="ready" data-v="${esc(f)}" aria-pressed="${r.ready.filled.includes(f)}">${esc(r.fields[f].label || f)}</button>`).join('')}
</div>
      <label class="row">Claim it after <input style="width:56px" type="number" min="0" max="60" data-bind="ready.settleMinutes" data-kind="num" value="${esc(r.ready.settleMinutes)}"> min (1 = next check)</label>
      <p class="small muted">Rows already posted when the shift starts are claimed at once. Link fields need at least one link.</p>`;
    const ruleHtml = (rule, i) => `<div class="rule${rule.on === false ? ' off' : ''}">
        <div class="rline"><b class="small faint">${i + 1}</b><b class="small">IF</b>
          <select aria-label="Rule ${i + 1} field" data-bind="rules.${i}.field">${names.map(f => opt(f, rule.field, r.fields[f].label || f)).join('')}</select>
          <select aria-label="Rule ${i + 1} test" data-bind="rules.${i}.test">${Object.entries(R.TESTS).map(([k, l]) => opt(k, rule.test, l)).join('')}</select></div>
        ${R.NO_VALUES.includes(rule.test) ? '' : `<input aria-label="Rule ${i + 1} values" data-bind="rules.${i}.values" data-kind="list" value="${esc((rule.values || []).join(', '))}" placeholder="Words, separated by commas">`}
        <div class="rline"><b class="small">THEN</b>
          <select aria-label="Rule ${i + 1} result" data-bind="rules.${i}.result">${['manual', 'skip', 'wait', 'others', 'done'].map(k => opt(k, rule.result, R.RESULTS[k])).join('')}</select>
          <span class="faint small">note ↓</span></div>
        <input aria-label="Rule ${i + 1} note" data-bind="rules.${i}.note" value="${esc(rule.note || '')}" placeholder="Note shown in the list">
        <div class="rline tools"><label class="small"><input type="checkbox" data-bind="rules.${i}.on" data-kind="bool"${rule.on !== false ? ' checked' : ''}> On</label>
          <span class="grow"></span><button class="icon" data-act="rule-up" data-v="${i}" aria-label="Move rule ${i + 1} up">↑</button><button class="icon" data-act="rule-down" data-v="${i}" aria-label="Move rule ${i + 1} down">↓</button><button class="icon" data-act="rule-del" data-v="${i}" aria-label="Delete rule ${i + 1}">Delete</button></div>
      </div>`;
    const rulesBody = `<p class="small muted">Checked top to bottom. The first match decides. If none match, the row is claimed.</p>
      ${r.rules.map(ruleHtml).join('')}<button class="add" data-act="rule-add">+ Add rule</button>`;
    const sendable = names.filter(f => !NAME_FIELDS.includes(f) && r.fields[f].read !== 'colour');
    const claimBody = `<p class="small">Writes your name in <b>${esc(r.fields.drafter.cols[0])}</b> (the Drafter field), reads it back, then sends:</p>
      <div class="sendgrid">${sendable.map(f => `<button class="sendopt" data-act="send" data-v="${esc(f)}" aria-pressed="${r.claim.send.includes(f)}" title="${r.claim.send.includes(f) ? 'Sent to Dock · click to stop sending' : 'Not sent · click to send'}"><span class="tick" aria-hidden="true">${r.claim.send.includes(f) ? '✓' : ''}</span>${esc(r.fields[f].label || f)}</button>`).join('')}</div>
      <p class="small muted">The row number is always sent. Names are never sent.</p>`;
    const alertHtml = (a, i) => `<div class="rule"><div class="row small"><b>Alert</b> when result is
        <select data-bind="alerts.${i}.result" aria-label="Alert ${i + 1} result">${['manual', 'claim', 'wait'].map(k => opt(k, a.result, R.RESULTS[k])).join('')}</select> and
        <select data-bind="alerts.${i}.field" aria-label="Alert ${i + 1} field">${names.map(f => opt(f, a.field, r.fields[f].label || f)).join('')}</select> is any of</div>
        <div class="row"><input class="grow" data-bind="alerts.${i}.values" data-kind="list" value="${esc(a.values.join(', '))}" aria-label="Alert ${i + 1} values"><button class="icon" data-act="alert-del" data-v="${i}" aria-label="Delete alert">×</button></div></div>`;
    const sessionBody = `<label class="row">Check every <input style="width:56px" type="number" min="0.5" max="30" step="0.5" data-bind="session.everyMinutes" data-kind="num" value="${esc(r.session.everyMinutes)}"> min</label>
      <label class="row"><input type="checkbox" data-bind="session.sound" data-kind="bool"${r.session.sound !== false ? ' checked' : ''}> Sound when something fails</label>
      <label class="field">Worksheet name<input data-bind="sheet" value="${esc(r.sheet)}"></label>
      ${(r.alerts || []).map(alertHtml).join('')}<button class="add" data-act="alert-add">+ Add alert</button>
      <p class="small muted">Every manual or update row is sent to Dock as a notice. Rows matching these rules also pop up on the desktop.</p>`;
    const locked = conn.token && !editConn;
    const connBody = `<div class="connstate">${connStateHtml()}</div>
      <label class="field">Queue repo<input id="repo" value="${esc(conn.repo)}" autocomplete="off"${locked ? ' disabled' : ''}></label>
      <label class="field">GitHub key<input id="token" type="password" autocomplete="off"${locked ? ' disabled value="••••••••••••••••"' : ` placeholder="${conn.token ? 'Paste the new key' : 'github_pat_…'}"`}></label>
      <div class="row">${locked
        ? `<button data-act="conn-test"${connState === 'checking' ? ' disabled' : ''}>${connState === 'checking' ? 'Testing…' : 'Test'}</button><button data-act="conn-edit">Change key</button>`
        : `<button class="primary" data-act="conn-save">Save connection</button>${conn.token ? '<button data-act="conn-cancel">Cancel</button>' : ''}`}</div>
      <p class="small muted">Saved in this browser only. Workbook id: <b>${esc(book)}</b></p>`;
    const manualCount = r.rules.filter(x => x.on !== false).length;
    return `
      <div class="row"><b class="grow" style="font-size:15px">${esc(r.name)} <span class="faint small">v${esc(r.version)}</span></b></div>
      <section class="card"><div class="row"><label class="row grow">Test on row <input id="testRow" type="number" min="2" style="width:80px" value="${esc(store.get('scout:testRow') || '')}"></label><button data-act="test-row">Test</button></div>
        <div id="testOut" class="small muted">Shows what Scout would do with this recipe. Writes nothing.</div></section>
      ${fold('fields', 1, 'Fields', names.length + ' fields · headline ' + esc(r.fields.headline.cols.join(',')) + ' · links ' + esc(r.fields.links.cols.join(',')), fieldsBody)}
      ${fold('ready', 2, 'Fully posted when', r.ready.filled.length + ' fields filled · claim after ' + esc(r.ready.settleMinutes) + ' min', readyBody)}
      ${fold('rules', 3, 'Rules', manualCount + ' active · first match wins', rulesBody)}
      ${fold('claim', 4, 'On claim', 'Write in ' + esc(r.fields.drafter.cols[0]) + ', send ' + r.claim.send.length + ' fields', claimBody)}
      ${fold('session', 5, 'Shift and alerts', 'Every ' + esc(r.session.everyMinutes) + ' min · ' + (r.alerts || []).length + ' alert rule(s)', sessionBody)}
      ${fold('conn', 6, 'Connection', { none: 'Not connected', checking: 'Connecting…', ok: 'Connected · ' + esc(conn.repo), fail: 'Failed · see details' }[connState], connBody)}
      <div id="savebar" class="savebar"${dirty ? '' : ' hidden'}><span class="grow small">Unsaved changes · used at the next check after saving</span>
        <button class="ghost" data-act="undo">Undo</button><button class="go" data-act="save">Save</button></div>`;
  }

  function setPath(obj, path, value) {
    const parts = path.split('.');
    let o = obj;
    for (let i = 0; i < parts.length - 1; i++) o = o[parts[i]];
    o[parts[parts.length - 1]] = value;
  }
  function markDirty() { dirty = true; const b = $('savebar'); if (b) b.hidden = false; }

  // ---------- LOG ----------
  function logView() {
    const problems = [...engine.problems.values()];
    return `
      ${problems.length ? `<section class="card problem"><h2>Open problems</h2>${problems.map(p => `<p>${esc(p)}</p>`).join('')}</section>` : ''}
      <section class="card"><div class="row"><h2 class="grow">Activity</h2><button data-act="copy-diag">Copy details</button></div>
        <ul class="log">${engine.log.slice(0, 150).map(l => `<li class="${l.kind}">${time(l.at)} ${esc(l.text)}</li>`).join('') || '<li>Nothing yet.</li>'}</ul></section>`;
  }
  function diagnostics() {
    const c = engine.counts();
    return ['Scout ' + VERSION, 'Workbook: ' + book, 'Recipe: ' + engine.recipe.name + ' v' + engine.recipe.version + ' · sheet ' + engine.recipe.sheet,
      'Queue: ' + conn.repo + ' · key ' + (conn.token ? 'saved' : 'missing'),
      'Shift: ' + (engine.shift ? 'from row ' + engine.shift.startRow + (engine.shift.paused ? ' (paused)' : '') : 'off'),
      'Counts: ' + JSON.stringify(c), 'Last check: ' + new Date(engine.lastCheck || 0).toISOString(),
      'Problems: ' + ([...engine.problems.values()].join(' | ') || 'none'), '', ...engine.log.slice(0, 60).map(l => new Date(l.at).toISOString() + ' ' + l.text)].join('\n');
  }

  // ---------- render ----------
  function render() {
    setStatus(); const typing = document.activeElement && document.activeElement.id === 'earlier';
    document.querySelectorAll('#tabs button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.tab === tab)));
    const v = $('view');
    if (tab === 'shift') v.innerHTML = shiftView();
    else if (tab === 'recipe') v.innerHTML = recipeView();
    else v.innerHTML = logView();
    if (typing && $('earlier')) $('earlier').focus();
  }
  /** Engine updates redraw Shift and Log; the Recipe tab is left alone while you edit. */
  function onEngineChange() {
    if (engine && !engine.problems.has('excel')) document.documentElement.dataset.scoutSession = 'ok';
    setStatus();
    if (tab === 'recipe') return;
    if (tab === 'shift' && !engine.shift && document.activeElement && document.activeElement.tagName === 'INPUT') return;
    render();
  }

  // ---------- actions ----------
  async function act(name, v, el) {
    switch (name) {
      case 'tab': tab = v; render(); break;
      case 'filter': filter = v; render(); break;
      case 'add-row': { const e = engine.addRow(parseInt($('earlier').value, 10)); if (e) return toast(e); earlier = ''; render(); toast('Added. Your start row stays the same.'); break; }
      case 'drop-row': engine.dropRow(Number(v)); render(); break;
      case 'start': case 'startread': {
        unlockAudio();
        const row = parseInt($('startRow').value, 10), me = R.clean($('me').value);
        if (!(row >= 2)) return toast('Enter a start row of 2 or more.');
        if (!me) return toast('Enter the name Scout writes in the Drafter column.');
        try {
          const names = await sheet.sheetNames();
          if (!names.includes(engine.recipe.sheet)) return toast('Sheet "' + engine.recipe.sheet + '" not found in this workbook.');
        } catch (e) { return toast('Could not read the workbook: ' + e.message); }
        store.set('scout:me', me);
        engine.start(row, me, { readOnly: name === 'startread' }); running = true; showSummary = false; render();
        if (!conn.token) toast('Shift started. Add your GitHub key so claimed rows can be sent.');
        break;
      }
      case 'resume': unlockAudio(); engine.resume(); running = true; render(); break;
      case 'retry': unlockAudio(); engine.check(); break;
      case 'adds': engine.setAdds(!engine.adds); render(); break;
      case 'readonly': engine.setReadOnly(!engine.shift.readOnly); render(); toast(engine.shift.readOnly ? 'Only reading now' : 'Claiming rows again'); break;
      case 'pause': engine.pause(!engine.shift.paused); render(); break;
      case 'end':
        if (!endArmed) { endArmed = true; render(); setTimeout(() => { endArmed = false; if (tab === 'shift') render(); }, 4000); return; }
        endArmed = false; lastSummary = engine.end(); running = false; showSummary = true; await suggest(); render(); break;
      case 'copy-summary': copyText(lastSummary); break;
      case 'show-summary': showSummary = true; render(); break;
      case 'hide-summary': showSummary = false; render(); break;
      case 'copy-diag': copyText(diagnostics()); break;
      case 'open-conn': tab = 'recipe'; openFolds.add('conn'); render(); break;
      case 'conn-save': {
        const repo = R.clean($('repo').value), token = R.clean($('token').value);
        if (!/^[\w.-]+\/[\w.-]+$/.test(repo)) return toast('Repo must look like owner/name.');
        if (!token && !conn.token) return toast('Paste your GitHub key first.');
        conn = { repo, token: token || conn.token }; queueObj = null; store.set('scout:conn', conn);
        editConn = false; render(); await checkConn(); render(); break;
      }
      case 'conn-edit': editConn = true; render(); setTimeout(() => $('token') && $('token').focus(), 0); break;
      case 'conn-cancel': editConn = false; render(); break;
      case 'conn-test': await checkConn(); break;
      case 'test-row': await testRow(); break;
      case 'ready': { const a = draft.ready.filled; const i = a.indexOf(v); if (i >= 0) a.splice(i, 1); else a.push(v); markDirty(); render(); break; }
      case 'needlink': draft.ready.needLink = !draft.ready.needLink; markDirty(); render(); break;
      case 'send': { const a = draft.claim.send; const i = a.indexOf(v); if (i >= 0) a.splice(i, 1); else a.push(v); markDirty(); render(); break; }
      case 'rule-add': draft.rules.push({ on: true, field: 'source', test: 'anyWord', values: [], result: 'manual', note: '' }); markDirty(); render(); break;
      case 'rule-del': draft.rules.splice(Number(v), 1); markDirty(); render(); break;
      case 'rule-up': case 'rule-down': {
        const i = Number(v), j = name === 'rule-up' ? i - 1 : i + 1;
        if (j < 0 || j >= draft.rules.length) return;
        [draft.rules[i], draft.rules[j]] = [draft.rules[j], draft.rules[i]]; markDirty(); render(); break;
      }
      case 'alert-add': (draft.alerts = draft.alerts || []).push({ on: true, result: 'manual', field: 'label', values: [] }); markDirty(); render(); break;
      case 'alert-del': draft.alerts.splice(Number(v), 1); markDirty(); render(); break;
      case 'add-field': {
        const id = R.clean($('newField').value).toLowerCase(), col = R.clean($('newFieldCol').value).toUpperCase();
        if (!/^[a-z][a-z0-9]{1,23}$/.test(id)) return toast('Field name: letters and numbers, starting with a letter.');
        if (draft.fields[id]) return toast('That field already exists.');
        if (R.colIndex(col) < 0) return toast('Enter a column letter, e.g. F.');
        draft.fields[id] = { label: id.charAt(0).toUpperCase() + id.slice(1), cols: [col], read: 'text' }; markDirty(); render(); break;
      }
      case 'undo': draft = clone(engine.recipe); dirty = false; render(); toast('Changes undone.'); break;
      case 'save': await saveRecipe(); break;
      default: break;
    }
  }

  async function saveRecipe() {
    const next = clone(draft);
    const errs = R.validate(next);
    if (errs.length) return toast('Not saved: ' + errs[0]);
    next.version = (Number(engine.recipe.version) || 0) + 1;
    const q = queue();
    if (!q) return toast('Add your GitHub key in Connection first, so the recipe can be shared with Dock.');
    const cur = await q.read('recipes/' + next.slug + '.json');
    if (cur.error) return toast('Not saved: ' + cur.error);
    if (cur.found && cur.sha !== engine.recipeSha && engine.recipeSha) return toast('The recipe changed elsewhere. Press Undo to load it, then edit again.');
    const r = await q.save('recipes/' + next.slug + '.json', next, cur.found ? cur.sha : '', 'Scout: recipe ' + next.name + ' v' + next.version);
    if (r.error) return toast('Not saved: ' + r.error);
    engine.setRecipe(next, r.sha || ''); draft = clone(next); dirty = false; render();
    toast('Recipe v' + next.version + ' saved. Scout and Dock use it from the next check.');
  }

  async function testRow() {
    const n = parseInt($('testRow').value, 10), out = $('testOut');
    if (!(n >= 2)) { out.textContent = 'Enter a row number.'; return; }
    store.set('scout:testRow', n);
    const errs = R.validate(draft);
    if (errs.length) { out.textContent = 'Fix first: ' + errs[0]; return; }
    try {
      const [cells] = await sheet.readText(draft.sheet, n, n, R.width(draft));
      const row = { row: n, cells };
      await sheet.readDetails(draft.sheet, [row], draft.fields.links.cols.map(R.colIndex),
        Object.values(draft.fields).filter(f => f.read === 'colour').flatMap(f => f.cols.map(R.colIndex)));
      const v = R.view(row.cells, draft), me = (engine.shift && engine.shift.me) || store.get('scout:me') || '';
      const o = R.evaluate(v, draft, me);
      const words = { claim: 'Claim: would write ' + (me || 'your name') + ' and send', mine: 'Already yours: would send', manual: 'Manual', skip: 'Skip', wait: 'Wait', others: 'Others', done: 'Done', notready: 'Not ready' };
      out.innerHTML = `<b>Row ${n} → ${esc(words[o.result] || o.result)}</b> · ${esc(o.reason)}${o.rule >= 0 ? ' (rule ' + (o.rule + 1) + ')' : ''}<br>
        <span class="muted">${esc(v.headline)} · ${esc(v.country)} · ${v.links.length} link(s)${R.wantsAlert(o, v, draft) ? ' · would alert' : ''}. Nothing written.</span>`;
    } catch (e) { out.textContent = 'Could not read row ' + n + ': ' + e.message; }
  }

  async function suggest() {
    try {
      const last = await sheet.lastRow(engine.recipe.sheet, engine.recipe.fields.headline.cols[0]);
      suggestRow = last + 1;
    } catch { suggestRow = ''; }
  }

  // ---------- wiring ----------
  function wire() {
    $('tabs').addEventListener('click', e => { const b = e.target.closest('button[data-tab]'); if (b) act('tab', b.dataset.tab); });
    const view = $('view');
    view.addEventListener('click', e => {
      const b = e.target.closest('[data-act]');
      if (b) { e.preventDefault(); act(b.dataset.act, b.dataset.v, b); }
    });
    view.addEventListener('toggle', e => {
      const d = e.target.closest && e.target.closest('details[data-fold]');
      if (d) { if (d.open) openFolds.add(d.dataset.fold); else openFolds.delete(d.dataset.fold); }
    }, true);
    const bind = e => {
      const el = e.target; const path = el.dataset && el.dataset.bind; if (!path || !draft) return;
      const kind = el.dataset.kind;
      let value = el.value;
      if (kind === 'bool') value = el.checked;
      else if (kind === 'num') value = Number(el.value);
      else if (kind === 'cols') value = el.value.split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
      else if (kind === 'list') value = el.value.split(',').map(s => s.trim()).filter(Boolean);
      setPath(draft, path, value); markDirty();
      if (e.type === 'change' && (el.tagName === 'SELECT' || kind === 'bool')) render();   // test type may show/hide the values box
    };
    view.addEventListener('input', bind);
    view.addEventListener('input', e => { if (e.target.id === 'earlier') earlier = e.target.value; });
    view.addEventListener('keydown', e => { if (e.target.id === 'earlier' && e.key === 'Enter') act('add-row'); });
    view.addEventListener('change', bind);
    setInterval(() => { if (tab === 'shift' && engine && engine.shift) render(); }, 15000); // countdowns
  }

  // Excel's session dropped (Office error 5012). Scout reloads its own pane once (at most every 10 minutes) and
  // carries on with the saved shift. It also marks the page, so the Scout Keeper extension can refresh the Excel tab.
  function onSessionLost(fails) {
    document.documentElement.dataset.scoutSession = 'lost';
    document.documentElement.dataset.scoutSessionFails = String(fails);
    if (fails < 2 || !ls) return;
    const lastReload = Number(ls.getItem('scout:lastReload') || 0);
    if (Date.now() - lastReload < 10 * 60000) return;
    ls.setItem('scout:lastReload', String(Date.now()));
    ls.setItem('scout:autoResume', String(Date.now()));
    location.reload();
  }

  Office.onReady(async info => {
    $('ver').textContent = VERSION;
    if (info.host !== Office.HostType.Excel) { $('view').innerHTML = '<section class="card">Open Scout inside Excel.</section>'; return; }
    if (!Office.context.requirements.isSetSupported('ExcelApi', '1.7')) { $('view').innerHTML = '<section class="card problem">This Excel is too old for Scout (needs ExcelApi 1.7).</section>'; return; }
    book = bookId();
    sheet = S.createSheet(Excel);
    engine = E.createEngine({ sheet, queue, store, sound: beep, onChange: onEngineChange, book, onSessionLost });
    wire();
    if (!engine.shift) await suggest();
    // Back after a reload for a dropped Excel session: carry on with the shift without asking.
    const auto = ls ? Number(ls.getItem('scout:autoResume') || 0) : 0;
    if (auto && Date.now() - auto < 5 * 60000 && engine.shift) { ls.removeItem('scout:autoResume'); engine.resume(); running = true; }
    document.documentElement.dataset.scoutSession = 'ok';
    render();
    checkConn();
    if (conn.token) engine.refreshRecipe().then(() => { if (!dirty) draft = null; if (tab !== 'recipe') render(); }).catch(() => {});
  });
})();
