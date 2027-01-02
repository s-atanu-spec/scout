/*
 * Scout 0.6 - the only file that talks to Excel.
 * Reads display text, hyperlinks and fill colours. Writes two cells only:
 * the drafter column when claiming, and "Yes" in the done column after
 * Scribe pasted the draft. Each write re-checks the row and reads it back.
 */
(function (root) {
  'use strict';
  const R = root.ScoutRecipe || (typeof require !== 'undefined' ? require('./recipe.js') : null);

  function createSheet(excel) {
    const run = fn => excel.run(fn);

    /**
 * Excel keeps a link with a "#" in two parts: address ("https://news.afp.com/") and documentReference
 * (the part after "#", e.g. "/c/main/actu/articles?id=…"). Join them. If the cell's own text is a longer
 * version of the same link, use the text.
 */
function fullLink(h, text) {
  if (!h) return '';
  let u = String(h.address || '');
  const ref = String(h.documentReference || '');
  if (u && ref && !u.includes('#')) u = u + '#' + ref.replace(/^#/, '');
  const t = String(text || '').trim();
  if (/^https?:\/\/\S+$/.test(t) && u && t.length > u.length && t.startsWith(u.split('#')[0])) u = t;
  return u;
}

/** Last row whose headline column has text (labels typed alone in other columns do not count). */
    // Excel on the web answers with at most 5 MB. A stray value or fill far below makes the sheet look a million rows long, so the
    // column is read in blocks from your start row, and a block with no headline at all is the end.
    async function lastRow(sheetName, headlineCol, from) {
      const BLOCK = 500;
      return run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheetName);
        const used = ws.getUsedRangeOrNullObject(true);
        used.load('rowIndex,rowCount');
        await ctx.sync();
        if (used.isNullObject) return 1;
        const end = used.rowIndex + used.rowCount;
        let a = Math.max(1, Math.min(Number(from) || 1, end) - 50);   // a little above the start: an empty new shift still finds the last row
        let last = Math.max(1, a - 1);
        for (; a <= end; a += BLOCK) {
          const col = ws.getRange(headlineCol + a + ':' + headlineCol + Math.min(end, a + BLOCK - 1));
          col.load('values');
          await ctx.sync();
          let hit = 0;
          for (let k = col.values.length - 1; k >= 0 && !hit; k--) if (String(col.values[k][0]).trim()) hit = a + k;
          if (!hit) break;
          last = hit;
        }
        return last;
      });
    }

    /** Display text of rows start..end, columns A..(width). Returns array of arrays of { text }. */
    async function readText(sheetName, start, end, width) {
      if (end < start) return [];
      // 100 rows at a time: long agency texts add up.
      if (end - start >= 100) { const out = []; for (let a = start; a <= end; a += 100) out.push(...await readText(sheetName, a, Math.min(end, a + 99), width)); return out; }
      return run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheetName);
        const range = ws.getRangeByIndexes(start - 1, 0, end - start + 1, width);
        range.load('text');
        await ctx.sync();
        return range.text.map(row => row.map(text => ({ text })));
      });
    }

    /**
     * Add hyperlinks and fill colours for chosen rows, in one round trip.
     * rows: [{ row, cells }], linkCols / colourCols: zero-based column numbers.
     */
    async function readDetails(sheetName, rows, linkCols, colourCols) {
      if (!rows.length) return;
      if (rows.length > 60) { for (let a = 0; a < rows.length; a += 60) await readDetails(sheetName, rows.slice(a, a + 60), linkCols, colourCols); return; }
      return run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheetName);
        const jobs = [];
        for (const r of rows) {
          for (const c of linkCols) {
            if (!String(r.cells[c] && r.cells[c].text || '').trim()) continue;
            const cell = ws.getCell(r.row - 1, c); cell.load('hyperlink');
            jobs.push(() => { r.cells[c].link = fullLink(cell.hyperlink, r.cells[c].text); });
          }
          for (const c of colourCols) {
            const cell = ws.getCell(r.row - 1, c); cell.format.fill.load('color');
            jobs.push(() => { (r.cells[c] = r.cells[c] || { text: '' }).fill = cell.format.fill.color; });
          }
        }
        await ctx.sync();
        jobs.forEach(j => j());
      });
    }

    /**
     * Write the name into the drafter cell, safely:
     * the cell must be empty (no value, no formula) and the headline unchanged.
     * Returns { ok } or { ok: false, reason }.
     */
    async function claim(sheetName, row, drafterCol, headlineCol, expectHeadline, name) {
      return run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheetName);
        const cell = ws.getRange(drafterCol + row);
        const head = ws.getRange(headlineCol + row);
        cell.load('values,formulas'); head.load('text');
        await ctx.sync();
        const now = R.clean(head.text[0][0]);
        if (now !== R.clean(expectHeadline)) return { ok: false, reason: 'Headline changed just now; will check again.' };
        const value = R.clean(cell.values[0][0]);
        const formula = String(cell.formulas[0][0] ?? '');
        if (value && value.toLowerCase() === name.toLowerCase()) return { ok: true, already: true };
        if (value || formula.startsWith('=')) return { ok: false, reason: 'M was taken by ' + (value || 'a formula') + ' just now.', taken: true };
        cell.values = [[name]];
        await ctx.sync();
        cell.load('values');
        await ctx.sync();
        const back = R.clean(cell.values[0][0]);
        if (back.toLowerCase() !== name.toLowerCase()) return { ok: false, reason: 'Your name did not stick in M (reads "' + back + '"). Not sent.' };
        return { ok: true };
      });
    }

    /**
     * After Scribe pasted a row into the shift doc: write "Yes" in the done
     * column, only if the drafter cell holds this name and the done cell is empty.
     */
    async function markDone(sheetName, row, doneCol, drafterCol, name) {
      return run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheetName);
        const done = ws.getRange(doneCol + row), who = ws.getRange(drafterCol + row);
        done.load('values,formulas'); who.load('values');
        await ctx.sync();
        const drafter = R.clean(who.values[0][0]);
        if (drafter.toLowerCase() !== String(name).toLowerCase()) return { ok: false, reason: 'Row ' + row + ': ' + drafterCol + ' is "' + (drafter || 'empty') + '", not you. ' + doneCol + ' left alone.' };
        const cur = R.clean(done.values[0][0]);
        if (cur.toLowerCase() === 'yes') return { ok: true, already: true };
        if (cur || String(done.formulas[0][0] ?? '').startsWith('=')) return { ok: false, reason: 'Row ' + row + ': ' + doneCol + ' already holds "' + cur + '". Left alone.' };
        done.values = [['Yes']];
        await ctx.sync();
        done.load('values');
        await ctx.sync();
        return R.clean(done.values[0][0]).toLowerCase() === 'yes' ? { ok: true } : { ok: false, reason: 'Row ' + row + ': "Yes" did not stick.' };
      });
    }

    /**
     * Put one new event in the first free row below the last one. d: { cols, name, values: { field: text }, links, force }.
     * Free = nothing in the event's own cells. Name, source and date may be filled in ahead (monitors drag them down), but then the
     * name must be yours. Nothing that stands in a cell is ever written over. The row is read back before it counts as written.
     */
    async function addRow(sheetName, from, d) {
      const C = d.cols, last = await lastRow(sheetName, C.headline, from), col = R.colIndex, W = Math.max(...Object.values(C).flat().map(col)) + 1;
      const plain = u => String(u || '').trim().replace(/^https?:\/\/(www\.)?/i, '').replace(/[?#]?(utm_[^&]*&?)+$/i, '').replace(/\/+$/, '').toLowerCase();
      const back = Math.max(2, last - 400), old = last >= 2 ? await readText(sheetName, back, last, W) : [], mine = d.links.map(plain);
      if (!d.force) for (let i = old.length - 1; i >= 0; i--) if (C.links.some(c => { const t = plain((old[i][col(c)] || {}).text); return t && mine.includes(t); })) return { ok: false, reason: 'exists', row: back + i };
      return run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheetName), N = 30, block = ws.getRangeByIndexes(last, 0, N, W);
        block.load('text'); await ctx.sync();
        const t = (i, c) => R.clean((block.text[i] || [])[col(c)]), own = [C.country, C.region, C.eventDate, C.type, C.headline, ...C.links, C.label, C.drafter, C.done], me = R.clean(d.name).toLowerCase();
        let at = -1; for (let i = 0; i < N && at < 0; i++) if (own.every(c => !t(i, c)) && (!t(i, C.analyst) || t(i, C.analyst).toLowerCase() === me)) at = i;
        if (at < 0) return { ok: false, reason: 'No free row was found below row ' + last + '.' };
        const row = last + 1 + at, cell = c => ws.getRange(c + row), safe = v => /^[=+\-@']/.test(v) ? "'" + v : v, above = f => { const a = ws.getRange(C[f] + last); a.load('numberFormat'); return a; };
        const dates = { date: above('date'), eventDate: above('eventDate') }; await ctx.sync();
        const put = (f, v) => { cell(C[f]).values = [[typeof v === 'number' ? v : safe(v)]]; };
        const day = (f, v) => { if (!v) return; const nf = (dates[f].numberFormat || [['']])[0][0]; cell(C[f]).numberFormat = [[/[dmy]/i.test(nf) ? nf : 'mm-dd-yy']]; put(f, v); };
        if (!t(at, C.analyst)) put('analyst', d.name); if (!t(at, C.source)) put('source', d.values.source); if (!t(at, C.date)) day('date', d.values.date);
        put('country', d.values.country); if (d.values.region) put('region', d.values.region); day('eventDate', d.values.eventDate); put('type', d.values.type); put('label', d.values.label);
        const spots = [...C.links, ...(d.links.length > C.links.length ? await beyond(ctx, ws, C, row, d.links.length - C.links.length) : [])], L = d.links.slice(0, spots.length);
        L.forEach((u, i) => { cell(spots[i]).values = [[u]]; });
        put('headline', d.values.headline);                                  // last: a row without a headline is not an event yet
        await ctx.sync();
        try { L.forEach((u, i) => { cell(spots[i]).hyperlink = { address: u, textToDisplay: u }; }); await ctx.sync(); } catch { /* the address stands there as text */ }
        await paint(ctx, cell(C.label), d.values.label);
        const see = ws.getRangeByIndexes(row - 1, 0, 1, W); see.load('text'); await ctx.sync();
        const s = c => R.clean(see.text[0][col(c)]);
        return s(C.headline) === R.clean(d.values.headline) && s(C.country) === R.clean(d.values.country) ? { ok: true, row } : { ok: false, reason: 'Row ' + row + ' does not show what was written. Please look at it.', row };
      });
    }

    const STATUS = { 'HIGH PRIORITY': ['#FF0000', '#FFFFFF'], PRIORITY: ['#FFA500', '#000000'], MODERATE: ['#FFFF00', '#000000'], NORMAL: ['#00B050', '#FFFFFF'] };   // as the December sheet coloured them by itself
    /** The colour of the status cell. Where the sheet has its own rule for it, that one does it. */
    async function paint(ctx, cell, label) {
      const c = STATUS[String(label || '').trim().toUpperCase()]; if (!c) return;
      try { const n = cell.conditionalFormats.getCount(); await ctx.sync(); if (n.value > 0) return; cell.format.fill.color = c[0]; cell.format.font.color = c[1]; await ctx.sync(); } catch { /* no colour, the row stands */ }
    }
    /** Where a fourth link goes: from column O on, the first columns without a heading (in the sheets of 2026 that is Q, R, S). Only empty cells. */
    async function beyond(ctx, ws, C, row, n) {
      const a = Math.max(R.colIndex('O'), ...[C.label, C.drafter, C.done].map(c => R.colIndex(c) + 1)), N = 12, head = ws.getRangeByIndexes(0, a, 1, N), line = ws.getRangeByIndexes(row - 1, a, 1, N); head.load('text'); line.load('text,formulas'); await ctx.sync();
      const out = []; for (let i = 0; i < N && out.length < n; i++) if (!R.clean(head.text[0][i]) && !R.clean(line.text[0][i]) && !String(line.formulas[0][i] ?? '').trim()) { let k = a + i + 1, s = ''; while (k > 0) { s = String.fromCharCode(65 + (k - 1) % 26) + s; k = Math.floor((k - 1) / 26); } out.push(s); }
      return out;
    }
    /**
     * New links for a row that stands in the sheet: the next free link cells beside the first one, marked green. Only while "Yes" does not stand
     * there, only when the headline is still the same, and never over anything.
     */
    async function addLinks(sheetName, from, d) {
      const C = d.cols, col = R.colIndex, plain = u => String(u || '').trim().replace(/^https?:\/\/(www\.)?/i, '').replace(/[?#]?(utm_[^&]*&?)+$/i, '').replace(/\/+$/, '').toLowerCase();
      return run(async ctx => {
        const ws = ctx.workbook.worksheets.getItem(sheetName), read = async r => { const g = ws.getRangeByIndexes(r - 1, 0, 1, 26); g.load('text,formulas'); await ctx.sync(); return g; }, same = g => R.clean(g.text[0][col(C.headline)]) === R.clean(d.headline);
        let row = d.row, g = await read(row);
        if (!same(g)) { const last = await lastRow(sheetName, C.headline, from), a = Math.max(2, from - 150), all = await readText(sheetName, a, last, col(C.headline) + 1), k = all.map((r, i) => R.clean((r[col(C.headline)] || {}).text) === R.clean(d.headline) ? a + i : 0).filter(Boolean); if (k.length !== 1) return { ok: false, reason: 'The row was not found again. Its headline has changed.' }; row = k[0]; g = await read(row); if (!same(g)) return { ok: false, reason: 'The row has just moved.' }; }
        if (/^yes$/i.test(R.clean(g.text[0][col(C.done)]))) return { ok: false, reason: 'written', row };
        const have = g.text[0].map(plain), L = d.links.filter(u => !have.includes(plain(u))); if (!L.length) return { ok: true, row, added: 0 };
        const free = C.links.filter(c => !R.clean(g.text[0][col(c)]) && !String(g.formulas[0][col(c)] ?? '').trim()), spots = [...free, ...(L.length > free.length ? await beyond(ctx, ws, C, row, L.length - free.length) : [])]; if (spots.length < L.length) return { ok: false, reason: 'No free cell for the link in row ' + row + '.', row };
        L.forEach((u, i) => { ws.getRange(spots[i] + row).values = [[u]]; }); await ctx.sync();
        try { L.forEach((u, i) => { const c = ws.getRange(spots[i] + row); c.hyperlink = { address: u, textToDisplay: u }; c.format.fill.color = '#92D050'; }); await ctx.sync(); } catch { /* the address stands there as text */ }
        const see = await read(row); return L.every(u => see.text[0].map(plain).includes(plain(u))) ? { ok: true, row, added: L.length, cells: spots.slice(0, L.length) } : { ok: false, reason: 'Row ' + row + ' does not show the link. Please look at it.', row };
      });
    }

    async function sheetNames() {
      return run(async ctx => {
        const s = ctx.workbook.worksheets; s.load('items/name');
        await ctx.sync();
        return s.items.map(x => x.name);
      });
    }

    return { lastRow, readText, readDetails, claim, markDone, addRow, addLinks, sheetNames };
  }

  const api = { createSheet };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ScoutSheet = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
