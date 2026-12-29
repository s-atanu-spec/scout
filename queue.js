/*
 * Scout 0.6 - GitHub queue. One small JSON file per event, alert or recipe.
 * GitHub refuses to create a file that already exists (HTTP 422), which is
 * how Scout blocks duplicates without any server of its own.
 */
(function (root) {
  'use strict';

  function b64encode(text) {
    const bytes = new TextEncoder().encode(text);
    let bin = '';
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }
  function b64decode(b64) {
    const bin = atob(String(b64).replace(/\s/g, ''));
    return new TextDecoder().decode(Uint8Array.from(bin, c => c.charCodeAt(0)));
  }

  /** Short, readable errors. Never includes the key. */
  function explain(status, body) {
    if (status === 0) return 'No connection to GitHub (internet or network).';
    if (status === 401) return 'GitHub key rejected. Paste a new key in Recipe › Connection.';
    if (status === 403) return 'GitHub refused: the key lacks Contents permission, or the hourly limit was reached.';
    if (status === 404) return 'Queue repo not found, or the key cannot see it.';
    if (status === 409) return 'Someone saved at the same moment. Try again.';
    return 'GitHub error ' + status + (body && body.message ? ': ' + body.message : '');
  }

  function createQueue({ repo, token, fetchImpl }) {
    const doFetch = fetchImpl || ((...a) => fetch(...a));
    const base = 'https://api.github.com/repos/' + repo + '/contents/';

    async function call(path, options = {}) {
      if (!/^[\w.-]+\/[\w.-]+$/.test(repo || '')) return { status: -1, error: 'Queue repo must look like owner/name.' };
      if (!token) return { status: -1, error: 'No GitHub key saved yet.' };
      let res;
      const ctl = typeof AbortController !== 'undefined' ? new AbortController() : null;
      const timer = ctl ? setTimeout(() => ctl.abort(), 20000) : null;   // never wait more than 20 s
      try {
        res = await doFetch(base + path.split('/').map(encodeURIComponent).join('/'), {
          ...options,
          ...(ctl ? { signal: ctl.signal } : {}),
          cache: 'no-store',
          headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json',
            'X-GitHub-Api-Version': '2022-11-28', ...(options.body ? { 'Content-Type': 'application/json' } : {}) },
        });
      } catch {
        if (timer) clearTimeout(timer);
        return { status: 0, error: explain(0) };
      }
      const body = await res.json().catch(() => ({}));
      if (timer) clearTimeout(timer);
      return { status: res.status, body, error: res.ok ? null : explain(res.status, body) };
    }

    return {
      repo,
      /** Read a JSON file. Returns { found, data, sha } or { error }. */
      async read(path) {
        const r = await call(path);
        if (r.status === 404) return { found: false };
        if (r.error) return { error: r.error, status: r.status };
        try { return { found: true, data: JSON.parse(b64decode(r.body.content)), sha: r.body.sha }; }
        catch { return { error: 'File ' + path + ' is not valid JSON.' }; }
      },
      /** Create a file only if it does not exist. Returns { created } or { exists } or { error }. */
      async create(path, data, message) {
        // 409: someone saved to the queue at the same moment and NOTHING was written. Wait a little and try again; only a file that can be read counts as "exists".
        for (let n = 0; ; n++) {
          const r = await call(path, { method: 'PUT', body: JSON.stringify({ message, content: b64encode(JSON.stringify(data, null, 2)) }) });
          if (r.status === 201) return { created: true, sha: r.body.content && r.body.content.sha };
          if (r.status !== 422 && r.status !== 409) return { error: r.error, status: r.status };
          const c = await call(path); if (c.status === 200) return { exists: true, sha: c.body && c.body.sha };
          if (n >= 5 || (c.status !== 404 && n >= 2)) return { error: r.error, status: r.status };
          await new Promise(ok => setTimeout(ok, 400 * (n + 1) + Math.random() * 300));
        }
      },
      /** Replace a file that exists (sha from read), or create it when sha is empty. */
      async save(path, data, sha, message) {
        const body = { message, content: b64encode(JSON.stringify(data, null, 2)) };
        if (sha) body.sha = sha;
        const r = await call(path, { method: 'PUT', body: JSON.stringify(body) });
        if (r.status === 200 || r.status === 201) return { saved: true, sha: r.body.content && r.body.content.sha };
        return { error: r.status === 409 || r.status === 422 ? 'The recipe changed elsewhere. Reload it, then save again.' : r.error, status: r.status };
      },
      /** List a folder: { items:[{name,path,type}] } (empty when missing) or { error }. */
      async list(path) {
        const r = await call(path);
        if (r.status === 404) return { items: [] };
        if (r.error) return { error: r.error };
        return { items: Array.isArray(r.body) ? r.body.map(x => ({ name: x.name, path: x.path, type: x.type })) : [] };
      },
      /** Check the key and repo. */
      async test() {
        const r = await call('');
        if (r.status === 200 || r.status === 404) return { ok: true };
        return { ok: false, error: r.error };
      },
    };
  }

  const api = { createQueue, b64encode, b64decode, explain };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ScoutQueue = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
