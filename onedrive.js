// OneDrive over Microsoft Graph. Sign-in happens in the system browser (OAuth with PKCE),
// so this app never sees the password.
const crypto = require('crypto');
const fs = require('fs/promises');
const http = require('http');
const path = require('path');

const AUTH = 'https://login.microsoftonline.com/common/oauth2/v2.0';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const SCOPE = 'offline_access User.Read Files.ReadWrite';

module.exports = function createOneDrive({ dir, safeStorage, openExternal }) {
  const store = path.join(dir, 'onedrive.bin');
  let session; // { clientId, refresh, access, expires, user }

  async function load() {
    if (session !== undefined) return session;
    try { session = JSON.parse(safeStorage.decryptString(await fs.readFile(store))); }
    catch { session = null; }
    return session;
  }

  async function persist() {
    if (!safeStorage.isEncryptionAvailable()) return; // stay signed in for this run only
    const { clientId, refresh, user } = session;
    await fs.writeFile(store, safeStorage.encryptString(JSON.stringify({ clientId, refresh, user })));
  }

  async function token(params) {
    const res = await fetch(`${AUTH}/token`, { method: 'POST', body: new URLSearchParams(params) });
    const body = await res.json();
    if (!res.ok) throw new Error(body.error_description || body.error || 'Sign-in failed');
    return body;
  }

  async function access() {
    if (!await load()) throw new Error('Not signed in to OneDrive');
    if (!session.access || Date.now() > session.expires) {
      const t = await token({ client_id: session.clientId, grant_type: 'refresh_token', refresh_token: session.refresh, scope: SCOPE });
      session.access = t.access_token;
      session.refresh = t.refresh_token || session.refresh;
      session.expires = Date.now() + (t.expires_in - 60) * 1000;
      await persist();
    }
    return session.access;
  }

  async function graph(url, options = {}) {
    const res = await fetch(url.startsWith('https:') ? url : GRAPH + url, {
      ...options,
      headers: { ...options.headers, Authorization: `Bearer ${await access()}` }
    });
    if (res.status === 412) throw new Error('This file changed on OneDrive since you opened it. Use Save As to keep both versions.');
    if (!res.ok) {
      const body = await res.json().catch(() => ({}));
      throw new Error(body.error?.message || `OneDrive error ${res.status}`);
    }
    return res;
  }

  function waitForCode(server, state) {
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error('Sign-in timed out')), 5 * 60 * 1000);
      server.on('request', (req, res) => {
        const q = new URL(req.url, 'http://localhost').searchParams;
        if (q.get('state') !== state) { res.writeHead(404); res.end(); return; }
        res.writeHead(200, { 'content-type': 'text/plain; charset=utf-8' });
        res.end(q.get('code') ? 'Signed in. You can close this tab and return to the app.' : 'Sign-in was not completed.');
        clearTimeout(timer);
        if (q.get('code')) resolve(q.get('code'));
        else reject(new Error(q.get('error_description') || 'Sign-in cancelled'));
      });
    });
  }

  return {
    async status() {
      await load();
      return session ? { signedIn: true, user: session.user, clientId: session.clientId } : { signedIn: false };
    },

    async signIn(clientId) {
      clientId = String(clientId || '').trim();
      if (!/^[0-9a-f]{8}-([0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(clientId)) throw new Error('That is not a valid application (client) ID.');
      const verifier = crypto.randomBytes(48).toString('base64url');
      const state = crypto.randomBytes(16).toString('hex');
      const server = http.createServer();
      await new Promise((ok, fail) => server.once('error', fail).listen(0, '127.0.0.1', ok));
      try {
        const redirect = `http://localhost:${server.address().port}`;
        const waiting = waitForCode(server, state);
        await openExternal(`${AUTH}/authorize?` + new URLSearchParams({
          client_id: clientId, response_type: 'code', redirect_uri: redirect, scope: SCOPE, state,
          code_challenge: crypto.createHash('sha256').update(verifier).digest('base64url'),
          code_challenge_method: 'S256', prompt: 'select_account'
        }));
        const code = await waiting;
        const t = await token({ client_id: clientId, grant_type: 'authorization_code', code, redirect_uri: redirect, code_verifier: verifier });
        session = { clientId, refresh: t.refresh_token, access: t.access_token, expires: Date.now() + (t.expires_in - 60) * 1000 };
        const me = await (await graph('/me')).json();
        session.user = me.userPrincipalName || me.displayName;
        await persist();
        return this.status();
      } finally {
        server.close();
      }
    },

    async signOut() {
      session = null;
      await fs.rm(store, { force: true });
    },

    async list(folderId) {
      let url = `${folderId ? `/me/drive/items/${encodeURIComponent(folderId)}` : '/me/drive/root'}/children?$top=200`;
      const items = [];
      while (url) {
        const page = await (await graph(url)).json();
        items.push(...page.value);
        url = page['@odata.nextLink'];
      }
      return items
        .filter(i => i.folder || /\.(docx?|docm|dot[xm]?|rtf|md|txt|html?|xlsx?|xlsm|xlt[xm]?|csv|xml|pptx?|pptm|pps[xm]?|pot[xm]?)$/i.test(i.name))
        .map(i => ({ id: i.id, name: i.name, folder: !!i.folder }));
    },

    async download(id) {
      const meta = await (await graph(`/me/drive/items/${encodeURIComponent(id)}`)).json();
      const data = Buffer.from(await (await graph(`/me/drive/items/${encodeURIComponent(id)}/content`)).arrayBuffer());
      return { id, name: meta.name, etag: meta.eTag, folderId: meta.parentReference?.id, data };
    },

    // With an id the file is replaced only if unchanged; without one, a new file is made
    // and renamed if that name is taken.
    async upload({ id, etag, folderId, name, data }) {
      let url;
      const headers = { 'content-type': 'application/octet-stream' };
      if (id) {
        url = `/me/drive/items/${encodeURIComponent(id)}/content`;
        if (etag) headers['if-match'] = etag;
      } else {
        const parent = folderId ? `items/${encodeURIComponent(folderId)}` : 'root';
        url = `/me/drive/${parent}:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=rename`;
      }
      const item = await (await graph(url, { method: 'PUT', headers, body: Buffer.from(data) })).json();
      return { id: item.id, name: item.name, etag: item.eTag, folderId: item.parentReference?.id };
    }
  };
};
