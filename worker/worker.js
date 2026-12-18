// AI Photo Finder — photo folder API on Cloudflare Workers (free plan, no dependencies).
//
// The folder owner authorizes ONCE with their personal Microsoft account (OAuth 2.0 auth-code + PKCE,
// public client — no client secret). The refresh token is kept in Workers KV and used to READ one
// OneDrive folder and all its sub-folders. Employees never sign in: they receive the photo list,
// thumbnails and originals of that folder only. Nothing is written to OneDrive.
//
// Bindings / variables (Settings → Variables):
//   APF_KV          KV namespace binding (required)
//   MS_CLIENT_ID    app registration (personal Microsoft accounts) — required
//   FOLDER_PATH     folder inside the owner's OneDrive, e.g. VYBE-2026
//   OWNER_DRIVE_ID  only this OneDrive may be connected (e.g. 63ae66b251083acf)
//   ALLOWED_ORIGINS comma-separated web origins allowed to call the API

const AUTH = 'https://login.microsoftonline.com/consumers/oauth2/v2.0';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const SCOPES = 'Files.Read User.Read offline_access';
const IMG = /\.(jpe?g|png|webp|heic|heif)$/i;
const RESCAN_MS = 15 * 60 * 1000;

// Per-isolate memo so busy endpoints (thumbnails) don't re-parse the whole index on every
// request — keeps CPU time inside the free plan's per-request limit even with thousands of photos.
let memo = { at: 0, scannedAt: '', byId: new Map() };
async function photoById(env, id) {
  if (Date.now() - memo.at > 60_000 || !memo.byId.size) {
    const meta = await env.APF_KV.get('meta', 'json');
    if (!memo.byId.size || !meta || meta.scannedAt !== memo.scannedAt) {
      const index = await env.APF_KV.get('index', 'json');
      memo = { at: Date.now(), scannedAt: index?.scannedAt || '', byId: new Map((index?.photos || []).map((p) => [p.id, p])) };
    } else {
      memo.at = Date.now();
    }
  }
  return memo.byId.get(id);
}

const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const rand = (n) => b64url(crypto.getRandomValues(new Uint8Array(n)));

function corsHeaders(req, env) {
  const o = req.headers.get('Origin');
  const allowed = (env.ALLOWED_ORIGINS || 'https://veera-gogasani.github.io').split(',').map((s) => s.trim());
  if (o && (allowed.includes(o) || /^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/.test(o))) {
    return { 'Access-Control-Allow-Origin': o, Vary: 'Origin' };
  }
  return {};
}
const json = (req, env, body, status = 200, extra = {}) =>
  new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json; charset=utf-8', 'X-Content-Type-Options': 'nosniff', ...corsHeaders(req, env), ...extra } });
const page = (status, title, msg) =>
  new Response(`<!doctype html><meta name=viewport content="width=device-width"><title>${title}</title><body style="font-family:Segoe UI,system-ui;max-width:560px;margin:60px auto;padding:0 20px;color:#0f1b33"><h2 style="color:#0b1f44">${title}</h2><p style="line-height:1.6">${msg}</p></body>`, { status, headers: { 'Content-Type': 'text/html; charset=utf-8' } });

async function tokenRequest(env, params) {
  const res = await fetch(`${AUTH}/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: env.MS_CLIENT_ID, scope: SCOPES, ...params }),
  });
  const body = await res.json();
  if (!res.ok) throw new Error(body.error_description || body.error || `token ${res.status}`);
  return body;
}

async function getAccess(env) {
  const cached = await env.APF_KV.get('access', 'json');
  if (cached && Date.now() < cached.exp - 60_000) return cached.token;
  const state = await env.APF_KV.get('owner', 'json');
  if (!state?.refresh_token) throw Object.assign(new Error('Photo folder not connected yet'), { status: 503 });
  const t = await tokenRequest(env, { grant_type: 'refresh_token', refresh_token: state.refresh_token });
  await env.APF_KV.put('access', JSON.stringify({ token: t.access_token, exp: Date.now() + t.expires_in * 1000 }), { expirationTtl: Math.max(60, t.expires_in) });
  if (t.refresh_token && t.refresh_token !== state.refresh_token) {
    await env.APF_KV.put('owner', JSON.stringify({ ...state, refresh_token: t.refresh_token }));
  }
  return t.access_token;
}

async function graph(env, url, init = {}) {
  for (let attempt = 0; ; attempt++) {
    const token = await getAccess(env);
    const res = await fetch(url.startsWith('http') ? url : GRAPH + url, { ...init, headers: { Authorization: `Bearer ${token}`, ...(init.headers || {}) } });
    if ([429, 503].includes(res.status) && attempt < 2) {
      await new Promise((r) => setTimeout(r, Math.min(5, Number(res.headers.get('Retry-After')) || 1) * 1000));
      continue;
    }
    if (res.status === 401 && attempt === 0) { await env.APF_KV.delete('access'); continue; }
    return res;
  }
}
async function graphJson(env, url) {
  const res = await graph(env, url);
  if (!res.ok) throw Object.assign(new Error(`Graph ${res.status}: ${(await res.text()).slice(0, 200)}`), { status: res.status });
  return res.json();
}

// Recursive scan of the folder and every sub-folder, following @odata.nextLink.
const MAX_PHOTOS = 10000; // safety limits for very large or looping folder trees
const MAX_FOLDERS = 2000;

async function scan(env) {
  const folderPath = env.FOLDER_PATH || 'VYBE-2026';
  const enc = folderPath.split('/').map(encodeURIComponent).join('/');
  const root = await graphJson(env, `/me/drive/root:/${enc}?$select=id,name,folder`);
  if (!root.folder) throw new Error('Configured path is not a folder');
  const photos = [];
  // Breadth-first, cycle-safe walk. Folder shortcuts ("Add shortcut to My files") appear as
  // remoteItem and live on another drive — follow them too, remembering which drive they're on.
  const queue = [{ id: root.id, drive: null, path: root.name }];
  const seen = new Set([`me:${root.id}`]);
  let folders = 0;
  while (queue.length && photos.length < MAX_PHOTOS && folders < MAX_FOLDERS) {
    const batch = queue.splice(0, 6); // a few folders in parallel
    await Promise.all(batch.map(async (f) => {
      folders++;
      const base = f.drive ? `/drives/${f.drive}/items/${f.id}` : `/me/drive/items/${f.id}`;
      let next = `${base}/children?$top=999&$select=id,name,size,file,folder,remoteItem`;
      while (next) {
        const pg = await graphJson(env, next);
        for (const it of pg.value || []) {
          const r = it.remoteItem;
          if (it.folder || r?.folder) {
            const drive = r ? r.parentReference?.driveId || null : f.drive;
            const id = r ? r.id : it.id;
            const key = `${drive || 'me'}:${id}`;
            if (!seen.has(key)) { seen.add(key); queue.push({ id, drive, path: `${f.path}/${it.name}` }); }
          } else if ((it.file || r?.file) && IMG.test(it.name) && photos.length < MAX_PHOTOS) {
            const drive = r ? r.parentReference?.driveId || null : f.drive;
            photos.push({ id: r ? r.id : it.id, ...(drive ? { d: drive } : {}), name: it.name, folderPath: f.path, size: (r ? r.size : it.size) || 0 });
          }
        }
        next = pg['@odata.nextLink'];
      }
    }));
  }
  photos.sort((a, b) => (a.folderPath + '/' + a.name).localeCompare(b.folderPath + '/' + b.name));
  const index = { folderName: root.name, folders, scannedAt: new Date().toISOString(), photos };
  await env.APF_KV.put('index', JSON.stringify(index));
  await env.APF_KV.put('meta', JSON.stringify({ folderName: index.folderName, folders, count: photos.length, scannedAt: index.scannedAt }));
  return index;
}
async function getMeta(env, ctx) {
  let meta = await env.APF_KV.get('meta', 'json');
  if (!meta) {
    const idx = await scan(env);
    return { folderName: idx.folderName, folders: idx.folders, count: idx.photos.length, scannedAt: idx.scannedAt };
  }
  if (Date.now() - Date.parse(meta.scannedAt) > RESCAN_MS) {
    const lock = await env.APF_KV.get('scanlock');
    if (!lock) {
      await env.APF_KV.put('scanlock', '1', { expirationTtl: 120 });
      ctx.waitUntil(scan(env).catch((e) => console.log('rescan failed', e.message)));
    }
  }
  return meta;
}

// ---- GitHub Actions identity (OIDC): lets the indexing job upload without any stored secret ----
const GH_ISSUER = 'https://token.actions.githubusercontent.com';
let ghKeys = { at: 0, keys: [] };
const b64urlBytes = (s) => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((s.length + 3) % 4)), (c) => c.charCodeAt(0));
async function verifyGitHubJob(env, authHeader) {
  const tok = (authHeader || '').replace(/^Bearer\s+/i, '');
  const parts = tok.split('.');
  if (parts.length !== 3 || !env.GITHUB_REPOSITORY) return false;
  const header = JSON.parse(new TextDecoder().decode(b64urlBytes(parts[0])));
  const claims = JSON.parse(new TextDecoder().decode(b64urlBytes(parts[1])));
  if (header.alg !== 'RS256') return false;
  if (Date.now() - ghKeys.at > 3600_000 || !ghKeys.keys.some((k) => k.kid === header.kid)) {
    const jwks = await (await fetch(`${GH_ISSUER}/.well-known/jwks`)).json();
    ghKeys = { at: Date.now(), keys: jwks.keys || [] };
  }
  const jwk = ghKeys.keys.find((k) => k.kid === header.kid);
  if (!jwk) return false;
  const key = await crypto.subtle.importKey('jwk', jwk, { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }, false, ['verify']);
  const ok = await crypto.subtle.verify('RSASSA-PKCS1-v1_5', key, b64urlBytes(parts[2]), new TextEncoder().encode(`${parts[0]}.${parts[1]}`));
  const now = Date.now() / 1000;
  return ok && claims.iss === GH_ISSUER && claims.aud === 'ai-photo-finder-api' && claims.repository === env.GITHUB_REPOSITORY
    && claims.ref === 'refs/heads/main' && claims.event_name !== 'pull_request' && claims.exp > now && (claims.nbf || 0) <= now + 60;
}

async function keyOk(env, req) {
  const key = req.headers.get('X-Engine-Key') || '';
  if (key && env.ENGINE_KEY_SHA256) {
    const digest = [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(key)))].map((b) => b.toString(16).padStart(2, '0')).join('');
    if (digest === env.ENGINE_KEY_SHA256) return true;
  }
  try { return await verifyGitHubJob(env, req.headers.get('Authorization')); } catch { return false; }
}

export default {
  async fetch(req, env, ctx) {
    const url = new URL(req.url);
    const base = `${url.protocol}//${url.host}`;
    try {
      if (req.method === 'OPTIONS') return new Response(null, { status: 204, headers: { ...corsHeaders(req, env), 'Access-Control-Allow-Methods': 'GET', 'Access-Control-Max-Age': '86400' } });
      if (url.pathname === '/') {
        const owner = await env.APF_KV.get('owner', 'json');
        return json(req, env, { service: 'AI Photo Finder photo API', connected: !!owner });
      }

      // ---- one-time owner authorization ----
      if (url.pathname === '/auth/start') {
        if (!env.MS_CLIENT_ID) return page(500, 'Not configured', 'MS_CLIENT_ID is missing.');
        const verifier = rand(32);
        const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
        const state = rand(16);
        await env.APF_KV.put(`pkce:${state}`, verifier, { expirationTtl: 600 });
        const q = new URLSearchParams({ client_id: env.MS_CLIENT_ID, response_type: 'code', redirect_uri: `${base}/auth/callback`, scope: SCOPES, state, code_challenge: challenge, code_challenge_method: 'S256', prompt: 'select_account' });
        return Response.redirect(`${AUTH}/authorize?${q}`, 302);
      }
      if (url.pathname === '/auth/callback') {
        if (url.searchParams.get('error')) return page(400, 'Not authorized', `Microsoft said: ${String(url.searchParams.get('error_description') || url.searchParams.get('error')).replace(/[<>&]/g, '')}`);
        const state = url.searchParams.get('state') || '';
        const verifier = await env.APF_KV.get(`pkce:${state}`);
        await env.APF_KV.delete(`pkce:${state}`);
        if (!verifier) return page(400, 'Link expired', 'Please click Authorize again.');
        const t = await tokenRequest(env, { grant_type: 'authorization_code', code: url.searchParams.get('code') || '', redirect_uri: `${base}/auth/callback`, code_verifier: verifier });
        const drive = await (await fetch(`${GRAPH}/me/drive?$select=id,owner`, { headers: { Authorization: `Bearer ${t.access_token}` } })).json();
        const driveId = String(drive.id || '').toLowerCase();
        if (env.OWNER_DRIVE_ID && driveId !== env.OWNER_DRIVE_ID.toLowerCase()) {
          return page(403, 'Wrong account', 'This Microsoft account does not own the photo folder. Please sign in with the account that owns it.');
        }
        await env.APF_KV.put('owner', JSON.stringify({ refresh_token: t.refresh_token, driveId, connectedAt: new Date().toISOString() }));
        await env.APF_KV.put('access', JSON.stringify({ token: t.access_token, exp: Date.now() + t.expires_in * 1000 }), { expirationTtl: Math.max(60, t.expires_in) });
        await env.APF_KV.delete('index');
        await env.APF_KV.delete('meta');
        memo = { at: 0, scannedAt: '', byId: new Map() };
        let summary = '';
        try { const idx = await scan(env); summary = ` Found <b>${idx.photos.length}</b> photos in <b>${idx.folders}</b> folder(s).`; } catch (e) { summary = ` (First scan: ${String(e.message).replace(/[<>&]/g, '')})`; }
        return page(200, 'Photo folder connected ✔', `AI Photo Finder can now read <b>${env.FOLDER_PATH || 'VYBE-2026'}</b> (read-only).${summary} You can close this tab.<br><br>To revoke later: account.microsoft.com → Privacy → Apps and services.`);
      }

      // ---- public read-only API ----
      // Cloud face index, built by the GitHub Actions job (key-protected upload), read by the web app.
      if (url.pathname === '/api/faceindex') {
        if (req.method === 'POST') {
          if (!(await keyOk(env, req))) return json(req, env, { error: 'Forbidden' }, 403);
          // Stored as-is (no parsing: large JSON would exceed the free plan's CPU limit). The summary
          // comes in a header so the app can show progress without downloading the index.
          const body = await req.text();
          if (body.length > 24 * 1024 * 1024) return json(req, env, { error: 'Index too large' }, 413);
          if (!body.startsWith('{') || !body.includes('"emb"')) return json(req, env, { error: 'Bad index' }, 400);
          let meta = {};
          try { meta = JSON.parse(req.headers.get('X-Index-Meta') || '{}'); } catch { /* ignore */ }
          await env.APF_KV.put('faceindex', body);
          await env.APF_KV.put('faceindex_meta', JSON.stringify({ model: String(meta.model || ''), photos: Number(meta.photos) || 0, faces: Number(meta.faces) || 0, total: Number(meta.total) || 0, updatedAt: new Date().toISOString() }));
          return json(req, env, { ok: true });
        }
        if (url.searchParams.get('meta') === '1') {
          const m = await env.APF_KV.get('faceindex_meta', 'json');
          return json(req, env, m || { photos: 0, faces: 0 }, 200, { 'Cache-Control': 'no-store' });
        }
        const raw = await env.APF_KV.get('faceindex', 'text');
        if (!raw) return json(req, env, { error: 'No index yet' }, 404);
        return new Response(raw, { headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', ...corsHeaders(req, env) } });
      }
      // Instant-search engine (Python server on the owner's PC): where the web app can reach it.
      if (url.pathname === '/api/engine') {
        if (req.method === 'POST') {
          const key = req.headers.get('X-Engine-Key') || '';
          const digest = [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(key)))].map((b) => b.toString(16).padStart(2, '0')).join('');
          if (!env.ENGINE_KEY_SHA256 || digest !== env.ENGINE_KEY_SHA256) return json(req, env, { error: 'Forbidden' }, 403);
          const body = await req.json().catch(() => ({}));
          const u = String(body.url || '');
          if (!/^https:\/\/[a-z0-9-]+\.trycloudflare\.com$/.test(u) && !/^https:\/\/[a-z0-9.-]+\.(hf\.space|onrender\.com|fly\.dev)$/.test(u)) return json(req, env, { error: 'Unsupported URL' }, 400);
          await env.APF_KV.put('engine', JSON.stringify({ url: u, at: new Date().toISOString() }));
          return json(req, env, { ok: true });
        }
        const e = await env.APF_KV.get('engine', 'json');
        return json(req, env, e || { url: null }, 200, { 'Cache-Control': 'no-store' });
      }
      if (url.pathname === '/api/status' || url.pathname === '/api/photos') {
        const owner = await env.APF_KV.get('owner', 'json');
        if (!owner) return json(req, env, { connected: false, error: 'Photo folder not connected yet' }, url.pathname === '/api/photos' ? 503 : 200);
        const meta = await getMeta(env, ctx);
        if (url.pathname === '/api/status') return json(req, env, { connected: true, folderName: meta.folderName, photos: meta.count, folders: meta.folders, scannedAt: meta.scannedAt });
        const raw = await env.APF_KV.get('index', 'text'); // served as-is: no parse, no re-stringify
        return new Response(raw, { headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', ...corsHeaders(req, env) } });
      }
      let m = url.pathname.match(/^\/api\/(thumb|file)\/([^/]+)$/);
      if (m) {
        const id = decodeURIComponent(m[2]);
        const size = ['medium', 'large', 'c1600x1600'].includes(url.searchParams.get('size')) ? url.searchParams.get('size') : 'large';
        const cache = caches.default;
        const key = new Request(`${base}/__thumb/${encodeURIComponent(id)}/${size}`);
        if (m[1] === 'thumb') {
          // A cached preview was validated when it was first stored — serve it straight away.
          const hit = await cache.match(key);
          if (hit) return new Response(hit.body, { headers: { 'Content-Type': hit.headers.get('content-type') || 'image/jpeg', 'Cache-Control': 'public, max-age=86400', 'X-Content-Type-Options': 'nosniff', ...corsHeaders(req, env) } });
        }
        const p = await photoById(env, id);
        if (!p) return json(req, env, { error: 'Not found' }, 404); // only photos inside the configured folder
        if (m[1] === 'thumb') {
          const itemPath = p.d ? `/drives/${p.d}/items/${p.id}` : `/me/drive/items/${p.id}`;
          const up = await graph(env, `${itemPath}/thumbnails/0/${size}/content`);
          if (!up.ok) return json(req, env, { error: 'Preview not available' }, up.status === 404 ? 404 : 502);
          const res = new Response(up.body, { headers: { 'Content-Type': up.headers.get('content-type') || 'image/jpeg', 'Cache-Control': 'public, max-age=86400', 'X-Content-Type-Options': 'nosniff', ...corsHeaders(req, env) } });
          const store = res.clone();
          ctx.waitUntil(cache.put(key, new Response(store.body, { headers: { 'Content-Type': store.headers.get('content-type') || 'image/jpeg', 'Cache-Control': 'public, max-age=86400' } })).catch(() => {}));
          return res;
        }
        const up = await graph(env, `${p.d ? `/drives/${p.d}/items/${p.id}` : `/me/drive/items/${p.id}`}/content`);
        if (!up.ok) return json(req, env, { error: 'File not available' }, 502);
        return new Response(up.body, { headers: { 'Content-Type': up.headers.get('content-type') || 'application/octet-stream', 'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(p.name)}`, 'Cache-Control': 'private, max-age=3600', 'X-Content-Type-Options': 'nosniff', ...corsHeaders(req, env) } });
      }
      return json(req, env, { error: 'Not found' }, 404);
    } catch (e) {
      console.log(url.pathname, e.message);
      return json(req, env, { error: e.status === 503 ? e.message : 'Server error' }, e.status === 503 ? 503 : 500);
    }
  },
};
