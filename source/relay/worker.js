// Voop Sheets relay: holds one ChatGPT sign-in and forwards AI requests for its owner.
// Tokens are encrypted in a Durable Object and never leave the relay. The app only gets a session pass.
import { DurableObject } from 'cloudflare:workers';
const ISS = 'https://auth.openai.com', API = 'https://api.openai.com/v1', AUTHZ = ISS + '/api/accounts/authorize', TOKEN = ISS + '/api/accounts/oauth/token';
const REDIRECT = 'http://127.0.0.1:1455/auth/callback', SCOPE = 'openid profile email offline_access resource.invoke chatgpt.tokens.use.direct', PLAN = 'chatgpt.tokens.use.direct';
const te = new TextEncoder(), td = new TextDecoder();
const b64 = b => { let s = ''; for (const x of new Uint8Array(b)) s += String.fromCharCode(x); return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); };
const un64 = s => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/')), c => c.charCodeAt(0));
const rnd = n => b64(crypto.getRandomValues(new Uint8Array(n || 32))), sha = async s => b64(await crypto.subtle.digest('SHA-256', te.encode(s)));
class Err extends Error { constructor(status, code, msg) { super(msg); this.status = status; this.code = code; } }
const form = o => ({ method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded', Accept: 'application/json' }, body: new URLSearchParams(o) });
const DEAD = /invalid_grant|invalid_refresh_token|token_expired|refresh_token_(expired|invalidated|reused)/;

export class Vault extends DurableObject {
  constructor(ctx, env) { super(ctx, env); this.s = ctx.storage; this.ref = null; }
  async key() { return this.k ||= await crypto.subtle.importKey('raw', un64(this.env.TOKEN_KEY), 'AES-GCM', false, ['encrypt', 'decrypt']); }
  async seal(o) { const iv = crypto.getRandomValues(new Uint8Array(12)); return b64(iv) + '.' + b64(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await this.key(), te.encode(JSON.stringify(o)))); }
  async open(s) { const [iv, d] = s.split('.'); return JSON.parse(td.decode(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: un64(iv) }, await this.key(), un64(d)))); }
  async tok() { const t = await this.s.get('tokens'); return t ? this.open(t) : null; }
  async run(fn) { try { return { ok: await fn() }; } catch (e) { return { err: { status: e.status || 500, code: e.code || 'relay_error', message: e.status ? e.message : 'The relay had a problem. Try again.' } }; } }

  start() {
    return this.run(async () => {
      const now = Date.now(), P = await this.s.list({ prefix: 'p:' }); let n = 0;
      for (const [k, v] of P) if (v.exp < now) await this.s.delete(k); else n++;
      if (n >= 20) throw new Err(429, 'busy', 'Too many sign-in attempts. Wait 15 minutes and try again.');
      let host = await this.s.get('host'); if (!host) await this.s.put('host', host = 'urn:uuid:' + crypto.randomUUID());
      const cid = await this.s.get('client'), id = rnd(), p = { state: rnd(), nonce: rnd(), ver: rnd(48), cid: cid || null, exp: now + 15 * 60e3 };
      await this.s.put('p:' + await sha(id), p);
      const q = new URLSearchParams({ client_id: cid || 'dynamic_agent_client', ...(cid ? {} : { agent_name_hint: 'Voop Sheets' }), ext_agent_host_id: host, response_type: 'code', redirect_uri: REDIRECT, scope: SCOPE, resource: API, state: p.state, nonce: p.nonce, code_challenge_method: 'S256', code_challenge: await sha(p.ver) });
      return { pending: id, url: AUTHZ + '?' + q };
    });
  }
  finish(pending, link) {
    return this.run(async () => {
      const k = 'p:' + await sha(String(pending || '')), p = await this.s.get(k); if (!p || p.exp < Date.now()) throw new Err(400, 'expired', 'That sign-in has timed out. Start again.');
      const i = String(link || '').indexOf('?'), q = new URLSearchParams(i < 0 ? '' : String(link).trim().slice(i + 1).split('#')[0]);
      if (!q.get('state')) throw new Err(400, 'bad_link', 'That is not the right link. It should start with 127.0.0.1 and contain "code=".');
      if (q.get('state') !== p.state) throw new Err(400, 'bad_state', 'That link is from an older sign-in. Start again.');
      if (q.get('error')) { await this.s.delete(k); throw new Err(400, 'denied', 'ChatGPT sign-in was cancelled.'); }
      const got = q.get('client_id'), cid = p.cid || got; if (!cid || !q.get('code')) throw new Err(400, 'bad_link', 'The link is incomplete. Copy the whole address and try again.');
      if (p.cid && got && got !== p.cid) throw new Err(400, 'bad_client', 'That sign-in did not match this app. Start again.');
      const r = await fetch(TOKEN, form({ grant_type: 'authorization_code', client_id: cid, code: q.get('code'), code_verifier: p.ver, redirect_uri: REDIRECT, resource: API }));
      const j = await r.json().catch(() => ({})); if (!r.ok) { if (r.status < 500) await this.s.delete(k); throw new Err(400, 'exchange', r.status < 500 ? 'ChatGPT did not accept that link. It may have expired, so start again.' : 'ChatGPT is not responding. Try again in a minute.'); }
      await this.s.delete(k); const id = await this.verify(j.id_token, cid, p.nonce), scopes = String(Array.isArray(j.scopes) ? j.scopes.join(' ') : j.scope || j.scopes || q.get('scope') || '');
      const kill = () => this.revoke(j.refresh_token, cid), own = await this.s.get('owner');
      if (own && own !== id.sub) { await kill(); throw new Err(403, 'not_owner', 'This app is already linked to a different ChatGPT account.'); }
      if (!scopes.split(/\s+/).includes(PLAN)) { await kill(); throw new Err(403, 'no_plan', 'You signed in, but did not allow use of your ChatGPT plan. Start again and allow it.'); }
      const ses = rnd(); await this.s.put({ owner: id.sub, client: cid, email: id.email || '', tokens: await this.seal({ a: j.access_token, r: j.refresh_token, exp: Date.now() + (j.expires_in || 3600) * 1e3 }), ['s:' + await sha(ses)]: Date.now() });
      return { session: ses, email: id.email || '' };
    });
  }
  async verify(jwt, aud, nonce) {
    const bad = () => new Err(400, 'bad_identity', 'The ChatGPT sign-in could not be verified. Start again.'); try {
      const [h, b, s] = jwt.split('.'), hd = JSON.parse(td.decode(un64(h))), c = JSON.parse(td.decode(un64(b))), cfg = await (await fetch(ISS + '/.well-known/openid-configuration')).json(), ks = (await (await fetch(cfg.jwks_uri)).json()).keys, jwk = ks.find(x => x.kid === hd.kid);
      const alg = { RS256: [{ name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }, 'RSASSA-PKCS1-v1_5'], ES256: [{ name: 'ECDSA', namedCurve: 'P-256' }, { name: 'ECDSA', hash: 'SHA-256' }] }[hd.alg]; if (!jwk || !alg) throw bad();
      const key = await crypto.subtle.importKey('jwk', { kty: jwk.kty, n: jwk.n, e: jwk.e, crv: jwk.crv, x: jwk.x, y: jwk.y }, alg[0], false, ['verify']);
      if (!await crypto.subtle.verify(alg[1], key, un64(s), te.encode(h + '.' + b))) throw bad();
      if (c.iss.replace(/\/$/, '') !== cfg.issuer.replace(/\/$/, '') || !new URL(cfg.issuer).hostname.endsWith('openai.com') || ![].concat(c.aud).includes(aud) || c.nonce !== nonce || !c.sub || c.exp * 1e3 < Date.now() - 6e4) throw bad(); return c;
    } catch { throw bad(); }
  }
  async revoke(t, cid) { if (!t) return true; try { const c = await (await fetch(ISS + '/.well-known/openid-configuration')).json(); return (await fetch(c.revocation_endpoint, form({ token: t, token_type_hint: 'refresh_token', client_id: cid }))).ok; } catch { return false; } }
  async auth(ses) { if (!ses || !await this.s.get('s:' + await sha(ses))) throw new Err(401, 'signed_out', 'Connect ChatGPT again in Settings.'); }
  access(ses, stale) {
    return this.run(async () => {
      await this.auth(ses); let t = await this.tok(); if (!t) throw new Err(401, 'signed_out', 'Connect ChatGPT again in Settings.');
      if (t.a !== stale && t.exp > Date.now() + 120e3) return t.a;
      this.ref ||= this.refresh(t).finally(() => this.ref = null); return this.ref; // refresh tokens work once, so never two at a time
    });
  }
  async refresh(t) {
    const cid = await this.s.get('client'); let r, x; try { r = await fetch(TOKEN, form({ grant_type: 'refresh_token', client_id: cid, refresh_token: t.r, resource: API })); x = await r.text(); } catch { throw new Err(503, 'unreachable', 'ChatGPT could not be reached. Try again in a minute.'); }
    if (!r.ok) { if (DEAD.test(x)) { await this.s.delete('tokens'); throw new Err(401, 'signed_out', 'Your ChatGPT sign-in has ended. Connect it again in Settings.'); } throw new Err(503, 'refresh_failed', 'ChatGPT could not renew the sign-in. Try again in a minute.'); }
    const j = JSON.parse(x); await this.s.put('tokens', await this.seal({ a: j.access_token, r: j.refresh_token || t.r, exp: Date.now() + (j.expires_in || 3600) * 1e3 })); return j.access_token;
  }
  logout(ses) { return this.run(async () => { await this.auth(ses); const t = await this.tok(), ok = t ? await this.revoke(t.r, await this.s.get('client')) : true; await this.s.delete('tokens'); for (const k of (await this.s.list({ prefix: 's:' })).keys()) await this.s.delete(k); return { revoked: ok }; }); }
}

const OK = ['model', 'instructions', 'input', 'tools', 'tool_choice', 'parallel_tool_calls', 'reasoning', 'text'];
export default {
  async fetch(req, env) {
    const o = req.headers.get('Origin'), cors = { 'Access-Control-Allow-Origin': env.APP_ORIGIN, 'Access-Control-Allow-Headers': 'Authorization, Content-Type', 'Access-Control-Allow-Methods': 'GET, POST, OPTIONS', 'Access-Control-Max-Age': '86400', Vary: 'Origin', 'Cache-Control': 'no-store' };
    const out = (b, s = 200) => new Response(JSON.stringify(b), { status: s, headers: { ...cors, 'Content-Type': 'application/json' } }), bad = e => out({ error: { code: e.code, message: e.message } }, e.status);
    if (o !== env.APP_ORIGIN) return new Response('Not found', { status: 404 }); if (req.method === 'OPTIONS') return new Response(null, { status: 204, headers: cors });
    const v = env.VAULT.get(env.VAULT.idFromName('owner'), { locationHint: 'apac' }), p = new URL(req.url).pathname, ses = (req.headers.get('Authorization') || '').replace(/^Bearer /, ''), send = r => r.err ? bad(r.err) : out(r.ok);
    try {
      if (req.method === 'POST' && p === '/start') return send(await v.start());
      if (req.method === 'POST' && p === '/finish') { const b = await req.json(); return send(await v.finish(b.pending, b.link)); }
      if (req.method === 'POST' && p === '/logout') return send(await v.logout(ses));
      const m = p === '/models' && req.method === 'GET', g = p === '/responses' && req.method === 'POST'; if (!m && !g) return out({ error: { code: 'not_found', message: 'Not found' } }, 404);
      let body; if (g) { const x = await req.text(); if (x.length > 4e6) return bad({ status: 413, code: 'too_big', message: 'This chat has grown too long. Start a new one.' }); const j = JSON.parse(x); body = { store: false, stream: true }; for (const k of OK) if (j[k] !== undefined) body[k] = j[k]; body = JSON.stringify(body); }
      let a = await v.access(ses), r; if (a.err) return bad(a.err);
      for (let i = 0; i < 2; i++) { r = await fetch(API + p, { method: req.method, body, signal: req.signal, headers: { Authorization: 'Bearer ' + a.ok, ...(g ? { 'Content-Type': 'application/json' } : {}) } }); if (r.status !== 401 || i) break; a = await v.access(ses, a.ok); if (a.err) return bad(a.err); }
      return new Response(r.body, { status: r.status, headers: { ...cors, 'Content-Type': r.headers.get('Content-Type') || 'application/json' } });
    } catch { return out({ error: { code: 'relay_error', message: 'The relay could not complete that. Try again.' } }, 502); }
  }
};
