'use strict';
// Google sign-in (OAuth 2.0 for desktop apps: loopback redirect + PKCE) and an authenticated API proxy.
// Tokens are encrypted with the OS keyring (safeStorage) and never reach the renderer.
const { app, shell, safeStorage } = require('electron');
const http = require('http');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');

// Tests can point everything at a local mock server.
const MOCK = process.env.GEESHEETS_GOOGLE_MOCK || '';
const EP = MOCK ? {
  auth: `${MOCK}/o/oauth2/v2/auth`, token: `${MOCK}/token`, revoke: `${MOCK}/revoke`, user: `${MOCK}/v1/userinfo`, apis: [MOCK],
} : {
  auth: 'https://accounts.google.com/o/oauth2/v2/auth', token: 'https://oauth2.googleapis.com/token', revoke: 'https://oauth2.googleapis.com/revoke',
  user: 'https://openidconnect.googleapis.com/v1/userinfo', apis: ['https://sheets.googleapis.com/', 'https://www.googleapis.com/drive/', 'https://www.googleapis.com/upload/drive/'],
};
const SCOPES = ['openid', 'email', 'profile', 'https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive.readonly'];

const FILE = () => path.join(app.getPath('userData'), 'google.json');
const enc = (s) => (s == null ? null : safeStorage.isEncryptionAvailable() ? { e: 1, d: safeStorage.encryptString(s).toString('base64') } : { e: 0, d: Buffer.from(s).toString('base64') });
const dec = (o) => (!o ? null : o.e ? safeStorage.decryptString(Buffer.from(o.d, 'base64')) : Buffer.from(o.d, 'base64').toString());
function load() { try { return JSON.parse(fs.readFileSync(FILE(), 'utf8')); } catch { return {}; } }
function save(s) { fs.mkdirSync(path.dirname(FILE()), { recursive: true }); fs.writeFileSync(FILE(), JSON.stringify(s, null, 1), { mode: 0o600 }); }

let access = null; // { token, exp }
const b64url = (buf) => buf.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');

function client() {
  const s = load();
  if (!s.clientId) return null;
  return { id: s.clientId, secret: dec(s.clientSecret) || '' };
}

// Accepts the JSON file Google Cloud Console downloads for a "Desktop app" OAuth client, or {clientId, clientSecret}.
function setClient(input) {
  let id; let secret;
  if (input?.json) {
    const j = JSON.parse(input.json); const c = j.installed || j.web || j;
    id = c.client_id; secret = c.client_secret;
  } else { id = input?.clientId; secret = input?.clientSecret; }
  if (!id || !/\.apps\.googleusercontent\.com$/.test(id) && !MOCK) throw new Error('That does not look like a Google OAuth client ID (it should end with .apps.googleusercontent.com).');
  const s = load(); s.clientId = id.trim(); s.clientSecret = enc((secret || '').trim()); delete s.refresh; delete s.user; save(s); access = null;
  return status();
}

function status() {
  const s = load();
  return { configured: !!s.clientId, signedIn: !!s.refresh, user: s.user || null, clientId: s.clientId ? `${s.clientId.slice(0, 12)}…` : null };
}

async function tokenRequest(params) {
  const r = await fetch(EP.token, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(params).toString() });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(j.error_description || j.error || `Google sign-in failed (${r.status})`);
  return j;
}

let pending = null;
async function signIn() {
  const c = client();
  if (!c) throw new Error('not-configured');
  if (pending) pending.close();
  const verifier = b64url(crypto.randomBytes(48));
  const challenge = b64url(crypto.createHash('sha256').update(verifier).digest());
  const state = b64url(crypto.randomBytes(16));
  const server = http.createServer();
  pending = server;
  await new Promise((res) => server.listen(0, '127.0.0.1', res));
  const redirect = `http://127.0.0.1:${server.address().port}`;
  const url = `${EP.auth}?${new URLSearchParams({ client_id: c.id, redirect_uri: redirect, response_type: 'code', scope: SCOPES.join(' '), code_challenge: challenge, code_challenge_method: 'S256', access_type: 'offline', prompt: 'consent', state }).toString()}`;
  const code = await new Promise((resolve, reject) => {
    const timer = setTimeout(() => { server.close(); reject(new Error('Sign-in timed out.')); }, 5 * 60 * 1000);
    server.on('request', (req, res) => {
      const q = new URL(req.url, redirect).searchParams;
      if (!q.get('code') && !q.get('error')) { res.writeHead(404); res.end(); return; }
      const ok = q.get('state') === state && q.get('code');
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      res.end(`<!doctype html><meta charset="utf-8"><title>geeSheets</title><body style="font:16px Segoe UI,sans-serif;display:flex;align-items:center;justify-content:center;height:90vh;color:#222"><div style="text-align:center"><h2 style="color:#107c41">${ok ? 'You are signed in to geeSheets' : 'Sign-in was not completed'}</h2><p>You can close this tab and go back to geeSheets.</p></div>`);
      clearTimeout(timer); server.close(); pending = null;
      if (ok) resolve(q.get('code')); else reject(new Error(q.get('error') === 'access_denied' ? 'Sign-in was cancelled.' : 'Sign-in failed.'));
    });
    if (MOCK) fetch(url).catch(() => {}); // tests: the mock consent page redirects straight back
    else shell.openExternal(url);
  });
  const t = await tokenRequest({ code, client_id: c.id, client_secret: c.secret, redirect_uri: redirect, grant_type: 'authorization_code', code_verifier: verifier });
  access = { token: t.access_token, exp: Date.now() + (t.expires_in - 60) * 1000 };
  const s = load(); if (t.refresh_token) s.refresh = enc(t.refresh_token);
  const u = await (await fetch(EP.user, { headers: { Authorization: `Bearer ${access.token}` } })).json().catch(() => ({}));
  s.user = { name: u.name || '', email: u.email || '', picture: u.picture || '' };
  save(s);
  return status();
}

async function token() {
  if (access && access.exp > Date.now()) return access.token;
  const c = client(); const s = load(); const refresh = dec(s.refresh);
  if (!c || !refresh) throw new Error('signed-out');
  try {
    const t = await tokenRequest({ client_id: c.id, client_secret: c.secret, refresh_token: refresh, grant_type: 'refresh_token' });
    access = { token: t.access_token, exp: Date.now() + (t.expires_in - 60) * 1000 };
    return access.token;
  } catch (e) {
    if (/invalid_grant|expired|revoked/i.test(e.message)) { delete s.refresh; save(s); throw new Error('signed-out'); }
    throw e;
  }
}

async function signOut() {
  const s = load(); const refresh = dec(s.refresh);
  if (refresh) fetch(`${EP.revoke}?token=${encodeURIComponent(refresh)}`, { method: 'POST' }).catch(() => {});
  delete s.refresh; delete s.user; save(s); access = null;
  return status();
}

// Authenticated request to a Google API (Sheets / Drive only).
async function api({ method = 'GET', url, body, raw }) {
  if (MOCK) url = url.replace(/^https:\/\/(sheets|www)\.googleapis\.com/, MOCK);
  if (!EP.apis.some((p) => url.startsWith(p))) throw new Error('Blocked request to a non-Google API URL.');
  const binary = body && body.__b64 != null; // file upload (e.g. a Drive-hosted .xlsx)
  const go = async () => {
    const r = await fetch(url, { method, headers: { Authorization: `Bearer ${await token()}`, ...(body ? { 'Content-Type': binary ? body.__mime : 'application/json' } : {}) }, body: body ? (binary ? Buffer.from(body.__b64, 'base64') : JSON.stringify(body)) : undefined });
    return r;
  };
  let r = await go();
  if (r.status === 401) { access = null; r = await go(); }
  if (raw) { const buf = Buffer.from(await r.arrayBuffer()); if (!r.ok) throw new Error(`Google API error ${r.status}`); return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength); }
  const text = await r.text();
  let j = null; try { j = text ? JSON.parse(text) : {}; } catch { j = { raw: text }; }
  if (!r.ok) { const err = new Error(j?.error?.message || `Google API error ${r.status}`); err.status = r.status; throw err; }
  return j;
}

async function clearClient() { await signOut(); save({}); access = null; return status(); }

module.exports = { setClient, clearClient, status, signIn, signOut, api };
