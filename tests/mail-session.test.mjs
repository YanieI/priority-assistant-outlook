import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { createProtectedSessionStore } from '../mail-session.mjs';
import { createApp } from '../server.mjs';

const clientId = '12345678-1234-1234-1234-123456789012';
const accountKey = createHash('sha256').update('common:owner').digest('hex');
const seed = () => ({ version: 1, clientId, tenantId: 'common', accountKey, refreshToken: 'private-refresh-old' });
const json = (data, status = 200) => new Response(JSON.stringify(data), { status });
const deferred = () => { let resolve; const promise = new Promise(yes => { resolve = yes; }); return { resolve, promise }; };
function memoryStore(initial = null) {
  let value = initial;
  return { exists: async () => Boolean(value), load: async () => structuredClone(value), save: async next => { value = structuredClone(next); }, clear: async () => { value = null; } };
}
async function serve(fn, { store, fetchImpl, now, env } = {}) {
  const root = await mkdtemp(join(tmpdir(), 'priority-login-test-'));
  const app = createApp({ root, env: { PORT: '0', CLIENT_ID: clientId, ...env }, sessionStore: store, fetchImpl, now });
  await new Promise(resolve => app.server.listen(0, '127.0.0.1', resolve));
  const base = `http://127.0.0.1:${app.server.address().port}`;
  const api = (path, data = {}) => fetch(base + path, { method: 'POST', headers: { Origin: base, 'Content-Type': 'application/json' }, body: JSON.stringify(data) });
  try { await fn({ api, base }); }
  finally { await new Promise(resolve => app.server.close(resolve)); await rm(root, { recursive: true, force: true }); }
}
function provider(grants, { tokenReply, profile = 'owner' } = {}) {
  return async (url, options) => {
    const parsed = new URL(url);
    if (parsed.pathname.endsWith('/token')) {
      grants.push(new URLSearchParams(options.body));
      return tokenReply ? tokenReply() : json({ access_token: 'private-access', refresh_token: `private-refresh-${grants.length}`, expires_in: 3600 });
    }
    if (parsed.pathname === '/v1.0/me') return json({ id: profile, displayName: 'Owner', mail: 'owner@example.test' });
    throw new Error('Unexpected network request');
  };
}

test('DPAPI ciphertext survives reopening and contains no plaintext token', { skip: process.platform !== 'win32' }, async () => {
  const root = await mkdtemp(join(tmpdir(), 'priority-dpapi-test-'));
  try {
    const store = createProtectedSessionStore(root);
    await store.save(seed());
    const bytes = await readFile(join(root, '.local', 'mail-session.dpapi'));
    assert.equal(bytes.includes(Buffer.from(seed().refreshToken)), false);
    assert.deepEqual(await createProtectedSessionStore(root).load(), seed());
    await store.clear();
    assert.equal(await store.exists(), false);
  } finally { await rm(root, { recursive: true, force: true }); }
});

test('a queued disconnect wins over a save whose encryption is still running', async () => {
  const root = await mkdtemp(join(tmpdir(), 'priority-save-order-')), gate = deferred(), entered = deferred();
  try {
    const store = createProtectedSessionStore(root, { protect: async bytes => { entered.resolve(); await gate.promise; return bytes; } });
    const saving = store.save(seed()); await entered.promise;
    const clearing = store.clear(); gate.resolve(); await Promise.all([saving, clearing]);
    assert.equal(await store.exists(), false);
  } finally { await rm(root, { recursive: true, force: true }); }
});

test('a real login is saved, then a restarted service renews silently and rotates the refresh token', async () => {
  const store = memoryStore(), grants = [], fetchImpl = provider(grants);
  await serve(async ({ api, base }) => {
    const start = await fetch(base + '/auth/start', { redirect: 'manual' });
    const state = new URL(start.headers.get('location')).searchParams.get('state');
    assert.equal((await fetch(base + '/auth/callback?code=code&state=' + state, { headers: { Cookie: start.headers.get('set-cookie').split(';')[0] } })).status, 200);
    assert.equal(await store.exists(), true);
    assert.equal((await store.load()).accountKey, accountKey);
  }, { store, fetchImpl });
  await serve(async ({ api, base }) => {
    const result = await (await api('/api/mail/restore')).json();
    assert.equal(result.connected, true); assert.equal(result.mailboxAddress, 'owner@example.test');
    assert.equal((await store.load()).refreshToken, 'private-refresh-2');
    assert.equal(grants[1].get('grant_type'), 'refresh_token'); assert.equal(grants[1].get('refresh_token'), 'private-refresh-1');
    assert.doesNotMatch(JSON.stringify(result) + await (await fetch(base + '/api/status')).text(), /private-/);
    assert.equal((await fetch(base + '/.local/mail-session.dpapi')).status, 404);
    assert.equal((await fetch(base + '/mail-session.mjs')).status, 404);
    assert.equal((await api('/api/mail/disconnect')).status, 200);
    assert.equal(await store.exists(), false);
  }, { store, fetchImpl });
  await serve(async ({ api }) => { assert.equal((await (await api('/api/mail/restore')).json()).connected, false); }, { store, fetchImpl });
  assert.equal(grants.length, 2);
});

test('concurrent restoration and expiry refresh each use one token exchange', async () => {
  const store = memoryStore(seed()), grants = []; let clock = 0;
  await serve(async ({ api }) => {
    const responses = await Promise.all([api('/api/mail/restore'), api('/api/mail/restore')]);
    assert.ok(responses.every(response => response.ok)); assert.equal(grants.length, 1);
    clock = 3_601_000;
    assert.ok((await Promise.all([api('/api/mail/restore'), api('/api/mail/restore')])).every(response => response.ok));
    assert.equal(grants.length, 2);
    assert.equal((await store.load()).refreshToken, 'private-refresh-2');
  }, { store, fetchImpl: provider(grants), now: () => clock });
});

test('temporary provider failures retain credentials, revoked grants delete them', async () => {
  for (const [status, error, retained] of [[503, 'temporarily_unavailable', true], [429, 'throttled', true], [400, 'invalid_grant', false]]) {
    const store = memoryStore(seed());
    await serve(async ({ api }) => {
      assert.equal((await api('/api/mail/restore')).ok, false);
      assert.equal(await store.exists(), retained);
    }, { store, fetchImpl: provider([], { tokenReply: () => json({ error }, status) }) });
  }
});

test('disconnect during a slow restore cannot bring the account or saved credentials back', async () => {
  const store = memoryStore(seed()), entered = deferred(), gate = deferred();
  await serve(async ({ api, base }) => {
    const restore = api('/api/mail/restore'); await entered.promise;
    assert.equal((await api('/api/mail/disconnect')).status, 200);
    gate.resolve(json({ access_token: 'private-late', refresh_token: 'private-late-refresh' }));
    assert.equal((await restore).status, 409);
    assert.equal(await store.exists(), false);
    assert.equal((await (await fetch(base + '/api/status')).json()).mail.connected, false);
  }, { store, fetchImpl: provider([], { tokenReply: () => { entered.resolve(); return gate.promise; } }) });
});

test('a cached credential is bound to the app, tenant and verified account', async () => {
  for (const changes of [{ clientId: 'different-client' }, { tenantId: 'different-tenant' }, { accountKey: '0'.repeat(64) }]) {
    const store = memoryStore({ ...seed(), ...changes }), grants = [];
    await serve(async ({ api, base }) => {
      await api('/api/mail/restore');
      assert.equal(await store.exists(), false);
      assert.equal((await (await fetch(base + '/api/status')).json()).mail.connected, false);
    }, { store, fetchImpl: provider(grants) });
    assert.equal(grants.length, changes.accountKey ? 1 : 0);
  }
});

test('changing app configuration deletes saved credentials and corrupt ciphertext never reaches Microsoft', async () => {
  const store = memoryStore(seed());
  await serve(async ({ api }) => {
    assert.equal((await api('/api/config/mail', { clientId, tenantId: 'consumers' })).status, 200);
    assert.equal(await store.exists(), false);
  }, { store });
  const broken = { ...memoryStore(), load: async () => { throw new Error('private-unsafe-error'); } };
  await serve(async ({ api }) => {
    const response = await api('/api/mail/restore');
    assert.equal(response.status, 401); assert.doesNotMatch(await response.text(), /private-unsafe/);
  }, { store: broken, fetchImpl: async () => assert.fail('Must not contact Microsoft') });
});
