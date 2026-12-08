import test from 'node:test';
import assert from 'node:assert/strict';
import { createIndexedDBAdapter, createWorkspaceStore, preserveOriginalLinks } from '../public/storage.js';

test('a stale tab cannot erase or roll back a saved original message link',()=>{
  const latest={id:'one',originalLink:'new-link',originalLinkUpdatedAt:22};
  for(const stale of [{id:'one'},{id:'one',originalLink:'old-link',originalLinkUpdatedAt:12}]){
    preserveOriginalLinks([stale],[latest]);
    assert.deepEqual(stale,latest);
  }
  const replacement={...latest,originalLink:'rebound',originalLinkUpdatedAt:30}, other={id:'different'};
  preserveOriginalLinks([replacement,other],[latest]);
  assert.equal(replacement.originalLink,'rebound');
  assert.equal(other.originalLink,undefined);
});

const accountA = 'priority-assistant-v2-outlook-a%40example.edu';
const accountB = 'priority-assistant-v2-outlook-b%40example.edu';
const fixedNow = () => new Date('2026-11-12T00:00:00Z');
function snapshot(title = 'saved', source = 'outlook') {
  return { state: { version: 1, source, emails: [{ id: title, body: title }], tasks: [], preferences: {} }, history: { past: [], future: [] } };
}
function memoryAdapter() {
  const data = new Map(), reads = [], writes = [];
  return { data, reads, writes, async get(key) { reads.push(key); return data.has(key) ? structuredClone(data.get(key)) : null; }, async put(record) { writes.push(structuredClone(record)); data.set(record.key, structuredClone(record)); } };
}
function deferred() { let resolve, reject; const promise = new Promise((yes, no) => { resolve = yes; reject = no; }); return { promise, resolve, reject }; }
const tick = () => new Promise(resolve => setImmediate(resolve));
const code = expected => error => { assert.equal(error.code, expected); return true; };

test('accounts and demonstration namespaces keep independent snapshots and versioned metadata', async () => {
  const adapter = memoryAdapter(), store = createWorkspaceStore({ adapter, legacyStorage: null, now: fixedNow });
  const demoKey = 'priority-assistant-v2-demo-outlook-a%40example.edu';
  await Promise.all([store.saveWorkspace(accountA, snapshot('A')), store.saveWorkspace(accountB, snapshot('B')), store.saveWorkspace(demoKey, snapshot('demo'))]);
  assert.equal((await store.loadWorkspace(accountA)).state.emails[0].id, 'A');
  assert.equal((await store.loadWorkspace(accountB)).state.emails[0].id, 'B');
  assert.equal((await store.loadWorkspace(demoKey)).state.emails[0].id, 'demo');
  assert.deepEqual(Object.keys(adapter.data.get(accountA)).sort(), ['key', 'revision', 'savedAt', 'snapshot', 'version']);
  assert.equal(adapter.data.get(accountA).version, 1);
  assert.equal(adapter.data.get(accountA).savedAt, '2026-11-12T00:00:00.000Z');
});

test('imported mailboxes are isolated from Outlook and Graph identities', async () => {
  const adapter = memoryAdapter(), store = createWorkspaceStore({ adapter, legacyStorage: null });
  const localKey = 'priority-assistant-v2-import-local-user';
  const importedAccount = 'priority-assistant-v2-import-a%40example.edu';
  await store.saveWorkspace(localKey, snapshot('local import', 'import'));
  await store.saveWorkspace(importedAccount, snapshot('account import', 'import'));
  await store.saveWorkspace(accountA, snapshot('live mail'));
  assert.equal((await store.loadWorkspace(localKey)).state.emails[0].id, 'local import');
  assert.equal((await store.loadWorkspace(importedAccount)).state.emails[0].id, 'account import');
  assert.equal((await store.loadWorkspace(accountA)).state.emails[0].id, 'live mail');
  await assert.rejects(store.saveWorkspace(localKey, snapshot('wrong source')), code('STORAGE_CORRUPT'));
});

test('clearing the inbox cache leaves another account intact and cannot be undone by a stale pane', async () => {
  const adapter=memoryAdapter(), open=()=>createWorkspaceStore({adapter,legacyStorage:null});
  const active=open(), stale=open(), key='priority-assistant-v2-graph-connected';
  const initial=snapshot('old email','graph');
  initial.state.tasks=[{id:'old task'}];
  initial.state.preferences.roles=['学生'];
  await active.saveWorkspace(key,initial);
  await active.saveWorkspace(accountA,snapshot('different source'));
  const oldView=await stale.loadWorkspace(key);
  const cleared=structuredClone(initial);
  Object.assign(cleared.state,{emails:[],tasks:[],inboxAutoReadPaused:true});
  await active.replaceInboxCache(key,cleared);
  oldView.state.emails.push({id:'stale append'});
  await assert.rejects(stale.saveWorkspace(key,oldView),code('STORAGE_CONFLICT'));
  const reopened=open();
  assert.deepEqual((await reopened.loadWorkspace(key)).state,cleared.state);
  assert.equal((await reopened.loadWorkspace(accountA)).state.emails[0].id,'different source');
  cleared.state.preferences.roles=['助教'];
  await reopened.saveWorkspace(key,cleared);
  const restored=await reopened.replaceInboxCache(key);
  assert.deepEqual(restored.state.emails,initial.state.emails);
  assert.deepEqual(restored.state.tasks,initial.state.tasks);
  assert.deepEqual(restored.state.preferences.roles,['助教']);
});

test('two panes merge an imported message with an older task edit and reject a conflicting preference',async()=>{
  const adapter=memoryAdapter(),open=()=>createWorkspaceStore({adapter,legacyStorage:null,now:fixedNow});
  const a=open(),b=open(),key='priority-assistant-v2-import-example';
  const initial=snapshot('one','import');initial.state.tasks=[{id:'task',status:'pending'}];
  await a.saveWorkspace(key,initial);
  const left=await a.loadWorkspace(key),right=await b.loadWorkspace(key);
  left.state.emails.push({id:'two',body:'示例'});left.state.lastReadIds=['one','two'];
  right.state.tasks[0].status='done';right.history.past.push({id:'done'});
  await Promise.all([a.saveWorkspace(key,left),b.saveWorkspace(key,right)]);
  const stored=await open().loadWorkspace(key);
  assert.deepEqual(stored.state.lastReadIds,['one','two']);
  assert.equal(stored.state.tasks[0].status,'done');assert.equal(stored.state.emails.length,2);
  // The stale pane can save again, even before it repaints the merged state.
  right.state.preferences.focusText='课程';await b.saveWorkspace(key,right);
  left.state.preferences.focusText='科研';
  await assert.rejects(a.saveWorkspace(key,left),code('STORAGE_CONFLICT'));
  const reopened=await a.loadWorkspace(key);
  assert.equal(reopened.state.preferences.focusText,'课程');assert.equal(reopened.state.emails.length,2);
});

test('writes capture immediately, serialize one account, and do not block a different account', async () => {
  const adapter = memoryAdapter(), firstGate = deferred(), originalPut = adapter.put;
  adapter.put = async record => { if (record.snapshot.state.emails[0].id === 'first') await firstGate.promise; return originalPut.call(adapter, record); };
  const store = createWorkspaceStore({ adapter, legacyStorage: null });
  const first = snapshot('first'), second = snapshot('second');
  const one = store.saveWorkspace(accountA, first), two = store.saveWorkspace(accountA, second);
  first.state.emails[0].body = 'changed after call';
  second.state.emails[0].id = 'mutated after call';
  await store.saveWorkspace(accountB, snapshot('B'));
  assert.equal(adapter.data.get(accountB).snapshot.state.emails[0].id, 'B');
  assert.equal(adapter.data.has(accountA), false);
  let loaded = false;
  const read = store.loadWorkspace(accountA).then(value => { loaded = true; return value; });
  await tick();
  assert.equal(loaded, false);
  firstGate.resolve();
  await Promise.all([one, two]);
  assert.deepEqual(adapter.writes.filter(record => record.key === accountA).map(record => record.snapshot.state.emails[0]), [{ id: 'first', body: 'first' }, { id: 'second', body: 'second' }]);
  const saved = await read;
  assert.equal(saved.state.emails[0].id, 'second');
  saved.state.emails[0].id = 'mutated return value';
  assert.equal((await store.loadWorkspace(accountA)).state.emails[0].id, 'second');
});

test('failed saves report quota and preserve data without poisoning the later save queue', async () => {
  const adapter = memoryAdapter(), originalPut = adapter.put, store = createWorkspaceStore({ adapter, legacyStorage: null });
  await store.saveWorkspace(accountA, snapshot('before'));
  adapter.put = async record => {
    if (record.snapshot.state.emails[0].id === 'fails') throw Object.assign(new Error('disk full'), { name: 'QuotaExceededError' });
    return originalPut.call(adapter, record);
  };
  await assert.rejects(store.saveWorkspace(accountA, snapshot('fails')), code('STORAGE_QUOTA'));
  assert.equal((await store.loadWorkspace(accountA)).state.emails[0].id, 'before');
  await store.saveWorkspace(accountA, snapshot('recovered'));
  assert.equal((await store.loadWorkspace(accountA)).state.emails[0].id, 'recovered');
});

test('legacy migration commits once, retains the original key, and never overwrites a newer queued save', async () => {
  const adapter = memoryAdapter(), legacy = new Map([[accountA, JSON.stringify(snapshot('legacy'))]]), requested = [];
  const store = createWorkspaceStore({ adapter, legacyStorage: { getItem(key) { requested.push(key); return legacy.get(key) ?? null; } } });
  const initial = store.loadWorkspace(accountA);
  const saved = store.saveWorkspace(accountA, snapshot('newer'));
  assert.equal((await initial).state.emails[0].id, 'legacy');
  await saved;
  assert.equal((await store.loadWorkspace(accountA)).state.emails[0].id, 'newer');
  assert.deepEqual(requested, [accountA]);
  assert.equal(JSON.parse(legacy.get(accountA)).state.emails[0].id, 'legacy');
});

test('failed migration keeps legacy data and surfaces an error instead of reporting a saved workspace', async () => {
  const legacy = JSON.stringify(snapshot('legacy'));
  const adapter = { async get() { return null; }, async put() { throw Object.assign(new Error(), { name: 'QuotaExceededError' }); } };
  const store = createWorkspaceStore({ adapter, legacyStorage: { getItem() { return legacy; } } });
  await assert.rejects(store.loadWorkspace(accountA), code('STORAGE_QUOTA'));
  assert.equal(JSON.parse(legacy).state.emails[0].id, 'legacy');
});

test('invalid keys and mismatched snapshot sources are rejected before any adapter or legacy access', async () => {
  const adapter = memoryAdapter(); let legacyReads = 0;
  const store = createWorkspaceStore({ adapter, legacyStorage: { getItem() { legacyReads++; return null; } } });
  for (const key of ['', 'other-prefix-a', 'priority-assistant-v2-outlook-', 'priority-assistant-v2-outlook-a@example.edu', 'priority-assistant-v2-outlook-%ZZ', 'priority-assistant-v2-outlook-a%00b', 'priority-assistant-v2-outlook-a%40example.edu ', 'priority-assistant-v2-mail-a']) {
    await assert.rejects(store.loadWorkspace(key), code('STORAGE_INVALID_KEY'));
    await assert.rejects(store.saveWorkspace(key, snapshot()), code('STORAGE_INVALID_KEY'));
  }
  await assert.rejects(store.saveWorkspace(accountA, snapshot('wrong source', 'graph')), code('STORAGE_CORRUPT'));
  assert.equal(adapter.reads.length + adapter.writes.length + legacyReads, 0);
});

test('corrupt or cross-partition IndexedDB data is not silently replaced by legacy data', async () => {
  const adapter = memoryAdapter(); let legacyReads = 0;
  const store = createWorkspaceStore({ adapter, legacyStorage: { getItem() { legacyReads++; return JSON.stringify(snapshot('legacy')); } } });
  adapter.data.set(accountA, { version: 1, key: accountB, savedAt: fixedNow().toISOString(), snapshot: snapshot('B') });
  await assert.rejects(store.loadWorkspace(accountA), code('STORAGE_CORRUPT'));
  adapter.data.set(accountA, { version: 7, key: accountA, savedAt: fixedNow().toISOString(), snapshot: snapshot('A') });
  await assert.rejects(store.loadWorkspace(accountA), code('STORAGE_CORRUPT'));
  assert.equal(legacyReads, 0);
  assert.equal(adapter.writes.length, 0);
});

test('blocked legacy access and corrupt legacy JSON are distinct visible failures', async () => {
  const denied = createWorkspaceStore({ adapter: memoryAdapter(), legacyStorage: { getItem() { throw Object.assign(new Error(), { name: 'SecurityError' }); } } });
  await assert.rejects(denied.loadWorkspace(accountA), code('STORAGE_DENIED'));
  const corrupt = createWorkspaceStore({ adapter: memoryAdapter(), legacyStorage: { getItem() { return 'not json'; } } });
  await assert.rejects(corrupt.loadWorkspace(accountA), code('STORAGE_CORRUPT'));
});

test('unavailable IndexedDB and blocked opening fail explicitly, while a later open may retry', async () => {
  await assert.rejects(createIndexedDBAdapter({ indexedDB: null }).get(accountA), code('STORAGE_UNAVAILABLE'));
  const requests = [];
  const adapter = createIndexedDBAdapter({ indexedDB: { open() { const request = {}; requests.push(request); return request; } } });
  const first = adapter.get(accountA);
  requests[0].onblocked();
  await assert.rejects(first, code('STORAGE_BLOCKED'));
  let closed = false;
  requests[0].result = { close() { closed = true; } };
  requests[0].onsuccess();
  assert.equal(closed, true, 'a request that succeeds after a blocked rejection must release its connection');
  const second = adapter.get(accountA);
  assert.equal(requests.length, 2);
  requests[1].error = Object.assign(new Error(), { name: 'SecurityError' });
  requests[1].onerror();
  await assert.rejects(second, code('STORAGE_DENIED'));
});

test('an IndexedDB request success is not reported as saved until its transaction commits', async () => {
  const opening = {}, requests = [], transactions = [];
  const db = { close() {}, transaction() { const transaction = { objectStore() { return { put() { const request = {}; requests.push(request); return request; } }; }, abort() {} }; transactions.push(transaction); return transaction; } };
  const adapter = createIndexedDBAdapter({ indexedDB: { open() { return opening; } } });
  let completed = false;
  const saving = adapter.put({ key: accountA }).then(() => { completed = true; });
  opening.result = db; opening.onsuccess();
  await tick();
  requests[0].result = accountA; requests[0].onsuccess();
  await tick();
  assert.equal(completed, false);
  transactions[0].oncomplete();
  await saving;
  assert.equal(completed, true);
  const failure = adapter.put({ key: accountA });
  await tick();
  requests[1].result = accountA; requests[1].onsuccess();
  transactions[1].error = Object.assign(new Error(), { name: 'QuotaExceededError' });
  transactions[1].onabort();
  await assert.rejects(failure, code('STORAGE_QUOTA'));
});

test('opening a store that never responds returns a timeout instead of hanging forever', async () => {
  const adapter = createIndexedDBAdapter({ indexedDB: { open() { return {}; } }, timeoutMs: 5 });
  await assert.rejects(adapter.get(accountA), code('STORAGE_TIMEOUT'));
});
