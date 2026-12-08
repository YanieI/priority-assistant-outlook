/** Account-partitioned browser storage. No mailbox or model network access. */
const DATABASE = 'priority-assistant-workspaces';
const STORE = 'workspaces';
const VERSION = 1;
// Old panes close on versionchange. Once upgraded, an old snapshot-only writer
// cannot reopen the database at version 1 and bypass the transaction below.
const DATABASE_VERSION = 2;
const object = value => value !== null && typeof value === 'object' && !Array.isArray(value);

export class WorkspaceStorageError extends Error {
  constructor(code, message, cause) {
    super(message, cause === undefined ? undefined : { cause });
    this.name = 'WorkspaceStorageError';
    this.code = code;
  }
}

function storageError(error, fallback = 'STORAGE_FAILED') {
  if (error instanceof WorkspaceStorageError) return error;
  if (error?.name === 'QuotaExceededError') return new WorkspaceStorageError('STORAGE_QUOTA', '浏览器存储空间不足，邮件未能保存。请释放此网站的存储空间后重试；现有数据未被删除。', error);
  if (['SecurityError', 'NotAllowedError'].includes(error?.name)) return new WorkspaceStorageError('STORAGE_DENIED', '浏览器阻止了加载项的数据存储。请检查此网站的存储或隐私权限后重试。', error);
  if (error?.name === 'DataCloneError') return new WorkspaceStorageError('STORAGE_INVALID_DATA', '保存的数据包含浏览器不支持的内容，本次未保存。', error);
  return new WorkspaceStorageError(fallback, '浏览器未能完成邮件数据存储，请保留当前页面并重试。', error);
}

function parseKey(key) {
  if (typeof key !== 'string' || key.length > 3200) throw new WorkspaceStorageError('STORAGE_INVALID_KEY', '邮箱存储标识无效，未读取或写入数据。');
  const match = /^priority-assistant-v2-(?:demo-)?(outlook|graph|import|demo)-([^\s]+)$/.exec(key);
  if (!match) throw new WorkspaceStorageError('STORAGE_INVALID_KEY', '邮箱存储标识无效，未读取或写入数据。');
  let identity;
  try { identity = decodeURIComponent(match[2]); }
  catch (error) { throw new WorkspaceStorageError('STORAGE_INVALID_KEY', '邮箱存储标识编码无效，未读取或写入数据。', error); }
  if (!identity || identity.length > 1024 || /[\u0000-\u0020\u007f]/.test(identity) || encodeURIComponent(identity) !== match[2]) {
    throw new WorkspaceStorageError('STORAGE_INVALID_KEY', '邮箱存储标识无效，未读取或写入数据。');
  }
  return { source: match[1], identity };
}

function snapshotCopy(snapshot, keyInfo) {
  if (!object(snapshot) || !object(snapshot.state) || snapshot.state.version !== 1 || snapshot.state.source !== keyInfo.source
      || !Array.isArray(snapshot.state.emails) || !Array.isArray(snapshot.state.tasks) || !object(snapshot.state.preferences)
      || !object(snapshot.history) || !Array.isArray(snapshot.history.past) || !Array.isArray(snapshot.history.future)) {
    throw new WorkspaceStorageError('STORAGE_CORRUPT', '邮箱缓存的结构或账号分区不匹配，未覆盖现有数据。');
  }
  try { return structuredClone({ state: snapshot.state, history: snapshot.history }); }
  catch (error) { throw storageError(error, 'STORAGE_INVALID_DATA'); }
}

/** Minimal adapter contract: get(key) -> record|null, put(record) -> committed. */
export function createIndexedDBAdapter({ indexedDB, timeoutMs = 10000 } = {}) {
  let opening = null;
  function openDatabase() {
    if (opening) return opening;
    const promise = new Promise((resolve, reject) => {
      let request, settled = false, timer;
      const failure = error => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        reject(storageError(error));
      };
      try {
        const factory = indexedDB === undefined ? globalThis.indexedDB : indexedDB;
        if (!factory || typeof factory.open !== 'function') throw new WorkspaceStorageError('STORAGE_UNAVAILABLE', '此浏览器环境不支持 IndexedDB，无法保存完整邮箱。请使用支持网站存储的 Outlook 浏览器环境。');
        request = factory.open(DATABASE, DATABASE_VERSION);
        timer = setTimeout(() => failure(new WorkspaceStorageError('STORAGE_TIMEOUT', '浏览器打开邮箱存储超时，请关闭其他旧版加载项窗口后重试。')), timeoutMs);
        request.onblocked = () => failure(new WorkspaceStorageError('STORAGE_BLOCKED', '其他加载项窗口正在占用旧版邮箱存储，请关闭这些窗口后重试。'));
        request.onerror = () => failure(request.error);
        request.onupgradeneeded = () => {
          if (settled) { try { request.transaction?.abort(); } catch { /* Already closed. */ } return; }
          try { if (!request.result.objectStoreNames.contains(STORE)) request.result.createObjectStore(STORE, { keyPath: 'key' }); }
          catch (error) { try { request.transaction?.abort(); } catch { /* The original failure is retained. */ } failure(error); }
        };
        request.onsuccess = () => {
          const db = request.result;
          if (settled) { db.close(); return; }
          settled = true;
          clearTimeout(timer);
          db.onversionchange = () => { db.close(); if (opening === promise) opening = null; };
          db.onclose = () => { if (opening === promise) opening = null; };
          resolve(db);
        };
      } catch (error) { failure(error); }
    });
    opening = promise;
    void promise.catch(() => { if (opening === promise) opening = null; });
    return promise;
  }

  async function transact(mode, operation, afterRead) {
    const db = await openDatabase();
    return new Promise((resolve, reject) => {
      let transaction, result, requestFailure;
      try {
        transaction = db.transaction(STORE, mode);
        transaction.oncomplete = () => resolve(result ?? null);
        transaction.onerror = () => { /* onabort reports the transaction's final outcome. */ };
        transaction.onabort = () => reject(storageError(requestFailure || transaction.error));
        const store = transaction.objectStore(STORE);
        const request = operation(store);
        request.onsuccess = () => {
          result = request.result;
          if (afterRead) {
            try { result=afterRead(store,result); }
            catch (error) { requestFailure=error; transaction.abort(); }
          }
        };
        request.onerror = () => { requestFailure = request.error; };
      } catch (error) {
        try { transaction?.abort(); } catch { /* No transaction was opened. */ }
        reject(storageError(error));
      }
    });
  }
  return {
    get: key => transact('readonly', store => store.get(key)),
    update: (key, transform) => transact('readwrite',store=>store.get(key),(store,previous)=>{
      const record=transform(previous || null);
      if(record!==previous)store.put(record);
      return record;
    }),
    put: record => {
      if (!record.snapshot?.state?.emails) return transact('readwrite',store=>store.put(record));
      // A stale Outlook tab can save its own work after a source was linked in another tab.
      return transact('readwrite',store=>store.get(record.key),(store,previous)=>{
        preserveOriginalLinks(record.snapshot.state.emails,previous?.snapshot?.state?.emails);
        store.put(record);
      });
    }
  };
}

export function preserveOriginalLinks(emails, saved) {
  const linked=new Map((saved || []).filter(m=>m.originalLink).map(m=>[m.id,m]));
  for(const mail of emails){
    const older=linked.get(mail.id);
    if(older && (!mail.originalLink || (older.originalLinkUpdatedAt || 0) > (mail.originalLinkUpdatedAt || 0))){
      mail.originalLink=older.originalLink;
      mail.originalLinkUpdatedAt=older.originalLinkUpdatedAt || 0;
    }
  }
}

const same = (a,b) => a===b || JSON.stringify(a)===JSON.stringify(b);
function conflictingEdit() {
  return new WorkspaceStorageError('STORAGE_CONFLICT','另一页同时修改了相同内容，此次保存发生冲突。');
}

// Compare against what this tab actually saw. A missing local edit keeps the
// committed value, including deletions. Conflicting changes are never guessed.
function mergeValue(base,local,remote,path='') {
  if(same(local,base) || same(local,remote))return remote;
  if(same(remote,base))return local;
  if(path==='state.emails' || path==='state.tasks'){
    const byId=list=>new Map((list||[]).map(item=>[item.id,item]));
    const before=byId(base),left=byId(local),right=byId(remote);
    const result=[];
    for(const id of new Set([...right.keys(),...left.keys()])){
      const item=mergeValue(before.get(id),left.get(id),right.get(id),path+'[]');
      if(item!==undefined)result.push(item);
    }
    return result;
  }
  if(path==='history.past' && Array.isArray(base) && Array.isArray(local) && Array.isArray(remote)){
    // Two new commands may append independently. Concurrent undo/redo
    // operates on a particular history tip and needs a fresh user decision.
    const appended=list=>{
      const start=base.length?list.findIndex(entry=>entry.id===base.at(-1).id)+1:0;
      if(base.length && !start || !same(list.slice(0,start),base.slice(base.length-start)))return null;
      return list.slice(start);
    };
    const localNew=appended(local),remoteNew=appended(remote);
    if(localNew && remoteNew){
      const ids=new Set(remote.map(entry=>entry.id));
      return [...remote,...localNew.filter(entry=>!ids.has(entry.id))].slice(-50);
    }
  }
  if(object(local) && object(remote) && (object(base) || base===undefined)){
    const entries=[];
    for(const key of new Set([...Object.keys(remote),...Object.keys(local)])){
      const get=obj=>obj && Object.hasOwn(obj,key)?obj[key]:undefined;
      const value=mergeValue(get(base),get(local),get(remote),path?path+'.'+key:key);
      if(value!==undefined)entries.push([key,value]);
    }
    return Object.fromEntries(entries);
  }
  throw conflictingEdit();
}

function mergeWorkspace(base,local,remote) {
  if(!remote)return local;
  if(!base){
    // Two tabs can start with the same empty account before its first write.
    base={state:{version:1,source:local.state.source,emails:[],tasks:[],preferences:{}},history:{past:[],future:[]}};
  }
  if(local.state.source!=='import')return mergeValue(base,local,remote);
  // Imported mail always covers the union of saved messages. Batch summaries
  // and scan counters describe one import, not two concurrently completed ones.
  const derived=['lastReadIds','lastBatchIds','summary','summaryPreferences','lastSyncAt','importWarnings','coverageNote'];
  const withoutDerived=snapshot=>({...snapshot,state:Object.fromEntries(Object.entries(snapshot.state).filter(([key])=>!derived.includes(key)))});
  const merged=mergeValue(withoutDerived(base),withoutDerived(local),withoutDerived(remote));
  const state={...merged.state};
  for(const key of derived){
    const value=same(local.state[key],base.state[key])?remote.state[key]:local.state[key];
    if(value!==undefined)state[key]=value;
  }
  state.lastReadIds=state.emails.map(mail=>mail.id);
  return {...merged,state};
}

// Older injected adapters expose only get/put. Their instances share an
// in-process queue; the browser adapter uses a native read/write transaction.
const adapterQueues=new WeakMap();
function updateRecord(adapter,key,transform) {
  if(adapter.update)return adapter.update(key,transform);
  if(!adapterQueues.has(adapter))adapterQueues.set(adapter,new Map());
  const queue=adapterQueues.get(adapter);
  const run=async()=>{
    const previous=await adapter.get(key), record=transform(previous);
    if(record!==previous)await adapter.put(record);
    return record;
  };
  const pending=(queue.get(key)||Promise.resolve()).then(run,run);
  queue.set(key,pending);
  const clean=()=>{if(queue.get(key)===pending)queue.delete(key);};
  void pending.then(clean,clean);
  return pending;
}

/** Serialize operations for one partition; independent accounts do not block each other. */
export function createWorkspaceStore({ adapter = createIndexedDBAdapter(), legacyStorage, now = () => new Date() } = {}) {
  if (!adapter || typeof adapter.get !== 'function' || typeof adapter.put !== 'function') throw new TypeError('A storage adapter with get and put is required.');
  const tails = new Map(), anchors=new Map();
  function enqueue(key, work) {
    const previous = tails.get(key) || Promise.resolve();
    const pending = previous.then(work, work);
    tails.set(key, pending);
    const clean = () => { if (tails.get(key) === pending) tails.delete(key); };
    void pending.then(clean, clean);
    return pending;
  }
  function envelope(key, snapshot) { return { version: VERSION, key, revision:crypto.randomUUID(), savedAt: new Date(now()).toISOString(), snapshot }; }
  function remember(key, record, snapshot = record.snapshot, revision = record.revision) {
    anchors.set(key,{revision,resetRevision:record.resetRevision,snapshot});
  }
  function checked(record,key,keyInfo) {
    if(!object(record) || record.key!==key || record.version!==VERSION || !Number.isFinite(Date.parse(record.savedAt)))throw new WorkspaceStorageError('STORAGE_CORRUPT','邮箱存储记录无效，未覆盖现有数据。');
    return snapshotCopy(record.snapshot,keyInfo);
  }
  async function loadWorkspace(key,{track=true,initial}={}) {
    const keyInfo = parseKey(key);
    return enqueue(key, async () => {
      try {
        let record = await adapter.get(key);
        if (record !== null && record !== undefined) {
          const snapshot=checked(record,key,keyInfo);
          if(track)remember(key,record,snapshot);
          return structuredClone(snapshot);
        }
        const legacy = legacyStorage === undefined ? globalThis.localStorage : legacyStorage;
        const value = legacy?.getItem?.(key);
        if(value===null || value===undefined){
          if(track && initial)anchors.set(key,{snapshot:snapshotCopy(initial,keyInfo)});
          else if(track)anchors.delete(key);
          return null;
        }
        let parsed;
        try { parsed = JSON.parse(value); }
        catch (error) { throw new WorkspaceStorageError('STORAGE_CORRUPT', '旧版邮箱缓存无法解析，未删除或覆盖原数据。', error); }
        const snapshot = snapshotCopy(parsed, keyInfo);
        record=await updateRecord(adapter,key,existing=>existing || envelope(key,snapshot));
        // The legacy key is intentionally retained. A successful commit, not a
        // get request, establishes migration; subsequent reads use IndexedDB.
        const migrated=checked(record,key,keyInfo);
        if(track)remember(key,record,migrated);
        return structuredClone(migrated);
      } catch (error) { throw storageError(error); }
    });
  }
  async function saveWorkspace(key, snapshot, adoptMerged) {
    const keyInfo = parseKey(key);
    // Capture before waiting for an earlier write: later app mutations must not
    // alter either account partition or this save's intended snapshot.
    const local = snapshotCopy(snapshot, keyInfo);
    return enqueue(key, async () => {
      try {
        const anchor=anchors.get(key);
        let rebased=false;
        const record=await updateRecord(adapter,key,previous=>{
          const metadata=previous?.resetRevision ? {resetRevision:previous.resetRevision,resetBackup:previous.resetBackup} : {};
          const write=value=>({...envelope(key,value),...metadata});
          if(!previous || (anchor?.revision && previous.revision===anchor.revision))return write(local);
          if(previous.resetRevision!==anchor?.resetRevision)throw conflictingEdit();
          const remote=checked(previous,key,keyInfo);
          if(same(anchor?.snapshot,remote))return write(local);
          const merged=mergeWorkspace(anchor?.snapshot,local,remote);
          rebased=!same(local,merged);
          return write(merged);
        });
        // A queued edit may have been made before this commit returned. Keep
        // its local base unless the pane actually adopted the merged snapshot.
        const adopted=rebased && adoptMerged?.(structuredClone(record.snapshot));
        remember(key,record,adopted?record.snapshot:local,!rebased || adopted?record.revision:null);
      }
      catch (error) { throw storageError(error); }
    });
  }
  async function replaceInboxCache(key, emptySnapshot) {
    const keyInfo=parseKey(key);
    if(keyInfo.source!=='graph')throw new WorkspaceStorageError('STORAGE_INVALID_KEY','只能清理当前收件箱的缓存。');
    const replacement=emptySnapshot && snapshotCopy(emptySnapshot,keyInfo);
    return enqueue(key,async()=>{
      try {
        const record=await updateRecord(adapter,key,previous=>{
          if(!previous || previous.revision!==anchors.get(key)?.revision)throw conflictingEdit();
          const current=checked(previous,key,keyInfo);
          if(replacement){
            const cleared=envelope(key,replacement);
            return {...cleared,resetRevision:cleared.revision,resetBackup:current};
          }
          if(!previous.resetBackup || current.state.emails.length || current.state.tasks.length)throw conflictingEdit();
          const backup=snapshotCopy(previous.resetBackup,keyInfo);
          backup.state.preferences=current.state.preferences;
          const restored=envelope(key,backup);
          return {...restored,resetRevision:restored.revision};
        });
        remember(key,record);
        return structuredClone(record.snapshot);
      } catch(error){throw storageError(error);}
    });
  }
  return { loadWorkspace, saveWorkspace, replaceInboxCache };
}

let browserStore;
function defaultStore() { return browserStore ||= createWorkspaceStore(); }
export async function loadWorkspace(key, options) { return defaultStore().loadWorkspace(key,options); }
export async function saveWorkspace(key, snapshot, adoptMerged) { return defaultStore().saveWorkspace(key,snapshot,adoptMerged); }
export async function replaceInboxCache(key, snapshot) { return defaultStore().replaceInboxCache(key,snapshot); }
