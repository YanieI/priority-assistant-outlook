import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import vm from 'node:vm';
import { webcrypto } from 'node:crypto';
import * as core from '../public/core.js';
import * as live from '../public/live.js';
import * as office from '../public/office.js';
import * as calendar from '../public/calendar.js';
import * as mailRange from '../public/mail-range.js';
import * as identity from '../public/identity.js';
import * as summaryFormat from '../public/summary-format.js';
import { createWorkspaceStore } from '../public/storage.js';

// Execute the actual application with its real domain modules. Only browser and
// transport boundaries are stubbed; assertions observe behavior, not source text.
const appSource = (await readFile(new URL('../public/app.js', import.meta.url), 'utf8'))
  .split(/\r?\n/).filter(line => !line.startsWith('import ')).join('\n');
const modelStatus = { model: { available: true, baseUrl: 'https://model.example/v1', model: 'configured-model' }, mail: {} };
const mail = (id, body = '请于2026年11月20日下午五点提交报告。') => ({ id, subject: `${id}报告`, sender: '老师', receivedAt: '2026-11-12T00:00:00Z', body });
function deferred() { let resolve, reject; const promise = new Promise((yes, no) => { resolve = yes; reject = no; }); return { promise, resolve, reject }; }
const httpReply = (status, body) => ({ httpStatus: status, httpBody: body });
async function settleUntil(check) { for (let attempt = 0; attempt < 100; attempt++) { if (check()) return; await new Promise(resolve => setImmediate(resolve)); } assert.fail('Expected application boundary was never reached'); }

async function harness(onRequest = () => ({}), { host = false, Office, storageLoad, storageSave, status = modelStatus, parseMail } = {}) {
  const elements = new Map(), requests = [], stored = new Map(), scripts = [], storageCalls = [], toasts = [], timers = [], documentListeners = new Map();
  function element(selector) {
    if (!elements.has(selector)) {
      const node = { innerHTML: '', textContent: '', value: '', checked: false, scrollTop: 0, open: false, classList: { add() {}, remove() {} }, addEventListener() {}, showModal() { this.open = true; }, close() { this.open = false; }, focus() {}, setSelectionRange() {}, click() {} };
      if (selector === '#toast') {
        let content = '';
        Object.defineProperty(node, 'textContent', { get: () => content, set: value => { content = String(value); toasts.push(content); } });
      }
      elements.set(selector, node);
    }
    return elements.get(selector);
  }
  const loadWorkspace = async (key,options) => {
    storageCalls.push({ kind: 'load', key });
    if (storageLoad) return storageLoad(key,options);
    return JSON.parse(stored.get(key) || 'null');
  };
  const saveWorkspace = async (key, value,adoptMerged) => {
    const snapshot = structuredClone(value);
    storageCalls.push({ kind: 'save', key, snapshot });
    if (storageSave) await storageSave(key, snapshot,adoptMerged);
    stored.set(key, JSON.stringify(snapshot));
  };
  const context = vm.createContext({
    ...core, ...live, ...office, ...calendar, ...mailRange, ...identity, ...summaryFormat, loadWorkspace, saveWorkspace,
    parseMailFile: parseMail || (async () => { throw new Error('Mail-file parsing is not part of this test boundary.'); }),
    structuredClone, URLSearchParams, URL, Blob, TextEncoder, Intl, Date, Promise, crypto:webcrypto,
    AbortSignal: { timeout: () => undefined },
    location: { search: host ? '?host=outlook' : '' },
    localStorage: { getItem: key => stored.get(key) ?? null, setItem: (key, value) => stored.set(key, value) },
    document: { body: {}, hidden: false, activeElement: { tagName: 'BODY' }, querySelector: element, querySelectorAll: selector => selector==='[data-role-goal]' ? [...elements.values()].filter(el=>el.dataset && 'roleGoal' in el.dataset) : [], addEventListener: (type, callback) => { if (!documentListeners.has(type)) documentListeners.set(type, []); documentListeners.get(type).push(callback); }, createElement: tag => ({ tagName: tag.toUpperCase() }), head: { append: script => scripts.push(script) } },
    window: { Office, addEventListener() {} }, navigator: { sendBeacon() {} },
    setTimeout: (callback, ms) => { const timer = { callback, ms, active: true }; timers.push(timer); if (ms === 0) setImmediate(() => { if (timer.active) { timer.active = false; callback(); } }); return timer; },
    clearTimeout: timer => { if (timer) timer.active = false; }, setInterval: () => 0,
    fetch: async (path, options = {}) => {
      const body = options.body ? JSON.parse(options.body) : undefined;
      requests.push({ path, body });
      const result = path === '/api/status' ? (typeof status === 'function' ? await status() : status) : await onRequest(path, body);
      return { ok: !result?.httpStatus || result.httpStatus < 400, status: result?.httpStatus || 200, json: async () => result?.httpStatus ? result.httpBody : result };
    }
  });
  const entry = `\nreturn {
    importMail, importFiles, openImported, readGraph, drainInbox, askAnalysis, runAnalysis, cancelAnalysis, showPreview, showTask, editedTask, action, readOffice, change, load, persist,
    currentIds:()=>structuredClone(mails().map(email=>email.id)),
    state:()=>structuredClone(state), status:()=>({source,account,busy,job:job&&structuredClone(job),owner:analysisOwner!==null,revision,operation,officeReading,officeAutoUpdate,hostMessage,workspaceLoading,workspaceVersion,saveState,error,inboxRunning,inboxStarting,inboxPaused,autoSync,importRunning,inbox:inboxSession&&structuredClone(inboxSession)}),
    consent:()=>analysisConsent&&structuredClone(analysisConsent),
    setOffice:value=>{window.Office=value;officeReady=true;}
  };`;
  const app = await new vm.Script(`(async()=>{${appSource}\n${entry}})()`, { filename: 'app.js' }).runInContext(context);
  await new Promise(resolve => setImmediate(resolve));
  const runTimer = ms => { const timer = timers.find(item => item.active && item.ms === ms); assert.ok(timer, `No pending ${ms}ms timer`); timer.active = false; return timer.callback(); };
  const dispatch = (type, event) => Promise.all((documentListeners.get(type) || []).map(callback => callback(event)));
  return { app, requests, stored, element, scripts, storageCalls, toasts, timers, runTimer, dispatch, setHidden: value => { context.document.hidden = value; } };
}

test('an older pane completes its task without erasing a second import, even after reopening',async()=>{
  const data=new Map(),adapter={get:async key=>data.get(key),put:async record=>data.set(record.key,record)};
  const open=async()=>{
    const store=createWorkspaceStore({adapter,legacyStorage:null});
    return harness(undefined,{storageLoad:store.loadWorkspace,storageSave:store.saveWorkspace,
      parseMail:async file=>({emails:[mail(file.name)],warnings:[]})});
  };
  const first=await open(),old=await open();
  const add=async name=>{first.element('#mail-files').files=[{name}];first.element('#import-range').value='all';await first.app.importFiles();};
  await add('one.eml');await old.app.load('import','local-user');await add('two.eml');
  const id=old.app.state().tasks[0].id;
  await old.app.action('task-toggle',id);
  await settleUntil(()=>old.app.currentIds().length===2 && old.app.status().saveState==='已保存');
  const reopened=await open();await reopened.app.load('import','local-user');
  assert.equal(reopened.app.state().emails.length,2);
  assert.equal(reopened.app.state().tasks.find(t=>t.id===id).status,'done');
});

test('a saved archive gains a missed local task on upgrade and retains model results and history',async()=>{
  const local={...mail('mixed','无需回复，但请于11月28日17:00前提交报告。'),analysisProvider:'local',localAnalysisVersion:3};
  const model={...mail('model'),analysisProvider:'model',summary:'已有模型结果'};
  const state=core.createState({source:'import',emails:[local,model]});
  state.lastModelSummary={summary:'之前的模型汇总'};state.preferences.focusText='报告';
  const {app}=await harness(undefined,{storageLoad:key=>key.includes('-import-')?{state,history:core.makeHistory()}:null});
  await app.load('import','review');
  const result=app.state();
  assert.equal(result.tasks.length,1);assert.equal(result.tasks[0].dueAt,'2026-11-28T09:00:00.000Z');
  assert.equal(result.emails.find(e=>e.id==='mixed').localAnalysisVersion,4);
  assert.equal(result.emails.find(e=>e.id==='model').summary,model.summary);
  assert.equal(result.lastModelSummary.summary,state.lastModelSummary.summary);
});

test('completing and restoring a task from the keyboard preserves its owner and deadline',async()=>{
  const {app,dispatch}=await harness();
  await app.importMail([mail('assignment')],'import','design-review');
  const task=app.state().tasks[0];
  const target={matches:()=>false,closest:()=>({dataset:{taskId:task.id}})};
  const shortcut={altKey:true,key:'d',target,preventDefault(){}};
  await dispatch('keydown',shortcut);
  assert.deepEqual(app.state().tasks[0],{...task,status:'done'});
  await dispatch('keydown',{...shortcut,repeat:true});
  assert.equal(app.state().tasks[0].status,'done');
  await dispatch('keydown',shortcut);
  assert.deepEqual(app.state().tasks[0],task);
});

test('a task can be ignored and restored from its card without opening its details',async()=>{
  const {app,dispatch,element}=await harness();
  const click=dataset=>dispatch('click',{target:{closest:()=>({dataset,hasAttribute:()=>false})}});
  await app.importMail([mail('quick-ignore')],'import','design-review');
  const task=app.state().tasks[0];
  await app.action('unassigned-tasks');
  const pairedActions=/<div class="task-status-actions"><button data-action="task-ignore"[^>]*>忽略事项<\/button><button data-action="task-toggle"[^>]*>标记完成<\/button>/;
  assert.match(element('#app').innerHTML,pairedActions);
  await click({taskMode:'timeline'});
  assert.match(element('#app').innerHTML,pairedActions);
  await click({action:'task-ignore',id:task.id});
  assert.equal(element('#dialog').open,false);
  assert.equal(app.state().tasks[0].status,'ignored');
  assert.doesNotMatch(element('#app').innerHTML,/data-task-id=/);
  await click({taskStatus:'ignored'});
  assert.match(element('#app').innerHTML,/data-action="task-ignore"[^>]*>恢复待处理/);
  await click({action:'task-ignore',id:task.id});
  assert.deepEqual(app.state().tasks[0],task);
});

test('narrowing a category filter cannot leave a hidden mail selected for batch correction',async()=>{
  const {app,dispatch,element}=await harness();
  await app.importMail([mail('first','请提交课程作业。'),mail('second','参加科研组会。')],'import','design-review');
  await app.action('all-mails');
  const first=app.state().emails.find(m=>m.id==='first');
  const second=app.state().emails.find(m=>m.id==='second');
  assert.notEqual(first.category,second.category);
  await dispatch('change',{target:{dataset:{select:first.id},checked:true}});
  assert.match(element('#app').innerHTML,/批量纠正 · 1/);
  const filter={dataset:{category:second.category},hasAttribute:name=>name==='data-category'};
  await dispatch('click',{target:{closest:()=>filter}});
  assert.match(element('#app').innerHTML,/data-action="batch" disabled>批量纠正/);
  assert.doesNotMatch(element('#app').innerHTML,/data-mail-id="first"/);
});

test('the settings dialog shows provider failures inline without changing the mailbox',async()=>{
  const {app,element}=await harness(()=>httpReply(503,{error:{message:'服务商暂时不可用（HTTP 503）'}}));
  const before=app.state();
  await app.action('test-model');
  assert.match(element('#model-check-result').textContent,/503/);
  assert.equal(element('#model-check-result').hidden,false);
  assert.deepEqual(app.state(),before);
});

test('an empty key field explains itself and the key check reports a rejected key without claiming a saved one',async()=>{
  const status={model:{available:true,baseUrl:'https://model.example/v1',model:'configured-model',maxTokens:12000,keycheck:true,
    key:{set:true,last4:'9f2c',length:48,fingerprint:'abc1234567',savedAt:'2026-11-27T10:00:00Z'}},mail:{}};
  let reply={httpStatus:401,httpBody:{error:{code:'MODEL_UNAUTHORIZED',message:'服务商拒绝了保存的密钥（HTTP 401）。请重新输入密钥并保存。'}}};
  const {app,element,requests}=await harness(path=>path==='/api/model/keycheck'?reply:{}, {status});
  await app.action('connections');
  // The field is intentionally blank, but the page states which key is stored.
  assert.match(element('#dialog-content').innerHTML,/id="model-key"[^>]*placeholder="已保存密钥（末 4 位 9f2c），留空即保留"/);
  assert.match(element('#dialog-content').innerHTML,/本机已保存 48 位密钥/);
  assert.match(element('#dialog-content').innerHTML,/指纹 abc1234567/);
  assert.match(element('#dialog-content').innerHTML,/检查密钥/);
  await app.action('keycheck-model');
  assert.equal(requests.at(-1).path,'/api/model/keycheck');
  assert.equal(element('#model-check-result').hidden,false);
  assert.match(element('#model-check-result').textContent,/拒绝了保存的密钥/);
  reply={ok:true,fingerprint:'abc1234567',last4:'9f2c',modelListed:false,modelCount:12,message:'密钥已被服务商接受；但可用模型列表里没有 configured-model，模型名称可能需要修改。'};
  await app.action('keycheck-model');
  assert.match(element('#model-check-result').textContent,/密钥有效/);
  assert.match(element('#model-check-result').textContent,/模型名称可能需要修改/);
  // A gateway failure is shown as a provider problem, not a key failure.
  reply={httpStatus:502,httpBody:{error:{code:'KEYCHECK_FAILED',message:'检查密钥时服务商返回 HTTP 502。这通常是服务商或网关问题，不代表密钥失效，请稍后重试。'}}};
  await app.action('keycheck-model');
  assert.match(element('#model-check-result').textContent,/不代表密钥失效/);
});

test('the role check sends only synthetic inputs and distinguishes valid and swapped assignments',async()=>{
  let wrong=false;
  const {app,element,requests}=await harness((path,input)=>{
    assert.equal(path,'/api/analyze');
    const mail=input.emails[0],role=input.preferences.roles[0];
    const tasks=mail.body.match(/[^。]+。/g).map(sentence=>{
      const [,who,day,time,verb,title]=sentence.match(/^(.*?)须于([\d-]+) ([\d:]+)前(提交|发布)(.+)。$/);
      return {title:verb+title,sourceIds:[mail.id],dueAt:day+'T'+time+':00+08:00',
        assignment:{match:((who===role)!==wrong)?'mine':'reference',quote:sentence,goalRole:who===role?role:'',advice:verb+title}};
    });
    return {emails:[{id:mail.id,category:'课程',requiresAction:true}],tasks};
  });
  const before=app.state();element('#sample-role').value='课程助教';
  await app.action('sample-model');
  assert.match(element('#model-check-result').textContent,/示例分析通过/);
  assert.equal(requests.at(-1).body.emails[0].id,'example-course-actions');
  wrong=true;await app.action('sample-model');
  assert.match(element('#model-check-result').textContent,/部分结果需核查/);
  assert.deepEqual(app.state(),before);
});

function officeHost({ id = 'new-mail', identity = 'same@example.edu', supported = true, read, register } = {}) {
  return { HostType: { Outlook: 'Outlook' }, EventType: { ItemChanged: 'itemChanged' }, AsyncResultStatus: { Succeeded: 'succeeded' }, onReady: callback => callback({ host: 'Outlook' }), context: {
    requirements: { isSetSupported: () => supported }, mailbox: {
      userProfile: { emailAddress: identity },
      item: { itemType: 'message', itemId: id, subject: id, dateTimeCreated: new Date('2026-11-12T00:00:00Z'), from: { displayName: 'sender' }, body: { getAsync: read || ((_, callback) => callback({ status: 'succeeded', value: '无需回复。' })) } },
      addHandlerAsync: register || ((_, handler, callback) => callback({ status: 'succeeded' }))
    }
  } };
}

test('grant feedback workflow previews broad and narrow rules, discards a draft and retains single-mail corrections after disable',async()=>{
  const {app,element}=await harness();
  const source=mail('grant','请提交资助申请材料。');
  const lecture={...mail('lecture','欢迎参加资助讲座。'),subject:'资助讲座邀请'};
  const unknown={...mail('unclear','请符合条件的学生提交资助申请材料。'),subject:'资格待审核的资助'};
  await app.importMail([source,lecture,unknown],'import','design-user');
  await app.action('edit-mail',source.id);
  element('#edit-focus').value='yes';element('#edit-action').value='auto';element('#edit-category').value='科研';element('#edit-participation').value='yes';
  await app.action('save-and-learn',source.id);
  const setRule=(personal,action)=>{
    for(const [field,value] of Object.entries({words:'资助',focus:'yes',scope:'all',personal,action,until:'',contains:''}))element('#learn-'+field).value=value;
  };
  setRule('all','');await app.action('preview-rule');
  assert.match(element('#dialog-content').innerHTML,/普通 → 重点/);
  assert.match(element('#dialog-content').innerHTML,/容易误匹配 · 1 封/);
  assert.equal(Object.keys(app.state().preferences.feedbackRules||{}).length,0);
  await app.action('close');
  assert.equal(app.state().focusOverrides.grant,true);
  await app.action('learn-rule',source.id);setRule('mine','提交');await app.action('preview-rule');
  assert.match(element('#dialog-content').innerHTML,/信息不足 · 1 封/);
  assert.match(element('#dialog-content').innerHTML,/普通 → 普通/);
  await app.action('save-rule');
  const id=Object.keys(app.state().preferences.feedbackRules)[0];assert.ok(id);
  await app.action('disable-rule',id);
  await app.persist();await app.load('import','design-user');
  const saved=app.state();
  assert.equal(saved.preferences.feedbackRules[id].status,'disabled');
  assert.equal(saved.emails.find(m=>m.id===source.id).category,'科研');
  assert.equal(saved.emails.find(m=>m.id===source.id).participation,'yes');
  assert.equal(saved.focusOverrides.grant,true);
});
test('overview shows an old source for a confirmed task due today and snooze never shifts its deadline',async()=>{
  const {app,element}=await harness();
  const now=new Date(),tenDaysAgo=new Date(+now-10*86400000);
  const source={...mail('older-source'),receivedAt:tenDaysAgo.toISOString()};
  await app.importMail([source],'import','design-user');
  const changed=app.state(),task=changed.tasks[0],zone=changed.preferences.timeZone;
  task.needsConfirmation=false;task.dueAt=now.toISOString();
  app.change(changed,'确认日期');
  assert.match(element('#app').innerHTML,new RegExp('原邮件 · '+core.dateKey(tenDaysAgo,{timeZone:zone})));
  await app.action('pin-task',task.id);app.showTask(task.id);
  element('#task-title').value=task.title;
  element('#task-date').value=core.dateKey(now,{timeZone:zone});
  const p=live.zonedParts(now,zone);
  element('#task-time').value=String(p.hour).padStart(2,'0')+':'+String(p.minute).padStart(2,'0');
  element('#task-confirmed').checked=true;element('#snooze-until').value='2027-05-19T09:00';
  await app.action('save-task',task.id);
  assert.equal(app.state().tasks[0].dueAt,task.dueAt);
  assert.ok(app.state().tasks[0].snoozeUntil);
  assert.equal(app.state().tasks[0].pinned,true);
});
test('refresh confirms the seven-day subset, preserves the archive and reuses an unchanged report', async () => {
  const reply = {summary:'已汇总近期邮件',emails:[{id:'recent',summary:'近期邮件内容'}],tasks:[]};
  const {app, requests, element} = await harness(path => path === '/api/analysis/start'
    ? {jobId:'test',jobSecret:'synthetic'} : {status:'completed',result:reply});
  const recent = {...mail('recent'),receivedAt:new Date().toISOString()};
  const old = {...mail('older'),receivedAt:'2001-01-01T08:00:00Z'};
  await app.importMail([old,recent], 'import','local-user');
  await app.action('refresh-summary');
  assert.deepEqual([...app.consent().emails.map(e=>e.id)], ['recent']);
  assert.equal(requests.filter(r=>r.path==='/api/analysis/start').length,0);
  await app.runAnalysis();
  await app.action('refresh-summary');
  assert.match(element('#dialog-content').innerHTML,/上次汇总/);
  assert.equal(requests.filter(r=>r.path==='/api/analysis/start').length,1);
  assert.equal(app.state().emails.length,2);
  assert.equal(app.state().lastModelSummary.scope,'最近 7 天');
});

test('incremental summaries only send new or materially changed mail and reuse saved results without provider access', async () => {
  const recent=new Date().toISOString();
  const old={...mail('already-analyzed'),receivedAt:recent};
  const fresh={...mail('fresh-mail'),receivedAt:recent};
  let sent=[];
  const {app,requests,element}=await harness((path,body)=>{
    if(path==='/api/analysis/start'){
      sent=body.emails;
      return {jobId:'model',jobSecret:'synthetic'};
    }
    return {status:'completed',result:{summary:'新分析',emails:sent.map(e=>({id:e.id,summary:'已分析 '+e.subject})),tasks:[]}};
  });
  const starts=()=>requests.filter(r=>r.path==='/api/analysis/start').map(r=>r.body.emails.map(e=>e.id));
  await app.importMail([old],'import','incremental');
  await app.action('refresh-summary');
  await app.runAnalysis();
  await app.load('import','incremental');
  await app.importMail([old,fresh],'import','incremental');
  await app.action('refresh-summary');
  assert.deepEqual(app.consent().emails.map(e=>e.id),[fresh.id]);
  assert.match(element('#dialog-content').innerHTML,/复用 1 封已保存的分析/);
  await app.runAnalysis();
  assert.deepEqual(starts(),[[old.id],[fresh.id]]);
  assert.equal(app.state().emails.find(e=>e.id===old.id).summary,'已分析 '+old.subject);
  const requestCount=requests.length;
  await app.action('refresh-summary');
  assert.equal(app.consent(),null);
  assert.equal(requests.length,requestCount);
  await app.importMail([{...old,body:'有新的正文。'},fresh],'import','incremental');
  await app.action('refresh-summary');
  assert.deepEqual(app.consent().emails.map(e=>e.id),[old.id]);
});

test('explicitly unrelated actions stay out of the task list while explicit deadlines remain visible on emails',async()=>{
  const deadline={...mail('explicit-deadline','课程助教请在2026年12月10日18:00前提交评分表。'),subject:'助教评分表'};
  const event={...mail('event-only','研讨会将于2026年12月11日16:00举行。'),subject:'研讨会日期'};
  const dateOnly={...mail('date-only','申请截止日期为2026年12月12日。'),subject:'申请截止通知'};
  const {app,element,dispatch}=await harness();
  await app.load('outlook','owner@example.edu');
  const state=app.state();state.preferences.roles=['选课学生'];state.preferences.timeZone='Asia/Shanghai';
  app.change(state,'设置角色');
  await app.importMail([deadline,event,dateOnly],'outlook','owner@example.edu');
  await app.action('all-tasks');
  assert.doesNotMatch(element('#app').innerHTML,/助教评分表/);
  await dispatch('change',{target:{id:'task-audience',value:'reference',dataset:{}}});
  assert.match(element('#app').innerHTML,/助教评分表/);
  assert.match(element('#app').innerHTML,/其他角色参考 · 1 项/);
  await app.action('all-deadlines');
  const list=element('#app').innerHTML;
  assert.match(list,/data-mail-id="explicit-deadline"/);
  assert.match(list,/<time datetime="2026-12-10T10:00:00\.000Z">[^<]*18:00/);
  assert.match(list,/<time datetime="2026-12-12">/);
  assert.doesNotMatch(list,/data-mail-id="event-only"/);
});

test('an imported source link survives reopening without changing the archive or sending mail to a model',async()=>{
  const {app,element,requests}=await harness(), original=mail('archive-one');
  await app.importMail([original,mail('archive-two')],'import','local-user');
  await app.action('original',original.id);
  assert.match(element('#dialog-content').innerHTML,/在 Outlook 定位原件/);
  element('#original-link').value='https://outlook.cloud.microsoft/mail/';
  await app.action('save-original-link',original.id);
  assert.equal(app.state().emails.find(e=>e.id===original.id).originalLink,undefined);
  const url='https://outlook.cloud.microsoft/mail/inbox/id/AAQk1234567890';
  element('#original-link').value=url+'?culture=zh-cn';
  await app.action('save-original-link',original.id);
  assert.match(element('#dialog-content').innerHTML,/已关联 Outlook 原件/);
  await app.load('import','local-user');
  assert.equal(app.state().emails.find(e=>e.id===original.id).originalLink,url);
  assert.equal(app.state().emails.length,2);
  assert.equal(requests.some(r=>r.path.includes('analysis')),false);
});

test('saving an edited identity updates priority in one click, clears the draft, persists it and remains undoable',async()=>{
  const {app,element,dispatch,requests,storageCalls,toasts}=await harness();
  await app.importMail([
    {...mail('research','请准备课题组组会。'),subject:'科研组会',receivedAt:new Date().toISOString()},
    {...mail('event','欢迎参加校园活动。'),subject:'活动报名',receivedAt:new Date().toISOString()}
  ],'import','profile-user');
  app.change(core.previewPreferences(app.state(),{roles:['科研']}).next,'原身份');
  await app.action('view-preferences');
  const field=element('#roles');field.id='roles';field.value='活动';
  element('#time-zone').value='Asia/Shanghai';
  await dispatch('input',{target:field});
  assert.deepEqual(app.state().preferences.roles,['科研']);
  assert.match(element('#identity-save-state').textContent,/尚未保存/);
  assert.match(element('#related-mail').innerHTML,/活动报名/);
  await app.action('save-preferences');
  assert.deepEqual(app.state().preferences.roles,['活动']);
  const focused=state=>state.emails.filter(email=>core.focusFor(email,state.preferences,state.focusOverrides)).map(email=>email.id);
  assert.deepEqual(focused(app.state()),['event']);
  assert.equal(element('#dialog').open,false);
  assert.match(element('#app').innerHTML,/已保存 · 活动/);
  assert.doesNotMatch(element('#app').innerHTML,/当前输入尚未保存/);
  await settleUntil(()=>storageCalls.some(call=>call.kind==='save'&&call.snapshot.state.preferences.roles[0]==='活动'));
  await settleUntil(()=>toasts.some(text=>text.includes('重点已更新')));
  assert.equal(requests.some(request=>request.path.includes('/analysis')||request.path.includes('/identity/suggest')),false);
  await app.action('undo');
  assert.deepEqual(app.state().preferences.roles,['科研']);
  assert.deepEqual(focused(app.state()),['research']);
  await app.action('redo');
  assert.deepEqual(focused(app.state()),['event']);
});

test('matching the already visible original closes the dialog without opening a duplicate; another mailbox cannot reuse it',async()=>{
  const {app,element}=await harness(), host=officeHost({id:'native-message'});
  host.context.mailbox.item.internetMessageId='<unique@example.edu>';
  const opened=[];
  host.context.mailbox.displayMessageFormAsync=(id,cb)=>{opened.push(id);cb({status:'succeeded'});};
  app.setOffice(host);
  const imported={...mail('archive'),internetMessageId:'<unique@example.edu>'};
  await app.importMail([imported],'import','same@example.edu');
  await app.action('original',imported.id);
  assert.deepEqual(opened,[]);
  assert.equal(element('#dialog').open,false);
  assert.equal(app.state().emails[0].officeId,'native-message');
  host.context.mailbox.userProfile.emailAddress='someone-else@example.edu';
  await app.action('original',imported.id);
  assert.deepEqual(opened,[]);
  assert.match(element('#dialog-content').innerHTML,/复制搜索词/);
});

test('Graph originals use the native host API before web links and bind the hashed account to the host mailbox',async()=>{
  const accountKey='a'.repeat(64), opened=[];
  const status={mail:{connected:true,accountKey,mailboxAddress:'same@example.edu'}};
  const {app,element,requests}=await harness(path=>{
    assert.equal(path,'/api/mail/original');
    return {accountKey,mailboxAddress:'same@example.edu',itemId:'native-other-message'};
  },{status});
  const host=officeHost();
  host.context.mailbox.displayMessageFormAsync=(id,cb)=>{opened.push(id);cb({status:'succeeded'});};
  app.setOffice(host);
  const original={...mail('immutable-graph-mail'),source:'graph',webLink:'https://outlook.live.com/owa/?ItemID=AAAAAAAAAAAAAAA'};
  await app.importMail([original],'graph',accountKey);
  await app.action('source-options',original.id);
  await app.action('original',original.id);
  assert.deepEqual(opened,['native-other-message']);
  assert.equal(element('#dialog').open,false);
  assert.deepEqual(requests.find(r=>r.path==='/api/mail/original').body,{id:original.id,accountKey});
  await app.action('mail-detail',original.id);
  assert.equal(requests.some(r=>r.path.includes('analysis')),false);
});

test('Graph original requests refuse a different host mailbox and discard results after an account switch',async()=>{
  const accountKey='b'.repeat(64), pending=deferred(), opened=[];
  const {app,element,requests}=await harness(()=>pending.promise,{status:{mail:{connected:true,accountKey,mailboxAddress:'same@example.edu'}}});
  const host=officeHost({identity:'different@example.edu'});
  host.context.mailbox.displayMessageFormAsync=(id,cb)=>{opened.push(id);cb({status:'succeeded'});};
  app.setOffice(host);
  await app.importMail([mail('immutable-graph-mail')],'graph',accountKey);
  await app.action('original','immutable-graph-mail');
  assert.equal(requests.some(r=>r.path==='/api/mail/original'),false);
  assert.match(element('#dialog-content').innerHTML,/另一个邮箱/);
  host.context.mailbox.userProfile.emailAddress='same@example.edu';
  const locating=app.action('original','immutable-graph-mail');
  await settleUntil(()=>requests.some(r=>r.path==='/api/mail/original'));
  host.context.mailbox.userProfile.emailAddress='different@example.edu';
  pending.resolve({accountKey,mailboxAddress:'same@example.edu',itemId:'do-not-open'});
  await locating;
  assert.deepEqual(opened,[]);
});

test('a native failure keeps a retry available without silently opening a link or local copy',async()=>{
  const accountKey='c'.repeat(64);
  const {app,element}=await harness(()=>({accountKey,mailboxAddress:'same@example.edu',itemId:'native-other-message'}),
    {status:{mail:{connected:true,accountKey,mailboxAddress:'same@example.edu'}}});
  const host=officeHost();
  host.context.mailbox.displayMessageFormAsync=(_,cb)=>cb({status:'failed'});
  app.setOffice(host);
  await app.importMail([{...mail('immutable-graph-mail'),webLink:'https://outlook.live.com/owa/?ItemID=AAAAAAAAAAAAAAA'}],'graph',accountKey);
  await app.action('original','immutable-graph-mail');
  assert.equal(element('#dialog').open,true);
  assert.match(element('#dialog-content').innerHTML,/Outlook 未能打开原邮件/);
  assert.match(element('#dialog-content').innerHTML,/data-action="original"/);
});

test('Graph and Office IDs for the already selected message can differ without opening a duplicate window',async()=>{
  const accountKey='d'.repeat(64),opened=[];
  const {app,element,toasts}=await harness(()=>({accountKey,mailboxAddress:'same@example.edu',itemId:'another-ews-encoding'}),
    {status:{mail:{connected:true,accountKey,mailboxAddress:'same@example.edu'}}});
  const host=officeHost({id:'office-id-encoding'});
  host.context.mailbox.item.internetMessageId='<unique@example.edu>';
  host.context.mailbox.displayMessageFormAsync=(id,cb)=>{opened.push(id);cb({status:'succeeded'});};
  app.setOffice(host);
  await app.importMail([{...mail('immutable-graph-mail'),internetMessageId:'<unique@example.edu>'}],'graph',accountKey);
  await app.action('source-options','immutable-graph-mail');
  await app.action('original','immutable-graph-mail');
  assert.equal(element('#dialog').open,false);
  assert.deepEqual(opened,[]);
  assert.match(toasts.at(-1),/阅读窗格中显示/);
});

test('saving role goals reaches the consented request, filters tasks and invalidates old suggestions', async () => {
  const original={...mail('exhibition','参展人请交海报。志愿者请签到。'),receivedAt:new Date().toISOString()};
  const {app,requests,element,dispatch}=await harness(path=>path==='/api/analysis/start'
    ? {jobId:'roles',jobSecret:'synthetic'} : {status:'completed',result:{
        summary:'请优先准备自己的海报。',
        emails:[{id:original.id,category:'学院活动',focus:true,nextStep:'交海报',summary:'展会有两项分工。'}],
        tasks:[
          {id:'p',title:'测试海报',sourceIds:[original.id],assignment:{scope:'role',match:'mine',quote:'参展人请交海报。',audience:'参展人',goalRole:'参展人',advice:'先准备海报。'}},
          {id:'v',title:'测试签到',sourceIds:[original.id],assignment:{scope:'role',match:'reference',quote:'志愿者请签到。',audience:'志愿者'}}
        ]
      }});
  const page=where=>dispatch('click',{target:{closest:()=>({dataset:{page:where}})}});
  const setRole=async(role,goal)=>{
    await page('preferences');
    element('#roles').value=role;
    Object.assign(element('#role-goal-0'),{dataset:{roleGoal:role},value:goal});
    element('#time-zone').value='Asia/Shanghai';
    await app.action('preview-preferences');
    await app.action('apply-preview');
  };
  await app.importMail([original],'import','role-test');
  await setRole('参展人','优先准备海报');
  await page('overview');
  await app.action('refresh-summary');
  assert.deepEqual({...app.consent().preferences.roleGoals},{参展人:'优先准备海报'});
  assert.equal(requests.some(r=>r.path==='/api/analysis/start'),false);
  await app.runAnalysis();
  assert.deepEqual({...requests.find(r=>r.path==='/api/analysis/start').body.preferences.roleGoals},{参展人:'优先准备海报'});
  await page('tasks');
  assert.match(element('#app').innerHTML,/测试海报/);
  assert.doesNotMatch(element('#app').innerHTML,/测试签到/);
  await dispatch('change',{target:{id:'task-audience',value:'reference',dataset:{}}});
  assert.match(element('#app').innerHTML,/测试签到/);
  assert.doesNotMatch(element('#app').innerHTML,/测试海报/);
  await app.action('original',original.id,'v');
  assert.match(element('#dialog-content').innerHTML,/在 Outlook 定位原件/);
  assert.match(element('#dialog-content').innerHTML,/要定位的原句<\/h4><p class="evidence">志愿者请签到。/);
  await app.action('local-copy',original.id,'v');
  assert.match(element('#dialog-content').innerHTML,/<mark[^>]*>志愿者请签到。<\/mark>/);
  await app.action('close');
  await setRole('志愿者','优先确认签到地点');
  await page('overview');
  assert.doesNotMatch(element('#app').innerHTML,/请优先准备自己的海报/);
  assert.match(element('#app').innerHTML,/按当前角色重新判断/);
  await app.action('refresh-summary');
  assert.equal(app.consent(),null);
  await app.action('repeat-summary');
  assert.deepEqual([...app.consent().preferences.roles],['志愿者']);
  assert.equal(requests.filter(r=>r.path==='/api/analysis/start').length,1);
});

test('identity is typed free text, model suggestions need verbatim evidence, and feedback shapes the next request', async () => {
  const notice={...mail('openhouse','请志愿者于11月18日8:30到主楼签到。'),subject:'学院开放日志愿者安排'};
  let refused=false;
  const {app,requests,element,dispatch}=await harness(path=>{
    if(path==='/api/identity/suggest')return {candidates:[
      ...(refused?[]:[{role:'志愿者',confidence:'high',reason:'原文点名志愿者签到。',evidence:[{mailId:'openhouse',field:'body',quote:'请志愿者于11月18日8:30到主楼签到。',mailCount:1}]}]),
      {role:'编造的身份',confidence:'high',reason:'没有原文',evidence:[{mailId:'openhouse',field:'body',quote:'原文里没有这句话。'}]}
    ]};
    return {};
  });
  const page=where=>dispatch('click',{target:{closest:()=>({dataset:{page:where}})}});
  await app.importMail([notice],'import','identity-user');
  await page('preferences');
  // The field is a free-text input, not a fixed choice.
  assert.match(element('#app').innerHTML,/id="roles"[^>]*placeholder="例如：数据库系统课程的学生，实验室组会报告人"/);
  assert.doesNotMatch(element('#app').innerHTML,/<select id="roles"/);
  // Text typed but not yet saved survives a re-render triggered by the suggestion refresh.
  element('#roles').value='数据库系统课程的学生';
  await app.action('suggest-identity');
  assert.match(element('#app').innerHTML,/value="数据库系统课程的学生"/);
  assert.match(element('#app').innerHTML,/当前输入尚未保存/);
  const request=requests.find(item=>item.path==='/api/identity/suggest');
  assert.ok(request,'the model is asked for identity suggestions when configured');
  assert.equal(request.body.emails[0].id,'openhouse');
  assert.ok(request.body.emails[0].body.includes('志愿者'));
  // Only the candidate whose quote really exists in the sample survives.
  assert.deepEqual(app.state().identitySuggestions.candidates.map(item=>item.role),['志愿者']);
  assert.match(element('#app').innerHTML,/较有把握/);
  assert.match(element('#app').innerHTML,/请志愿者于11月18日8:30到主楼签到。/);
  // Adopting fills the draft box; the saved profile only changes when the user saves.
  await app.action('adopt-identity','志愿者');
  assert.deepEqual(app.state().preferences.roles,[]);
  assert.match(element('#app').innerHTML,/value="数据库系统课程的学生，志愿者"/);
  assert.deepEqual(app.state().preferences.identityFeedback.map(item=>[item.verdict,item.role]),[['adopted','志愿者']]);
  // The rendered input is what a browser would show; mirror it into the stub node before saving.
  element('#roles').value='数据库系统课程的学生，志愿者';
  element('#time-zone').value='Asia/Shanghai';
  await app.action('preview-preferences');
  await app.action('apply-preview');
  assert.deepEqual(app.state().preferences.roles,['数据库系统课程的学生','志愿者']);
  refused=true;
  await app.action('suggest-identity');
  assert.deepEqual(app.state().identitySuggestions.candidates,[]);
  await app.action('reject-identity','志愿者');
  const second=requests.filter(item=>item.path==='/api/identity/suggest').at(-1);
  assert.deepEqual(second.body.preferences.feedback.map(item=>[item.verdict,item.role]),[['adopted','志愿者']]);
  // A typed role replaces the suggestion; the old wording is rejected for future runs.
  await app.action('rename-identity','志愿者');
  assert.match(element('#dialog-content').innerHTML,/改名|改写/);
  element('#rename-role').value='开放日志愿者';
  await app.action('save-rename-identity','志愿者');
  // The rewrite fills the draft box; the saved profile keeps its earlier value until the user saves.
  assert.match(element('#app').innerHTML,/value="数据库系统课程的学生，志愿者，开放日志愿者"/);
  assert.deepEqual(app.state().preferences.roles,['数据库系统课程的学生','志愿者']);
  assert.deepEqual(app.state().preferences.identityFeedback.filter(item=>item.verdict==='renamed').map(item=>[item.role,item.toRole]),[['志愿者','开放日志愿者']]);
  await app.action('suggest-identity');
  assert.deepEqual(requests.filter(item=>item.path==='/api/identity/suggest').at(-1).body.preferences.feedback.filter(item=>item.verdict==='renamed').map(item=>item.role),['志愿者']);
  const feedbackId=app.state().preferences.identityFeedback.find(item=>item.verdict==='renamed').id;
  await app.action('undo-identity-feedback',feedbackId);
  assert.equal(app.state().preferences.identityFeedback.some(item=>item.verdict==='renamed'),false);
  // Removing the role also clears its adopted record so it cannot silently return.
  await app.action('remove-role','开放日志愿者');
  assert.deepEqual(app.state().preferences.roles,['数据库系统课程的学生','志愿者']);
  assert.equal(app.state().preferences.identityFeedback.some(item=>item.verdict==='adopted'&&item.role==='志愿者'),false);
});

test('identity actions never discard unsaved typing, and removing a chip does not save it', async () => {
  const notice={...mail('openhouse','请志愿者于11月18日8:30到主楼签到。'),subject:'学院开放日志愿者安排'};
  const {app,element,dispatch}=await harness(path=>path==='/api/identity/suggest'
    ? {candidates:[{role:'志愿者',confidence:'high',reason:'原文点名。',evidence:[{mailId:'openhouse',field:'body',quote:'请志愿者于11月18日8:30到主楼签到。'}]}]}
    : {});
  const page=where=>dispatch('click',{target:{closest:()=>({dataset:{page:where}})}});
  await app.importMail([notice],'import','typing-user');
  await page('preferences');
  await app.action('suggest-identity');
  // Rejecting a suggestion must keep whatever else the user is typing.
  element('#roles').value='数据库系统课程的学生';
  await app.action('reject-identity','志愿者');
  assert.match(element('#app').innerHTML,/value="数据库系统课程的学生"/);
  assert.deepEqual(app.state().preferences.roles,[]);
  // A chip removal edits only the saved identities; unconfirmed typing is not promoted.
  element('#roles').value='数据库系统课程的学生，还没确认的临时身份';
  await app.action('remove-role','数据库系统课程的学生');
  assert.deepEqual(app.state().preferences.roles,[]);
  assert.match(element('#app').innerHTML,/还没确认的临时身份/);
  assert.equal(app.state().preferences.roles.includes('还没确认的临时身份'),false);
});

test('an old correction preview cannot replace newer task edits or another account', async () => {
  const { app, stored } = await harness();
  await app.importMail([mail('a')], 'outlook', 'account-a@example.edu');
  app.showPreview(core.previewPreferences(app.state(), { focusText: '旧的预览' }), '修改偏好');
  const newer = app.state(); newer.tasks[0].status = 'done'; app.change(newer, '标记完成');
  await assert.rejects(app.action('apply-preview'), /重新预览/);
  assert.equal(app.state().tasks[0].status, 'done');
  assert.equal(app.state().preferences.focusText, '');
  app.showPreview(core.previewPreferences(app.state(), { focusText: '账号 A 预览' }), '修改偏好');
  await app.importMail([mail('b')], 'outlook', 'account-b@example.edu');
  await app.action('apply-preview');
  assert.deepEqual(app.state().emails.map(email => email.id), ['b']);
  assert.equal(app.state().preferences.focusText, '');
  const saved = JSON.parse(stored.get('priority-assistant-v2-outlook-account-b%40example.edu'));
  assert.deepEqual(saved.state.emails.map(email => email.id), ['b']);
});

test('switching mail after model confirmation cancels consent before any model request', async () => {
  const { app, requests } = await harness();
  await app.importMail([mail('approved')], 'outlook', 'same@example.edu');
  await app.askAnalysis();
  assert.equal(app.consent().emails[0].id, 'approved');
  await app.importMail([mail('not-approved')], 'outlook', 'same@example.edu');
  await assert.rejects(app.runAnalysis(), /重新确认/);
  assert.equal(requests.filter(request => request.path === '/api/analysis/start').length, 0);
});

test('the request contains the confirmed snapshot and rejects results after preferences change', async () => {
  const completion = deferred();
  const { app, requests } = await harness((path) => path === '/api/analysis/start' ? { jobId: 'first', jobSecret: 'first-secret' } : path === '/api/analysis/status' ? completion.promise : {});
  await app.importMail([mail('approved')], 'outlook', 'same@example.edu');
  await app.askAnalysis();
  const consent = app.consent();
  const running = app.runAnalysis();
  await settleUntil(() => requests.some(request => request.path === '/api/analysis/status'));
  const changed = app.state(); changed.preferences.focusText = '新的关注'; app.change(changed, '修改偏好');
  assert.deepEqual(requests.find(request => request.path === '/api/analysis/start').body, { emails: consent.emails, preferences: consent.preferences });
  completion.resolve({ status: 'completed', result: { summary: 'obsolete result', emails: [], tasks: [] } });
  await assert.rejects(running, /偏好已修改/);
  assert.equal(app.state().preferences.focusText, '新的关注');
  assert.notEqual(app.state().summary, 'obsolete result');
});

test('a cancelled old analysis cannot clear the replacement job when its poll resolves', async () => {
  const oldPoll = deferred(), newPoll = deferred(); let starts = 0;
  const { app, requests } = await harness((path, body) => {
    if (path === '/api/analysis/start') return { jobId: ++starts === 1 ? 'old' : 'new', jobSecret: 'secret' };
    if (path === '/api/analysis/status') return body.jobId === 'old' ? oldPoll.promise : newPoll.promise;
    return {};
  });
  await app.importMail([mail('same')], 'outlook', 'same@example.edu');
  await app.askAnalysis(); const first = app.runAnalysis();
  await settleUntil(() => requests.some(request => request.path === '/api/analysis/status' && request.body.jobId === 'old'));
  await app.cancelAnalysis();
  await app.askAnalysis(); const second = app.runAnalysis();
  await settleUntil(() => app.status().job?.jobId === 'new');
  oldPoll.resolve({ status: 'completed', result: { summary: 'stale', tasks: [], emails: [] } }); await first;
  assert.equal(app.status().job.jobId, 'new');
  assert.equal(app.status().owner, true);
  assert.notEqual(app.status().busy, '');
  assert.notEqual(app.state().summary, 'stale');
  newPoll.resolve({ status: 'completed', result: { summary: 'new result', tasks: [], emails: [] } }); await second;
  assert.equal(app.state().summary, 'new result');
  assert.equal(app.status().job, null);
});

test('a delayed start reply is cancelled without stealing the newer analysis owner', async () => {
  const oldStart = deferred(), newPoll = deferred(); let starts = 0;
  const { app, requests } = await harness(path => {
    if (path === '/api/analysis/start') return ++starts === 1 ? oldStart.promise : { jobId: 'new', jobSecret: 'new-secret' };
    if (path === '/api/analysis/status') return newPoll.promise;
    return {};
  });
  await app.importMail([mail('same')], 'outlook', 'same@example.edu');
  await app.askAnalysis(); const first = app.runAnalysis();
  await settleUntil(() => starts === 1); await app.cancelAnalysis();
  await app.askAnalysis(); const second = app.runAnalysis();
  await settleUntil(() => app.status().job?.jobId === 'new');
  oldStart.resolve({ jobId: 'old', jobSecret: 'old-secret' }); await first;
  assert.equal(app.status().job.jobId, 'new');
  assert.notEqual(app.status().busy, '');
  assert.ok(requests.some(request => request.path === '/api/analysis/cancel' && request.body.jobId === 'old'));
  newPoll.resolve({ status: 'completed', result: { summary: 'new result', tasks: [], emails: [] } }); await second;
});

test('two cancellation clicks and a late cancel response cannot clear a newer busy job', async () => {
  const oldPoll = deferred(), newPoll = deferred(), cancellation = deferred(); let starts = 0;
  const { app } = await harness((path, body) => {
    if (path === '/api/analysis/start') return { jobId: ++starts === 1 ? 'old' : 'new', jobSecret: 'secret' };
    if (path === '/api/analysis/status') return body.jobId === 'old' ? oldPoll.promise : newPoll.promise;
    if (path === '/api/analysis/cancel' && body.jobId === 'old') return cancellation.promise;
    return {};
  });
  await app.importMail([mail('same')], 'outlook', 'same@example.edu');
  await app.askAnalysis(); const first = app.runAnalysis();
  await settleUntil(() => app.status().job?.jobId === 'old');
  const cancelling = app.cancelAnalysis();
  await app.cancelAnalysis();
  await app.askAnalysis(); const second = app.runAnalysis();
  await settleUntil(() => app.status().job?.jobId === 'new');
  cancellation.resolve({}); await cancelling;
  assert.equal(app.status().job.jobId, 'new');
  assert.notEqual(app.status().busy, '');
  oldPoll.resolve({ status: 'cancelled' }); await first;
  assert.equal(app.status().job.jobId, 'new');
  newPoll.resolve({ status: 'completed', result: { summary: 'new result', tasks: [], emails: [] } }); await second;
});

test('an Outlook read waiting for cancellation cannot overwrite a later selected mail', async () => {
  const cancellation = deferred(), oldPoll = deferred();
  const { app, requests } = await harness(path => path === '/api/analysis/start' ? { jobId: 'old', jobSecret: 'secret' } : path === '/api/analysis/status' ? oldPoll.promise : path === '/api/analysis/cancel' ? cancellation.promise : {});
  await app.importMail([mail('initial')], 'outlook', 'same@example.edu');
  await app.askAnalysis(); const running = app.runAnalysis();
  await settleUntil(() => app.status().job?.jobId === 'old');
  const officeItem = id => ({ itemType: 'message', itemId: id, subject: id, dateTimeCreated: new Date('2026-11-12T00:00:00Z'), from: { displayName: 'sender' }, body: { getAsync: (_, callback) => callback({ status: 'succeeded', value: '无需回复。' }) } });
  const Office = { context: { mailbox: { userProfile: { emailAddress: 'same@example.edu' }, item: officeItem('old-selected') } } };
  app.setOffice(Office); const olderRead = app.readOffice();
  await settleUntil(() => requests.some(request => request.path === '/api/analysis/cancel'));
  Office.context.mailbox.item = officeItem('latest-selected');
  await app.readOffice();
  cancellation.resolve({}); await olderRead;
  assert.deepEqual(app.state().lastReadIds, ['office:latest-selected']);
  assert.equal(app.state().emails.some(email => email.id === 'office:old-selected'), false);
  oldPoll.resolve({ status: 'cancelled' }); await running;
});

test('confirming unchanged wall-clock fields preserves the exact instant and automatic updates', async () => {
  const { app, element } = await harness();
  await app.importMail([mail('same')], 'outlook', 'same@example.edu');
  const current = app.state(); current.preferences.timeZone = 'Asia/Shanghai';
  current.tasks[0].dueAt = '2026-11-20T17:00:30+08:00'; app.change(current, '准备核查');
  const task = app.state().tasks[0]; app.showTask(task.id);
  for (const [selector, value] of Object.entries({ '#task-title': task.title, '#task-date': '2026-11-20', '#task-time': '17:00', '#task-reminder': '' })) element(selector).value = value;
  element('#task-confirmed').checked = true;
  const checked = app.editedTask(task.id);
  assert.equal(checked.dueAt, '2026-11-20T17:00:30+08:00');
  assert.equal(Boolean(checked.manualDeadline), false);
  assert.equal(checked.needsConfirmation, false);
});

test('a task form opened before a model deadline update cannot restore the obsolete date', async () => {
  const completion = deferred();
  const { app, element } = await harness(path => path === '/api/analysis/start' ? { jobId: 'updating', jobSecret: 'secret' } : path === '/api/analysis/status' ? completion.promise : {});
  await app.importMail([mail('same')], 'outlook', 'same@example.edu');
  await app.askAnalysis(); const running = app.runAnalysis();
  await settleUntil(() => app.status().job?.jobId === 'updating');
  const task = app.state().tasks[0]; app.showTask(task.id);
  element('#task-title').value = task.title; element('#task-date').value = '2026-11-20'; element('#task-time').value = '17:00'; element('#task-confirmed').checked = true;
  const newerDeadline = '2026-11-21T09:00:00Z';
  completion.resolve({ status: 'completed', result: { emails: [], tasks: [{ id: task.id, title: task.title, dueAt: newerDeadline, sourceIds: task.sourceIds }] } });
  await running;
  assert.throws(() => app.editedTask(task.id), /更新|重新/);
  assert.equal(app.state().tasks[0].dueAt, newerDeadline);
  assert.equal(Boolean(app.state().tasks[0].manualDeadline), false);
});

test('switching mail clears the current batch before retrieval and blocks analysis even if reading fails', async () => {
  const { app, requests, element } = await harness();
  await app.importMail([mail('previous')], 'outlook', 'same@example.edu');
  await app.askAnalysis();
  let bodyCallback;
  app.setOffice(officeHost({ read: (_, callback) => { bodyCallback = callback; } }));
  const reading = app.readOffice();
  assert.equal(app.status().officeReading, true);
  await settleUntil(() => typeof bodyCallback === 'function');
  assert.deepEqual(app.state().lastReadIds, []);
  assert.equal(app.state().tasks.length, 1);
  assert.equal(app.state().emails[0].id, 'previous');
  assert.match(element('#app').innerHTML, /正在读取当前邮件/);
  assert.doesNotMatch(element('#app').innerHTML, /data-action="ask-analysis"/);
  await app.action('local-analysis'); await app.askAnalysis(); await app.runAnalysis();
  assert.equal(requests.some(request => request.path === '/api/analysis/start'), false);
  bodyCallback({ status: 'failed', error: { message: '无法读取新邮件' } }); await reading;
  assert.equal(app.status().officeReading, false);
  assert.deepEqual(app.state().lastReadIds, []);
  assert.equal(app.state().tasks.length, 1);
  assert.match(element('#app').innerHTML, /无法读取新邮件/);
  assert.doesNotMatch(element('#app').innerHTML, /data-action="ask-analysis"/);
});

test('a new account is selected before body retrieval so the prior account cache is not shown', async () => {
  const { app, stored } = await harness();
  await app.importMail([mail('private-old-account')], 'outlook', 'old@example.edu');
  let bodyCallback;
  app.setOffice(officeHost({ identity: 'new@example.edu', read: (_, callback) => { bodyCallback = callback; } }));
  const reading = app.readOffice();
  assert.equal(app.status().account, 'new@example.edu');
  assert.deepEqual(app.state().emails, []);
  assert.deepEqual(app.state().tasks, []);
  await settleUntil(() => typeof bodyCallback === 'function');
  assert.deepEqual(app.state().lastReadIds, []);
  bodyCallback({ status: 'succeeded', value: '无需回复。' }); await reading;
  assert.deepEqual(app.state().lastReadIds, ['office:new-mail']);
  assert.equal(JSON.parse(stored.get('priority-assistant-v2-outlook-old%40example.edu')).state.emails[0].id, 'private-old-account');
});

test('first Outlook read succeeds even when ItemChanged registration throws synchronously', async () => {
  let registrations = 0;
  const Office = officeHost({ register: () => { registrations++; throw new Error('Unsupported event'); } });
  const { app, scripts } = await harness(undefined, { host: true, Office });
  assert.equal(scripts.length, 1); scripts[0].onload();
  await settleUntil(() => app.state().lastReadIds?.includes('office:new-mail'));
  assert.equal(registrations, 1);
  assert.equal(app.status().officeAutoUpdate, false);
  assert.match(app.status().hostMessage, /手动/);
  assert.equal(app.status().officeReading, false);
});

test('Mailbox versions below 1.5 retain manual reading without registering ItemChanged', async () => {
  let registrations = 0;
  const Office = officeHost({ supported: false, register: () => { registrations++; } });
  const { app, scripts } = await harness(undefined, { host: true, Office });
  scripts[0].onload();
  await settleUntil(() => app.state().lastReadIds?.includes('office:new-mail'));
  assert.equal(registrations, 0);
  assert.equal(app.status().officeAutoUpdate, false);
  assert.match(app.status().hostMessage, /手动/);
});

test('clearing the Outlook selection during a read clears the loading flag and ignores its late callback', async () => {
  let bodyCallback, itemChanged;
  const Office = officeHost({ read: (_, callback) => { bodyCallback = callback; }, register: (_, handler, callback) => { itemChanged = handler; callback({ status: 'succeeded' }); } });
  const { app, scripts } = await harness(undefined, { host: true, Office });
  await app.importMail([mail('saved')], 'outlook', 'same@example.edu');
  scripts[0].onload();
  assert.equal(app.status().officeReading, true);
  await settleUntil(() => typeof bodyCallback === 'function');
  Office.context.mailbox.item = null; itemChanged();
  assert.equal(app.status().officeReading, false);
  assert.deepEqual(app.state().lastReadIds, []);
  bodyCallback({ status: 'succeeded', value: 'old body' });
  await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(app.state().lastReadIds, []);
  assert.equal(app.state().tasks.length, 1);
  assert.match(app.status().hostMessage, /请选择/);
});

function workspaceWith(id, source = 'outlook') {
  return { state: core.createState({ source, emails: [mail(id)] }), history: core.makeHistory() };
}

test('a new Outlook tab opens the existing import and preserves it across navigation and item changes', async () => {
  let itemChanged, reads=0;
  const Office=officeHost({
    read: (_, callback) => { reads++; callback({ status:'succeeded', value:'当前正文' }); },
    register: (_, handler, callback) => { itemChanged=handler; callback({status:'succeeded'}); }
  });
  const importedKey='priority-assistant-v2-import-same%40example.edu';
  const emails=Array.from({length:96}, (_, i)=>mail('imported-'+i));
  const saved={state:core.createState({source:'import',emails}),history:core.makeHistory()};
  saved.state.lastReadIds=[emails[0].id];
  saved.state.preferences.focusText='我的偏好';
  const {app,scripts,dispatch,element,storageCalls}=await harness(undefined,{
    host:true,Office,storageLoad:async key=>key===importedKey?structuredClone(saved):null
  });
  scripts[0].onload();
  await settleUntil(()=>app.status().source==='import'&&!app.status().officeReading);
  for(const page of ['categories','tasks','overview']){
    await dispatch('click',{target:{closest:()=>({dataset:{page}})}});
    assert.equal(app.currentIds().length,96);
  }
  const item=Office.context.mailbox.item;
  Office.context.mailbox.item=null; itemChanged();
  Office.context.mailbox.item=item; itemChanged();
  assert.equal(reads,0);
  assert.equal(app.state().preferences.focusText,'我的偏好');
  assert.deepEqual(app.currentIds(),emails.map(e=>e.id));
  assert.equal(storageCalls.some(c=>c.kind==='save'),false);
  await app.action('read-current');
  assert.equal(reads,1);
  assert.deepEqual(app.currentIds(),['office:new-mail']);
  await app.action('show-import');
  assert.equal(app.currentIds().length,96);
  assert.match(element('#app').innerHTML,/共 96 封/);
  Office.context.mailbox.userProfile.emailAddress='different@example.edu';
  itemChanged();
  assert.equal(app.state().emails.length,0);
  await settleUntil(()=>!app.status().officeReading);
  assert.equal(app.status().source,'outlook');
  assert.deepEqual(app.currentIds(),['office:new-mail']);
  assert.equal(app.state().preferences.focusText,'');
});

test('an item change during startup cannot replace the saved import with a current-mail read', async () => {
  let itemChanged, reads=0;
  const hydration=deferred();
  const Office=officeHost({
    read: ()=>{reads++;},register:(_, handler,cb)=>{itemChanged=handler;cb({status:'succeeded'});}
  });
  const {app,scripts}=await harness(undefined,{host:true,Office,storageLoad:key=>
    key==='priority-assistant-v2-import-same%40example.edu'?hydration.promise:null});
  scripts[0].onload();
  itemChanged();
  hydration.resolve(workspaceWith('saved-in-older-version','import'));
  await settleUntil(()=>!app.status().workspaceLoading&&!app.status().officeReading);
  assert.equal(reads,0);
  assert.deepEqual(app.currentIds(),['saved-in-older-version']);
});

test('late hydration of an earlier account cannot replace the newly selected account', async () => {
  const oldLoad = deferred();
  const { app, storageCalls } = await harness(undefined, { storageLoad: key => key.includes('old%40') ? oldLoad.promise : key.includes('new%40') ? workspaceWith('new-account-cache') : null });
  const older = app.load('outlook', 'old@example.edu');
  assert.equal(app.status().workspaceLoading, true);
  assert.deepEqual(app.state().emails, []);
  assert.equal(await app.load('outlook', 'new@example.edu'), true);
  assert.equal(app.status().workspaceLoading, false);
  oldLoad.resolve(workspaceWith('old-account-private-mail'));
  assert.equal(await older, false);
  assert.equal(app.status().account, 'new@example.edu');
  assert.deepEqual(app.state().emails.map(email => email.id), ['new-account-cache']);
  assert.equal(storageCalls.some(call => call.kind === 'save'), false);
});

test('a late hydration error belongs to its original account and cannot mark another account unavailable', async () => {
  const oldLoad = deferred();
  const { app, toasts } = await harness(undefined, { storageLoad: key => key.includes('old%40') ? oldLoad.promise : null });
  const older = app.load('outlook', 'old@example.edu');
  await app.load('outlook', 'new@example.edu');
  oldLoad.reject(new Error('旧账号缓存读取失败'));
  assert.equal(await older, false);
  assert.equal(app.status().account, 'new@example.edu');
  assert.equal(app.status().saveState, '已保存');
  assert.equal(app.status().error, '');
  assert.equal(toasts.includes('旧账号缓存读取失败'), false);
});

test('save success is announced only after the durable storage promise resolves', async () => {
  const commit = deferred(); let delaySave = false;
  const { app, toasts, stored } = await harness(undefined, { storageSave: () => delaySave ? commit.promise : undefined });
  await app.importMail([mail('saved')], 'outlook', 'same@example.edu');
  delaySave = true;
  const next = app.state(); next.preferences.focusText = '需要可靠保存的关注';
  app.change(next, '已保存个人偏好');
  assert.equal(app.status().saveState, '正在保存…');
  assert.equal(toasts.includes('已保存个人偏好'), false);
  assert.equal(JSON.parse(stored.get('priority-assistant-v2-outlook-same%40example.edu')).state.preferences.focusText, '');
  commit.resolve();
  await settleUntil(() => toasts.includes('已保存个人偏好'));
  assert.equal(app.status().saveState, '已保存');
  assert.equal(JSON.parse(stored.get('priority-assistant-v2-outlook-same%40example.edu')).state.preferences.focusText, '需要可靠保存的关注');
});

test('a rejected durable save retains the last stored snapshot and never displays a saved-success toast', async () => {
  let failSave = false;
  const { app, toasts, stored, element } = await harness(undefined, { storageSave: () => { if (failSave) throw new Error('浏览器存储空间不足，本次未保存'); } });
  await app.importMail([mail('saved')], 'outlook', 'same@example.edu');
  failSave = true;
  const next = app.state(); next.preferences.focusText = '这次不能伪称已保存';
  app.change(next, '已保存个人偏好');
  await settleUntil(() => app.status().saveState === '保存失败');
  assert.equal(toasts.includes('已保存个人偏好'), false);
  assert.equal(toasts.at(-1), '浏览器存储空间不足，本次未保存');
  assert.equal(element('#save-status').textContent, '保存失败');
  assert.equal(JSON.parse(stored.get('priority-assistant-v2-outlook-same%40example.edu')).state.preferences.focusText, '');
});

test('a failed write from a previous account cannot replace the new account status or emit its old failure', async () => {
  const oldSave = deferred(); let delayOldSave = false;
  const { app, toasts } = await harness(undefined, { storageSave: key => delayOldSave && key.includes('old%40') ? oldSave.promise : undefined });
  await app.importMail([mail('old')], 'outlook', 'old@example.edu');
  delayOldSave = true;
  const next = app.state(); next.preferences.focusText = '旧账号修改'; app.change(next, '已保存旧账号修改');
  await app.importMail([mail('new')], 'outlook', 'new@example.edu');
  oldSave.reject(new Error('旧账号写入失败'));
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(app.status().account, 'new@example.edu');
  assert.equal(app.status().saveState, '已保存');
  assert.equal(app.status().error, '');
  assert.equal(toasts.includes('旧账号写入失败'), false);
  assert.equal(toasts.includes('已保存旧账号修改'), false);
});

test('mail import waiting on an old account cache cannot import into a newer account', async () => {
  const oldLoad = deferred();
  const { app, stored } = await harness(undefined, { storageLoad: key => key.includes('old%40') ? oldLoad.promise : null });
  const olderImport = app.importMail([mail('old-account-private-mail')], 'outlook', 'old@example.edu');
  await app.importMail([mail('new-account-mail')], 'outlook', 'new@example.edu');
  oldLoad.resolve(workspaceWith('old-account-cache'));
  await olderImport;
  assert.equal(app.status().account, 'new@example.edu');
  assert.deepEqual(app.state().emails.map(email => email.id), ['new-account-mail']);
  const newPartition = JSON.parse(stored.get('priority-assistant-v2-outlook-new%40example.edu'));
  assert.deepEqual(newPartition.state.emails.map(email => email.id), ['new-account-mail']);
});

test('a completed write from a previous account cannot announce success inside a different account', async () => {
  const oldSave = deferred(); let delayOldSave = false;
  const { app, toasts, stored } = await harness(undefined, { storageSave: key => delayOldSave && key.includes('old%40') ? oldSave.promise : undefined });
  await app.importMail([mail('old')], 'outlook', 'old@example.edu');
  delayOldSave = true;
  const next = app.state(); next.preferences.focusText = '旧账号修改'; app.change(next, '已保存旧账号修改');
  await app.importMail([mail('new')], 'outlook', 'new@example.edu');
  oldSave.resolve();
  await settleUntil(() => JSON.parse(stored.get('priority-assistant-v2-outlook-old%40example.edu')).state.preferences.focusText === '旧账号修改');
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(app.status().account, 'new@example.edu');
  assert.equal(app.status().saveState, '已保存');
  assert.equal(toasts.includes('已保存旧账号修改'), false);
});

test('clearing the selected Outlook item while hydrating cannot restore a cached current-mail batch', async () => {
  const hydration = deferred(); let itemChanged, bodyReads = 0;
  const Office = officeHost({ identity: 'slow@example.edu', read: () => { bodyReads++; }, register: (_, handler, callback) => { itemChanged = handler; callback({ status: 'succeeded' }); } });
  const { app, scripts } = await harness(undefined, { host: true, Office, storageLoad: key => key.includes('slow%40') ? hydration.promise : null });
  scripts[0].onload();
  assert.equal(app.status().workspaceLoading, true);
  Office.context.mailbox.item = null; itemChanged();
  assert.equal(app.status().officeReading, false);
  const saved = workspaceWith('cached-old-selection'); saved.state.lastReadIds = ['cached-old-selection'];
  hydration.resolve(saved);
  await settleUntil(() => !app.status().workspaceLoading);
  assert.equal(bodyReads, 0);
  assert.deepEqual(app.state().lastReadIds, []);
  assert.deepEqual(app.state().emails.map(email => email.id), ['cached-old-selection']);
  assert.match(app.status().hostMessage, /请选择/);
});

const graphAccount = 'inbox-owner@example.edu';
const graphStatus = { ...modelStatus, mail: { connected: true, configured: true, accountKey: graphAccount, displayName: 'Inbox owner' } };
const graphStart = { syncId: 'sync', syncSecret: 'secret', accountKey: graphAccount, range: 'all', nextPage: 0 };
const graphPage = (emails, nextPage, done = false, extra = {}) => ({ accountKey: graphAccount, emails, removedIds: [], nextPage, done, deltaReady: done, ...extra });

test('opening Outlook restores saved login and reads all inbox pages without sending mail to a model', async()=>{
  for(const alreadyConnected of [false,true]){
    let connected=alreadyConnected;
    const status=()=>({...graphStatus,mail:{...graphStatus.mail,connected,rememberLogin:true,savedLogin:true,mailboxAddress:'same@example.edu'}});
    const {app,scripts,requests,element}=await harness((path,body)=>{
      if(path==='/api/mail/restore'){connected=true;return status().mail;}
      if(path==='/api/mail/read/start'){assert.equal(body.range,'all');return graphStart;}
      if(path==='/api/mail/read/page')return graphPage([mail('automatic-'+body.pageNumber)],body.pageNumber+1,body.pageNumber===1);
      return {};
    },{host:true,Office:officeHost(),status});
    scripts[0].onload();
    await settleUntil(()=>app.status().inbox?.complete);
    assert.equal(app.status().source,'graph'); assert.equal(app.status().autoSync,true);
    assert.deepEqual(app.currentIds(),['automatic-0','automatic-1']);
    assert.equal(requests.filter(r=>r.path==='/api/mail/restore').length,1);
    assert.equal(requests.some(r=>r.path.includes('/analysis')||r.path==='/api/analyze'),false);
    assert.match(element('#app').innerHTML,/当前读取范围/);
  }
});

test('automatic restore will not read a different mailbox or replace a manually selected source',async()=>{
  for(const differentAccount of [true,false]){
    const pending=deferred();
    const {app,scripts,requests}=await harness(path=>path==='/api/mail/restore'?pending.promise:{},
      {host:true,Office:officeHost(),status:{...graphStatus,mail:{...graphStatus.mail,connected:false,rememberLogin:true,savedLogin:true}}});
    scripts[0].onload();await settleUntil(()=>requests.some(r=>r.path==='/api/mail/restore'));
    if(!differentAccount)await app.load('import','selected-by-user');
    pending.resolve({...graphStatus.mail,connected:true,mailboxAddress:differentAccount?'someone-else@example.edu':'same@example.edu'});
    await new Promise(resolve=>setImmediate(resolve));await new Promise(resolve=>setImmediate(resolve));
    assert.equal(requests.some(r=>r.path==='/api/mail/read/start'),false);
    assert.equal(app.status().source,differentAccount?'outlook':'import');
    if(differentAccount)assert.match(app.status().error,/当前 Outlook 邮箱不同/);
  }
});

test('disconnect cancels a pending automatic restore in the pane',async()=>{
  const pending=deferred();let remembered=true;
  const {app,scripts,requests}=await harness(path=>{
    if(path==='/api/mail/restore')return pending.promise;
    if(path==='/api/mail/disconnect')remembered=false;
    return {};
  },{host:true,Office:officeHost(),status:()=>({...graphStatus,mail:{...graphStatus.mail,connected:false,rememberLogin:true,savedLogin:remembered}})});
  scripts[0].onload();await settleUntil(()=>requests.some(r=>r.path==='/api/mail/restore'));
  await app.action('disconnect-mail');
  pending.resolve({...graphStatus.mail,mailboxAddress:'same@example.edu'});
  await new Promise(resolve=>setImmediate(resolve));
  assert.equal(requests.some(r=>r.path==='/api/mail/read/start'),false);
  assert.equal(app.status().source,'outlook');
});

test('625 historical inbox messages accumulate across pages and delta removal keeps task source evidence', async () => {
  const inbox = Array.from({ length: 625 }, (_, index) => mail(`history-${index}`, index ? '无需回复。' : '请于2026年11月20日下午五点提交报告。'));
  const { app, requests, storageCalls, stored, runTimer } = await harness((path, body) => {
    if (path === '/api/mail/read/start') return graphStart;
    if (path === '/api/mail/read/page') { const end = (body.pageNumber + 1) * 250; return graphPage(inbox.slice(body.pageNumber * 250, end), body.pageNumber + 1, end >= inbox.length); }
    if (path === '/api/mail/read/changes') return graphPage([mail('new-inbox-mail', '无需回复。')], 4, true, { removedIds: ['history-0'] });
    return {};
  }, { status: graphStatus });
  await app.readGraph('all');
  assert.equal(app.state().emails.length, 625);
  assert.equal(app.currentIds().length, 625);
  assert.equal(app.status().inbox.complete, true);
  assert.equal(app.status().autoSync, true);
  assert.deepEqual(requests.filter(request => request.path === '/api/mail/read/page').map(request => request.body.pageNumber), [0, 1, 2]);
  assert.deepEqual(storageCalls.filter(call => call.kind === 'save').map(call => call.snapshot.state.lastReadIds.length), [250, 500, 625]);
  const task = app.state().tasks.find(item => item.sourceIds.includes('history-0')); assert.ok(task);
  await runTimer(60000);
  assert.equal(app.currentIds().length, 625);
  assert.equal(app.currentIds().includes('history-0'), false);
  assert.equal(app.currentIds().includes('new-inbox-mail'), true);
  assert.equal(app.state().emails.some(email => email.id === 'history-0'), true);
  assert.equal(app.state().tasks.some(item => item.id === task.id && item.sourceIds.includes('history-0')), true);
  assert.equal(app.status().inbox.nextPage, 4);
  assert.deepEqual(JSON.parse(stored.get('priority-assistant-v2-graph-inbox-owner%40example.edu')).state.lastReadIds, app.currentIds());
});

test('a failed inbox save pauses without advancing the page and continuation replays it without duplicates', async () => {
  let failSave = true;
  const { app, requests, stored } = await harness(path => path === '/api/mail/read/start' ? graphStart : path === '/api/mail/read/page' ? graphPage([mail('replayed')], 1, true) : {}, {
    status: graphStatus,
    storageSave: () => { if (failSave) throw new Error('浏览器空间不足'); }
  });
  await app.readGraph('all');
  assert.equal(app.status().inboxPaused, true);
  assert.equal(app.status().inbox.nextPage, 0);
  assert.equal(app.status().inbox.complete, false);
  assert.equal(stored.has('priority-assistant-v2-graph-inbox-owner%40example.edu'), false);
  assert.match(app.status().error, /未成功保存/);
  failSave = false;
  await app.drainInbox();
  assert.deepEqual(requests.filter(request => request.path === '/api/mail/read/page').map(request => request.body.pageNumber), [0, 0]);
  assert.deepEqual(app.currentIds(), ['replayed']);
  assert.equal(app.state().emails.length, 1);
  assert.equal(app.state().tasks.length, 1);
  assert.equal(app.status().inbox.nextPage, 1);
  assert.equal(app.status().inbox.complete, true);
  assert.equal(JSON.parse(stored.get('priority-assistant-v2-graph-inbox-owner%40example.edu')).state.emails.length, 1);
});

test('a late inbox page cannot merge or persist its messages into a newly selected account', async () => {
  const oldPage = deferred();
  const { app, requests, storageCalls } = await harness(path => path === '/api/mail/read/start' ? graphStart : path === '/api/mail/read/page' ? oldPage.promise : {}, { status: graphStatus });
  const reading = app.readGraph('all');
  await settleUntil(() => requests.some(request => request.path === '/api/mail/read/page'));
  await app.importMail([mail('new-account-mail')], 'outlook', 'new@example.edu');
  oldPage.resolve(graphPage([mail('old-private-inbox')], 1, true));
  await reading;
  assert.equal(app.status().account, 'new@example.edu');
  assert.deepEqual(app.currentIds(), ['new-account-mail']);
  assert.equal(storageCalls.some(call => call.kind === 'save' && call.snapshot.state.emails.some(email => email.id === 'old-private-inbox')), false);
  assert.equal(requests.some(request => request.path === '/api/mail/read/cancel' && request.body.syncId === 'sync'), true);
  assert.equal(app.status().inboxRunning, false);
  assert.equal(app.status().busy, '');
});

test('a throttled inbox request waits the server delay then retries exactly the same page', async () => {
  let attempts = 0;
  const { app, requests, timers, runTimer } = await harness(path => {
    if (path === '/api/mail/read/start') return graphStart;
    if (path === '/api/mail/read/page') return ++attempts === 1 ? httpReply(429, { error: { message: 'Too many requests', retryAfter: 2 } }) : graphPage([mail('retry')], 1, true);
    return {};
  }, { status: graphStatus });
  const reading = app.readGraph('all');
  await settleUntil(() => timers.some(timer => timer.active && timer.ms === 2000));
  assert.equal(attempts, 1);
  assert.match(app.status().busy, /2 秒/);
  runTimer(2000); await reading;
  assert.deepEqual(requests.filter(request => request.path === '/api/mail/read/page').map(request => request.body.pageNumber), [0, 0]);
  assert.deepEqual(app.currentIds(), ['retry']);
});

test('expired inbox sessions are discarded with a visible reauthentication instruction', async () => {
  const { app, requests } = await harness(path => path === '/api/mail/read/start' ? graphStart : path === '/api/mail/read/page' ? httpReply(410, { error: { message: 'Session expired' } }) : {}, { status: graphStatus });
  await app.readGraph('all');
  assert.equal(app.status().inbox, null);
  assert.equal(app.status().inboxRunning, false);
  assert.match(app.status().error, /重新登录|重新读取/);
  await app.drainInbox();
  assert.equal(requests.filter(request => request.path === '/api/mail/read/page').length, 1);
});

test('reimporting the same historical mail preserves one message, one task, and manual completion', async () => {
  let parsed = 0;
  const { app, element, stored, requests } = await harness(undefined, { parseMail: async () => { parsed++; return { emails: [mail('file:stable-id')], warnings: [] }; } });
  element('#mail-files').files = [{ name: 'history.eml' }];
  element('#import-range').value = 'all';
  await app.importFiles();
  const completed = app.state(); completed.tasks[0].status = 'done'; app.change(completed, '标记完成');
  await app.importFiles();
  assert.equal(parsed, 2);
  assert.equal(app.status().source, 'import');
  assert.equal(app.status().account, 'local-user');
  assert.equal(app.state().emails.length, 1);
  assert.equal(app.state().tasks.length, 1);
  assert.equal(app.state().tasks[0].status, 'done');
  assert.deepEqual(app.currentIds(), ['file:stable-id']);
  assert.match(element('#dialog-content').innerHTML, /新增 0 封/);
  assert.equal(JSON.parse(stored.get('priority-assistant-v2-import-local-user')).state.tasks[0].status, 'done');
  assert.equal(requests.some(request => request.path.startsWith('/api/analysis/')), false);
});

test('a mail file that finishes parsing after an account switch cannot be saved to that account', async () => {
  const parsing = deferred(); let started = false;
  const { app, element, storageCalls } = await harness(undefined, { parseMail: () => { started = true; return parsing.promise; } });
  element('#mail-files').files = [{ name: 'private.eml' }];
  element('#import-range').value = 'all';
  const importing = app.importFiles();
  await settleUntil(() => started);
  await app.importMail([mail('new-account')], 'outlook', 'new@example.edu');
  parsing.resolve({ emails: [mail('private-file')], warnings: [] });
  await importing;
  assert.equal(app.status().account, 'new@example.edu');
  assert.deepEqual(app.currentIds(), ['new-account']);
  assert.equal(storageCalls.some(call => call.kind === 'save' && call.snapshot.state.emails.some(email => email.id === 'private-file')), false);
});

test('625 confirmed messages reach the model in bounded groups and no results apply before every group succeeds', async () => {
  const lastResult = deferred(); let starts = 0;
  const input = Array.from({ length: 625 }, (_, index) => mail(`model-${index}`, '无需回复。'));
  const resultFor = emails => ({ summary: '模型结果', emails: emails.map(email => ({ id: email.id, summary: '模型已核查', category: '科研' })), tasks: [] });
  const { app, requests, storageCalls } = await harness((path, body) => {
    if (path === '/api/analysis/start') return { jobId: `group-${++starts}`, jobSecret: 'secret' };
    if (path === '/api/analysis/status') return body.jobId === 'group-1' ? { status: 'completed', result: resultFor(input.slice(0, 500)) } : lastResult.promise;
    return {};
  });
  await app.importMail(input, 'graph', graphAccount);
  await app.askAnalysis();
  const confirmed = app.consent();
  const running = app.runAnalysis();
  await settleUntil(() => requests.filter(request => request.path === '/api/analysis/status').length === 2);
  const jobs = requests.filter(request => request.path === '/api/analysis/start');
  assert.deepEqual(jobs.map(request => request.body.emails.length), [500, 125]);
  assert.deepEqual(jobs.flatMap(request => request.body.emails), confirmed.emails);
  assert.equal(jobs.every(request => JSON.stringify(request.body.preferences) === JSON.stringify(confirmed.preferences)), true);
  assert.equal(app.state().emails.some(email => email.analysisProvider === 'model'), false);
  assert.equal(storageCalls.filter(call => call.kind === 'save').length, 1);
  lastResult.resolve({ status: 'completed', result: resultFor(input.slice(500)) });
  await running;
  assert.equal(app.state().emails.length, 625);
  assert.equal(app.state().emails.every(email => email.analysisProvider === 'model' && email.summary === '模型已核查'), true);
  assert.equal(storageCalls.filter(call => call.kind === 'save').length, 2);
  assert.match(app.state().summary, /625/);
  assert.equal(app.status().busy, '');
  assert.equal(app.status().owner, false);
});

test('failure in a later model group preserves all prior analysis and avoids saving a partial first group', async () => {
  let starts = 0;
  const input = Array.from({ length: 501 }, (_, index) => mail(`failure-${index}`, '无需回复。'));
  const { app, storageCalls, stored, toasts } = await harness((path, body) => {
    if (path === '/api/analysis/start') return { jobId: `group-${++starts}`, jobSecret: 'secret' };
    if (path === '/api/analysis/status') return body.jobId === 'group-1' ? { status: 'completed', result: { summary: '不应保存的部分结果', emails: [{ id: input[0].id, summary: '只完成了第一组' }], tasks: [] } } : { status: 'failed', error: { message: '第二组模型请求失败' } };
    return {};
  });
  await app.importMail(input, 'graph', graphAccount);
  const before = app.state(), savedBefore = stored.get('priority-assistant-v2-graph-inbox-owner%40example.edu');
  await app.askAnalysis();
  await assert.rejects(app.runAnalysis(), /第二组模型请求失败/);
  assert.equal(starts, 2);
  assert.deepEqual(app.state(), before);
  assert.equal(stored.get('priority-assistant-v2-graph-inbox-owner%40example.edu'), savedBefore);
  assert.equal(storageCalls.filter(call => call.kind === 'save').length, 1);
  assert.equal(toasts.some(message => message.includes('模型分析完成')), false);
  assert.equal(app.status().owner, false);
  assert.equal(app.status().busy, '');
});

test('repeated cache restoration failures prevent imports and direct persistence from overwriting saved history', async () => {
  const partition = 'priority-assistant-v2-outlook-recovery%40example.edu';
  const saved = workspaceWith('historical-private-mail'), savedText = JSON.stringify(saved); let reads = 0;
  const { app, stored, storageCalls } = await harness(undefined, { storageLoad: key => {
    if (key !== partition) return null;
    reads++; throw new Error('历史邮箱缓存暂时无法读取');
  } });
  stored.set(partition, savedText);
  assert.equal(await app.load('outlook', 'recovery@example.edu'), false);
  assert.equal(await app.persist(), false);
  await app.importMail([mail('first-new-mail')], 'outlook', 'recovery@example.edu');
  await app.importMail([mail('second-new-mail')], 'outlook', 'recovery@example.edu');
  assert.equal(reads, 3);
  assert.equal(storageCalls.some(call => call.kind === 'save'), false);
  assert.equal(stored.get(partition), savedText);
  assert.equal(app.state().emails.length, 0);
  assert.equal(app.status().saveState, '存储不可用');
  assert.match(app.status().error, /缓存暂时无法读取/);
});

test('an import retries a failed restoration and appends only after saved mail, tasks, and preferences recover', async () => {
  const partition = 'priority-assistant-v2-outlook-recovery%40example.edu';
  const saved = workspaceWith('historical-mail'); let reads = 0;
  saved.state.preferences.focusText = '保留的历史偏好';
  saved.state.tasks = [{ id: 'confirmed-task', title: '已核查的历史任务', sourceIds: ['historical-mail'], status: 'done', dueAt: null, needsConfirmation: false, manualTitle: true }];
  const { app, stored, storageCalls } = await harness(undefined, { storageLoad: key => {
    if (key !== partition) return null;
    if (++reads === 1) throw new Error('首次恢复失败');
    return structuredClone(saved);
  } });
  stored.set(partition, JSON.stringify(saved));
  assert.equal(await app.load('outlook', 'recovery@example.edu'), false);
  await app.importMail([mail('new-mail', '无需回复。')], 'outlook', 'recovery@example.edu');
  assert.equal(reads, 2);
  assert.deepEqual(app.state().emails.map(email => email.id).sort(), ['historical-mail', 'new-mail']);
  assert.deepEqual(app.state().tasks, saved.state.tasks);
  assert.equal(app.state().preferences.focusText, '保留的历史偏好');
  assert.equal(app.status().saveState, '已保存');
  assert.equal(storageCalls.filter(call => call.kind === 'save').length, 1);
  const persisted = JSON.parse(stored.get(partition));
  assert.deepEqual(persisted.state.emails.map(email => email.id).sort(), ['historical-mail', 'new-mail']);
  assert.deepEqual(persisted.state.tasks, saved.state.tasks);
});

test('synchronous double inbox reads start one session and finish without leaving the UI busy', async () => {
  const starting = deferred();
  const { app, requests, stored } = await harness(path => path === '/api/mail/read/start' ? starting.promise : path === '/api/mail/read/page' ? graphPage([mail('double-click-mail')], 1, true) : {}, { status: graphStatus });
  const firstRead = app.readGraph('all'), secondRead = app.readGraph('all');
  await settleUntil(() => requests.some(request => request.path === '/api/mail/read/start'));
  assert.equal(requests.filter(request => request.path === '/api/mail/read/start').length, 1);
  starting.resolve(graphStart);
  await Promise.all([firstRead, secondRead]);
  assert.equal(requests.filter(request => request.path === '/api/mail/read/start').length, 1);
  assert.equal(requests.filter(request => request.path === '/api/mail/read/page').length, 1);
  assert.deepEqual(app.currentIds(), ['double-click-mail']);
  assert.equal(app.status().inbox.complete, true);
  assert.equal(app.status().inbox.nextPage, 1);
  assert.equal(app.status().inboxRunning, false);
  assert.equal(app.status().inboxStarting, false);
  assert.equal(app.status().busy, '');
  assert.equal(app.status().saveState, '已保存');
  assert.equal(JSON.parse(stored.get('priority-assistant-v2-graph-inbox-owner%40example.edu')).state.emails[0].id, 'double-click-mail');
});

test('the default seven-day inbox stays automatic and renews its rolling range after sixty seconds', async () => {
  let sessions = 0;
  const { app, requests, runTimer, timers } = await harness((path, body) => {
    if (path === '/api/mail/read/start') return { ...graphStart, syncId: `week-${++sessions}`, range: body.range };
    if (path === '/api/mail/read/page') return graphPage([mail(`range-${body.syncId}`, '无需回复。')], 1, true, { deltaReady: false });
    return {};
  }, { status: graphStatus });
  await app.readGraph();
  assert.equal(requests.find(request => request.path === '/api/mail/read/start').body.range, '7d');
  assert.equal(app.state().inboxRange, '7d');
  assert.equal(app.status().autoSync, true);
  assert.equal(app.status().inbox.complete, true);
  assert.equal(timers.filter(timer => timer.active && timer.ms === 60000).length, 1);
  await runTimer(60000);
  assert.deepEqual(requests.filter(request => request.path === '/api/mail/read/start').map(request => request.body.range), ['7d', '7d']);
  assert.deepEqual(requests.filter(request => request.path.startsWith('/api/mail/read/')).map(request => request.path), ['/api/mail/read/start', '/api/mail/read/page', '/api/mail/read/cancel', '/api/mail/read/start', '/api/mail/read/page']);
  assert.equal(requests.find(request => request.path === '/api/mail/read/cancel').body.syncId, 'week-1');
  assert.deepEqual(app.currentIds(), ['range-week-2']);
  assert.equal(app.status().inbox.syncId, 'week-2');
  assert.equal(app.status().autoSync, true);
  assert.equal(app.status().inboxRunning, false);
  assert.equal(timers.filter(timer => timer.active && timer.ms === 60000).length, 1);
});

test('a hidden page postpones seven-day renewal until the next visible timer', async () => {
  let sessions = 0;
  const { app, requests, runTimer, timers, setHidden } = await harness((path, body) => path === '/api/mail/read/start' ? { ...graphStart, syncId: `visible-${++sessions}`, range: body.range } : path === '/api/mail/read/page' ? graphPage([mail('visible-mail', '无需回复。')], 1, true, { deltaReady: false }) : {}, { status: graphStatus });
  await app.readGraph();
  const beforeHidden = requests.length;
  setHidden(true); await runTimer(60000);
  assert.equal(requests.length, beforeHidden);
  assert.equal(sessions, 1);
  assert.equal(app.status().autoSync, true);
  assert.equal(timers.filter(timer => timer.active && timer.ms === 60000).length, 1);
  setHidden(false); await runTimer(60000);
  assert.equal(sessions, 2);
  assert.equal(requests.some(request => request.path === '/api/mail/read/changes'), false);
});

test('pausing a seven-day read saves the current page and retains continuation without scheduling renewal', async () => {
  const firstPage = deferred();
  const { app, requests, timers, stored } = await harness((path, body) => path === '/api/mail/read/start' ? { ...graphStart, range: body.range } : path === '/api/mail/read/page' ? firstPage.promise : {}, { status: graphStatus });
  const reading = app.readGraph();
  await settleUntil(() => requests.some(request => request.path === '/api/mail/read/page'));
  await app.action('pause-inbox');
  firstPage.resolve(graphPage([mail('paused-page')], 1, false));
  await reading;
  assert.equal(requests.filter(request => request.path === '/api/mail/read/page').length, 1);
  assert.equal(app.status().inbox.nextPage, 1);
  assert.equal(app.status().inbox.complete, false);
  assert.equal(app.status().inboxPaused, true);
  assert.equal(app.status().inboxRunning, false);
  assert.equal(app.status().autoSync, false);
  assert.equal(timers.some(timer => timer.active && timer.ms === 60000), false);
  assert.equal(JSON.parse(stored.get('priority-assistant-v2-graph-inbox-owner%40example.edu')).state.emails[0].id, 'paused-page');
});

test('pausing automatic seven-day synchronization retains the session and switching source stops future timers', async () => {
  const { app, requests, timers } = await harness((path, body) => path === '/api/mail/read/start' ? { ...graphStart, range: body.range } : path === '/api/mail/read/page' ? graphPage([mail('week-mail', '无需回复。')], 1, true, { deltaReady: false }) : {}, { status: graphStatus });
  await app.readGraph();
  const savedSession = app.status().inbox;
  await app.action('toggle-sync');
  assert.equal(app.status().autoSync, false);
  assert.deepEqual(app.status().inbox, savedSession);
  assert.equal(timers.some(timer => timer.active && timer.ms === 60000), false);
  assert.equal(requests.some(request => request.path === '/api/mail/read/cancel'), false);
  await app.action('toggle-sync');
  assert.equal(app.status().autoSync, true);
  assert.equal(timers.filter(timer => timer.active && timer.ms === 60000).length, 1);
  await app.importMail([mail('selected-outlook-mail')], 'outlook', 'same@example.edu');
  assert.equal(app.status().source, 'outlook');
  assert.equal(app.status().inbox, null);
  assert.equal(app.status().autoSync, false);
  assert.equal(timers.some(timer => timer.active && timer.ms === 60000), false);
  assert.equal(requests.filter(request => request.path === '/api/mail/read/start').length, 1);
  assert.equal(requests.filter(request => request.path === '/api/mail/read/cancel').length, 1);
});

test('the inbox selector defaults to seven days and changes range only when reading is requested', async () => {
  let range = '7d';
  const { app, requests, element, dispatch } = await harness((path, body) => {
    if (path === '/api/mail/read/start') { range = body.range; return { ...graphStart, range }; }
    if (path === '/api/mail/read/page') return graphPage([mail(`choice-${range}`, '无需回复。')], 1, true, { deltaReady: range === 'all' });
    return {};
  }, { status: graphStatus });
  const options = /<select\b[^>]*id="inbox-range"[^>]*>([\s\S]*?)<\/select>/.exec(element('#app').innerHTML)?.[1];
  assert.ok(options);
  assert.match(options, /<option\b[^>]*value="7d"[^>]*selected/);
  assert.match(options, /<option\b[^>]*value="custom"/);
  assert.match(options, /<option\b[^>]*value="all"/);
  await app.action('graph-read');
  await dispatch('change', { target: { id: 'inbox-range', value: 'all', dataset: {} } });
  assert.equal(requests.filter(request => request.path === '/api/mail/read/start').length, 1);
  await app.action('graph-read');
  await dispatch('change', { target: { id: 'inbox-range', value: '7d', dataset: {} } });
  await app.action('graph-read-all');
  assert.deepEqual(requests.filter(request => request.path === '/api/mail/read/start').map(request => request.body.range), ['7d', 'all', 'all']);
});

test('custom inbox dates honor the saved timezone and automatic rescans retain their original bounds', async () => {
  const { app, requests, dispatch, runTimer } = await harness((path, body) => path === '/api/mail/read/start' ? { ...graphStart, ...body } : path === '/api/mail/read/page' ? graphPage([mail('custom-window', '无需回复。')], 1, true, { deltaReady: false }) : {}, { status: graphStatus });
  await app.importMail([mail('cached', '无需回复。')], 'graph', graphAccount);
  const preferences = app.state(); preferences.preferences.timeZone = 'America/New_York'; app.change(preferences, '设置时区');
  await dispatch('change', { target: { id: 'inbox-range', value: 'custom', dataset: {} } });
  await dispatch('change', { target: { id: 'inbox-start-date', value: '2026-03-08', dataset: {} } });
  await dispatch('change', { target: { id: 'inbox-end-date', value: '2026-03-08', dataset: {} } });
  await app.action('graph-read');
  const expected = { range: 'custom', since: '2026-03-08T05:00:00.000Z', until: '2026-03-09T04:00:00.000Z' };
  const first = requests.find(request => request.path === '/api/mail/read/start');
  assert.deepEqual(first.body, expected);
  assert.equal(app.status().autoSync, true);
  await dispatch('change', { target: { id: 'inbox-start-date', value: '2026-03-09', dataset: {} } });
  await dispatch('change', { target: { id: 'inbox-end-date', value: '2026-03-10', dataset: {} } });
  await runTimer(60000);
  assert.deepEqual(requests.filter(request => request.path === '/api/mail/read/start').map(request => request.body), [expected, expected]);
  assert.equal(requests.some(request => request.path === '/api/mail/read/changes'), false);
  assert.equal(app.status().autoSync, true);
});

test('custom mail imports capture timezone date bounds before parsing and report excluded and unknown dates', async () => {
  const parsing = deferred(); let parsingStarted = false;
  const emails = [
    { ...mail('before-start', '无需回复。'), receivedAt: '2026-03-08T04:59:59Z' },
    { ...mail('at-start', '无需回复。'), receivedAt: '2026-03-08T05:00:00Z' },
    { ...mail('before-end', '无需回复。'), receivedAt: '2026-03-09T03:59:59Z' },
    { ...mail('at-end', '无需回复。'), receivedAt: '2026-03-09T04:00:00Z' },
    { ...mail('unknown-date', '无需回复。'), receivedAt: null }
  ];
  const { app, element, requests } = await harness(undefined, { parseMail: () => { parsingStarted = true; return parsing.promise; } });
  await app.openImported();
  const preferences = app.state(); preferences.preferences.timeZone = 'America/New_York'; app.change(preferences, '设置时区');
  element('#mail-files').files = [{ name: 'cross-zone.mbox' }];
  element('#import-range').value = 'custom';
  element('#import-start-date').value = '2026-03-08';
  element('#import-end-date').value = '2026-03-08';
  const importing = app.importFiles();
  await settleUntil(() => parsingStarted);
  element('#import-start-date').value = '2026-03-09';
  element('#import-end-date').value = '2026-03-09';
  parsing.resolve({ emails, warnings: [] });
  await importing;
  assert.deepEqual(app.state().emails.map(email => email.id).sort(), ['at-start', 'before-end']);
  const result = element('#dialog-content').innerHTML;
  assert.match(result, /范围[^<。]*2|2[^<。]*范围/);
  assert.match(result, /(?:日期|时间)[^<。]*1|1[^<。]*(?:日期|时间)/);
  element('#import-range').value = 'all';
  await app.importFiles();
  assert.equal(app.state().emails.length, 5);
  assert.equal(app.state().emails.some(email => email.id === 'unknown-date' && email.receivedAt === null), true);
  assert.equal(requests.some(request => request.path.startsWith('/api/analysis/')), false);
});

test('automatic renewal defers when a task dialog opens while mailbox status is still loading', async () => {
  const pendingStatus = deferred(); let delayStatus = false, statusWaiting = false, sessions = 0;
  const { app, requests, runTimer, timers, element } = await harness((path, body) => path === '/api/mail/read/start' ? { ...graphStart, syncId: `dialog-${++sessions}`, range: body.range } : path === '/api/mail/read/page' ? graphPage([mail('reviewed-mail')], 1, true, { deltaReady: false }) : {}, {
    status: () => { if (delayStatus) { statusWaiting = true; return pendingStatus.promise; } return graphStatus; }
  });
  await app.readGraph();
  delayStatus = true;
  const renewing = runTimer(60000);
  await settleUntil(() => statusWaiting);
  app.showTask(app.state().tasks[0].id);
  const dialogContent = element('#dialog-content').innerHTML;
  assert.equal(element('#dialog').open, true);
  pendingStatus.resolve(graphStatus); await renewing;
  assert.equal(element('#dialog').open, true);
  assert.equal(element('#dialog-content').innerHTML, dialogContent);
  assert.equal(requests.filter(request => request.path === '/api/mail/read/start').length, 1);
  assert.equal(requests.some(request => request.path === '/api/mail/read/cancel'), false);
  assert.equal(app.status().autoSync, true);
  assert.equal(app.status().inboxStarting, false);
  assert.equal(timers.filter(timer => timer.active && timer.ms === 60000).length, 1);
  delayStatus = false; await app.action('close'); await runTimer(60000);
  assert.equal(sessions, 2);
});

test('editing a task during automatic mailbox-status loading preserves the edit and schedules another renewal', async () => {
  const pendingStatus = deferred(); let delayStatus = false, statusWaiting = false, sessions = 0;
  const { app, requests, runTimer, timers } = await harness((path, body) => path === '/api/mail/read/start' ? { ...graphStart, syncId: `editing-${++sessions}`, range: body.range } : path === '/api/mail/read/page' ? graphPage([mail('completed-mail')], 1, true, { deltaReady: false }) : {}, {
    status: () => { if (delayStatus) { statusWaiting = true; return pendingStatus.promise; } return graphStatus; }
  });
  await app.readGraph();
  delayStatus = true;
  const renewing = runTimer(60000);
  await settleUntil(() => statusWaiting);
  const completed = app.state(); completed.tasks[0].status = 'done'; app.change(completed, '标记完成');
  pendingStatus.resolve(graphStatus); await renewing;
  assert.equal(app.state().tasks[0].status, 'done');
  assert.equal(requests.filter(request => request.path === '/api/mail/read/start').length, 1);
  assert.equal(requests.some(request => request.path === '/api/mail/read/cancel'), false);
  assert.equal(app.status().autoSync, true);
  assert.equal(app.status().inboxStarting, false);
  assert.equal(timers.filter(timer => timer.active && timer.ms === 60000).length, 1);
  delayStatus = false; await runTimer(60000);
  assert.equal(sessions, 2);
  assert.equal(app.state().tasks[0].status, 'done');
});

test('viewing last summary renders structured highlights, stats and folded batches instead of a long prose block', async () => {
  const recent = new Date().toISOString();
  const batchSummary = [
    '第 1 批：本批共12封邮件，暂无立即行动项。其余为系统通知。',
    '第 2 批：本批共12封邮件，需本人优先处理：1. 明天上午完成HCI最终展示；2. 周五前提交最终报告。待确认事项：核实助教排班。',
    '第 3 批：本批共8封邮件，本人需处理：回复导师确认周会。其余为讲座预告。',
  ].join('\n');
  const m1 = { ...mail('s1', '请于明天提交报告。'), receivedAt: recent };
  const m2 = { ...mail('s2', '请回复导师确认时间。'), receivedAt: recent };
  const reply = {
    summary: batchSummary,
    emails: [
      { id: 's1', category: '课程', focus: true, summary: '课程报告通知' },
      { id: 's2', category: '科研', focus: false, summary: '周会确认邮件' },
    ],
    tasks: [],
  };
  const { app, element } = await harness(path => path === '/api/analysis/start'
    ? { jobId: 'sum-job', jobSecret: 'secret' } : { status: 'completed', result: reply });
  await app.importMail([m1, m2], 'import', 'summary-readability');
  await app.action('refresh-summary');
  await app.runAnalysis();

  const overviewHtml = element('#app').innerHTML;
  assert.match(overviewHtml, /summary-points/);
  assert.match(overviewHtml, /展开分批详情（共 3 批）/);
  assert.match(overviewHtml, /data-action="last-summary"/);

  await app.action('last-summary');
  const modalHtml = element('#dialog-content').innerHTML;
  assert.match(modalHtml, /上次汇总/);
  assert.match(modalHtml, /summary-modal-meta/);
  assert.match(modalHtml, /范围：最近 7 天/);
  assert.match(modalHtml, /summary-metrics/);
  assert.match(modalHtml, /核心要点（从 3 批汇总中提炼）/);
  assert.match(modalHtml, /展开完整分批记录（共 3 批）/);
  assert.match(modalHtml, /data-action="repeat-summary"/);
});

test('a task in check or reference can be confirmed as mine directly from its card without opening details', async () => {
  const { app, dispatch, element } = await harness();
  const click = dataset => dispatch('click', { target: { closest: () => ({ dataset, hasAttribute: () => false }) } });
  const checkMail = mail('quick-mine', '请于2026年12月15日前提交实验报告。');
  const refMail = { ...mail('ref-mine', '课程助教请在2026年12月16日18:00前提交评分表。'), subject: '助教评分表' };
  await app.load('outlook', 'owner@example.edu');
  const state = app.state(); state.preferences.roles = ['选课学生']; app.change(state, '设置角色');
  await app.importMail([checkMail, refMail], 'outlook', 'owner@example.edu');

  const checkTask = app.state().tasks.find(t => t.sourceIds.includes('quick-mine'));
  const refTask = app.state().tasks.find(t => t.sourceIds.includes('ref-mine'));
  assert.equal(checkTask.needsConfirmation, true);

  await app.action('unassigned-tasks');
  assert.match(element('#app').innerHTML, /data-action="task-confirm-mine"[^>]*>与我有关<\/button>/);
  await click({ taskMode: 'timeline' });
  assert.match(element('#app').innerHTML, /data-action="task-confirm-mine"[^>]*>与我有关<\/button>/);
  await click({ taskMode: 'list' });

  await click({ action: 'task-confirm-mine', id: checkTask.id });
  assert.equal(element('#dialog').open, false);
  assert.equal(app.state().tasks.find(t => t.id === checkTask.id).needsConfirmation, false);
  assert.doesNotMatch(element('#app').innerHTML, new RegExp(`data-task-id="${checkTask.id}"`));

  // After switching to 与我有关, the confirmed task appears without a redundant confirm button.
  await dispatch('change', { target: { id: 'task-audience', value: 'mine', dataset: {} } });
  assert.match(element('#app').innerHTML, new RegExp(`data-task-id="${checkTask.id}"`));
  assert.doesNotMatch(element('#app').innerHTML, /data-action="task-confirm-mine"/);

  // Reference tasks can also be promoted to mine directly from their card.
  await dispatch('change', { target: { id: 'task-audience', value: 'reference', dataset: {} } });
  assert.match(element('#app').innerHTML, /data-action="task-confirm-mine"[^>]*>与我有关<\/button>/);
  await click({ action: 'task-confirm-mine', id: refTask.id });
  assert.equal(app.state().tasks.find(t => t.id === refTask.id).needsConfirmation, false);
});

test('same-page task actions preserve instant scroll position instead of jumping to top', async () => {
  const { app, dispatch, element } = await harness();
  const click = dataset => dispatch('click', { target: { closest: () => ({ dataset, hasAttribute: () => false }) } });
  await app.importMail([mail('scroll-1', '请于2026年12月15日前提交报告一。'), mail('scroll-2', '请于2026年12月16日前提交报告二。')], 'import', 'scroll-keep');
  await app.action('unassigned-tasks');
  const pageNode = element('#page');
  const scrollCalls = [];
  pageNode.dataset = { page: 'tasks' };
  pageNode.scrollTop = 420;
  pageNode.scrollTo = opts => { scrollCalls.push(opts); pageNode.scrollTop = opts.top; };

  const firstTask = app.state().tasks[0];
  await click({ action: 'task-confirm-mine', id: firstTask.id });
  assert.equal(pageNode.scrollTop, 420);
  assert.deepEqual({ ...scrollCalls.at(-1) }, { top: 420, behavior: 'instant' });
});
