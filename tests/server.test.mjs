import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { mkdtemp, mkdir, writeFile, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createApp, validateInput, validateAnalysis, splitAnalysisInput, loadEnv } from '../server.mjs';

const mail = { id: 'm1', subject: '作业提醒', sender: '助教', receivedAt: '2026-10-28T08:00:00+08:00', body: '请于10月30日17:00前提交数据库作业。', analysisTimeZone: 'Asia/Shanghai' };
const input = { emails: [mail], preferences: { roles: ['学生'], focusText: '数据库', categoryRules: {}, timeZone: 'Asia/Shanghai' } };
const analysis = { summary: '作业需要安排。', emails: [{ id: 'm1', category: '课程', summary: '提交作业', urgency: 'yellow', focus: true, requiresAction: true, analysisTimeZone: 'Asia/Shanghai', evidence: '10月30日17:00', reason: '邮件给出截止时间。' }], tasks: [{ id: 'course-homework', title: '提交数据库作业', dueAt: '2026-10-30T17:00:00+08:00', dateOnly: null, previousDueAt: null, sourceIds: ['m1'], needsConfirmation: true }] };
const verifiedAnalysis = {...analysis,tasks:analysis.tasks.map(task=>({...task,deadlineEvidence:mail.body}))};
const modelEnv = { MODEL_BASE_URL: 'https://model.example/v1', MODEL_NAME: 'test-model', MODEL_API_KEY: 'server-secret-never-return' };
const jsonResponse = (data, status = 200) => new Response(JSON.stringify(data), { status, headers: { 'Content-Type': 'application/json' } });

async function withOriginalServer(fn, convert) {
  await withServer(async context=>{
    const start=await fetch(context.base+'/auth/start',{redirect:'manual'});
    const state=new URL(start.headers.get('location')).searchParams.get('state');
    const callback=await fetch(context.base+'/auth/callback?code=stub&state='+state,{headers:{Cookie:start.headers.get('set-cookie').split(';')[0]}});
    assert.equal(callback.status,200);
    const status=await (await fetch(context.base+'/api/status')).json();
    await fn({...context,accountKey:status.mail.accountKey});
  },{env:{CLIENT_ID:'12345678-1234-1234-1234-123456789012'},fetchImpl:async(url,options)=>{
    if(String(url).endsWith('/token'))return jsonResponse({access_token:'private-token',expires_in:7200});
    if(new URL(url).pathname==='/v1.0/me')return jsonResponse({id:'owner',mail:'owner@example.test'});
    assert.equal(url,'https://graph.microsoft.com/v1.0/me/translateExchangeIds');
    assert.equal(options.headers.Authorization,'Bearer private-token');
    return convert(JSON.parse(options.body));
  }});
}

test('original lookup converts immutable IDs to EWS only for the active account and rejects malformed provider output',async()=>{
  const requests=[],id='AAkImmutableMessage123',ews='AAMkNativeMessage123';let valid=true;
  await withOriginalServer(async({api,accountKey})=>{
    assert.equal((await api('/api/mail/original',{id,accountKey:'wrong-account'})).status,409);
    assert.equal((await api('/api/mail/original',{id:'../../other',accountKey})).status,400);
    assert.equal((await api('/api/mail/original',{id,accountKey},{headers:{Origin:'https://untrusted.example'}})).status,403);
    assert.equal(requests.length,0);
    const result=await api('/api/mail/original',{id,accountKey});
    assert.equal(result.status,200);
    assert.deepEqual(await result.json(),{accountKey,mailboxAddress:'owner@example.test',itemId:ews});
    assert.deepEqual(requests,[{inputIds:[id],sourceIdType:'restImmutableEntryId',targetIdType:'ewsId'}]);
    valid=false;
    assert.equal((await api('/api/mail/original',{id,accountKey})).status,404);
  },body=>{requests.push(body);return jsonResponse({value:[{sourceId:valid?id:'other',targetId:ews}]});});
});

test('disconnecting while an original is resolving discards the stale result',async()=>{
  let release,entered;
  const gate=new Promise(resolve=>release=resolve),started=new Promise(resolve=>entered=resolve);
  const id='AAkImmutableMessage123';
  await withOriginalServer(async({api,accountKey})=>{
    const locating=api('/api/mail/original',{id,accountKey});
    await started;
    assert.equal((await api('/api/mail/disconnect',{})).status,200);
    release(jsonResponse({value:[{sourceId:id,targetId:'AAMkNativeMessage123'}]}));
    const result=await locating;
    assert.equal(result.status,409);
    assert.doesNotMatch(await result.text(),/AAMkNative|private-token/);
  },()=>{entered();return gate;});
});

async function withServer(fn, options = {}) {
  const dir = await mkdtemp(join(tmpdir(), 'priority-assistant-test-'));
  await mkdir(join(dir, 'public'));
  await writeFile(join(dir, 'public', 'index.html'), '<!doctype html><title>test</title>');
  await writeFile(join(dir, '.env'), 'MODEL_API_KEY=not-public');
  await writeFile(join(dir, 'manifest.xml'), '<OfficeApp>test-manifest</OfficeApp>');
  if (options.env?.CODEX_BRIDGE_EXECUTABLE) {
    await mkdir(join(dir,'.local'));
    await writeFile(join(dir,'.local','codex-api.key'),'pa_'+'c'.repeat(43));
  }
  const app = createApp({ ...options, root: dir, env: { PORT: '0', ...options.env } });
  await new Promise(resolve => app.server.listen(0, '127.0.0.1', resolve));
  const base = `http://127.0.0.1:${app.server.address().port}`;
  const api = (path, body, extra = {}) => fetch(base + path, { method: 'POST', headers: { Origin: base, 'Content-Type': 'application/json', ...extra.headers }, body: JSON.stringify(body), ...extra });
  try { await fn({ base, api, server: app.server, root: dir }); }
  finally { await new Promise(resolve => app.server.close(resolve)); await rm(dir, { recursive: true, force: true }); }
}

test('local Codex API requires its own key and the add-in can switch providers without replacing the saved external key', async () => {
  const calls=[];
  await withServer(async ({ base, api, root }) => {
    const url=base+'/codex/v1/chat/completions';
    const body=JSON.stringify({model:'codex-local',messages:[{role:'user',content:'synthetic test'}]});
    const headers={'Content-Type':'application/json',Authorization:'Bearer pa_'+'c'.repeat(43)};
    assert.equal((await fetch(url,{method:'POST',body,headers:{...headers,Authorization:'Bearer wrong'}})).status,401);
    assert.equal((await fetch(url,{method:'POST',body,headers:{...headers,Origin:'https://untrusted.example'}})).status,403);
    assert.equal(calls.length,0);
    const compatible=await (await fetch(url,{method:'POST',body,headers})).json();
    assert.equal(compatible.choices[0].message.content,'OK');
    assert.equal((await api('/api/config/model-provider',{provider:'codex'})).status,200);
    const status=await (await fetch(base+'/api/status')).json();
    assert.equal(status.model.provider,'codex');
    assert.equal(status.model.baseUrl,base+'/codex/v1');
    assert.doesNotMatch(JSON.stringify(status),new RegExp('c'.repeat(43)));
    assert.equal((await api('/api/model/test',{})).status,200);
    assert.deepEqual(calls.map(messages=>messages[0].content),['synthetic test','Reply with only: OK']);
    assert.equal((await api('/api/config/model-provider',{provider:'external'})).status,200);
    const external=await (await fetch(base+'/api/status')).json();
    assert.equal(external.model.provider,'external');
    assert.equal(external.model.model,modelEnv.MODEL_NAME);
    assert.match(await readFile(join(root,'.env'),'utf8'),/^MODEL_API_KEY=not-public/m);
  },{env:{...modelEnv,CODEX_BRIDGE_EXECUTABLE:'codex-test'},codexRunner:async ({messages})=>{calls.push(messages);return 'OK';}});
});

test('input validation rejects duplicate ids and oversized bodies', () => {
  assert.throws(() => validateInput({ emails: [mail, mail] }), /不能重复/);
  assert.throws(() => validateInput({ emails: [{ ...mail, body: 'x'.repeat(20001) }] }), /正文/);
  assert.deepEqual(validateInput(input), input);
});
test('live input preserves fixed parsing zones, missing timestamps and Unicode body bounds', () => {
  const normalized = validateInput({ emails: [{ ...mail, receivedAt: null, body: '📅'.repeat(20000) }], preferences: { timeZone: 'America/Los_Angeles' } });
  assert.equal(normalized.preferences.timeZone, 'America/Los_Angeles');
  assert.equal(normalized.emails[0].analysisTimeZone, 'Asia/Shanghai');
  assert.equal(normalized.emails[0].receivedAt, null);
  assert.equal(Array.from(normalized.emails[0].body).length, 20000);
  assert.throws(() => validateInput({ ...input, preferences: { timeZone: 'invalid-zone' } }), /时区/);
  assert.throws(() => validateInput({ ...input, emails: [{ ...mail, analysisTimeZone: 'invalid-zone' }] }), /时区/);
  assert.throws(() => validateInput({ ...input, emails: [{ ...mail, body: '📅'.repeat(20001) }] }), /正文/);
  const fresh = { ...mail }; delete fresh.analysisTimeZone;
  assert.equal(validateInput({ emails: [fresh], preferences: {} }).emails[0].analysisTimeZone, 'Asia/Shanghai');
  assert.equal(validateInput({ emails: [fresh], preferences: { timeZone: 'America/Los_Angeles' } }).emails[0].analysisTimeZone, 'America/Los_Angeles');
});
test('model deadline validation uses each mail fixed zone and never invents missing reception dates', () => {
  const source = validateInput({ ...input, preferences: { timeZone: 'Asia/Shanghai' }, emails: [{ ...mail, analysisTimeZone: 'America/Los_Angeles', receivedAt: '2026-11-12T00:30:00Z', body: '请明天下午三点半提交。' }] });
  const output = { ...analysis, emails: [{ ...analysis.emails[0], evidence: '' }], tasks: [{ ...analysis.tasks[0], dueAt: '2026-11-12T23:30:00Z' }] };
  assert.equal(validateAnalysis(output, source).tasks[0].dueAt, '2026-11-12T23:30:00Z');
  assert.equal(validateAnalysis(output, source).emails[0].analysisTimeZone, 'America/Los_Angeles');
  source.emails[0].receivedAt = null;
  assert.equal(validateAnalysis(output, source).tasks[0].dueAt, null);
  source.emails[0].body = '请2026年11月12日下午三点半提交。';
  assert.equal(validateAnalysis(output, source).tasks[0].dueAt, '2026-11-12T23:30:00Z');
});
test('model dateOnly precision and requiresAction survive validation without fabricated clock times', () => {
  const source = { ...input, emails: [{ ...mail, body: '请2026年11月15日提交材料。' }] };
  const output = { ...analysis, emails: [{ ...analysis.emails[0], evidence: '', requiresAction: false }], tasks: [{ ...analysis.tasks[0], dueAt: null, dateOnly: '2026-11-15' }] };
  const checked = validateAnalysis(output, source);
  assert.equal(checked.tasks[0].dateOnly, '2026-11-15');
  assert.equal(checked.tasks[0].dueAt, null);
  assert.equal(checked.tasks[0].needsConfirmation, true);
  assert.equal(checked.emails[0].requiresAction, false);
  assert.throws(() => validateAnalysis({ ...output, emails: [{ ...output.emails[0], requiresAction: 'yes' }] }, source), /布尔/);
  assert.equal(validateAnalysis({ ...output, tasks: [{ ...output.tasks[0], dateOnly: '2026-11-16' }] }, source).tasks[0].dateOnly, null);
  assert.equal(validateAnalysis({ ...output, tasks: [{ ...output.tasks[0], dateOnly: '2026-02-30' }] }, source).tasks[0].dateOnly, null);
});

test('model evidence must be verbatim and every input mail must be represented', () => {
  assert.deepEqual(validateAnalysis(analysis, input), verifiedAnalysis);
  assert.throws(() => validateAnalysis({ ...analysis, emails: [{ ...analysis.emails[0], evidence: '明天中午' }] }, input), /依据/);
  assert.throws(() => validateAnalysis({ ...analysis, emails: [] }, input), /漏掉/);
  assert.throws(() => validateAnalysis({ ...analysis, tasks: [{ ...analysis.tasks[0], sourceIds: ['invented'] }] }, input), /来源/);
});

test('an invented or date-only deadline is downgraded to unknown', () => {
  const result = validateAnalysis({ ...analysis, tasks: [{ ...analysis.tasks[0], dueAt: '2026-10-29T17:00:00+08:00' }] }, input);
  assert.equal(result.tasks[0].dueAt, null);
  const dateOnly = { ...input, emails: [{ ...mail, body: '10月30日前提交，具体时刻未说明。' }] };
  const noEvidence = { ...analysis, emails: [{ ...analysis.emails[0], evidence: '' }] };
  assert.equal(validateAnalysis(noEvidence, dateOnly).tasks[0].dueAt, null);
});

test('deadline evidence compares Shanghai time regardless of ISO offset', () => {
  const utc = { ...analysis, tasks: [{ ...analysis.tasks[0], dueAt: '2026-10-30T09:00:00Z' }] };
  assert.equal(validateAnalysis(utc, input).tasks[0].dueAt, '2026-10-30T09:00:00Z');
  const relative = { ...input, emails: [{ ...mail, receivedAt: '2026-10-27T23:30:00Z', body: '今天09:00举行组会。' }] };
  const result = { ...analysis, emails: [{ ...analysis.emails[0], evidence: '今天09:00' }], tasks: [{ ...analysis.tasks[0], dueAt: '2026-10-28T01:00:00Z' }] };
  assert.equal(validateAnalysis(result, relative).tasks[0].dueAt, '2026-10-28T01:00:00Z');
  result.tasks[0].dueAt = '2026-10-27T01:00:00Z';
  assert.equal(validateAnalysis(result, relative).tasks[0].dueAt, null);
});

test('model categories normalize to the visible filter choices', () => {
  const category = value => validateAnalysis({ ...analysis, emails: [{ ...analysis.emails[0], category: value }] }, input).emails[0].category;
  assert.equal(category('活动'), '学院活动');
  assert.equal(category('学院活动'), '学院活动');
  assert.equal(category('招聘与课程'), '其他');
});

test('server serves public files, never .env, and does not expose keys', async () => {
  await withServer(async ({ base }) => {
    assert.equal((await fetch(base)).status, 200);
    assert.equal((await fetch(base + '/.env')).status, 404);
    assert.equal((await fetch(base + '/%2e%2e%5c.env')).status, 404);
    assert.equal(await (await fetch(base + '/manifest.xml')).text(), '<OfficeApp>test-manifest</OfficeApp>');
    const status = await (await fetch(base + '/api/status')).json();
    assert.equal(status.model.configured, true);
    assert.equal(status.model.available, true);
    assert.equal(status.capabilities.maxEmails, 500);
    assert.equal(JSON.stringify(status).includes(modelEnv.MODEL_API_KEY), false);
    assert.equal(status.mail.connected, false);
  }, { env: modelEnv });
});

test('cross-site and originless writes are rejected before upstream calls', async () => {
  let calls = 0;
  await withServer(async ({ base, api }) => {
    const cross = await fetch(base + '/api/model/test', { method: 'POST', headers: { Origin: 'https://attacker.example', 'Content-Type': 'application/json' }, body: '{}' });
    assert.equal(cross.status, 403);
    const missing = await fetch(base + '/api/model/test', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' });
    assert.equal(missing.status, 403);
    const malformed = await api('/api/analyze', { emails: [] });
    assert.equal(malformed.status, 400);
    assert.equal(calls, 0);
  }, { env: modelEnv, fetchImpl: async () => { calls++; return jsonResponse({}); } });
});

test('Host validation rejects DNS rebinding', async () => {
  await withServer(async ({ base }) => {
    const url = new URL(base);
    const status = await new Promise((resolve, reject) => {
      const request = http.request({ hostname: url.hostname, port: url.port, path: '/api/status', headers: { Host: 'attacker.example' } }, response => { response.resume(); resolve(response.statusCode); });
      request.on('error', reject); request.end();
    });
    assert.equal(status, 403);
  });
});

test('model adapter uses server credentials, accepts fenced JSON, validates output', async () => {
  let captured;
  await withServer(async ({ api }) => {
    const response = await api('/api/analyze', input);
    assert.equal(response.status, 200);
    assert.deepEqual(await response.json(), verifiedAnalysis);
    assert.equal(String(captured.url), 'https://model.example/v1/chat/completions');
    assert.equal(captured.options.headers.Authorization, `Bearer ${modelEnv.MODEL_API_KEY}`);
    const body = JSON.parse(captured.options.body);
    assert.equal(body.model, 'test-model');
    assert.match(body.messages[0].content, /Asia\/Shanghai/);
    assert.match(body.messages[0].content, /2026-11-12T00:00:00.000Z/);
    assert.match(body.messages[0].content, /课程\/教学\/科研\/求职\/学术会议\/学院活动\/其他/);
    assert.equal(JSON.stringify(body).includes(modelEnv.MODEL_API_KEY), false);
  }, { env: modelEnv, now: () => Date.parse('2026-11-12T00:00:00Z'), fetchImpl: async (url, options) => { captured = { url, options }; return jsonResponse({ choices: [{ message: { content: '```json\n' + JSON.stringify(analysis) + '\n```' }, finish_reason: 'stop' }] }); } });
});

test('upstream error content and keys are never reflected to the browser', async () => {
  await withServer(async ({ api }) => {
    const response = await api('/api/model/test', {});
    assert.equal(response.status, 502);
    assert.equal((await response.text()).includes(modelEnv.MODEL_API_KEY), false);
  }, { env: modelEnv, fetchImpl: async () => jsonResponse({ error: { message: modelEnv.MODEL_API_KEY } }, 401) });
});

test('model test reports a provider 503 even if the upstream body is HTML, and rejects an empty success', async () => {
  let call=0;
  await withServer(async ({api})=>{
    const failure=await api('/api/model/test',{});
    assert.equal(failure.status,503);
    assert.match((await failure.json()).error.message,/HTTP 503.*服务商暂时/);
    const empty=await api('/api/model/test',{});
    assert.equal((await empty.json()).error.code,'MODEL_FORMAT');
  },{env:modelEnv,fetchImpl:async()=>++call===1?new Response('<h1>unavailable</h1>',{status:503}):jsonResponse({choices:[{message:{content:'  '}}]})});
});
test('identity suggestions stay verbatim, honor rejected roles and never reach the model unconfigured', async () => {
  let captured;
  const identityInput = { account: { address: 'student@example.edu', displayName: 'Student' },
    emails: [{ id: 'm1', subject: '课程答疑', sender: '教务处', body: '你担任本课程助教，请于11月20日提交答疑时间。', receivedAt: mail.receivedAt }],
    preferences: { roles: ['选课学生'], feedback: [{ id: 'f1', verdict: 'rejected', role: '志愿者' }, { id: 'f2', verdict: 'renamed', role: '学生', toRole: '研究生', toRole2: 'x' }] } };
  const modelReply = { candidates: [
    { role: '课程助教', confidence: 'high', reason: '原文点名。', evidence: [{ mailId: 'm1', field: 'body', quote: '你担任本课程助教' }] },
    { role: '志愿者', confidence: 'high', reason: '用户说过不准确。', evidence: [{ mailId: 'm1', field: 'body', quote: '你担任本课程助教' }] },
    { role: '凭空身份', confidence: 'high', reason: '无依据', evidence: [{ mailId: 'm1', field: 'body', quote: '你担任本课程教授' }] },
    { role: '研究生', confidence: 'medium', reason: '主题依据', evidence: [{ mailId: 'm1', field: 'subject', quote: '课程答疑' }] }
  ] };
  await withServer(async ({ api, base }) => {
    const response = await api('/api/identity/suggest', identityInput);
    assert.equal(response.status, 200);
    const body = await response.json();
    assert.deepEqual(body.candidates.map(item => item.role), ['课程助教', '研究生']);
    assert.equal(body.sampled, 1);
    const sent = JSON.parse(captured.options.body);
    assert.match(sent.messages[0].content, /逐字复制/);
    assert.match(sent.messages[0].content, /rejected/);
    assert.equal(sent.messages[0].content.includes(modelEnv.MODEL_API_KEY), false);
    assert.deepEqual(JSON.parse(sent.messages[1].content).preferences.feedback.map(item => item.verdict), ['rejected', 'renamed']);
    assert.equal(JSON.parse(sent.messages[1].content).preferences.feedback[1].toRole2, undefined);
    assert.equal((await api('/api/identity/suggest', { ...identityInput, emails: [] })).status, 400);
    assert.equal((await api('/api/identity/suggest', { ...identityInput, emails: [{ id: 'x', body: 'x'.repeat(1501) }] })).status, 400);
    assert.equal((await api('/api/identity/suggest', { ...identityInput, emails: [{ id: 'x' }, { id: 'x' }] })).status, 400);
    const status = (await (await fetch(base + '/api/status')).json()).capabilities;
    assert.equal(status.identitySuggest, true);
  }, { env: modelEnv, fetchImpl: async (url, options) => { captured = { url, options }; return jsonResponse({ choices: [{ message: { content: JSON.stringify(modelReply) }, finish_reason: 'stop' }] }); } });
  await withServer(async ({ api }) => {
    const response = await api('/api/identity/suggest', identityInput);
    assert.equal(response.status, 503);
    assert.equal((await response.json()).error.code, 'MODEL_NOT_CONFIGURED');
  });
});

test('the status endpoint fingerprints the stored key without returning it', async () => {
  await withServer(async ({ base }) => {
    const status = (await (await fetch(base + '/api/status')).json()).model;
    assert.equal(status.key.set, true);
    assert.equal(status.key.length, modelEnv.MODEL_API_KEY.length);
    assert.equal(status.key.last4, modelEnv.MODEL_API_KEY.slice(-4));
    assert.match(status.key.fingerprint, /^[a-f0-9]{10}$/);
    assert.equal(status.keycheck, true);
    assert.equal(JSON.stringify(status).includes(modelEnv.MODEL_API_KEY), false);
  }, { env: modelEnv, fetchImpl: async () => jsonResponse({ data: [] }) });
  await withServer(async ({ base }) => {
    const status = (await (await fetch(base + '/api/status')).json()).model;
    assert.equal(status.key.set, false);
    assert.equal(status.key.fingerprint, '');
  }, { env: { MODEL_BASE_URL: 'https://model.example/v1', MODEL_NAME: 'test-model' } });
});

test('a 504 from the provider is never reported as a bad key', async () => {
  await withServer(async ({ api }) => {
    const response = await api('/api/model/test', {});
    assert.equal(response.status, 502);
    const body = await response.json();
    assert.equal(body.error.code, 'MODEL_GATEWAY_TIMEOUT');
    assert.match(body.error.message, /不是本机密钥失效/);
    assert.match(body.error.message, /检查密钥/);
  }, { env: modelEnv, fetchImpl: async () => new Response('gateway timeout', { status: 504 }) });
  await withServer(async ({ api }) => {
    const missing = await (await api('/api/model/test', {})).json();
    assert.equal(missing.error.code, 'MODEL_NOT_FOUND');
    assert.match(missing.error.message, /\/v1/);
  }, { env: modelEnv, fetchImpl: async () => new Response('not found', { status: 404 }) });
  await withServer(async ({ api }) => {
    const denied = await (await api('/api/model/test', {})).json();
    assert.equal(denied.error.code, 'MODEL_UNAUTHORIZED');
    assert.match(denied.error.message, /拒绝/);
  }, { env: modelEnv, fetchImpl: async () => new Response('nope', { status: 401 }) });
});

test('the key check distinguishes a rejected key, a provider outage and an unreachable host', async () => {
  let calls = [];
  await withServer(async ({ api, base }) => {
    const good = await (await api('/api/model/keycheck', {})).json();
    assert.equal(good.ok, true);
    assert.equal(good.modelListed, true);
    assert.equal(good.fingerprint.length, 10);
    assert.equal(good.last4, modelEnv.MODEL_API_KEY.slice(-4));
    assert.equal(JSON.stringify(good).includes(modelEnv.MODEL_API_KEY), false);
    assert.equal(calls.at(-1).url, 'https://model.example/v1/models');
    assert.equal(calls.at(-1).options.headers.Authorization, `Bearer ${modelEnv.MODEL_API_KEY}`);
    const unlisted = await (await api('/api/model/keycheck', {})).json();
    assert.equal(unlisted.modelListed, false);
    assert.match(unlisted.message, /模型名称可能需要修改/);
  }, { env: modelEnv, fetchImpl: async (url, options) => {
    calls.push({ url: String(url), options });
    const body = calls.length === 1 ? { data: [{ id: 'test-model' }, { id: 'other' }] } : { data: [{ id: 'other' }] };
    return jsonResponse(body);
  } });

  const providerScript = [new Response('denied', { status: 401 }), new Response('bad gateway', { status: 502 }), new Response('no models route', { status: 404 })];
  await withServer(async ({ api }) => {
    const denied = await api('/api/model/keycheck', {});
    assert.equal(denied.status, 401);
    const body = await denied.json();
    assert.equal(body.error.code, 'MODEL_UNAUTHORIZED');
    assert.match(body.error.message, /拒绝/);

    const down = await api('/api/model/keycheck', {});
    assert.equal(down.status, 502);
    assert.match((await down.json()).error.message, /不代表密钥失效/);

    const noRoute = await api('/api/model/keycheck', {});
    assert.equal((await noRoute.json()).error.code, 'KEYCHECK_UNAVAILABLE');
  }, { env: modelEnv, fetchImpl: async () => providerScript.shift() });

  await withServer(async ({ api }) => {
    const unreachable = await api('/api/model/keycheck', {});
    assert.equal(unreachable.status, 504);
    assert.match((await unreachable.json()).error.message, /没有得到结论/);
  }, { env: modelEnv, fetchImpl: async () => { throw Object.assign(new Error('connect failed'), { name: 'TypeError' }); } });

  await withServer(async ({ api }) => {
    const unconfigured = await api('/api/model/keycheck', {});
    assert.equal(unconfigured.status, 503);
  });
});

test('model-free startup returns explicit unconfigured response', async () => {
  await withServer(async ({ api, base }) => {
    const status = await (await fetch(base + '/api/status')).json();
    assert.equal(status.model.available, false);
    assert.equal(status.capabilities.modelAvailable, false);
    const response = await api('/api/analyze', input);
    assert.equal(response.status, 503);
    assert.equal((await response.json()).error.code, 'MODEL_NOT_CONFIGURED');
  });
});

test('OAuth PKCE binds state to cookie; Graph paging caps at 500 without model calls', async () => {
  const clientId = '12345678-1234-1234-1234-123456789012';
  let exchange, graphCalls = 0;
  const fetchImpl = async (url, options) => {
    if (String(url).includes('/oauth2/v2.0/token')) {
      exchange = new URLSearchParams(options.body);
      return jsonResponse({ access_token: 'graph-access-token', refresh_token: 'graph-refresh-token', expires_in: 3600 });
    }
    assert.match(String(url), /^https:\/\/graph\.microsoft\.com\/v1\.0\//);
    assert.equal(options.headers.Authorization, 'Bearer graph-access-token');
    if (new URL(url).pathname === '/v1.0/me') return jsonResponse({ id: 'account-a', displayName: 'Alice', userPrincipalName: 'alice@example.test' });
    assert.match(options.headers.Prefer, /body-content-type="text"/);
    graphCalls++;
    const value = Array.from({ length: 50 }, (_, i) => ({ id: `${graphCalls}-${i}`, subject: '主题', from: { emailAddress: { name: '助教' } }, receivedDateTime: '2026-10-28T00:00:00Z', body: { contentType: 'text', content: graphCalls === 1 && i === 0 ? '📅'.repeat(20001) : '正文' } }));
    return jsonResponse({ value, '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$skip=' + graphCalls * 50 });
  };
  await withServer(async ({ base, api }) => {
    const start = await fetch(base + '/auth/start', { redirect: 'manual' });
    assert.equal(start.status, 302);
    const auth = new URL(start.headers.get('location'));
    assert.equal(auth.searchParams.get('code_challenge_method'), 'S256');
    assert.equal(auth.searchParams.get('client_id'), clientId);
    const cookie = start.headers.get('set-cookie').split(';')[0];
    const callback = await fetch(base + '/auth/callback?code=valid-code&state=' + auth.searchParams.get('state'), { headers: { Cookie: cookie, 'Sec-Fetch-Site': 'cross-site' } });
    assert.equal(callback.status, 200);
    assert.equal(exchange.get('grant_type'), 'authorization_code');
    assert.ok(exchange.get('code_verifier'));
    const messages = await (await fetch(base + '/api/mail/messages')).json();
    assert.equal(messages.emails.length, 500);
    assert.equal(Array.from(messages.emails[0].body).length, 20000);
    assert.equal(messages.emails[0].bodyTruncated, true);
    assert.equal(messages.emails[0].body, '📅'.repeat(20000));
    assert.equal(messages.hasMore, true);
    assert.match(messages.accountKey, /^[a-f0-9]{64}$/);
    assert.equal(messages.displayName, 'Alice');
    assert.equal(graphCalls, 10);
    const status = (await (await fetch(base + '/api/status')).json()).mail;
    assert.equal(status.connected, true);
    assert.equal(status.accountKey, messages.accountKey);
    assert.equal(status.displayName, 'Alice');
    assert.equal(status.redirectUri, base + '/auth/callback');
    const replay = await fetch(base + '/auth/callback?code=valid-code&state=' + auth.searchParams.get('state'), { headers: { Cookie: cookie } });
    assert.equal(replay.status, 400);
    await api('/api/mail/disconnect', {});
    assert.equal((await fetch(base + '/api/mail/messages')).status, 401);
    const disconnected = (await (await fetch(base + '/api/status')).json()).mail;
    assert.equal(disconnected.accountKey, null);
    assert.equal(disconnected.displayName, '');
  }, { env: { CLIENT_ID: clientId }, fetchImpl });
});

test('reconnecting clears old identity and uses a stable account partition', async () => {
  let identity = 'account-a';
  await withServer(async ({ base }) => {
    const login = async () => {
      const start = await fetch(base + '/auth/start', { redirect: 'manual' });
      const status = (await (await fetch(base + '/api/status')).json()).mail;
      assert.equal(status.connected, false);
      assert.equal(status.accountKey, null);
      const auth = new URL(start.headers.get('location'));
      const cookie = start.headers.get('set-cookie').split(';')[0];
      const callback = await fetch(base + '/auth/callback?code=valid&state=' + auth.searchParams.get('state'), { headers: { Cookie: cookie } });
      assert.equal(callback.status, 200);
      return (await (await fetch(base + '/api/status')).json()).mail.accountKey;
    };
    const a = await login();
    assert.equal(await login(), a);
    identity = 'account-b';
    assert.notEqual(await login(), a);
  }, { env: { CLIENT_ID: '12345678-1234-1234-1234-123456789012' }, fetchImpl: async url => String(url).includes('/token') ? jsonResponse({ access_token: 'token', expires_in: 3600 }) : jsonResponse({ id: identity, displayName: identity }) });
});

test('localhost auth start redirects before setting an OAuth cookie', async () => {
  await withServer(async ({ base }) => {
    const url = new URL(base);
    const result = await new Promise((resolve, reject) => {
      const req = http.request({ hostname: url.hostname, port: url.port, path: '/auth/start', headers: { Host: `localhost:${url.port}` } }, res => { res.resume(); resolve({ status: res.statusCode, headers: res.headers }); });
      req.on('error', reject); req.end();
    });
    assert.equal(result.status, 302);
    assert.equal(result.headers.location, base + '/auth/start');
    assert.equal(result.headers['set-cookie'], undefined);
  });
});

test('failure to identify the Graph account leaves no connected session', async () => {
  await withServer(async ({ base }) => {
    const start = await fetch(base + '/auth/start', { redirect: 'manual' });
    const auth = new URL(start.headers.get('location'));
    const cookie = start.headers.get('set-cookie').split(';')[0];
    const callback = await fetch(base + '/auth/callback?code=valid&state=' + auth.searchParams.get('state'), { headers: { Cookie: cookie } });
    assert.equal(callback.status, 502);
    const status = (await (await fetch(base + '/api/status')).json()).mail;
    assert.equal(status.connected, false);
    assert.equal(status.accountKey, null);
    assert.equal((await fetch(base + '/api/mail/messages')).status, 401);
  }, { env: { CLIENT_ID: '12345678-1234-1234-1234-123456789012' }, fetchImpl: async url => String(url).includes('/token') ? jsonResponse({ access_token: 'token', expires_in: 3600 }) : jsonResponse({}, 403) });
});

test('OAuth callback with no matching browser cookie cannot exchange a code', async () => {
  let calls = 0;
  await withServer(async ({ base }) => {
    const start = await fetch(base + '/auth/start', { redirect: 'manual' });
    const state = new URL(start.headers.get('location')).searchParams.get('state');
    const callback = await fetch(base + '/auth/callback?code=stolen&state=' + state);
    assert.equal(callback.status, 400);
    assert.equal(calls, 0);
  }, { env: { CLIENT_ID: '12345678-1234-1234-1234-123456789012' }, fetchImpl: async () => { calls++; return jsonResponse({}); } });
});

test('.env loader preserves existing process values', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'priority-env-'));
  try {
    const path = join(dir, '.env');
    await writeFile(path, 'MODEL_NAME="from file"\nMODEL_API_KEY=file-key\nPORT=3210 # comment\n');
    const target = { MODEL_API_KEY: 'existing-key' };
    loadEnv(path, target);
    assert.deepEqual(target, { MODEL_API_KEY: 'existing-key', MODEL_NAME: 'from file', PORT: '3210' });
  } finally { await rm(dir, { recursive: true, force: true }); }
});

test('configuration persists without overwriting TLS settings and takes effect without restart', async () => {
  let captured;
  await withServer(async ({ base, api, root }) => {
    await writeFile(join(root, '.env'), '# local settings\nSSL_CERT_FILE=certs/localhost.pem\nSSL_KEY_FILE=certs/localhost-key.pem\nMODEL_API_KEY=old-key\n');
    assert.equal((await api('/api/config/model', { baseUrl: 'http://example.com', model: 'x', apiKey: 'new-key' })).status, 503);
    assert.equal((await api('/api/config/model', { baseUrl: 'https://new-model.example/v1', model: 'new-model', apiKey: 'new-key', maxTokens: 8000 })).status, 200);
    const disk = await readFile(join(root, '.env'), 'utf8');
    assert.match(disk, /SSL_CERT_FILE=certs\/localhost.pem/);
    assert.match(disk, /MODEL_API_KEY="new-key"/);
    assert.doesNotMatch(disk, /old-key/);
    assert.equal((await api('/api/config/model', { baseUrl: 'https://new-model.example/v1', model: 'changed', apiKey: '' })).status, 200);
    const status = await (await fetch(base + '/api/status')).json();
    assert.equal(status.model.model, 'changed');
    assert.equal(status.model.maxTokens, 8000);
    assert.equal(status.model.available, true);
    assert.equal(JSON.stringify(status).includes('new-key'), false);
    assert.equal((await api('/api/model/test', {})).status, 200);
    assert.equal(captured.headers.Authorization, 'Bearer new-key');
    assert.equal(JSON.parse(captured.body).model, 'changed');
    assert.equal((await api('/api/config/mail', { clientId: '12345678-1234-1234-1234-123456789012', tenantId: 'organizations' })).status, 200);
    const mailStatus = (await (await fetch(base + '/api/status')).json()).mail;
    assert.equal(mailStatus.configured, true);
    assert.equal(mailStatus.tenantId, 'organizations');
    assert.equal(mailStatus.connected, false);
    assert.equal((await api('/api/config/model', { baseUrl: 'https://ok.example', model: 'x\nSSL_KEY_FILE=bad' })).status, 400);
  }, { fetchImpl: async (url, options) => { captured = options; return jsonResponse({ choices: [{ message: { content: 'OK' }, finish_reason: 'stop' }] }); } });
});

test('missing or mistaken mailbox identifiers give actionable errors without overwriting saved configuration', async () => {
  let upstreamCalls=0;
  const existingId='12345678-1234-1234-1234-123456789012';
  await withServer(async({api,root,base})=>{
    const saved=`CLIENT_ID=${existingId}\nTENANT_ID=organizations\nSSL_CERT_FILE=certs/localhost.pem\n`;
    await writeFile(join(root,'.env'),saved);
    for(const clientId of [undefined,null,'','   ']) {
      const response=await api('/api/config/mail',{clientId,tenantId:'organizations'});
      assert.equal(response.status,400);
      const data=await response.json();assert.equal(data.error.code,'MAIL_CLIENT_ID_REQUIRED');assert.match(data.error.message,/应用程序（客户端）ID/);
    }
    for(const clientId of ['mail@example.invalid','https://outlook.cloud.microsoft/mail','not-a-model-key',{},'a'.repeat(200)]) {
      const response=await api('/api/config/mail',{clientId});assert.equal(response.status,400);
      const data=await response.json();assert.equal(data.error.code,'MAIL_CLIENT_ID_INVALID');assert.match(data.error.message,/36 位/);
    }
    assert.equal(await readFile(join(root,'.env'),'utf8'),saved);
    const status=await (await fetch(base+'/api/status')).json();assert.equal(status.mail.clientId,existingId);assert.equal(status.mail.configured,true);assert.equal(upstreamCalls,0);
  },{env:{CLIENT_ID:existingId},fetchImpl:async()=>{upstreamCalls++;return jsonResponse({});}});
});

test('device login binds the local flow, enforces polling intervals and never exposes tokens', async () => {
  let clock = Date.parse('2026-11-12T00:00:00Z'), polls = 0;
  const fetchImpl = async (url, options) => {
    const form = new URLSearchParams(options.body);
    if (String(url).endsWith('/devicecode')) {
      assert.equal(form.get('client_id'), '12345678-1234-1234-1234-123456789012');
      assert.match(form.get('scope'), /Mail.Read/);
      return jsonResponse({ device_code: 'private-device-code', user_code: 'ABCD-EFGH', verification_uri: 'https://microsoft.com/devicelogin', expires_in: 900, interval: 5 });
    }
    if (String(url).endsWith('/token')) {
      polls++;
      assert.equal(form.get('grant_type'), 'urn:ietf:params:oauth:grant-type:device_code');
      assert.equal(form.get('device_code'), 'private-device-code');
      if (polls === 1) return jsonResponse({ error: 'authorization_pending' }, 400);
      if (polls === 2) return jsonResponse({ error: 'slow_down' }, 400);
      return jsonResponse({ access_token: 'private-access-token', refresh_token: 'private-refresh-token', expires_in: 3600 });
    }
    assert.equal(options.headers.Authorization, 'Bearer private-access-token');
    return jsonResponse({ id: 'device-user', displayName: 'Device User' });
  };
  await withServer(async ({ base, api }) => {
    const started = await (await api('/api/mail/device/start', {})).json();
    assert.equal(started.userCode, 'ABCD-EFGH');
    assert.equal(JSON.stringify(started).includes('private-device-code'), false);
    assert.equal((await api('/api/mail/device/start', {})).status, 429);
    const identity = { flowId: started.flowId, flowSecret: started.flowSecret };
    assert.equal((await api('/api/mail/device/poll', { ...identity, flowSecret: 'wrong' })).status, 404);
    assert.equal((await (await api('/api/mail/device/poll', identity)).json()).status, 'pending');
    assert.equal(polls, 0);
    clock += 5000;
    assert.equal((await (await api('/api/mail/device/poll', identity)).json()).status, 'pending');
    clock += 5000;
    assert.equal((await (await api('/api/mail/device/poll', identity)).json()).retryAfter, 10);
    clock += 5000;
    assert.equal((await (await api('/api/mail/device/poll', identity)).json()).status, 'pending');
    assert.equal(polls, 2);
    clock += 5000;
    const connected = await (await api('/api/mail/device/poll', identity)).json();
    assert.equal(connected.status, 'connected');
    assert.match(connected.accountKey, /^[a-f0-9]{64}$/);
    assert.equal(connected.displayName, 'Device User');
    assert.doesNotMatch(JSON.stringify(connected), /private-/);
    assert.equal((await (await api('/api/mail/device/poll', identity)).json()).status, 'connected');
    assert.equal(polls, 3);
    await api('/api/mail/disconnect', {});
    assert.equal((await api('/api/mail/device/poll', identity)).status, 404);
    assert.equal((await (await fetch(base + '/api/status')).json()).mail.connected, false);
  }, { env: { CLIENT_ID: '12345678-1234-1234-1234-123456789012' }, now: () => clock, fetchImpl });
});

test('device authorization decline and expiry never establish a mailbox session', async () => {
  for (const outcome of ['authorization_declined', 'expired_token']) {
    let clock = Date.now();
    await withServer(async ({ base, api }) => {
      const flow = await (await api('/api/mail/device/start', {})).json();
      clock += 5000;
      const response = await (await api('/api/mail/device/poll', flow)).json();
      assert.equal(response.status, outcome === 'authorization_declined' ? 'declined' : 'expired');
      assert.equal((await (await fetch(base + '/api/status')).json()).mail.connected, false);
    }, { env: { CLIENT_ID: '12345678-1234-1234-1234-123456789012' }, now: () => clock, fetchImpl: async url => String(url).endsWith('/devicecode') ? jsonResponse({ device_code: 'private', user_code: 'CODE', verification_uri: 'https://microsoft.com/devicelogin', interval: 5 }) : jsonResponse({ error: outcome }, 400) });
  }
});

const batchResponse = request => {
  const source = JSON.parse(JSON.parse(request.body).messages[1].content);
  return { summary: `本批 ${source.emails.length} 封`, emails: source.emails.map(mail => ({ id: mail.id, category: '其他', summary: '摘要', urgency: 'gray', focus: false, evidence: '', reason: '未确认期限' })), tasks: source.emails.map(mail => ({ id: `task-${mail.id}`, title: '核对事项', dueAt: null, previousDueAt: null, sourceIds: [mail.id] })) };
};

async function waitForJob(api, identity) {
  const deadline = Date.now() + 8000;
  while (Date.now() < deadline) {
    const job = await (await api('/api/analysis/status', identity)).json();
    if (job.status !== 'running') return job;
    await new Promise(resolve => setTimeout(resolve, 20));
  }
  throw new Error('job did not finish');
}

test('batch planning preserves all 500 mails and adjacent conversations while limiting context', () => {
  const emails = Array.from({ length: 500 }, (_, index) => ({ ...mail, id: `mail-${index}`, body: '字'.repeat(20000), conversationId: `thread-${index % 20}` }));
  const batches = splitAnalysisInput(validateInput({ ...input, emails }));
  assert.equal(batches.flatMap(batch => batch.emails).length, 500);
  assert.ok(batches.every(batch => batch.emails.length <= 12 && JSON.stringify(batch.emails).length <= 28002));
  assert.throws(() => validateInput({ ...input, emails: [...emails, { ...mail, id: 'extra' }] }), /500/);
});

test('async analysis accepts more than 1.6MB, reports all batches and only releases complete result', async () => {
  let calls = 0;
  const emails = Array.from({ length: 35 }, (_, index) => ({ ...mail, id: `mail-${index}`, body: '字'.repeat(20000) }));
  assert.ok(Buffer.byteLength(JSON.stringify({ ...input, emails })) > 1_600_000);
  await withServer(async ({ api }) => {
    const started = await api('/api/analysis/start', { ...input, emails });
    assert.equal(started.status, 202);
    const identity = await started.json();
    assert.equal(identity.totalBatches, 35);
    assert.equal((await api('/api/analysis/status', { ...identity, jobSecret: 'wrong' })).status, 404);
    const completed = await waitForJob(api, identity);
    assert.equal(completed.status, 'completed');
    assert.equal(completed.completedBatches, 35);
    assert.equal(completed.processedCount, 35);
    assert.equal(completed.result.emails.length, 35);
    assert.equal(new Set(completed.result.tasks.map(task => task.id)).size, 35);
    assert.equal(calls, 35);
  }, { env: modelEnv, fetchImpl: async (url, options) => { calls++; return jsonResponse({ choices: [{ message: { content: JSON.stringify(batchResponse(options)) }, finish_reason: 'stop' }] }); } });
});

test('a failed later batch never exposes a partial analysis as success', async () => {
  let calls = 0;
  await withServer(async ({ api }) => {
    const identity = await (await api('/api/analysis/start', { ...input, emails: Array.from({ length: 13 }, (_, index) => ({ ...mail, id: String(index) })) })).json();
    const job = await waitForJob(api, identity);
    assert.equal(job.status, 'failed');
    assert.equal(job.completedBatches, 1);
    assert.equal(job.processedCount, 12);
    assert.equal(job.result, undefined);
    assert.equal(job.error.code, 'MODEL_REQUEST_FAILED');
    assert.equal(calls, 3);
  }, { env: modelEnv, fetchImpl: async (url, options) => ++calls >= 2 ? jsonResponse({ error: 'provider error' }, 500) : jsonResponse({ choices: [{ message: { content: JSON.stringify(batchResponse(options)) }, finish_reason: 'stop' }] }) });
});

test('50-mail analysis retries an interrupted batch and splits an incomplete response without replaying earlier batches', async () => {
  const emails = Array.from({ length: 50 }, (_, index) => ({ ...mail, id: String(index) }));
  const calls = [];
  await withServer(async ({ api }) => {
    const identity = await (await api('/api/analysis/start', { ...input, emails })).json();
    const recovering = await (await api('/api/analysis/status', identity)).json();
    assert.equal(recovering.recovery, 'retry');
    assert.equal(recovering.processedCount, 12);
    const job = await waitForJob(api, identity);
    assert.equal(job.status, 'completed');
    assert.equal(job.completedBatches, 5);
    assert.equal(job.processedCount, 50);
    assert.deepEqual(job.result.emails.map(email => email.id), emails.map(email => email.id));
    assert.deepEqual(calls, ['0:12', '12:12', '12:12', '24:12', '24:6', '30:6', '36:12', '48:2']);
  }, { env: modelEnv, fetchImpl: async (_url, options) => {
    const result = batchResponse(options);
    const batch = `${result.emails[0].id}:${result.emails.length}`;
    if (batch === '12:12' && !calls.includes(batch)) { calls.push(batch); throw new TypeError('fetch failed'); }
    calls.push(batch);
    return jsonResponse({ choices: [{ message: { content: JSON.stringify(result) }, finish_reason: batch === '24:12' ? 'length' : 'stop' }] });
  } });
});

test('analysis cancellation aborts the in-flight provider request', async () => {
  let aborted = false;
  await withServer(async ({ api }) => {
    const identity = await (await api('/api/analysis/start', input)).json();
    assert.equal((await api('/api/model/test', {})).status, 429);
    const result = await (await api('/api/analysis/cancel', identity)).json();
    assert.equal(result.status, 'cancelled');
    assert.equal(result.result, undefined);
    await new Promise(resolve => setTimeout(resolve, 5));
    assert.equal(aborted, true);
  }, { env: modelEnv, fetchImpl: (url, options) => new Promise((resolve, reject) => {
    options.signal.addEventListener('abort', () => { aborted = true; reject(new DOMException('aborted', 'AbortError')); }, { once: true });
  }) });
});

const inboxPath = '/v1.0/me/mailFolders/inbox/messages';
const inboxFolderId = 'actual-inbox-id';
const inboxDeltaPath = `/v1.0/me/mailFolders/${inboxFolderId}/messages/delta`;
const inboxNext = skip => `https://graph.microsoft.com${inboxDeltaPath}?$skip=${skip}`;
const inboxDelta = marker => `https://graph.microsoft.com${inboxDeltaPath}?$deltatoken=${marker}`;
const inboxMail = index => ({ id: `inbox-${index}`, subject: `历史邮件 ${index}`, from: { emailAddress: { name: '发件人', address: 'sender@example.test' } }, receivedDateTime: '2015-06-01T08:30:00Z', body: { contentType: 'text', content: '邮件正文' }, conversationId: `conversation-${index}` });

async function withInboxServer(fn, { pageImpl, detailImpl, now, identity = () => 'inbox-account', autoDelta = true } = {}) {
  const graphRequests = [];
  await withServer(async context => {
    const login = async () => {
      const start = await fetch(context.base + '/auth/start', { redirect: 'manual' });
      const state = new URL(start.headers.get('location')).searchParams.get('state');
      const cookie = start.headers.get('set-cookie').split(';')[0];
      const callback = await fetch(context.base + '/auth/callback?code=stub-code&state=' + state, { headers: { Cookie: cookie } });
      assert.equal(callback.status, 200);
    };
    await login();
    await fn({ ...context, login, graphRequests });
  }, {
    env: { CLIENT_ID: '12345678-1234-1234-1234-123456789012' }, ...(now ? { now } : {}),
    fetchImpl: async (url, options) => {
      if (String(url).endsWith('/token')) return jsonResponse({ access_token: 'stub-only-token', refresh_token: 'stub-only-refresh', expires_in: 7200 });
      if (new URL(url).pathname === '/v1.0/me') return jsonResponse({ id: identity(), displayName: identity() });
      if (new URL(url).pathname === '/v1.0/me/mailFolders/inbox') return jsonResponse({ id: inboxFolderId });
      assert.equal(new URL(url).origin, 'https://graph.microsoft.com');
      if (new URL(url).pathname.startsWith(`/v1.0/me/mailFolders/${inboxFolderId}/messages/`) && !new URL(url).pathname.endsWith('/delta')) {
        assert.equal(typeof detailImpl, 'function');
        return detailImpl(url, options);
      }
      assert.ok([inboxPath, inboxDeltaPath, `/v1.0/me/mailfolders('${inboxFolderId}')/messages/delta`].includes(new URL(url).pathname));
      assert.equal(options.headers.Authorization, 'Bearer stub-only-token');
      assert.match(options.headers.Prefer, /ImmutableId/);
      assert.match(options.headers.Prefer, /odata.maxpagesize=50/);
      graphRequests.push(String(url));
      const response = await pageImpl(url, options);
      if (autoDelta && new URL(url).pathname.endsWith('/delta') && response.ok) {
        const data = await response.json();
        if (!data['@odata.nextLink'] && !data['@odata.deltaLink']) data['@odata.deltaLink'] = inboxDelta('initial');
        return jsonResponse(data, response.status);
      }
      return response;
    }
  });
}

test('all-history inbox pagination reads beyond 500 without a date filter or other folders', async () => {
  const total = 625;
  await withInboxServer(async ({ api, base, graphRequests }) => {
    const capabilities = (await (await fetch(base + '/api/status')).json()).capabilities;
    assert.equal(capabilities.pagedInbox, true);
    assert.equal(capabilities.allHistory, true);
    assert.equal(capabilities.inboxDelta, true);
    const start = await (await api('/api/mail/read/start', { range: 'all' })).json();
    assert.equal(start.since, null);
    assert.equal(start.until, null);
    assert.equal(start.nextPage, 1);
    assert.equal(start.pageSize, 50);
    assert.equal(start.deltaSupported, true);
    assert.equal(graphRequests.length, 0);
    const identity = { syncId: start.syncId, syncSecret: start.syncSecret };
    assert.equal((await api('/api/mail/read/page', { ...identity, syncSecret: 'wrong' })).status, 404);
    let pageNumber = 1, totalRead = 0, done = false;
    const ids = new Set();
    while (!done) {
      const response = await api('/api/mail/read/page', { ...identity, pageNumber });
      assert.equal(response.status, 200);
      const page = await response.json();
      assert.equal(page.accountKey, start.accountKey);
      assert.equal(page.pageNumber, pageNumber);
      assert.equal(page.nextPage, pageNumber + 1);
      assert.equal(page.count, page.emails.length);
      for (const mail of page.emails) { assert.equal(mail.source, 'graph'); assert.equal(mail.receivedAtSource, 'graph'); ids.add(mail.id); }
      if (pageNumber === 1) {
        assert.equal(Array.from(page.emails[0].body).length, 20000);
        assert.equal(page.emails[0].body.endsWith('😀'), true);
        assert.equal(page.emails[0].bodyTruncated, true);
        assert.equal(page.emails[0].receivedAt, '2015-06-01T08:30:00Z');
      }
      totalRead += page.count;
      assert.equal(page.totalRead, totalRead);
      done = page.done; pageNumber = page.nextPage;
    }
    assert.equal(totalRead, total);
    assert.equal(ids.size, total);
    assert.equal(graphRequests.length, 13);
    assert.equal(graphRequests.every(url => !new URL(url).searchParams.has('$filter')), true);
    const finished = await (await api('/api/mail/read/page', { ...identity, pageNumber })).json();
    assert.equal(finished.done, true);
    assert.equal(finished.count, 0);
    assert.equal(finished.totalRead, total);
    assert.equal(graphRequests.length, 13);
  }, { pageImpl: async url => {
    const parsed = new URL(url), offset = Number(parsed.searchParams.get('$skip') || 0);
    if (!offset) { assert.equal(parsed.searchParams.get('$top'), '50'); assert.equal(parsed.searchParams.get('$orderby'), 'receivedDateTime desc'); }
    const value = Array.from({ length: Math.min(50, total - offset) }, (_, index) => inboxMail(offset + index));
    if (!offset) value[0].body.content = '😀'.repeat(20001);
    return jsonResponse({ value, ...(offset + 50 < total ? { '@odata.nextLink': inboxNext(offset + 50) } : {}) });
  } });
});

test('7-day inbox pagination keeps the exact time filter and retains missing received dates as unknown', async () => {
  const clock = Date.parse('2026-11-12T00:00:00Z');
  await withInboxServer(async ({ api, graphRequests }) => {
    assert.equal((await api('/api/mail/read/start', { range: 'sent' })).status, 400);
    const start = await (await api('/api/mail/read/start', { range: '7d' })).json();
    assert.equal(start.since, '2026-11-05T00:00:00.000Z');
    assert.equal(start.until, null);
    assert.equal(start.deltaSupported, false);
    const page = await (await api('/api/mail/read/page', { ...start, pageNumber: 1 })).json();
    assert.equal(page.done, true);
    assert.equal(page.emails[0].receivedAt, null);
    assert.equal(page.emails[0].receivedAtSource, 'missing');
    assert.equal(new URL(graphRequests[0]).searchParams.get('$filter'), 'receivedDateTime ge 2026-11-05T00:00:00.000Z');
    assert.equal((await api('/api/mail/read/changes', { ...start, pageNumber: page.nextPage })).status, 409);
  }, { now: () => clock, pageImpl: async () => jsonResponse({ value: [{ ...inboxMail(0), receivedDateTime: null }] }) });
});

test('explicit inbox page numbers replay lost responses; failed pages retry without skipping or double counting', async () => {
  let secondAttempts = 0;
  await withInboxServer(async ({ api, graphRequests }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    const first = await (await api('/api/mail/read/page', { ...session, pageNumber: 1 })).json();
    const replay = await (await api('/api/mail/read/page', { ...session, pageNumber: 1 })).json();
    assert.deepEqual(replay, first);
    assert.equal(graphRequests.length, 1);
    assert.equal((await api('/api/mail/read/page', { ...session, pageNumber: 3 })).status, 409);
    assert.equal((await api('/api/mail/read/page', { ...session, pageNumber: 2 })).status, 502);
    const second = await (await api('/api/mail/read/page', { ...session, pageNumber: 2 })).json();
    assert.equal(second.pageNumber, 2);
    assert.equal(second.done, true);
    assert.equal(second.totalRead, 3);
    assert.deepEqual(second.emails.map(mail => mail.id), ['inbox-0', 'inbox-1', 'inbox-2']);
    assert.equal(graphRequests[1], graphRequests[2]);
    assert.equal((await api('/api/mail/read/page', { ...session, pageNumber: 1 })).status, 409);
  }, { pageImpl: async url => {
    if (!new URL(url).searchParams.has('$skip')) return jsonResponse({ value: [inboxMail(0)], '@odata.nextLink': inboxNext(1) });
    if (++secondAttempts === 1) return jsonResponse({ error: 'temporary outage' }, 503);
    return jsonResponse({ value: [inboxMail(0), inboxMail(1), inboxMail(1), inboxMail(2)] });
  } });
});

test('inbox throttling honors Retry-After and retries the same page after the delay', async () => {
  let clock = Date.parse('2026-11-12T00:00:00Z'), calls = 0;
  await withInboxServer(async ({ api, graphRequests }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    const throttled = await api('/api/mail/read/page', { ...session, pageNumber: 1 });
    assert.equal(throttled.status, 429);
    assert.equal(throttled.headers.get('retry-after'), '12');
    const error = (await throttled.json()).error;
    assert.equal(error.retryAfter, 12);
    assert.match(error.message, /本页尚未推进/);
    clock += 5000;
    const waiting = await api('/api/mail/read/page', { ...session, pageNumber: 1 });
    assert.equal(waiting.status, 429);
    assert.equal((await waiting.json()).error.retryAfter, 7);
    assert.equal(calls, 1);
    clock += 7000;
    const page = await (await api('/api/mail/read/page', { ...session, pageNumber: 1 })).json();
    assert.equal(page.totalRead, 1);
    assert.equal(page.done, true);
    assert.equal(graphRequests[0], graphRequests[1]);
  }, { now: () => clock, pageImpl: async () => ++calls === 1 ? new Response('temporarily throttled', { status: 429, headers: { 'Retry-After': '12' } }) : jsonResponse({ value: [inboxMail(0)] }) });
});

test('cancel aborts an in-flight inbox page and concurrent page requests cannot advance twice', async () => {
  let entered, aborted = false;
  const ready = new Promise(resolve => { entered = resolve; });
  await withInboxServer(async ({ api, graphRequests }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    const pending = api('/api/mail/read/page', { ...session, pageNumber: 1 });
    await ready;
    const busy = await api('/api/mail/read/page', { ...session, pageNumber: 1 });
    assert.equal(busy.status, 409);
    assert.equal((await busy.json()).error.code, 'MAIL_READ_BUSY');
    assert.equal((await api('/api/mail/read/cancel', session)).status, 200);
    const stopped = await pending;
    assert.equal(stopped.status, 409);
    assert.equal((await stopped.json()).error.code, 'MAIL_READ_CANCELLED');
    assert.equal(aborted, true);
    assert.equal(graphRequests.length, 1);
    assert.equal((await api('/api/mail/read/page', { ...session, pageNumber: 1 })).status, 409);
  }, { pageImpl: (url, options) => new Promise((resolve, reject) => {
    options.signal.addEventListener('abort', () => { aborted = true; reject(new DOMException('aborted', 'AbortError')); }, { once: true });
    entered();
  }) });
});

test('account changes and the one-hour expiry invalidate inbox cursors before Graph requests', async () => {
  let clock = Date.parse('2026-11-12T00:00:00Z'), currentIdentity = 'account-a';
  await withInboxServer(async ({ api, login, graphRequests }) => {
    const oldSession = await (await api('/api/mail/read/start', { range: 'all' })).json();
    currentIdentity = 'account-b';
    await login();
    const changed = await api('/api/mail/read/page', { ...oldSession, pageNumber: 1 });
    assert.equal(changed.status, 409);
    assert.equal((await changed.json()).error.code, 'MAIL_ACCOUNT_CHANGED');
    const expiredSession = await (await api('/api/mail/read/start', { range: 'all' })).json();
    assert.notEqual(expiredSession.accountKey, oldSession.accountKey);
    clock += 60 * 60 * 1000;
    const expired = await api('/api/mail/read/page', { ...expiredSession, pageNumber: 1 });
    assert.equal(expired.status, 410);
    assert.equal((await expired.json()).error.code, 'MAIL_READ_EXPIRED');
    assert.equal(graphRequests.length, 0);
  }, { now: () => clock, identity: () => currentIdentity, pageImpl: async () => jsonResponse({ value: [] }) });
});

test('unsafe or repeating inbox next links do not save the page and can be retried', async () => {
  let attempts = 0;
  await withInboxServer(async ({ api, graphRequests }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    for (let index = 0; index < 3; index++) {
      const response = await api('/api/mail/read/page', { ...session, pageNumber: 1 });
      assert.equal(response.status, 502);
      assert.equal((await response.json()).error.code, 'MAIL_PAGING');
    }
    const page = await (await api('/api/mail/read/page', { ...session, pageNumber: 1 })).json();
    assert.equal(page.count, 1);
    assert.equal(page.totalRead, 1);
    assert.equal(page.done, true);
    assert.equal(new Set(graphRequests).size, 1);
  }, { pageImpl: async url => {
    const invalid = ['https://attacker.example/v1.0/me/messages', 'https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages', String(url)];
    const next = invalid[attempts++];
    return jsonResponse({ value: [inboxMail(0)], ...(next ? { '@odata.nextLink': next } : {}) });
  } });
});

test('inbox delta synchronizes updates, old-dated moved-in mail and removals with replayable page numbers', async () => {
  let requests = 0;
  await withInboxServer(async ({ api, graphRequests }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    assert.equal((await api('/api/mail/read/changes', { ...session, pageNumber: 1 })).status, 409);
    const initial = await (await api('/api/mail/read/page', { ...session, pageNumber: 1 })).json();
    assert.equal(initial.done, true);
    assert.equal(initial.deltaReady, true);
    assert.equal(initial.phase, 'initial');
    assert.equal(initial.totalRead, 2);
    const changes = await (await api('/api/mail/read/changes', { ...session, pageNumber: initial.nextPage })).json();
    assert.equal(changes.done, false);
    assert.equal(changes.phase, 'changes');
    assert.equal(changes.cycle, 1);
    assert.equal(changes.updatedCount, 2);
    assert.deepEqual(changes.removedIds, ['inbox-1']);
    assert.equal(changes.totalRead, 2);
    assert.equal(changes.emails[0].subject, '已更新的主题');
    assert.equal(changes.emails[1].receivedAt, '2015-06-01T08:30:00Z');
    const last = await (await api('/api/mail/read/changes', { ...session, pageNumber: changes.nextPage })).json();
    assert.equal(last.done, true);
    assert.equal(last.deltaReady, true);
    assert.equal(last.totalRead, 2);
    assert.equal(JSON.stringify(last).includes('$deltatoken'), false);
    const replay = await (await api('/api/mail/read/changes', { ...session, pageNumber: last.pageNumber })).json();
    assert.deepEqual(replay, last);
    assert.equal(requests, 3);
    const nextCycle = await (await api('/api/mail/read/changes', { ...session, pageNumber: last.nextPage })).json();
    assert.equal(nextCycle.done, true);
    assert.equal(nextCycle.updatedCount, 0);
    assert.equal(nextCycle.cycle, 2);
    assert.equal(nextCycle.nextPage, 5);
    assert.equal(graphRequests[1], inboxDelta('initial-complete'));
    assert.equal(graphRequests[3], inboxDelta('round-one-complete'));
  }, { autoDelta: false, pageImpl: async url => {
    requests++;
    if (requests === 1) return jsonResponse({ value: [inboxMail(0), inboxMail(1)], '@odata.deltaLink': inboxDelta('initial-complete') });
    if (requests === 2) return jsonResponse({ value: [{ ...inboxMail(0), subject: '已更新的主题' }, inboxMail(2), { id: 'inbox-1', '@removed': { reason: 'deleted' } }], '@odata.nextLink': `https://graph.microsoft.com/v1.0/me/mailfolders('${inboxFolderId}')/messages/delta?$skiptoken=round-one` });
    return jsonResponse({ value: [], '@odata.deltaLink': inboxDelta('round-one-complete') });
  } });
});

test('active delta polling renews the idle timeout and invalid Microsoft tokens require a full resync', async () => {
  let clock = Date.parse('2026-11-12T00:00:00Z'), requests = 0;
  await withInboxServer(async ({ api, base }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    const initial = await (await api('/api/mail/read/page', { ...session, pageNumber: 1 })).json();
    clock += 50 * 60 * 1000;
    const firstCheck = await api('/api/mail/read/changes', { ...session, pageNumber: initial.nextPage });
    assert.equal(firstCheck.status, 200);
    const first = await firstCheck.json();
    clock += 50 * 60 * 1000;
    const secondCheck = await api('/api/mail/read/changes', { ...session, pageNumber: first.nextPage });
    assert.equal(secondCheck.status, 200);
    const second = await secondCheck.json();
    const invalidated = await api('/api/mail/read/changes', { ...session, pageNumber: second.nextPage });
    assert.equal(invalidated.status, 410);
    assert.equal((await invalidated.json()).error.code, 'MAIL_SYNC_RESET_REQUIRED');
    assert.equal((await (await fetch(base + '/api/status')).json()).mail.connected, true);
  }, { now: () => clock, autoDelta: false, pageImpl: async () => ++requests === 4 ? jsonResponse({ error: { code: 'syncStateNotFound' } }, 410) : jsonResponse({ value: [], '@odata.deltaLink': inboxDelta(`state-${requests}`) }) });
});

test('partial delta updates fetch their full body within the same Inbox before publishing', async () => {
  let calls = 0, detailCalls = 0;
  await withInboxServer(async ({ api }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    const initial = await (await api('/api/mail/read/page', { ...session, pageNumber: 1 })).json();
    const changes = await (await api('/api/mail/read/changes', { ...session, pageNumber: initial.nextPage })).json();
    assert.equal(changes.done, true);
    assert.equal(changes.emails[0].body, '完整正文不会被部分 delta 覆盖为空');
    assert.equal(changes.emails[0].subject, '完整主题');
    assert.deepEqual(changes.removedIds, ['inbox-1']);
    assert.equal(changes.totalRead, 1);
    assert.equal(detailCalls, 2);
  }, { autoDelta: false, pageImpl: async () => ++calls === 1 ? jsonResponse({ value: [inboxMail(0), inboxMail(1)], '@odata.deltaLink': inboxDelta('a') }) : jsonResponse({ value: [{ id: 'inbox-0', isRead: true }, { id: 'inbox-1', isRead: true }], '@odata.deltaLink': inboxDelta('b') }), detailImpl: async url => {
    detailCalls++;
    if (new URL(url).pathname.endsWith('/inbox-1')) return jsonResponse({ error: 'already moved out' }, 404);
    return jsonResponse({ ...inboxMail(0), subject: '完整主题', body: { contentType: 'text', content: '完整正文不会被部分 delta 覆盖为空' } });
  } });
});

test('a delta round without its completion token does not publish or advance a page', async () => {
  let calls = 0;
  await withInboxServer(async ({ api, graphRequests }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    assert.equal((await api('/api/mail/read/page', { ...session, pageNumber: 1 })).status, 502);
    const page = await (await api('/api/mail/read/page', { ...session, pageNumber: 1 })).json();
    assert.equal(page.totalRead, 1);
    assert.equal(page.nextPage, 2);
    assert.equal(graphRequests[0], graphRequests[1]);
  }, { autoDelta: false, pageImpl: async () => jsonResponse({ value: [inboxMail(0)], ...(++calls === 2 ? { '@odata.deltaLink': inboxDelta('complete') } : {}) }) });
});

test('long historical model queues evict old completed jobs instead of stopping at ten groups', async () => {
  await withServer(async ({ api }) => {
    let oldest;
    for (let index = 0; index < 11; index++) {
      const response = await api('/api/analysis/start', input);
      assert.equal(response.status, 202);
      const job = await response.json();
      if (!oldest) oldest = job;
      assert.equal((await waitForJob(api, job)).status, 'completed');
    }
    assert.equal((await api('/api/analysis/status', oldest)).status, 404);
  }, { env: modelEnv, fetchImpl: async (url, options) => jsonResponse({ choices: [{ message: { content: JSON.stringify(batchResponse(options)) }, finish_reason: 'stop' }] }) });
});

test('a completed Graph response from a disconnected account is never published', async () => {
  let entered, release;
  const ready = new Promise(resolve => { entered = resolve; });
  await withInboxServer(async ({ api }) => {
    const session = await (await api('/api/mail/read/start', { range: 'all' })).json();
    const reading = api('/api/mail/read/page', { ...session, pageNumber: 1 });
    await ready;
    await api('/api/mail/disconnect', {});
    release(jsonResponse({ value: [inboxMail(0)], '@odata.deltaLink': inboxDelta('old-account') }));
    const response = await reading;
    assert.equal(response.status, 409);
    const data = await response.json();
    assert.equal(data.error.code, 'MAIL_ACCOUNT_CHANGED');
    assert.equal(data.emails, undefined);
  }, { autoDelta: false, pageImpl: () => new Promise(resolve => { release = resolve; entered(); }) });
});

test('custom inbox dates use an inclusive start and exclusive end throughout pagination beyond 500', async () => {
  const since = '2026-11-01T00:00:00+08:00', until = '2026-12-01T00:00:00+08:00';
  const startMs = Date.parse(since), endMs = Date.parse(until);
  const source = [
    { ...inboxMail('before'), receivedDateTime: new Date(startMs - 1).toISOString() },
    ...Array.from({ length: 600 }, (_, index) => ({ ...inboxMail(index), receivedDateTime: new Date(startMs + index * 60000).toISOString() })),
    { ...inboxMail('last'), receivedDateTime: new Date(endMs - 1).toISOString() },
    { ...inboxMail('end'), receivedDateTime: new Date(endMs).toISOString() },
    { ...inboxMail('after'), receivedDateTime: new Date(endMs + 1).toISOString() }
  ];
  const expected = source.filter(mail => Date.parse(mail.receivedDateTime) >= startMs && Date.parse(mail.receivedDateTime) < endMs);
  await withInboxServer(async ({ api, graphRequests }) => {
    const startResponse = await api('/api/mail/read/start', { range: 'custom', since, until });
    assert.equal(startResponse.status, 200);
    const session = await startResponse.json();
    assert.equal(session.range, 'custom');
    assert.equal(session.since, '2026-10-31T16:00:00.000Z');
    assert.equal(session.until, '2026-11-30T16:00:00.000Z');
    assert.equal(session.deltaSupported, false);
    let pageNumber = 1, done = false;
    const collected = [];
    while (!done) {
      const response = await api('/api/mail/read/page', { ...session, pageNumber });
      assert.equal(response.status, 200);
      const page = await response.json();
      assert.equal(page.range, 'custom');
      assert.equal(page.since, session.since);
      assert.equal(page.until, session.until);
      assert.equal(page.deltaReady, false);
      collected.push(...page.emails);
      assert.equal(page.totalRead, collected.length);
      done = page.done; pageNumber = page.nextPage;
    }
    assert.equal(collected.length, 601);
    assert.ok(collected.some(mail => mail.id === 'inbox-0'));
    assert.ok(collected.some(mail => mail.id === 'inbox-last'));
    assert.equal(collected.some(mail => ['inbox-before', 'inbox-end', 'inbox-after'].includes(mail.id)), false);
    assert.equal(graphRequests.length, 13);
    assert.equal((await api('/api/mail/read/changes', { ...session, pageNumber })).status, 409);
  }, { pageImpl: async url => {
    const parsed = new URL(url), offset = Number(parsed.searchParams.get('$skiptoken') || 0);
    if (!offset) {
      assert.equal(parsed.pathname, inboxPath);
      assert.equal(parsed.searchParams.get('$filter'), 'receivedDateTime ge 2026-10-31T16:00:00.000Z and receivedDateTime lt 2026-11-30T16:00:00.000Z');
      assert.equal(parsed.searchParams.get('$orderby'), 'receivedDateTime desc');
      assert.equal(parsed.searchParams.get('$top'), '50');
    }
    return jsonResponse({ value: expected.slice(offset, offset + 50), ...(offset + 50 < expected.length ? { '@odata.nextLink': `https://graph.microsoft.com${inboxPath}?$skiptoken=${offset + 50}` } : {}) });
  } });
});

test('custom inbox dates reject missing time zones, impossible dates and reversed or empty intervals', async () => {
  await withInboxServer(async ({ api, graphRequests }) => {
    const valid = { range: 'custom', since: '2026-11-01T00:00:00Z', until: '2026-11-02T00:00:00Z' };
    const invalid = [
      { ...valid, since: undefined }, { ...valid, until: null },
      { ...valid, since: '2026-11-01' }, { ...valid, since: '2026-11-01T00:00:00' },
      { ...valid, since: '2026-02-30T00:00:00Z' }, { ...valid, since: '2025-02-29T00:00:00Z' },
      { ...valid, until: '2026-13-01T00:00:00Z' }, { ...valid, until: '2026-11-00T00:00:00Z' },
      { ...valid, until: '2026-11-02T24:01:00Z' }, { ...valid, until: '2026-11-02T00:61:00Z' },
      { ...valid, until: '2026-11-02T00:00:61Z' }, { ...valid, until: '2026-11-02T00:00:00+24:00' },
      { ...valid, until: '2026-11-02T00:00:00+08:60' },
      { ...valid, until: valid.since }, { ...valid, until: '2026-10-31T23:59:59Z' },
      { ...valid, until: '2026-11-01T07:00:00+08:00' },
      { ...valid, since: '2026-11-01T00:00:00Z or 1 eq 1' }
    ];
    for (const input of invalid) {
      const response = await api('/api/mail/read/start', input);
      assert.equal(response.status, 400, JSON.stringify(input));
      assert.equal((await response.json()).error.code, 'INVALID_INPUT');
    }
    assert.equal(graphRequests.length, 0);
    const leap = await api('/api/mail/read/start', { range: 'custom', since: '2024-02-29T00:00Z', until: '2024-03-01T00:00Z' });
    assert.equal(leap.status, 200);
    const session = await leap.json();
    assert.equal(session.since, '2024-02-29T00:00:00.000Z');
    assert.equal(session.until, '2024-03-01T00:00:00.000Z');
  }, { pageImpl: async () => jsonResponse({ value: [] }) });
});
