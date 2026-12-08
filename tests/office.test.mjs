import test from 'node:test';
import assert from 'node:assert/strict';
import { readCurrentMail, accountIdentity, displayOutlookMessage, matchesOriginal, outlookMessageLink } from '../public/office.js';

test('only specific Outlook message links can be bound; extra query parameters are discarded', () => {
  const direct='https://outlook.cloud.microsoft/mail/inbox/id/AAQk1234%2F9876%3D';
  assert.equal(outlookMessageLink(direct+'?culture=zh-cn'),direct);
  const graph='https://outlook.office365.com/owa/?ItemID=AAMk123456789%2B&exvsurl=1&viewmodel=ReadMessageItem';
  assert.equal(outlookMessageLink(graph),graph);
  for (const invalid of ['https://outlook.cloud.microsoft/mail/','https://outlook.office.com/mail/search?q=test',direct.replace('https:','http:'),direct.replace('cloud.microsoft','office.com.example.org'),direct.replace('https://','https://login@')]) assert.equal(outlookMessageLink(invalid),'');
});

test('legacy mail match requires sender, subject, close time and body; contradictory Message-IDs prevent a match', () => {
  const sample={subject:'Review',senderAddress:'team@example.edu',receivedAt:'2026-11-25T08:00:00Z',body:'A substantive message.'};
  assert.equal(matchesOriginal(sample,{...sample,receivedAt:'2026-11-25T08:00:12Z'}),true);
  for(const change of [{receivedAt:null},{senderAddress:'other@example.edu'},{body:'Another message.'},{subject:'Fwd: Review'}])assert.equal(matchesOriginal(sample,{...sample,...change}),false);
  assert.equal(matchesOriginal({...sample,internetMessageId:'<a@x>'},{...sample,internetMessageId:'<b@x>'}),false);
});

test('native original uses Outlook display API and exposes its failure to the lookup fallback',async()=>{
  let opened;
  const ctx={requirements:{isSetSupported:()=>true},mailbox:{displayMessageFormAsync:(id,cb)=>{opened=id;cb({status:'succeeded'});}}};
  await displayOutlookMessage({context:ctx},'test-item');
  assert.equal(opened,'test-item');
  ctx.mailbox.displayMessageFormAsync=(_,cb)=>cb({status:'failed'});
  await assert.rejects(displayOutlookMessage({context:ctx},'test-item'),/未能打开/);
  ctx.requirements.isSetSupported=()=>false;
  ctx.mailbox.displayMessageForm=id=>{opened=id;};
  await displayOutlookMessage({context:ctx},'legacy-item');
  assert.equal(opened,'legacy-item');
});

test('native original opening times out when the host never answers',async()=>{
  const Office={context:{requirements:{isSetSupported:()=>true},mailbox:{displayMessageFormAsync(){}}}};
  await assert.rejects(displayOutlookMessage(Office,'item',{timeoutMs:5}),/超时/);
});

function host({ body = '请明天提交报告。', item = {}, response, delayed = false } = {}) {
  let callback;
  const Office = { CoercionType: { Text: 'text' }, AsyncResultStatus: { Succeeded: 'succeeded' }, MailboxEnums: { ItemType: { Message: 'message', Appointment: 'appointment' } }, context: { mailbox: {
    userProfile: { emailAddress: ' STUDENT@Example.edu ' },
    item: { itemType: 'message', itemId: 'office-item-1', subject: '报告', from: { displayName: '课程助教', emailAddress: 'ta@example.edu' }, dateTimeCreated: new Date('2026-11-12T08:00:00+08:00'), body: { getAsync(type, cb) {
      assert.equal(type, 'text'); callback = cb;
      if (!delayed) cb(response || { status: 'succeeded', value: body });
    } }, ...item }
  } } };
  return { Office, finish: result => callback(result || { status: 'succeeded', value: body }) };
}

test('Office reads return plain text, stable identifiers and the actual available timestamp', async () => {
  const { Office } = host();
  assert.equal(accountIdentity(Office), 'student@example.edu');
  const result = await readCurrentMail(Office);
  assert.equal(result.id, 'office:office-item-1');
  assert.equal(result.officeId, 'office-item-1');
  assert.equal(result.subject, '报告');
  assert.equal(result.senderAddress, 'ta@example.edu');
  assert.equal(result.sender, '课程助教');
  assert.equal(result.body, '请明天提交报告。');
  assert.equal(result.bodyTruncated, false);
  assert.equal(result.receivedAt, '2026-11-12T00:00:00.000Z');
  assert.equal(result.receivedAtSource, 'office-created');
});

test('missing item dates stay missing instead of being fabricated from now', async () => {
  const result = await readCurrentMail(host({ item: { dateTimeCreated: null } }).Office);
  assert.equal(result.receivedAt, null);
  assert.equal(result.receivedAtSource, 'unknown');
});

test('long Unicode bodies are capped at 20000 characters without breaking emoji', async () => {
  const result = await readCurrentMail(host({ body: '📅'.repeat(20_001) }).Office);
  assert.equal(Array.from(result.body).length, 20_000);
  assert.equal(result.bodyTruncated, true);
  assert.doesNotMatch(result.body, /\uFFFD/);
});

test('appointments, compose objects, missing hosts and unknown accounts are rejected', async () => {
  await assert.rejects(readCurrentMail(undefined), /阅读窗口/);
  await assert.rejects(readCurrentMail(host({ item: { itemType: 'appointment' } }).Office), /阅读窗口/);
  await assert.rejects(readCurrentMail(host({ item: { subject: { getAsync() {} } } }).Office), /阅读窗口/);
  await assert.rejects(readCurrentMail(host({ item: { itemId: null } }).Office), /阅读窗口/);
  const { Office } = host(); Office.context.mailbox.userProfile.emailAddress = '';
  assert.equal(accountIdentity(Office), null);
  await assert.rejects(readCurrentMail(Office), /无法识别/);
});

test('a late callback cannot import the body after switching messages or accounts', async () => {
  const changed = host({ delayed: true });
  const pending = readCurrentMail(changed.Office);
  changed.Office.context.mailbox.item = { ...changed.Office.context.mailbox.item, itemId: 'office-item-2' };
  changed.finish();
  await assert.rejects(pending, /已切换邮件或邮箱/);
  const account = host({ delayed: true });
  const reading = readCurrentMail(account.Office);
  account.Office.context.mailbox.userProfile.emailAddress = 'other@example.edu';
  account.finish();
  await assert.rejects(reading, /已切换邮件或邮箱/);
});

test('metadata is captured before body callbacks and host failures are surfaced', async () => {
  const captured = host({ delayed: true });
  const pending = readCurrentMail(captured.Office);
  captured.Office.context.mailbox.item.subject = '后续变更';
  captured.finish();
  assert.equal((await pending).subject, '报告');
  await assert.rejects(readCurrentMail(host({ response: { status: 'failed', error: { message: '读取权限不足' } } }).Office), /权限不足/);
  await assert.rejects(readCurrentMail(host({ response: { status: 'succeeded', value: { html: 'wrong type' } } }).Office), /无法识别/);
  await assert.rejects(readCurrentMail(host({ item: { body: { getAsync() { throw new Error('宿主异常'); } } } }).Office), /宿主异常/);
});
test('a host that never calls back times out instead of leaving the UI busy forever', async () => {
  const stalled = host({ delayed: true });
  await assert.rejects(readCurrentMail(stalled.Office, { timeoutMs: 5 }), /读取超时/);
  stalled.finish();
});
