import test from 'node:test';
import assert from 'node:assert/strict';
import { parseEml, parseMailFile, MAX_MAIL_FILE_BYTES } from '../public/mail-import.js';

const headers = ['From: "Alice" <alice@example.edu>', 'To: student@example.edu', 'Date: Thu, 12 Nov 2026 10:30:00 +0800', 'Subject: Course report', 'MIME-Version: 1.0'];
const message = (body = 'Please submit the report.', extra = []) => [...headers, ...extra, '', body].join('\r\n');
const base64 = text => Buffer.from(text, 'utf8').toString('base64');
const file = (name, value) => { const blob = new Blob([value]); return { name, size: blob.size, arrayBuffer: () => blob.arrayBuffer() }; };
const envelope = 'From alice@example.edu Thu Nov 12 10:30:00 2026\n';

test('RFC Message-ID survives import for mailbox matching and is distinct from an Outlook item ID',async()=>{
  const mail=await parseEml(message('sample',['Message-ID: <abc@school.example>']));
  assert.equal(mail.internetMessageId,'<abc@school.example>');
  assert.equal(mail.officeId,undefined);
  assert.equal((await parseEml(message('sample',['Message-ID: invalid']))).internetMessageId,undefined);
});

test('plain EML preserves supplied identity and absolute header date with stable content IDs', async () => {
  const raw = message('请明天提交。', ['Content-Type: text/plain; charset=utf-8']);
  const first = await parseEml(raw, 'one.eml'), second = await parseEml(new TextEncoder().encode(raw), 'renamed.eml');
  assert.match(first.id, /^import:[a-f0-9]{64}$/);
  assert.equal(first.id, second.id);
  assert.equal(first.id, (await parseEml(raw.replace(/\r\n/g, '\n'))).id);
  assert.notEqual(first.id, (await parseEml(raw.replace('请明天提交', '请下周提交'))).id);
  assert.equal(first.subject, 'Course report');
  assert.equal(first.sender, 'Alice');
  assert.equal(first.senderAddress, 'alice@example.edu');
  assert.equal(first.receivedAt, '2026-11-12T02:30:00.000Z');
  assert.equal(first.receivedAtSource, 'import-header');
  assert.equal(first.source, 'import');
  assert.equal(first.body, '请明天提交。');
});

test('folded adjacent RFC2047 words decode UTF-8 and GB18030 without artificial spaces', async () => {
  const raw = [
    `From: =?UTF-8?B?${base64('李老师')}?= <teacher@example.edu>`,
    `Subject: =?UTF-8?B?${base64('课程')}?=`,
    `\t=?GB18030?B?${Buffer.from([0xd6, 0xd0, 0xce, 0xc4]).toString('base64')}?=`,
    'Date: Thu, 12 Nov 2026 10:30:00 +0800', '', 'body'
  ].join('\r\n');
  const result = await parseEml(raw);
  assert.equal(result.sender, '李老师');
  assert.equal(result.subject, '课程中文');
  const q = await parseEml('From: sender@example.edu\nSubject: =?UTF-8?Q?Re=3A_Course_=E4=B8=AD=E6=96=87?=\n\nbody');
  assert.equal(q.subject, 'Re: Course 中文');
});

test('quoted-printable and base64 decode bodies including soft breaks and declared Chinese charsets', async () => {
  const quoted = await parseEml(message('=E4=BD=A0=E5=A5=BD=EF=BC=8C=\r\n=E4=B8=96=E7=95=8C', ['Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: quoted-printable']));
  assert.equal(quoted.body, '你好，世界');
  const encoded = await parseEml(message(base64('正文📅\n下一行'), ['Content-Type: text/plain; charset=utf-8', 'Content-Transfer-Encoding: base64']));
  assert.equal(encoded.body, '正文📅\n下一行');
  const gb = await parseEml(message(Buffer.from([0xd6, 0xd0, 0xce, 0xc4]).toString('base64'), ['Content-Type: text/plain; charset=GB18030', 'Content-Transfer-Encoding: base64']));
  assert.equal(gb.body, '中文');
});

test('multipart alternatives prefer plain text and ignore text attachments rather than creating extra tasks', async () => {
  const body = [
    '--outer', 'Content-Type: multipart/alternative; boundary="inner"', '',
    '--inner', 'Content-Type: text/html; charset=utf-8', '', '<p>HTML alternative should not win</p>',
    '--inner', 'Content-Type: text/plain; charset=utf-8', '', '请提交正文任务。', '--inner--',
    '--outer', 'Content-Type: text/plain; charset=utf-8; name="attachment.txt"', 'Content-Disposition: attachment; filename="attachment.txt"', '', '请不要从附件创建任务。',
    '--outer', 'Content-Type: image/png', 'Content-Transfer-Encoding: base64', '', 'not-a-valid-base64-image', '--outer--'
  ].join('\r\n');
  const result = await parseEml(message(body, ['Content-Type: multipart/mixed; boundary="outer"']));
  assert.equal(result.body, '请提交正文任务。');
  assert.ok(result.warnings.some(warning => /2 个附件/.test(warning)));
  assert.equal(result.warnings.some(warning => /Base64/.test(warning)), false);
});

test('HTML is converted as inert text with scripts, hidden content and resource attributes removed', async () => {
  const html = '<html><head><style>body{display:none}</style><script>globalThis.pwned=1</script></head><body><p>你好 &amp; 欢迎</p><img src="https://tracker.invalid/pixel" onerror="steal()"><a href="javascript:evil()">查看说明</a><iframe src="https://evil.invalid">hidden frame</iframe><svg><script>bad()</script><text>hidden vector</text></svg><!-- secret --><p>日期&#x1F4C5; &#20013;&#25991;</p></body></html>';
  const result = await parseEml(message(html, ['Content-Type: text/html; charset=utf-8']));
  assert.equal(result.body, '你好 & 欢迎\n查看说明\n日期📅 中文');
  assert.doesNotMatch(result.body, /pwned|steal|tracker|javascript|hidden|secret|<img/);
  assert.equal(globalThis.pwned, undefined);
});

test('unknown encodings remain explicit warnings instead of guessed mail content', async () => {
  const charset = await parseEml(message('raw text', ['Content-Type: text/plain; charset=x-unknown']));
  assert.equal(charset.body, '');
  assert.ok(charset.warnings.some(warning => /不支持字符集/.test(warning)));
  const transfer = await parseEml(message('encoded data', ['Content-Transfer-Encoding: x-unknown']));
  assert.equal(transfer.body, '');
  assert.ok(transfer.warnings.some(warning => /不支持正文传输编码/.test(warning)));
  const broken = await parseEml(message('not!base64', ['Content-Transfer-Encoding: base64']));
  assert.equal(broken.body, '');
  assert.ok(broken.warnings.some(warning => /Base64/.test(warning)));
});

test('missing or ambiguous dates and sender fields are never filled using file names or current time', async () => {
  const missing = await parseEml('Subject: Undated notice\r\n\r\nbody', 'fake-sender-2026.eml');
  assert.equal(missing.sender, '');
  assert.equal(missing.senderAddress, '');
  assert.equal(missing.receivedAt, null);
  for (const date of ['12 Nov 2026 10:30:00', '12 Nov 2026 10:30:00 CST', '31 Feb 2026 10:30:00 +0800']) {
    assert.equal((await parseEml(`From: user@example.edu\nDate: ${date}\n\nbody`)).receivedAt, null);
  }
  const multiple = await parseEml('From: Alice <a@example.edu>, Bob <b@example.edu>\nSubject: many senders\n\nbody');
  assert.equal(multiple.senderAddress, '');
  assert.ok(multiple.warnings.some(warning => /无法唯一确认/.test(warning)));
});

test('body truncation counts Unicode code points and reports the retained limit', async () => {
  const result = await parseEml(message('📅'.repeat(20001), ['Content-Type: text/plain; charset=utf-8']));
  assert.equal(Array.from(result.body).length, 20000);
  assert.equal(result.body, '📅'.repeat(20000));
  assert.equal(result.bodyTruncated, true);
  assert.ok(result.warnings.some(warning => /20,000/.test(warning)));
});

test('MBOX imports multiple messages, unescapes From quoting and leaves ordinary body From lines intact', async () => {
  const first = message('First message\nFrom ordinary prose is not a separator\n>From quoted line\n>>From nested quote').replace(/\r\n/g, '\n');
  const second = message('Second message').replace('Course report', 'Other report').replace(/\r\n/g, '\n');
  const progress = [];
  const result = await parseMailFile(file('history.mbox', envelope + first + '\n\n' + envelope + second + '\n'), { onProgress: value => progress.push(value) });
  assert.equal(result.emails.length, 2);
  assert.equal(result.emails[0].body, 'First message\nFrom ordinary prose is not a separator\nFrom quoted line\n>From nested quote');
  assert.equal(result.emails[1].subject, 'Other report');
  assert.deepEqual(progress.map(value => [value.processed, value.total]), [[0, 2], [1, 2], [2, 2]]);
});

test('MBOX envelope-shaped body prose without mail headers does not split a message', async () => {
  const prose = 'Meeting notes\nFrom visitor@example.edu Thu Nov 12 10:30:00 2026\nThis is prose, not headers.\nEnd.';
  const result = await parseMailFile(file('history.mbox', envelope + message(prose).replace(/\r\n/g, '\n') + '\n'));
  assert.equal(result.emails.length, 1);
  assert.equal(result.emails[0].body, prose);
  assert.ok(result.warnings.some(warning => /无法确认|未将其拆分/.test(warning)));
});

test('MBOX Content-Length prevents a complete embedded email example from becoming a new message', async () => {
  const embedded = 'Example begins\n' + envelope + message('embedded example').replace(/\r\n/g, '\n') + '\nExample ends\n';
  const first = message(embedded, [`Content-Length: ${Buffer.byteLength(embedded)}`]).replace(/\r\n/g, '\n');
  const second = message('Actual second message').replace(/\r\n/g, '\n');
  const result = await parseMailFile(file('length.mbox', envelope + first + '\n' + envelope + second + '\n'));
  assert.equal(result.emails.length, 2);
  assert.ok(result.emails[0].body.includes('embedded example'));
  assert.equal(result.emails[1].body, 'Actual second message');
});

test('repeated messages in an archive deduplicate with stable IDs and EML file parsing aggregates warnings', async () => {
  const raw = message('Repeated message').replace(/\r\n/g, '\n');
  const archive = await parseMailFile(file('repeated.mbox', envelope + raw + '\n\n' + envelope + raw + '\n'));
  const standalone = await parseMailFile(file('one.eml', raw));
  assert.equal(archive.emails.length, 1);
  assert.equal(archive.emails[0].id, standalone.emails[0].id);
  assert.ok(archive.warnings.some(warning => /重复/.test(warning)));
  const warnings = await parseMailFile(file('unknown.eml', 'Subject: No dates\n\nbody'));
  assert.ok(warnings.warnings.some(warning => /日期/.test(warning)));
});

test('empty, invalid and oversized files fail clearly before data is invented or oversized input read', async () => {
  await assert.rejects(parseEml(''), /为空/);
  await assert.rejects(parseEml('this is not mail'), /邮件头/);
  await assert.rejects(parseMailFile(file('empty.eml', '')), /空文件/);
  await assert.rejects(parseMailFile(file('invalid.mbox', message())), /MBOX/);
  let read = false;
  await assert.rejects(parseMailFile({ name: 'huge.mbox', size: MAX_MAIL_FILE_BYTES + 1, arrayBuffer() { read = true; } }), /50 MiB/);
  assert.equal(read, false);
});
