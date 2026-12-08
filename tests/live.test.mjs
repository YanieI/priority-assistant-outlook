import test from 'node:test';
import assert from 'node:assert/strict';
import { analyzeLocally, extractDeadline, evaluateUrgency, taskTiming, taskDateLabel, zonedInstant } from '../public/live.js';
import { createState, mergeAnalysis } from '../public/core.js';

test('an optional reply cannot suppress a separate required submission in Chinese or English',()=>{
  const run=body=>analyzeLocally([{id:'sample',subject:'课程通知',body,receivedAt:'2026-11-27T01:00:00Z'}],{}, {timeZone:'Asia/Shanghai'}).tasks;
  for(const body of ['无需回复，但请于11月28日17:00前提交实验报告。','请于11月28日17:00前提交实验报告，无需回复。','No action required on the invitation. Please submit the lab report by November 28 at 5 PM.']){
    const tasks=run(body);
    assert.equal(tasks.length,1);assert.equal(tasks[0].dueAt,'2026-11-28T09:00:00.000Z');
    assert.ok(body.includes(tasks[0].actionEvidence));assert.doesNotMatch(tasks[0].actionEvidence,/无需回复|no action/i);
  }
  assert.equal(run('自愿参加，感兴趣的同学请提交。').length,0);
  assert.equal(run('Please do not submit the report.').length,0);
  assert.equal(run('选课学生须提交实验报告。课程助教须发布评分细则。').length,2);
});

const receivedAt = '2026-11-12T10:00:00+08:00';
const email = (body, fields = {}) => ({ id: 'real-1', subject: '研究材料提交安排', sender: '导师', body, receivedAt, ...fields });
const options = { timeZone: 'Asia/Shanghai' };

test('relative wording stays anchored to reception even when reopened weeks later', () => {
  const mail = email('请在明天下午三点半前提交研究材料。');
  const early = analyzeLocally([mail], {}, { ...options, now: '2026-11-12T12:00:00+08:00' });
  const late = analyzeLocally([mail], {}, { ...options, now: '2026-12-12T12:00:00+08:00' });
  assert.equal(early.tasks[0].dueAt, '2026-11-13T07:30:00.000Z');
  assert.equal(late.tasks[0].dueAt, early.tasks[0].dueAt);
  assert.equal(late.emails[0].urgency, 'red');
  assert.equal(evaluateUrgency(late.emails[0], late.tasks, { ...options, now: '2026-12-12T12:00:00+08:00' }).overdue, true);
});

test('relative dates and midnight use the selected timezone, not the execution host', () => {
  const mail = email('请今天晚上九点前回复确认。', { receivedAt: '2026-11-12T00:30:00Z' });
  const result = analyzeLocally([mail], {}, { timeZone: 'America/Los_Angeles', now: mail.receivedAt });
  assert.equal(result.tasks[0].dueAt, '2026-11-12T05:00:00.000Z');
  assert.equal(taskTiming(result.tasks[0], { timeZone: 'America/Los_Angeles', now: '2026-11-12T04:00:00Z' }).relativeDay, 0);
  assert.equal(taskTiming(result.tasks[0], { timeZone: 'Asia/Shanghai', now: '2026-11-11T15:59:59Z' }).relativeDay, 1);
});

test('date-only deadlines cross midnight without inventing an end-of-day time', () => {
  const task = { dateOnly: '2026-11-12', dueAt: null, status: 'pending' };
  const before = taskTiming(task, { ...options, now: '2026-11-12T23:59:59+08:00' });
  const after = taskTiming(task, { ...options, now: '2026-11-13T00:00:00+08:00' });
  assert.equal(before.code, 'gray');
  assert.equal(before.overdue, false);
  assert.equal(before.relativeDay, 0);
  assert.equal(after.code, 'red');
  assert.equal(after.overdue, true);
  assert.equal(after.relativeDay, -1);
  assert.equal(task.dueAt, null);
  assert.match(taskDateLabel(task, { ...options, now: '2026-11-13T00:00:00+08:00' }), /时间待确认.*已逾期/);
});

test('explicit dates, year boundary and calendar validity are handled conservatively', () => {
  const base = { receivedAt: '2026-12-30T10:00:00+08:00', ...options };
  assert.equal(extractDeadline('请于1月2日 17:00前提交。', base).dueAt, '2027-01-02T09:00:00.000Z');
  assert.equal(extractDeadline('请于明天17:00前提交。', { ...base, receivedAt: '2026-12-31T10:00:00+08:00' }).dueAt, '2027-01-01T09:00:00.000Z');
  assert.equal(extractDeadline('请于2028年2月29日提交。', base).dateOnly, '2028-02-29');
  assert.equal(extractDeadline('请于2027年2月29日提交。', base).dateOnly, null);
  assert.equal(extractDeadline('请于2026-11-14 09:15前提交。', base).dueAt, '2026-11-14T01:15:00.000Z');
});

test('weekdays are anchored to the received week', () => {
  assert.equal(extractDeadline('请本周五下午五点前提交。', { receivedAt, ...options }).dueAt, '2026-11-13T09:00:00.000Z');
  assert.equal(extractDeadline('请下周一提交。', { receivedAt, ...options }).dateOnly, '2026-11-16');
});

test('missing dates and ambiguous multiple dates remain unknown', () => {
  assert.equal(extractDeadline('请在17:00前提交。', { receivedAt, ...options }).dueAt, null);
  assert.equal(extractDeadline('请尽快提交，具体日期另行通知。', { receivedAt, ...options }).dateOnly, null);
  assert.equal(extractDeadline('11月14日答辩，11月16日提交。', { receivedAt, ...options }).ambiguous, true);
  const range = extractDeadline('请11月14日 09:00至17:00参加会议。', { receivedAt, ...options });
  assert.equal(range.dueAt, null);
  assert.equal(range.dateOnly, '2026-11-14');
});

test('explicit rescheduling retains the original timestamp and uses the new one', () => {
  const result = extractDeadline('今天的组会从原定10:00提前至09:00，请准备汇报。', { receivedAt, ...options });
  assert.equal(result.dueAt, '2026-11-12T01:00:00.000Z');
  assert.equal(result.previousDueAt, '2026-11-12T02:00:00.000Z');
});

test('DST gaps and repeated wall times require confirmation', () => {
  assert.equal(zonedInstant({ year: 2026, month: 3, day: 8, hour: 2, minute: 30 }, 'America/New_York'), null);
  assert.equal(zonedInstant({ year: 2026, month: 11, day: 1, hour: 1, minute: 30 }, 'America/New_York'), null);
  assert.equal(zonedInstant({ year: 2026, month: 11, day: 1, hour: 3, minute: 30 }, 'America/New_York'), '2026-11-01T08:30:00.000Z');
});

test('completion removes urgency without changing the original deadline', () => {
  const task = { id: 'task-1', sourceIds: ['real-1'], dueAt: '2026-11-12T01:00:00Z', status: 'done' };
  const now = '2026-11-20T10:00:00Z';
  assert.equal(taskTiming(task, { now }).overdue, false);
  assert.equal(evaluateUrgency({ id: 'real-1' }, [task], { now }).code, 'green');
  assert.equal(task.dueAt, '2026-11-12T01:00:00Z');
});
test('ignored tasks no longer raise urgency, while other pending tasks still do', () => {
  const ignored = { id: 'task-1', sourceIds: ['real-1'], dueAt: '2026-11-12T01:00:00Z', status: 'ignored' };
  const now = '2026-11-20T10:00:00Z';
  assert.equal(taskTiming(ignored, { now }).label, '已忽略');
  assert.equal(taskTiming(ignored, { now }).overdue, false);
  assert.equal(evaluateUrgency({ id: 'real-1' }, [ignored], { now }).label, '已忽略');
  assert.equal(evaluateUrgency({ id: 'real-1' }, [ignored, { ...ignored, id: 'other', status: 'pending' }], { now }).code, 'red');
});

test('personal reminders do not become claimed source deadlines', () => {
  const task = { dueAt: null, dateOnly: null, reminderAt: '2026-11-12T09:00:00+08:00' };
  assert.equal(taskTiming(task, { ...options, now: '2026-12-01T10:00:00Z' }).code, 'gray');
  assert.match(taskDateLabel(task, options), /^个人提醒/);
});

test('model urgency without a grounded task does not become a perpetual red or false green', () => {
  assert.equal(evaluateUrgency({ id: 'real-1', analysisProvider: 'model', urgency: 'red' }, []).code, 'gray');
  assert.equal(evaluateUrgency({ id: 'real-1', analysisProvider: 'model', urgency: 'gray' }, []).code, 'gray');
  assert.equal(evaluateUrgency({ id: 'real-1', analysisProvider: 'model', urgency: 'green' }, []).code, 'green');
});

test('local analysis labels provenance, cites original text and preserves unknown-date tasks', () => {
  const mail = email('同学你好：\n请准备研究材料初稿，具体日期另行通知。\n导师');
  const result = analyzeLocally([mail], {}, { ...options, now: receivedAt });
  assert.equal(result.analysisProvider, 'local');
  assert.match(result.summary, /不是模型分析/);
  assert.match(result.emails[0].reason, /不是 AI/);
  assert.equal(result.emails[0].urgency, 'gray');
  assert.equal(mail.body.includes(result.emails[0].evidence), true);
  assert.equal(result.tasks.length, 1);
  assert.equal(result.tasks[0].needsConfirmation, true);
  assert.equal(result.tasks[0].dueAt, null);
  assert.equal(result.tasks[0].dateOnly, null);
  const state = mergeAnalysis(createState(), result, [mail]);
  assert.equal(state.emails.length, 1);
  assert.equal(state.tasks[0].analysisProvider, 'local');
  assert.equal(state.lastSyncAt, new Date(receivedAt).toISOString());
});

test('optional announcements do not create mandatory tasks or fabricated evidence', () => {
  const mail = email('学院11月16日举办开放日，欢迎感兴趣的同学参加。仅供参考，无需回复。', { subject: '学院开放日预告' });
  const result = analyzeLocally([mail], {}, { ...options, now: receivedAt });
  assert.equal(result.tasks.length, 0);
  assert.equal(result.emails.length, 1);
  assert.equal(result.emails[0].category, '学院活动');
  assert.equal(result.emails[0].evidence, '');
  assert.equal(result.emails[0].urgency, 'green');
});

test('account activity is not classified as a campus activity', () => {
  const mail = email('如果不是你本人，请查看帐户活动。Review account activity.', { subject: '检测到 Microsoft 帐户的新登录' });
  const result = analyzeLocally([mail], {roles:['活动']}, { ...options, now: receivedAt });
  assert.equal(result.emails[0].category, '其他');
  assert.equal(result.emails[0].focus, false);
});
test('generic offers and conference building names do not imply jobs or academic conferences', () => {
  const messages = [
    email('The library offers trial access to online databases. We offer access until November. No action required.', { id: 'library', subject: 'Library database trial' }),
    email('The shuttle bus will stop at the Conference Complex entrance. No action required.', { id: 'transport', subject: 'Campus transport notice' }),
    email('Please confirm acceptance of your job offer.', { id: 'job', subject: 'Job offer letter' }),
    email('Call for papers for the scientific conference. Participation is optional.', { id: 'conference', subject: 'Research conference CFP' })
  ];
  const result = analyzeLocally(messages, {}, { ...options, now: receivedAt });
  assert.equal(result.emails.find(mail => mail.id === 'library').category, '其他');
  assert.equal(result.emails.find(mail => mail.id === 'transport').category, '其他');
  assert.equal(result.emails.find(mail => mail.id === 'job').category, '求职');
  assert.equal(result.emails.find(mail => mail.id === 'conference').category, '学术会议');
  assert.equal(result.emails.every(mail => mail.analysisProvider === 'local'), true);
});

test('an unrelated project date is not silently assigned as an unknown task deadline', () => {
  const mail = email('项目于11月15日启动。请准备研究材料，具体提交时间另行通知。');
  const result = analyzeLocally([mail], {}, { ...options, now: receivedAt });
  assert.equal(result.tasks.length, 1);
  assert.equal(result.tasks[0].dueAt, null);
  assert.equal(result.tasks[0].dateOnly, null);
  const explicit = analyzeLocally([email('请准备并提交研究材料。提交时间为11月15日下午五点。')], {}, { ...options, now: receivedAt });
  assert.equal(explicit.tasks[0].dueAt, '2026-11-15T09:00:00.000Z');
});

test('re-analysis is stable across clocks and preserves completion plus human confirmation', () => {
  const mail = email('请11月14日提交研究材料。');
  const first = analyzeLocally([mail], {}, { ...options, now: receivedAt });
  const before = mergeAnalysis(createState(), first, [mail]);
  before.tasks[0].status = 'done';
  before.tasks[0].needsConfirmation = false;
  const later = analyzeLocally([mail], {}, { ...options, now: '2026-12-12T10:00:00Z' });
  const after = mergeAnalysis(before, later, [mail]);
  assert.equal(after.tasks.length, 1);
  assert.equal(after.tasks[0].id, before.tasks[0].id);
  assert.equal(after.tasks[0].dateOnly, '2026-11-14');
  assert.equal(after.tasks[0].status, 'done');
  assert.equal(after.tasks[0].needsConfirmation, false);
});
test('changing the display timezone does not reinterpret an already parsed mail deadline', () => {
  const mail = email('请明天下午五点提交研究材料。');
  const before = mergeAnalysis(createState(), analyzeLocally([mail], {}, { ...options, now: receivedAt }), [mail]);
  assert.equal(before.emails[0].analysisTimeZone, 'Asia/Shanghai');
  const after = mergeAnalysis(before, analyzeLocally(before.emails, {}, { now: receivedAt, timeZone: 'America/Los_Angeles' }), before.emails);
  assert.equal(after.tasks[0].dueAt, before.tasks[0].dueAt);
  assert.equal(after.emails[0].analysisTimeZone, 'Asia/Shanghai');
  const newMail = email(mail.body, { id: 'new-real-mail' });
  assert.notEqual(analyzeLocally([newMail], {}, { now: receivedAt, timeZone: 'America/Los_Angeles' }).tasks[0].dueAt, before.tasks[0].dueAt);
});
