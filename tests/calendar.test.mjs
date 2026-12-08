import test from 'node:test';
import assert from 'node:assert/strict';
import { taskToIcs } from '../public/calendar.js';

const task = (fields = {}) => ({ id: 'a-real-task', title: '提交研究材料', status: 'pending', needsConfirmation: false, dueAt: '2026-11-14T17:00:00+08:00', sourceIds: ['email-1'], ...fields });
const options = { now: '2026-11-12T12:34:56+08:00', timeZone: 'Asia/Shanghai' };
const unfold = value => value.replace(/\r\n[ \t]/g, '');
const uid = value => unfold(value).split('\r\n').find(line => line.startsWith('UID:'));

test('a confirmed precise deadline exports UTC with an explicit default duration', () => {
  const result = unfold(taskToIcs(task(), options));
  assert.match(result, /DTSTAMP:20261112T043456Z\r\n/);
  assert.match(result, /DTSTART:20261114T090000Z\r\nDTEND:20261114T093000Z/);
  assert.match(result, /30 分钟/);
  assert.match(result, /^BEGIN:VCALENDAR\r\nVERSION:2.0/);
  assert.match(result, /END:VEVENT\r\nEND:VCALENDAR\r\n$/);
  assert.doesNotMatch(result, /METHOD:REQUEST|ATTENDEE|ORGANIZER/);
});

test('a date-only task stays all-day with exclusive next-day end across year boundary', () => {
  const result = unfold(taskToIcs(task({ dueAt: null, dateOnly: '2026-12-31' }), options));
  assert.match(result, /DTSTART;VALUE=DATE:20261231\r\nDTEND;VALUE=DATE:20270101/);
  assert.doesNotMatch(result, /DTSTART:\d+T/);
  assert.match(result, /没有指定时刻/);
});

test('UID remains stable when the title and deadline are edited, and differs for distinct tasks', () => {
  const first = taskToIcs(task(), options);
  const updated = taskToIcs(task({ title: '人工更名', dueAt: '2026-11-16T08:00:00Z' }), { ...options, now: '2026-11-13T10:00:00Z' });
  assert.equal(uid(first), uid(updated));
  assert.notEqual(uid(first), uid(taskToIcs(task({ id: 'another-task' }), options)));
});

test('text properties cannot inject calendar fields and escape RFC text delimiters', () => {
  const title = '提交,附件;路径\\文件\r\nBEGIN:VEVENT\nATTENDEE:evil@example.com';
  const result = unfold(taskToIcs(task({ title }), options));
  assert.match(result, /SUMMARY:提交\\,附件\\;路径\\\\文件\\nBEGIN:VEVENT\\nATTENDEE:evil@example.com/);
  assert.equal(result.split('\r\n').filter(line => line === 'BEGIN:VEVENT').length, 1);
  assert.equal(result.split('\r\n').filter(line => line.startsWith('ATTENDEE:')).length, 0);
});

test('folding respects 75 UTF-8 octets and preserves Chinese and emoji characters', () => {
  const title = '课题组进展提交📅'.repeat(40);
  const result = taskToIcs(task({ title }), options);
  for (const line of result.split('\r\n')) assert.ok(Buffer.byteLength(line, 'utf8') <= 75);
  assert.match(result, /\r\n /);
  assert.ok(unfold(result).includes(`SUMMARY:${title}\r\n`));
  assert.doesNotMatch(result, /\uFFFD/);
  assert.equal(result.replace(/\r\n/g, '').includes('\n'), false);
});

test('only an explicit earlier reminder becomes an absolute UTC display alarm', () => {
  const result = unfold(taskToIcs(task({ reminderAt: '2026-11-14T16:45:00+08:00' }), options));
  assert.match(result, /BEGIN:VALARM\r\nACTION:DISPLAY\r\nTRIGGER;VALUE=DATE-TIME:20261114T084500Z/);
  assert.doesNotMatch(taskToIcs(task(), options), /VALARM/);
  assert.throws(() => taskToIcs(task({ reminderAt: '2026-11-14T17:01:00+08:00' }), options), /早于事项/);
  const allDay = taskToIcs(task({ dueAt: null, dateOnly: '2026-11-14', reminderAt: '2026-11-13T21:00:00+08:00' }), options);
  assert.match(unfold(allDay), /TRIGGER;VALUE=DATE-TIME:20261113T130000Z/);
});

test('unknown dates, unconfirmed tasks and invalid date precision are rejected', () => {
  assert.throws(() => taskToIcs(task({ needsConfirmation: true }), options), /先核查并确认/);
  assert.throws(() => taskToIcs(task({ needsConfirmation: undefined }), options), /先核查并确认/);
  assert.throws(() => taskToIcs(task({ dueAt: null }), options), /没有明确日期/);
  assert.throws(() => taskToIcs(task({ dueAt: null, dateOnly: '2026-02-30' }), options), /没有明确日期/);
  assert.throws(() => taskToIcs(task({ dueAt: '2026-11-14' }), options), /带时区/);
  assert.throws(() => taskToIcs(task({ dueAt: '2026-02-30T09:00:00Z' }), options), /带时区/);
  assert.throws(() => taskToIcs(task({ status: 'ignored' }), options), /已忽略/);
});
