import test from 'node:test';
import assert from 'node:assert/strict';
import { createState, focusFor, filteredEmails, previewCorrection, previewPreferences, mergeAnalysis, makeHistory, commit, undo, redo, dateKey, formatDate } from '../public/core.js';
import { demoEmails, demoTasks } from '../public/demo.js';

const initial = () => createState({ emails: demoEmails, tasks: demoTasks });
test('fresh live state is empty and does not assume a demonstration identity', () => {
  const state = createState();
  assert.equal(state.source, 'outlook');
  assert.deepEqual(state.emails, []);
  assert.deepEqual(state.tasks, []);
  assert.deepEqual(state.preferences.roles, []);
});
test('date filters use the chosen timezone across a local midnight', () => {
  const state = createState({ emails: [{ id: 'real', subject: 'test', receivedAt: '2026-11-12T00:30:00Z' }] });
  assert.equal(dateKey(state.emails[0].receivedAt, { timeZone: 'America/Los_Angeles' }), '2026-11-11');
  assert.equal(filteredEmails(state, { date: '2026-11-11', timeZone: 'America/Los_Angeles' }).length, 1);
  assert.equal(filteredEmails(state, { date: '2026-11-11', timeZone: 'Asia/Shanghai' }).length, 0);
});
test('historical date display can include the year without changing the default format', () => {
  assert.equal(formatDate('2020-10-29'), '10月29日');
  assert.equal(formatDate('2020-10-29', { year: true }), '2020年10月29日');
  assert.match(formatDate('2020-12-31T20:00:00Z', { year: true, timeZone: 'Asia/Shanghai' }), /2021年1月1日.*04:00/);
  assert.equal(formatDate('2020-12-31T20:00:00Z', { year: true, time: false, timeZone: 'Asia/Shanghai' }), '2021年1月1日');
});
test('date-only results retain precision, evidence, provenance and user decisions', () => {
  const mail = { id: 'real', subject: '提交材料', body: '请于11月14日提交材料。', receivedAt: '2026-11-12T00:30:00Z' };
  const first = mergeAnalysis(createState(), { analysisProvider: 'local', analyzedAt: '2026-11-12T10:00:00Z', tasks: [
    { id: 'task', title: '提交材料', dueAt: null, dateOnly: '2026-11-14', sourceIds: ['real'], needsConfirmation: true, deadlineEvidence: '11月14日' }
  ] }, [mail]);
  assert.equal(first.tasks[0].dueAt, null);
  assert.equal(first.tasks[0].dateOnly, '2026-11-14');
  assert.equal(first.tasks[0].deadlineEvidence, '11月14日');
  assert.equal(first.tasks[0].analysisProvider, 'local');
  assert.equal(first.lastSyncAt, '2026-11-12T10:00:00Z');
  first.tasks[0].status = 'done'; first.tasks[0].needsConfirmation = false;
  const next = mergeAnalysis(first, { tasks: [{ id: 'changed-id', title: '提交材料', dateOnly: '2026-02-30', sourceIds: ['real'], needsConfirmation: true }] });
  assert.equal(next.tasks.length, 1);
  assert.equal(next.tasks[0].dateOnly, '2026-11-14');
  assert.equal(next.tasks[0].status, 'done');
  assert.equal(next.tasks[0].needsConfirmation, false);
});
test('a correction defaults to one message; preview is isolated and urgency is unchanged', () => {
  const before = initial(), snapshot = structuredClone(before);
  const result = previewCorrection(before, { ids: ['demo-meeting-update'], focus: false });
  assert.deepEqual(before, snapshot);
  assert.equal(focusFor(result.next.emails.find(mail => mail.id === 'demo-meeting-update'), result.next.preferences, result.next.focusOverrides), false);
  assert.equal(focusFor(result.next.emails.find(mail => mail.id === 'demo-research-draft'), result.next.preferences, result.next.focusOverrides), true);
  assert.equal(result.removed.length, 1);
  assert.equal(result.next.emails.find(mail => mail.id === 'demo-meeting-update').urgency, 'red');
});
test('category rules apply to future emails while preserving explicit exceptions', () => {
  let state = previewCorrection(initial(), { ids: ['demo-research-draft'], focus: true }).next;
  state = previewCorrection(state, { ids: ['demo-meeting-update'], focus: false, scope: 'category' }).next;
  assert.equal(focusFor({ id: 'new', category: '科研', focus: true }, state.preferences, state.focusOverrides), false);
  assert.equal(focusFor(state.emails[0], state.preferences, state.focusOverrides), true);
  assert.equal(state.focusOverrides['demo-meeting-update'], undefined);
});
test('preferences preview and combined search, date, category filters', () => {
  const state = initial();
  const { next, added } = previewPreferences(state, { focusText: '关注学院活动和数据库作业' });
  assert.equal(state.preferences.focusText, '');
  assert.equal(added.some(mail => mail.id === 'demo-open-day'), true);
  assert.equal(filteredEmails(next, { category: '课程', query: '数据库', focus: 'focused', date: '2026-10-27' }).length, 1);
  assert.equal(filteredEmails(next, { category: '课程', date: '2026-10-28' }).length, 0);
});
test('re-analysis deduplicates changed model task ids and preserves completion and personal reminders', () => {
  const before = initial();
  before.tasks[0].status = 'done'; before.tasks[0].reminderAt = '2026-10-28T08:45:00+08:00';
  before.focusOverrides['demo-meeting-update'] = false;
  const next = mergeAnalysis(before, { summary: '更新', emails: [{ id: 'demo-meeting-update', focus: true }], tasks: [
    { id: 'model-changed-id', title: '参加课题组会议', dueAt: '2026-10-28T09:30:00+08:00', sourceIds: ['demo-meeting-update'] }
  ] }, [demoEmails[2]]);
  assert.equal(next.tasks.length, 3);
  assert.equal(next.tasks[0].status, 'done');
  assert.equal(next.tasks[0].reminderAt, before.tasks[0].reminderAt);
  assert.equal(next.tasks[0].previousDueAt, '2026-10-28T09:00:00+08:00');
  assert.equal(next.focusOverrides['demo-meeting-update'], false);
  assert.equal(next.tasks.some(task => task.id === 'demo-task-draft'), true);
});
test('unknown dates stay unknown and invalid task references/evidence are ignored', () => {
  const next = mergeAnalysis(initial(), { emails: [{ id: 'demo-research-draft', evidence: '明天12点' }], tasks: [
    { id: 'bad', title: '虚构事项', dueAt: '2026-10-29T00:00:00+08:00', sourceIds: ['missing'] },
    { id: 'date-only', title: '准备调研材料初稿', dueAt: '2026-10-29', sourceIds: ['demo-research-draft'] }
  ] }, []);
  assert.equal(next.tasks.find(task => task.id === 'demo-task-draft').dueAt, null);
  assert.equal(next.tasks.some(task => task.id === 'bad'), false);
  assert.equal(next.emails.find(mail => mail.id === 'demo-research-draft').evidence, '');
  assert.equal(formatDate('2026-10-29'), '10月29日');
  assert.equal(dateKey('2026-10-27T17:00:00Z'), '2026-10-28');
});
test('undo and redo preserve new mail and fresher task deadlines after refresh', () => {
  const before = initial(), completed = structuredClone(before);
  completed.tasks[0].status = 'done';
  const history = commit(makeHistory(), before, completed, '完成组会');
  const newMail = { ...demoEmails[0], id: 'new-message', receivedAt: '2026-10-29T09:00:00+08:00' };
  const refreshed = mergeAnalysis(completed, { summary: '新增邮件', emails: [], tasks: [
    { id: 'demo-task-meeting', title: '参加课题组会议', dueAt: '2026-10-28T11:00:00+08:00', sourceIds: ['demo-meeting-update'] }
  ] }, [newMail]);
  const undone = undo(refreshed, history);
  assert.equal(undone.state.tasks[0].status, 'pending');
  assert.equal(undone.state.tasks[0].dueAt, '2026-10-28T11:00:00+08:00');
  assert.equal(undone.state.emails.some(mail => mail.id === 'new-message'), true);
  assert.equal(undone.state.summary, '新增邮件');
  const redone = redo(undone.state, undone.history);
  assert.equal(redone.state.tasks[0].status, 'done');
  assert.equal(redone.state.emails.length, refreshed.emails.length);
});
test('undo only changes the corrected category and leaves later new category rules', () => {
  const before = initial(), after = previewCorrection(before, { ids: ['demo-conference'], focus: false, scope: 'category' }).next;
  const history = commit(makeHistory(), before, after, '修改会议规则');
  after.preferences.categoryRules['活动'] = true;
  const result = undo(after, history);
  assert.equal(result.state.preferences.categoryRules['学术会议'], undefined);
  assert.equal(result.state.preferences.categoryRules['活动'], true);
  assert.equal(redo(result.state, result.history).state.preferences.categoryRules['学术会议'], false);
});
test('timezone preference is included in undo and redo without overwriting newer mailbox data', () => {
  const before = initial(); before.preferences.timeZone = 'Asia/Shanghai';
  const after = previewPreferences(before, { timeZone: 'America/Los_Angeles' }).next;
  const history = commit(makeHistory(), before, after, '更改显示时区');
  after.emails.push({ id: 'new-real-mail', subject: 'new' });
  const restored = undo(after, history);
  assert.equal(restored.state.preferences.timeZone, 'Asia/Shanghai');
  assert.equal(restored.state.emails.at(-1).id, 'new-real-mail');
  assert.equal(redo(restored.state, restored.history).state.preferences.timeZone, 'America/Los_Angeles');
});
test('two different tasks from the same email are not collapsed', () => {
  const state = createState({ emails: [demoEmails[0]] });
  const next = mergeAnalysis(state, { tasks: [
    { id: 'same-id', title: '阅读论文', dueAt: null, sourceIds: [demoEmails[0].id] },
    { id: 'same-id', title: '整理研究问题', dueAt: null, sourceIds: [demoEmails[0].id] }
  ] }, []);
  assert.equal(next.tasks.length, 2);
  assert.notEqual(next.tasks[0].id, next.tasks[1].id);
});
test('manual titles and deadlines survive a repeated analysis without duplicate tasks', () => {
  const state = initial(), task = state.tasks[0];
  task.originalTitle = task.title; task.title = '自己修改后的组会事项'; task.manualTitle = true;
  task.dueAt = null; task.dateOnly = '2026-10-29'; task.manualDeadline = true;
  task.needsConfirmation = false; task.status = 'ignored';
  const next = mergeAnalysis(state, { tasks: [
    { id: 'changed-model-id', title: task.originalTitle, dueAt: '2026-10-30T09:00:00+08:00', sourceIds: ['demo-meeting-update'], needsConfirmation: true }
  ] });
  assert.equal(next.tasks.length, state.tasks.length);
  assert.equal(next.tasks[0].title, task.title);
  assert.equal(next.tasks[0].dateOnly, '2026-10-29');
  assert.equal(next.tasks[0].dueAt, null);
  assert.equal(next.tasks[0].status, 'ignored');
  assert.equal(next.tasks[0].needsConfirmation, false);
  assert.equal(next.tasks[0].suggestedDueAt, '2026-10-30T09:00:00+08:00');
});
test('a stable task ID matches a manually renamed task while new source IDs remain isolated', () => {
  const state = initial(), task = state.tasks[0];
  task.title = '人工标题'; task.manualTitle = true;
  const next = mergeAnalysis(state, { tasks: [
    { id: task.id, title: '模型标题改变', dueAt: null, sourceIds: ['demo-meeting-update'] },
    { id: task.id, title: '不同邮件的新任务', dueAt: null, sourceIds: ['demo-database'] }
  ] });
  assert.equal(next.tasks.length, state.tasks.length + 1);
  assert.equal(next.tasks[0].title, '人工标题');
});
test('a model pass replaces untouched local candidates even when its task title differs', () => {
  const mail = { id: 'current', subject: '邮件主题', body: '请提交材料。' };
  const state = createState({ emails: [mail], tasks: [
    { id: 'local-task', title: '邮件主题', sourceIds: ['current'], status: 'pending', needsConfirmation: true, analysisProvider: 'local', dueAt: null },
    { id: 'other-local', title: '其他邮件的本地事项', sourceIds: ['other'], status: 'pending', needsConfirmation: true, analysisProvider: 'local', dueAt: null }
  ] });
  const next = mergeAnalysis(state, { emails: [], tasks: [{ id: 'model-task', title: '提交研究材料', sourceIds: ['current'], dueAt: null }] }, [mail]);
  assert.equal(next.tasks.length, 2);
  assert.equal(next.tasks.some(task => task.id === 'local-task'), false);
  assert.equal(next.tasks.some(task => task.id === 'other-local'), true);
  assert.equal(next.tasks.find(task => task.id === 'model-task').analysisProvider, 'model');
});
test('model replacement preserves every local candidate the user has acted on', () => {
  const mail = { id: 'current', subject: '邮件主题', body: '请提交材料。' };
  const modifications = [{ needsConfirmation: false }, { status: 'done' }, { status: 'ignored' }, { manualTitle: true }, { manualDeadline: true }, { reminderAt: '2026-11-20T10:00:00Z' }];
  const state = createState({ emails: [mail], tasks: modifications.map((fields, index) => ({ id: 'kept-' + index, title: '人工事项' + index, sourceIds: ['current'], status: 'pending', needsConfirmation: true, analysisProvider: 'local', dueAt: null, ...fields })) });
  const next = mergeAnalysis(state, { emails: [], tasks: [] }, [mail]);
  assert.deepEqual(next.tasks, state.tasks);
});
test('matching preference snapshots use model focus while changed preferences use local preview', () => {
  const before = initial();
  before.preferences.focusText = '跨学科协作机会';
  const analysis = { emails: [{ id: 'demo-open-day', focus: true }] };
  const next = mergeAnalysis(before, analysis, [demoEmails[1]]);
  const email = next.emails.find(mail => mail.id === 'demo-open-day');
  assert.equal(focusFor(email, next.preferences, next.focusOverrides), true);
  assert.equal(email.analysisFocusText, '跨学科协作机会');
  const changed = previewPreferences(next, { focusText: '数据库作业' }).next;
  assert.equal(focusFor(email, changed.preferences, changed.focusOverrides), false);
  assert.equal(focusFor(email, { ...next.preferences, roles: ['教师'] }, {}), false);
  assert.equal(focusFor(email, next.preferences, { [email.id]: false }), false);
});
test('restore default clears only intended overrides and invalidates obsolete model rule conclusions', () => {
  let state = initial();
  state = previewCorrection(state, { ids: ['demo-research-draft'], focus: true }).next;
  state = previewCorrection(state, { ids: ['demo-meeting-update'], focus: false, scope: 'category' }).next;
  state = mergeAnalysis(state, { emails: [{ id: 'demo-meeting-update', focus: false }] }, []);
  const restored = previewCorrection(state, { ids: ['demo-meeting-update'], focus: null, scope: 'category' }).next;
  assert.equal(restored.preferences.categoryRules['科研'], undefined);
  assert.equal(restored.focusOverrides['demo-research-draft'], true);
  assert.equal(focusFor(restored.emails.find(mail => mail.id === 'demo-meeting-update'), restored.preferences, restored.focusOverrides), true);
  const singleRestored = previewCorrection(restored, { ids: ['demo-research-draft'], focus: null }).next;
  assert.equal(singleRestored.focusOverrides['demo-research-draft'], undefined);
  assert.equal(restored.focusOverrides['demo-research-draft'], true);
});
test('a preview honors a negative interest and a single-mail correction overrides it', () => {
  const prefs = {focusText:'关注学院活动和数据库作业，学术会议暂时不用推荐'};
  const mail = {id:'cfp',category:'学术会议',subject:'学术会议征稿',focus:true};
  assert.equal(focusFor(mail,prefs),false);
  assert.equal(focusFor(mail,prefs,{cfp:true}),true);
  assert.equal(focusFor({id:'hw',category:'课程',subject:'数据库作业'},prefs),true);
});

