import test from 'node:test';
import assert from 'node:assert/strict';
import {
  rolesFromText, roleListText, addRole, removeRole, suggestIdentitiesLocally, accountHints,
  filterFeedback, sanitizeFeedback, recordFeedback, dropFeedback, identityRequest, verifyCandidates,
  confidenceLabel, identityInputIssue
} from '../public/identity.js';

const mail = (id, subject, body, extra = {}) => ({ id, subject, sender: '教务办公室', receivedAt: '2026-11-10T01:00:00Z', body, ...extra });

const taMail = mail('ta', '数据库课程答疑安排', '你担任本课程助教，请于11月20日下午三点前提交答疑时间。');
const studentMail = mail('student', '实验报告提交提醒', '你选修的数据库系统课程作业，请于11月25日17:00前提交实验报告。');
const volunteerMail = mail('volunteer', '学院开放日志愿者安排', '请志愿者于11月18日8:30到主楼签到。');
const recruitmentMail = mail('recruit', '招聘科研助理', '现招聘科研助理两名，欢迎研究生申请。');

test('identity is free text: typed separators split, but inner spaces and punctuation survive', () => {
  assert.deepEqual(rolesFromText('参展人，志愿者、课程助教;实验室组会报告人'), ['参展人', '志愿者', '课程助教', '实验室组会报告人']);
  assert.deepEqual(rolesFromText('  数据库系统  课程的学生  '), ['数据库系统 课程的学生']);
  assert.deepEqual(rolesFromText('参展人\n志愿者'), ['参展人', '志愿者']);
  assert.deepEqual(rolesFromText('参展人，参展人'), ['参展人']);
  assert.equal(rolesFromText('x'.repeat(3)).length, 1);
  assert.equal(rolesFromText(Array.from({ length: 40 }, (_, i) => `角色${i}`).join('，')).length, 20);
  assert.deepEqual(rolesFromText(undefined), []);
  assert.equal(roleListText(['a', 'b', 'a']), 'a，b');
  assert.deepEqual(addRole(['参展人'], '志愿者'), ['参展人', '志愿者']);
  assert.deepEqual(addRole(['参展人'], ' 参展人 '), ['参展人']);
  assert.deepEqual(removeRole(['参展人', '志愿者'], '参展人'), ['志愿者']);
});

test('local suggestions quote real mail text and never invent a role from a recruitment notice', () => {
  const candidates = suggestIdentitiesLocally([taMail, studentMail, volunteerMail, recruitmentMail]);
  const roles = candidates.map(candidate => candidate.role);
  assert.ok(roles.includes('课程助教'));
  assert.ok(roles.includes('志愿者'));
  assert.ok(roles.includes('选课学生'));
  assert.equal(roles.includes('科研助理'), false, 'a hiring notice is not the reader’s identity');
  const ta = candidates.find(candidate => candidate.role === '课程助教');
  const bodies = new Map([taMail, studentMail, volunteerMail, recruitmentMail].map(item => [item.id, `${item.subject}\n${item.body}`]));
  assert.ok(ta.evidence.length > 0);
  for (const item of ta.evidence) assert.ok(bodies.get(item.mailId).includes(item.quote), `quote must be verbatim: ${item.quote}`);
  for (const item of ta.evidence) assert.ok(taMail.body.includes(item.quote));
  assert.match(ta.reason, /本地规则/);
  assert.ok(['high', 'medium', 'low'].includes(ta.confidence));
  assert.ok(candidates.length <= 6);
});

test('local suggestions respect saved feedback instead of repeating a rejected identity', () => {
  const before = suggestIdentitiesLocally([taMail, studentMail]);
  assert.ok(before.some(candidate => candidate.role === '课程助教'));
  const feedback = recordFeedback([], { id: 'f1', verdict: 'rejected', role: '课程助教', at: '2026-11-20T00:00:00Z' });
  const after = suggestIdentitiesLocally([taMail, studentMail], { feedback });
  assert.equal(after.some(candidate => candidate.role === '课程助教'), false);
  assert.ok(after.some(candidate => candidate.role === '选课学生'));
});

test('feedback is bounded, typed, and can be undone one entry at a time', () => {
  assert.deepEqual(sanitizeFeedback([{ verdict: 'nonsense', role: 'x' }]), []);
  assert.deepEqual(sanitizeFeedback([{ verdict: 'rejected', role: '  ' }]), []);
  assert.equal(sanitizeFeedback([{ verdict: 'renamed', role: 'a', toRole: '' }]).length, 0);
  const recorded = recordFeedback([], { id: 'f1', verdict: 'renamed', role: '学生', toRole: '数据库系统课程的学生' });
  assert.deepEqual(recorded.map(item => [item.verdict, item.role, item.toRole]), [['renamed', '学生', '数据库系统课程的学生']]);
  const two = recordFeedback(recorded, { id: 'f2', verdict: 'adopted', role: '志愿者' });
  assert.deepEqual(dropFeedback(two, 'f1').map(item => item.id), ['f2']);
  assert.equal(sanitizeFeedback(Array.from({ length: 80 }, (_, i) => ({ id: `f${i}`, verdict: 'rejected', role: `角色${i}` }))).length, 40);
  const renamed = filterFeedback([{ role: '学生', confidence: 'low', evidence: [], mailCount: 1 }], two);
  assert.deepEqual(renamed.candidates.map(candidate => candidate.role), ['数据库系统课程的学生']);
});

test('feedback survives candidates that were renamed into the same role', () => {
  const feedback = recordFeedback([], { id: 'f1', verdict: 'renamed', role: '学生', toRole: '研究生' });
  const merged = filterFeedback([{ role: '学生', confidence: 'low', evidence: [], mailCount: 1 }, { role: '研究生', confidence: 'high', evidence: [], mailCount: 2 }], feedback);
  assert.equal(merged.candidates.length, 1);
  assert.equal(merged.candidates[0].role, '研究生');
  assert.equal(merged.candidates[0].mailCount, 2);
});

test('account clues are hints only and never become an adopted role', () => {
  const hints = accountHints({ address: 'SDS226040179@example.edu', displayName: 'Yanhan Li (SDS,226040179)' });
  assert.equal(hints.length, 2);
  assert.match(hints[0].text, /226040179/);
  assert.match(hints[1].text, /example\.edu/);
  assert.deepEqual(accountHints({}), []);
  assert.deepEqual(accountHints({ displayName: '普通用户' }), []);
});

test('the suggestion request carries a bounded sample and never the whole mailbox', () => {
  const many = Array.from({ length: 60 }, (_, i) => mail(`m${i}`, `主题${i}`, '正文'.repeat(2000)));
  const request = identityRequest(many, { address: 'a@b.edu', roles: ['参展人'], feedback: [{ verdict: 'rejected', role: '志愿者' }] });
  assert.equal(request.emails.length, 16);
  assert.ok(request.emails.every(item => Array.from(item.body).length <= 1200));
  assert.deepEqual(request.preferences.roles, ['参展人']);
  assert.deepEqual(request.preferences.feedback.map(item => item.role), ['志愿者']);
  assert.equal(request.emails[0].id, 'm0');
});

test('model candidates without verbatim evidence or with a rejected role are dropped', () => {
  const request = identityRequest([taMail, studentMail], { feedback: [{ verdict: 'rejected', role: '志愿者' }] });
  const result = { candidates: [
    { role: '课程助教', confidence: 'high', reason: '原文点名你担任助教。', evidence: [{ mailId: 'ta', field: 'body', quote: '你担任本课程助教' }] },
    { role: '编造的身份', confidence: 'high', reason: '没有依据', evidence: [{ mailId: 'ta', field: 'body', quote: '你担任本课程教授' }] },
    { role: '志愿者', confidence: 'medium', reason: '用户说过不准确', evidence: [{ mailId: 'ta', field: 'body', quote: '你担任本课程助教' }] },
    { role: '选课学生', confidence: 'medium', reason: '主题依据', evidence: [{ mailId: 'student', field: 'subject', quote: '实验报告提交提醒' }] },
    { role: '不存在的邮件', confidence: 'low', reason: 'x', evidence: [{ mailId: 'missing', field: 'body', quote: '你选修' }] }
  ] };
  const verified = verifyCandidates(result, request);
  assert.deepEqual(verified.map(candidate => candidate.role), ['课程助教', '选课学生']);
  assert.equal(verified[0].confidence, 'high');
  assert.equal(verified[1].evidence[0].field, 'subject');
  assert.deepEqual(verifyCandidates({ candidates: [{ role: '课程助教', evidence: [] }] }, request), []);
  assert.deepEqual(verifyCandidates({ candidates: [{ role: 'A', confidence: 'certain', reason: 42, evidence: [{ mailId: 'ta', field: 'body', quote: '你担任本课程助教' }] }] }, request).map(item => item.confidence), ['low']);
  assert.deepEqual(verifyCandidates(null, request), []);
});

test('confidence wording stays cautious rather than claiming certainty', () => {
  assert.equal(confidenceLabel('high'), '较有把握');
  assert.equal(confidenceLabel('medium'), '需要核对');
  assert.equal(confidenceLabel('low'), '仅供参考');
  assert.equal(confidenceLabel(undefined), '仅供参考');
});

test('the latest feedback per role wins, so adopting or renaming twice is not a dead end', () => {
  const rejectedFirst = recordFeedback([], { id: 'a', verdict: 'rejected', role: '志愿者' });
  assert.deepEqual(suggestIdentitiesLocally([volunteerMail], { feedback: rejectedFirst }), []);
  const thenAdopted = recordFeedback(rejectedFirst, { id: 'b', verdict: 'adopted', role: '志愿者' });
  assert.deepEqual(suggestIdentitiesLocally([volunteerMail], { feedback: thenAdopted }).map(item => item.role), ['志愿者']);
  // Renaming twice follows the chain instead of leaving the first target dead.
  const renamed = recordFeedback([], { id: 'c', verdict: 'renamed', role: '学生', toRole: '研究生' });
  const renamedAgain = recordFeedback(renamed, { id: 'd', verdict: 'renamed', role: '研究生', toRole: '博士研究生' });
  const chained = filterFeedback([{ role: '学生', confidence: 'low', evidence: [], mailCount: 1 }], renamedAgain);
  assert.deepEqual(chained.candidates.map(item => item.role), ['博士研究生']);
  assert.ok(!filterFeedback([{ role: '学生', confidence: 'low', evidence: [], mailCount: 1 }], renamedAgain).candidates.some(item => item.role === '学生'));
  assert.equal(sanitizeFeedback(renamedAgain).length, 2);
});

test('feedback ids and roles are bounded, de-duplicated and cannot crowd out other roles', () => {
  const same = sanitizeFeedback([{ id: 'same', verdict: 'rejected', role: '甲' }, { id: 'same', verdict: 'rejected', role: '乙' }]);
  assert.equal(same.length, 1);
  const many = Array.from({ length: 41 }, (_, i) => ({ id: `x${i}`, verdict: 'rejected', role: '甲' }));
  assert.deepEqual(sanitizeFeedback([...many, { id: 'keep', verdict: 'adopted', role: '乙' }]).map(item => item.role).sort(), ['乙', '甲']);
  assert.equal(sanitizeFeedback(Array.from({ length: 60 }, (_, i) => ({ id: `r${i}`, verdict: 'rejected', role: `角色${i}` }))).length, 40);
});

test('a verbatim quote must carry evidence, and renames apply on the client too', () => {
  const request = identityRequest([taMail], { feedback: recordFeedback([], { id: 'r1', verdict: 'renamed', role: '课程助教', toRole: '数据库课程助教' }) });
  assert.deepEqual(verifyCandidates({ candidates: [
    { role: '课程助教', evidence: [{ mailId: 'ta', field: 'body', quote: '你担任本课程助教' }] }
  ] }, request).map(item => item.role), ['数据库课程助教']);
  for (const quote of ['。', ' ', '  ']) {
    assert.deepEqual(verifyCandidates({ candidates: [{ role: '甲', evidence: [{ mailId: 'ta', field: 'body', quote }] }] }, identityRequest([taMail])), []);
  }
});

test('over-long or over-count typing is reported instead of silently truncated', () => {
  assert.equal(identityInputIssue('参展人，志愿者'), '');
  assert.match(identityInputIssue(Array.from({ length: 21 }, (_, i) => `角色${i}`).join('，')), /最多 20 个/);
  assert.match(identityInputIssue('x'.repeat(101)), /超过 100 字/);
  assert.equal(addRole([], 'x'.repeat(150))[0].length, 100);
});
