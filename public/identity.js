/**
 * Identity suggestions from real mail. Nothing here decides who the user is:
 * every candidate is a proposal with a verbatim quote, and only the user's own
 * adopted roles reach assignment matching. No network access, no clock guesses.
 */

const MAX_ROLES = 20;
const MAX_ROLE_LENGTH = 100;
const MAX_CANDIDATES = 6;
const MAX_FEEDBACK = 40;
// Shorter than this, a "verbatim quote" carries no evidence (e.g. a lone "。").
const MIN_QUOTE_LENGTH = 2;
const CONFIDENCE_LABELS = { high: '较有把握', medium: '需要核对', low: '仅供参考' };
const VERDICTS = new Set(['adopted', 'rejected', 'renamed']);
const normalize = value => String(value || '').normalize('NFKC').replace(/\s+/gu, ' ').trim();
const lower = value => normalize(value).toLocaleLowerCase();
const hash = text => { let value = 2166136261; for (const ch of text) value = Math.imul(value ^ ch.charCodeAt(0), 16777619); return (value >>> 0).toString(36); };

export const confidenceLabel = level => CONFIDENCE_LABELS[level] || CONFIDENCE_LABELS.low;

/** Roles are free text; commas only separate entries the user typed. */
export function rolesFromText(value, limit = MAX_ROLES) {
  return [...new Set(String(value || '').split(/[,，、;；\n]/).map(role => normalize(role)).filter(Boolean))].slice(0, limit);
}

/** Typing beyond the cap or past the length limit is reported, never silently dropped. */
export function identityInputIssue(value) {
  const all = [...new Set(String(value || '').split(/[,，、;；\n]/).map(role => normalize(role)).filter(Boolean))];
  if (all.length > MAX_ROLES) return `身份最多 ${MAX_ROLES} 个；超出的 ${all.length - MAX_ROLES} 个不会被保存，请精简后再保存。`;
  const long = all.find(role => role.length > MAX_ROLE_LENGTH);
  if (long) return `有一个身份超过 ${MAX_ROLE_LENGTH} 字（“${long.slice(0, 12)}…”），请缩短后再保存。`;
  return '';
}

export function roleListText(roles = []) {
  return [...new Set((roles || []).map(role => normalize(role)).filter(Boolean))].slice(0, MAX_ROLES).join('，');
}

export function addRole(roles, role) {
  const next = [...new Set((roles || []).map(value => normalize(value)).filter(Boolean))];
  const name = normalize(role).slice(0, MAX_ROLE_LENGTH);
  if (name && !next.includes(name) && next.length < MAX_ROLES) next.push(name);
  return next;
}

export function removeRole(roles, role) {
  const target = normalize(role);
  return (roles || []).map(value => normalize(value)).filter(value => value !== target);
}

/** Split quoted mail text into sentences that stay verbatim substrings of the body. */
function sentences(text) {
  return String(text || '').split(/[。！？!?\n\r；;]+/).map(part => part.trim()).filter(part => part.length > 3);
}

// A notice that offers a role does not make the reader that role: hiring,
// recruitment and "apply to join" wording is skipped sentence by sentence.
const OFFERING = /招聘|招募|招收|招生|应聘|申请担任|报名参加|欢迎.{0,6}申请|职位|岗位|开放申请|申请现已/;

const RULES = [
  { role: '课程助教', score: 3, match: /助教|teaching assistant|\bTA\b|批改作业|答疑安排|习题课/i },
  { role: '授课教师', score: 3, match: /任课教师|授课教师|开课教师|教师登录|课程负责教师/ },
  { role: '选课学生', score: 2, match: /您选修|你选修|本课程同学|各位同学|选课名单|课程作业提交|学分|成绩单/ },
  { role: '研究生', score: 3, match: /研究生院|硕士生|博士生|学位论文|开题报告|答辩|培养方案/ },
  { role: '科研助理', score: 2, match: /科研助理|研究助理|课题组|组会|实验室例会|课题经费/ },
  { role: '求职者', score: 2, match: /面试|简历|笔试邀请|录用通知|offer letter|面试安排/i },
  { role: '实习生', score: 2, match: /实习生|实习协议|实习证明|暑期实习/ },
  { role: '会议投稿人', score: 2, match: /征稿|camera-ready|论文接收|提交稿件|submission deadline|审稿意见/i },
  { role: '参赛选手', score: 2, match: /参赛队|竞赛报名|比赛签到|参赛选手|队长/ },
  { role: '参展人', score: 2, match: /参展人|参展同学|展位|布展/ },
  { role: '志愿者', score: 2, match: /志愿者|志愿服务|义教|志愿时长/ },
  { role: '学生干部', score: 2, match: /班长|班委|团支书|学生会|辅导员助理/ },
  { role: '奖学金申请人', score: 2, match: /奖学金申请|资助申请|助学金|名额推荐/ },
  { role: '校友', score: 1, match: /校友|毕业生联络|返校日/ }
];

/** Local keyword pass. Always reports itself as a rule-based guess. */
export function suggestIdentitiesLocally(emails = [], { feedback = [], limit = MAX_CANDIDATES } = {}) {
  const candidates = new Map();
  for (const mail of emails) {
    if (!mail?.id) continue;
    const body = String(mail.body || ''), subject = String(mail.subject || '');
    const bodyLines = sentences(body);
    for (const rule of RULES) {
      const hits = [];
      for (const line of bodyLines) if (rule.match.test(line) && !OFFERING.test(line)) hits.push({ mailId: mail.id, field: 'body', quote: line });
      if (!hits.length && subject.trim() && rule.match.test(subject) && !OFFERING.test(subject)) hits.push({ mailId: mail.id, field: 'subject', quote: subject.trim() });
      if (!hits.length) continue;
      const entry = candidates.get(rule.role) || { role: rule.role, mails: new Set(), evidence: [], score: 0, base: rule.score };
      entry.mails.add(mail.id);
      for (const hit of hits) {
        if (entry.evidence.length < 3 && !entry.evidence.some(item => item.quote === hit.quote)) entry.evidence.push(hit);
      }
      candidates.set(rule.role, entry);
    }
  }
  const ranked = [...candidates.values()].map(entry => {
    const score = entry.base + Math.min(3, entry.mails.size - 1) * 2 + Math.min(2, entry.evidence.length - 1);
    return { role: entry.role, score, mailCount: entry.mails.size, evidence: entry.evidence, confidence: score >= 6 ? 'high' : score >= 4 ? 'medium' : 'low',
      reason: `本地规则在 ${entry.mails.size} 封邮件中发现“${entry.role}”相关措辞；这是关键词判断，不是 AI 结论。` };
  }).sort((a, b) => b.score - a.score || a.role.localeCompare(b.role)).slice(0, limit);
  return filterFeedback(ranked.map(({ score, ...rest }) => rest), feedback).candidates;
}

/** Account-level clues. Shown as hints, never as an adopted role. */
export function accountHints({ address = '', displayName = '' } = {}) {
  const hints = [];
  const text = `${displayName} ${address}`;
  const number = /(?:^|[^\d])(\d{8,12})(?:[^\d]|$)/.exec(text);
  if (number) hints.push({ text: `显示名或邮箱含编号 ${number[1]}，学校常把这类编号用作学号。`, quote: normalize(text) });
  const domain = /@([A-Za-z0-9.-]+\.[A-Za-z]{2,})/.exec(address);
  if (domain) hints.push({ text: `当前登录邮箱属于 ${domain[1]}，请确认这是你的学校或工作邮箱。`, quote: address.trim() });
  return hints;
}

/**
 * Resolve saved feedback into one verdict per role. The latest entry wins, so
 * adopting a previously rejected identity, or renaming twice, behaves the way
 * the user's last action implied instead of leaving a dead end behind.
 */
export function resolveFeedback(feedback = []) {
  const state = new Map();
  for (const item of sanitizeFeedback(feedback)) {
    const key = lower(item.role);
    if (!key) continue;
    if (item.verdict === 'renamed' && lower(item.toRole)) state.set(key, { verdict: 'renamed', toRole: normalize(item.toRole) });
    else if (item.verdict === 'renamed') continue;
    else state.set(key, { verdict: item.verdict });
  }
  return state;
}

/** Follow rename chains (A→B→C) so an old wording maps to the name the user settled on. */
function renameTarget(key, feedbackState) {
  let current = key, target = '';
  for (let hop = 0; hop < 8; hop++) {
    const entry = feedbackState.get(current);
    if (!entry || entry.verdict !== 'renamed') break;
    target = lower(entry.toRole);
    if (!target || target === current) break;
    current = target;
  }
  return target;
}

/** Apply saved feedback: rejections disappear, renames take effect, adoptions are marked. */
export function filterFeedback(candidates = [], feedback = []) {
  const resolved = resolveFeedback(feedback);
  const out = new Map();
  for (const candidate of candidates) {
    if (!candidate?.role) continue;
    const key = lower(candidate.role);
    const entry = resolved.get(key);
    if (entry?.verdict === 'rejected') continue;
    const renamed = entry?.verdict === 'renamed' ? renameTarget(key, resolved) : '';
    const name = renamed ? (resolved.get(renamed)?.toRole || renamed) : normalize(candidate.role);
    const existing = out.get(lower(name));
    if (existing) {
      existing.evidence = [...existing.evidence, ...(candidate.evidence || [])].slice(0, 3);
      existing.mailCount = Math.max(existing.mailCount || 0, candidate.mailCount || 0);
      continue;
    }
    out.set(lower(name), { ...candidate, role: name, adopted: resolved.get(lower(name))?.verdict === 'adopted' });
  }
  return { candidates: [...out.values()] };
}

/** Feedback is bounded, de-duplicated per role, and never carries mail content. */
export function sanitizeFeedback(feedback = []) {
  const byId = new Map();
  for (const item of Array.isArray(feedback) ? feedback : []) {
    if (!item || typeof item !== 'object' || !VERDICTS.has(item.verdict)) continue;
    const role = normalize(item.role).slice(0, MAX_ROLE_LENGTH);
    if (!role) continue;
    const toRole = item.verdict === 'renamed' ? normalize(item.toRole).slice(0, MAX_ROLE_LENGTH) : '';
    if (item.verdict === 'renamed' && !toRole) continue;
    const id = typeof item.id === 'string' ? item.id.slice(0, 80) : `fb-${hash(role + item.verdict + toRole)}`;
    byId.set(id, { id, verdict: item.verdict, role, ...(toRole ? { toRole } : {}),
      ...(typeof item.source === 'string' ? { source: item.source.slice(0, 20) } : {}),
      ...(typeof item.at === 'string' && Number.isFinite(Date.parse(item.at)) ? { at: item.at } : {}) });
  }
  // Only the latest verdict per role is effective; keeping older copies would let
  // one role's history crowd out other roles and make the list contradict itself.
  const latest = new Map();
  for (const item of byId.values()) latest.set(lower(item.role), item);
  return [...latest.values()].slice(-MAX_FEEDBACK);
}

/** Appending feedback uses a fresh id every time, so one action never overwrites another. */
export function recordFeedback(feedback = [], entry) {
  const incoming = entry && typeof entry === 'object' ? entry : {};
  const id = typeof incoming.id === 'string' && incoming.id ? incoming.id : `fb-${hash(`${incoming.role}|${incoming.verdict}|${Date.now()}`)}`;
  return sanitizeFeedback([...(Array.isArray(feedback) ? feedback : []), { ...incoming, id }]);
}

/** Drop one feedback record (undo a single 采用/不准确/改写成). */
export function dropFeedback(feedback = [], id) {
  return sanitizeFeedback(feedback).filter(item => item.id !== id);
}

/** Compact, bounded sample for the model. Only what identity inference needs. */
export function identitySample(emails = [], { limit = 16, chars = 1200 } = {}) {
  return (emails || []).filter(mail => mail?.id).slice(0, limit).map(mail => ({
    id: String(mail.id).slice(0, 1024),
    subject: String(mail.subject || '').slice(0, 300),
    sender: String(mail.sender || '').slice(0, 200),
    receivedAt: Number.isFinite(Date.parse(mail.receivedAt)) ? mail.receivedAt : null,
    body: Array.from(String(mail.body || '')).slice(0, chars).join('')
  }));
}

/** Build the suggestion request shared by the model call and its audit trail. */
export function identityRequest(emails, { address = '', displayName = '', roles = [], feedback = [] } = {}) {
  return {
    account: { address: String(address || '').slice(0, 300), displayName: String(displayName || '').slice(0, 300) },
    emails: identitySample(emails),
    preferences: { roles: (roles || []).map(role => normalize(role)).filter(Boolean).slice(0, MAX_ROLES), feedback: sanitizeFeedback(feedback) }
  };
}

/** Keep verified model candidates from inventing mail or text. */
export function verifyCandidates(result, request) {
  const mails = new Map((request?.emails || []).map(mail => [mail.id, mail]));
  const resolved = resolveFeedback(request?.preferences?.feedback || []);
  const candidates = [];
  for (const raw of Array.isArray(result?.candidates) ? result.candidates.slice(0, 40) : []) {
    if (!raw || typeof raw.role !== 'string') continue;
    const key = lower(raw.role);
    // The user's latest word on this wording decides; an adoption lifts an old rejection.
    const entry = resolved.get(key);
    if (entry?.verdict === 'rejected') continue;
    const renamed = entry?.verdict === 'renamed' ? renameTarget(key, resolved) : '';
    const role = renamed ? (resolved.get(renamed)?.toRole || renamed) : normalize(raw.role);
    if (!role || role.length > MAX_ROLE_LENGTH) continue;
    const evidence = [];
    for (const item of Array.isArray(raw.evidence) ? raw.evidence.slice(0, 6) : []) {
      const mail = mails.get(String(item?.mailId || ''));
      const quote = typeof item?.quote === 'string' ? item.quote.trim() : '';
      // A one-character or whitespace-trimmed "quote" is not evidence of anything.
      if (!mail || Array.from(quote).length < MIN_QUOTE_LENGTH) continue;
      const field = item.field === 'subject' ? 'subject' : 'body';
      if (!String(mail[field] || '').includes(quote)) continue;
      if (!evidence.some(known => known.quote === quote && known.mailId === mail.id)) evidence.push({ mailId: mail.id, field, quote });
    }
    if (!evidence.length) continue;
    if (candidates.some(known => lower(known.role) === lower(role))) continue;
    candidates.push({ role, confidence: ['high', 'medium', 'low'].includes(raw.confidence) ? raw.confidence : 'low',
      reason: typeof raw.reason === 'string' ? raw.reason.trim().slice(0, 400) : '', evidence: evidence.slice(0, 3),
      mailCount: new Set(evidence.map(item => item.mailId)).size });
  }
  return candidates.slice(0, MAX_CANDIDATES);
}
