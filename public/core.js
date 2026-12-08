/** Priority Assistant domain functions. No browser, mailbox or model side effects. */
const copy = value => structuredClone(value);
const own = (value, key) => Object.prototype.hasOwnProperty.call(value || {}, key);
const labels = { red: '现在看', yellow: '需安排', green: '暂无迫近', gray: '需确认' };
const sortedRoles = roles => [...new Set((roles || []).map(String))].sort();
const activeRules = rules => Object.fromEntries(Object.entries(rules || {}).filter(([, value]) => typeof value === 'boolean').sort(([left], [right]) => left.localeCompare(right)));

function basePreferenceParts(preferences) {
  const roles = sortedRoles(preferences.roles);
  const goals = roles.map(role => own(preferences.roleGoals,role) ? preferences.roleGoals[role] : '');
  return [roles, goals, effectiveFocusText(preferences), activeRules(preferences.categoryRules), preferences.timeZone || ''];
}
export function preferenceKey(preferences = {}) {
  const parts=basePreferenceParts(preferences);
  const rules = effectiveRules(preferences);
  if (rules.length) parts.push(rules);
  return JSON.stringify(parts);
}

export function effectiveFocusText(prefs, now = new Date()) {
  if (prefs.focusUntil && prefs.focusUntil < dateKey(now, prefs)) return '';
  return (prefs.focusText || '').trim();
}

export function effectiveRules(prefs, now = new Date()) {
  return Object.values(prefs.feedbackRules || {}).filter(rule => rule.status === 'active'
    && (!rule.until || rule.until >= dateKey(now, prefs))).sort((a,b) => b.updated - a.updated);
}

export function actionKinds(text) {
  const patterns = {回复:/回复|答复|回信|\breply\b|\brespond\b/i, 提交:/提交|递交|上传|交付|交材料|\bsubmit|\bupload/i,
    参加:/参加|出席|签到|到场|集合|\battend/i, 确认:/确认|核实|\bconfirm/i, 报名:/报名|注册|\bregister/i};
  return Object.keys(patterns).filter(kind => patterns[kind].test(text || ''));
}

export function ruleMatch(rule, mail) {
  const text = [mail.subject,mail.body].filter(Boolean).join('\n').toLowerCase();
  const terms = rule.keywords.split(/[,，、]/).map(term=>term.trim().toLowerCase()).filter(Boolean);
  if (!terms.some(term=>text.includes(term))) return {kind:'outside',reason:'未出现所选主题词'};
  if (rule.sender && mail.sender !== rule.sender) return {kind:'outside',reason:'发件人不在所选范围'};
  if (rule.action && !actionKinds(text).includes(rule.action)) return {kind:'near',reason:'主题相关，未出现所选行动'};
  if (rule.contains && !text.includes(rule.contains.toLowerCase())) return {kind:'near',reason:'主题相关，未出现限定的原文短语'};
  if (rule.personal && mail.participation === 'no') return {kind:'near',reason:'你已确认不参与'};
  if (rule.personal && mail.participation !== 'yes') return {kind:'unknown',reason:'主题和行动相符，参与意愿或资格尚未确认'};
  return {kind:'match',reason:[`命中主题词“${terms.find(term=>text.includes(term))}”`,rule.action,rule.personal?'已确认本人参与':''].filter(Boolean).join(' · ')};
}

export function appliedRule(mail, prefs) {
  return effectiveRules(prefs).find(rule => ruleMatch(rule,mail).kind === 'match');
}

const recipientRoles = [
  /^(?:选课学生|课程学生|学生|同学|本科生|研究生|硕士生|博士生|(?:graduate\s+|undergraduate\s+)?student(?:s)?)$/i,
  /^(?:课程助教|助教|(?:teaching|course) assistant(?:s)?|TA(?:s)?)$/i,
  /^(?:授课教师|任课教师|任课老师|教师|老师|teacher(?:s)?|instructor(?:s)?)$/i,
  /^(?:志愿者|volunteer(?:s)?)$/i,
  /^(?:参展人|参展者|参展同学|exhibitor(?:s)?)$/i,
  /^(?:组织者|主办方|organizer(?:s)?)$/i,
  /^(?:物业|物业员工|物业人员|property management(?: staff)?)$/i,
  /^(?:研究生项目组|项目办公室|项目组|programme offices?)$/i
];
function recipientRole(text) {
  const label=String(text??'').trim().replace(/^(?:各位|全体|所有|all\s+|the\s+)/i,'').trim();
  return recipientRoles.findIndex(pattern=>pattern.test(label));
}
function expresslyAssignedElsewhere(task,roles) {
  // Only an explicit named role in the action clause is strong enough to hide it.
  const evidence=(task.assignment?.quote || task.actionEvidence || '').trim();
  const clause=evidence.match(/^(?:请\s*)?([^，。！？：:；\n]{1,30}?)\s*(?:请|务必|必须|需要|须|应当|应|于|在|\bmust\b|\bare required to\b)/i);
  const directedTo=recipientRole(clause?.[1]);
  if(directedTo<0 || !roles.length)return false;
  const ownRoles=roles.map(recipientRole);
  return ownRoles.every(role=>role>=0 && role!==directedTo);
}
export function taskBucket(task, preferences = {}) {
  if (task.needsConfirmation === false) return 'mine';
  const assignment=task.assignment, roles=sortedRoles(preferences.roles);
  if(assignment?.scope!=='everyone' && expresslyAssignedElsewhere(task,roles))return 'reference';
  if(assignment && ['mine','reference'].includes(assignment.match) && (assignment.scope==='everyone' || JSON.stringify(task.assignmentRoles)===JSON.stringify(roles)))return assignment.match;
  return 'check';
}

export function visibleTasks(state) {
  return state.tasks.filter(task => !task.needsConfirmation || task.status !== 'pending' || task.manualTitle || task.manualDeadline
    || !task.sourceIds?.length || !task.sourceIds.every(id=>state.mailEdits?.[id]?.requiresAction===false));
}

export function createState({ source = 'outlook', emails = [], tasks = [] } = {}) {
  return {
    version: 1, source, emails: copy(emails), tasks: copy(tasks),
    preferences: { roles: [], roleGoals: {}, focusText: '', categoryRules: {} },
    focusOverrides: {}, summary: '', lastSyncAt: null, lastBatchIds: []
  };
}

const profileTopics = [
  {names:['科研','研究生','科研人员','研究人员','研究员'],categories:['科研'],terms:/科研|研究|课题|组会|实验室|论文|\bresearch\b|\blaboratory\b/i},
  {names:['活动','学院活动','校园活动'],categories:['学院活动','活动'],categoryExcludes:/[帐账]户活动|账号活动|帐号活动|\baccount activity\b/i,terms:/活动邀请|活动报名|校园活动|学院活动|开放日|音乐会|展览|展会|(?:报名|参加|举办|举行).{0,10}活动|\bevent\b|\bconcert\b|\bexhibition\b/i},
  {names:['课程','学生','大学生'],categories:['课程'],terms:/课程|作业|考试|选课|\bcourse\b|\bhomework\b|\bexam\b/i},
  {names:['教学','教师','老师','助教'],categories:['教学'],terms:/教学|授课|备课|批改|监考|\bteaching\b/i},
  {names:['求职','求职者'],categories:['求职'],terms:/求职|实习|招聘|面试|\binternship\b|\brecruitment\b|\binterview\b/i},
  {names:['学术会议'],categories:['学术会议'],terms:/学术会议|征稿|会议投稿|\bconference\b|call for papers/i},
  {names:['奖助'],categories:['奖助'],terms:/奖学金|奖助|资助|\bscholarship\b/i}
];
const profileExcludes = /暂时不|暂不|不用推荐|不再关注|不关注|不推荐|不列为?重点|不要|不需要|不考虑|排除|忽略/;
const profileStop = /(?:这个月|这周|当前|近期|暂时|暂|不用|推荐|请|帮我|希望|助手|优先|处理|重点看|重点|关注|留意|相关|方面|有关|邮件|信息|内容|事项|只|仅)/g;
const profileGeneric = new Set(['我的','自己','本人','我是','需要','可以','希望','关于','任务','需求','学生','同学','课程','系统','通知','提醒','安排','机会','准备','提交','交付','参加','确认','整理','查看']);
const profileSegmenter = typeof Intl.Segmenter === 'function' ? new Intl.Segmenter('zh',{granularity:'word'}) : null;
const profileTerms = ['组会','签到','开题','答辩','报名','选课','投稿','海报','奖学金','实习','招聘','面试'];

function profileTextMatch(text, email) {
  const haystack = `${email.subject || ''}\n${email.body || ''}\n${email.sender || ''}`.toLocaleLowerCase();
  // Older local classifications may mistake account activity for a campus event.
  const topicMatches=topic=>topic.terms.test(haystack)||(topic.categories.includes(email.category)&&!topic.categoryExcludes?.test(haystack));
  const match = value => {
    const cleaned=value.replace(profileExcludes,' ').replace(profileStop,' ').toLocaleLowerCase().trim();
    const phrases=cleaned.split(/[\s、和与及]+/).filter(word=>word.length>1);
    const exactTopics=phrases.map(word=>profileTopics.find(topic=>topic.names.includes(word)));
    if(phrases.length && exactTopics.every(Boolean))return exactTopics.some(topicMatches);
    if(phrases.some((word,index)=>!exactTopics[index]&&haystack.includes(word)))return true;
    if(exactTopics.some(topic=>topic&&topicMatches(topic)))return true;
    const words=profileSegmenter?[...profileSegmenter.segment(cleaned)].filter(part=>part.isWordLike).map(part=>part.segment):phrases.slice();
    words.push(...profileTerms.filter(term=>cleaned.includes(term)));
    const specific=words.filter(word=>word.length>1 && !profileGeneric.has(word) && !profileTopics.some(topic=>topic.names.includes(word)));
    // A specific subject such as “数据库课程” must not expand to every course.
    if(specific.length)return specific.some(word=>haystack.includes(word));
    return profileTopics.some(topic=>topic.names.some(name=>cleaned.includes(name)) && topicMatches(topic));
  };
  const clauses=String(text || '').split(/[，,。；;\n]+/).map(s=>s.trim()).filter(Boolean);
  const positive=clauses.filter(s=>!profileExcludes.test(s));
  return {excluded:clauses.some(s=>profileExcludes.test(s)&&match(s)),positive:positive.length>0,matched:positive.some(match)};
}

/** Recompute interest locally; matching an interest never confirms a task's owner. */
export function localProfileFocus(email, preferences = {}) {
  const focusText=effectiveFocusText(preferences), recent=profileTextMatch(focusText,email);
  if(recent.excluded)return {active:true,focus:false,reason:'当前重点中已排除这类内容。'};
  if(recent.positive)return {active:true,focus:recent.matched,reason:recent.matched?'本地匹配当前重点。':'本地未匹配当前重点。'};
  const roles=sortedRoles(preferences.roles);
  for(const role of roles){
    const goal=profileTextMatch(preferences.roleGoals?.[role],email);
    if(goal.excluded)continue;
    const matched=goal.positive?goal.matched:profileTextMatch(role,email).matched;
    if(matched)return {active:true,focus:true,reason:goal.positive?`本地匹配「${role}」的任务需求。`:`本地匹配身份「${role}」。`};
  }
  return {active:roles.length>0,focus:false,reason:'本地未匹配已保存的身份与任务需求。'};
}

/** Local preview uses keywords only; it never rewrites urgency or deadlines. */
export function focusFor(email, preferences = {}, overrides = {}) {
  if (typeof overrides[email.id] === 'boolean') return overrides[email.id];
  const learned = appliedRule(email,preferences);
  if (learned) return learned.focus;
  const rule = preferences.categoryRules?.[email.category];
  if (typeof rule === 'boolean') return rule;
  const focusText = effectiveFocusText(preferences);
  const sameContext=email.analysisBaseKey ? email.analysisBaseKey===JSON.stringify(basePreferenceParts(preferences)) : email.analysisPreferenceKey ? email.analysisPreferenceKey===JSON.stringify(basePreferenceParts(preferences)) : !Object.keys(preferences.roleGoals || {}).length;
  if (email.analysisProvider !== 'local' && sameContext && email.analysisFocusText === focusText
    && JSON.stringify(email.analysisRoles) === JSON.stringify(sortedRoles(preferences.roles))
    && JSON.stringify(email.analysisCategoryRules) === JSON.stringify(activeRules(preferences.categoryRules))) return Boolean(email.focus);
  const local=localProfileFocus(email,preferences);
  return local.active ? local.focus : Boolean(email.baselineFocus ?? email.focus);
}

export function dateKey(value, { timeZone = 'Asia/Shanghai' } = {}) {
  if (!value) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
  const date = new Date(value);
  if (!Number.isFinite(date.getTime())) return '';
  const parts = new Intl.DateTimeFormat('en-CA', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(date);
  const get = type => parts.find(part => part.type === type)?.value;
  return `${get('year')}-${get('month')}-${get('day')}`;
}

export function filteredEmails(state, { query = '', category = '', focus = 'all', date = '', workflow = 'all', kind = '', timeZone = 'Asia/Shanghai' } = {}) {
  const text = String(query).trim().toLocaleLowerCase();
  const byMail = new Map();
  for (const task of visibleTasks({...state,tasks:state.tasks || []})) for (const id of task.sourceIds || []) {
    if (!byMail.has(id)) byMail.set(id,[]);
    byMail.get(id).push(task);
  }
  return state.emails.filter(email => {
    const focused = focusFor(email, state.preferences, state.focusOverrides);
    const related = byMail.get(email.id) || [];
    const active = related.filter(t=>!['done','ignored'].includes(t.status) && taskBucket(t,state.preferences)!=='reference');
    const needsAction = active.length>0 || (!related.length && email.requiresAction===true);
    const uncertain = active.some(t=>taskBucket(t,state.preferences)==='check' || (!t.dueAt && !t.dateOnly))
      || (!related.length && email.requiresAction!==false && email.urgency==='gray');
    if (workflow==='action' && !needsAction || workflow==='check' && !uncertain) return false;
    if (kind && !active.some(t=>{
      const specific=actionKinds(t.actionEvidence || t.title);
      return (specific.length?specific:actionKinds(t.assignment?.quote || email.evidence)).includes(kind);
    }) && !(!related.length && needsAction && actionKinds(email.evidence).includes(kind))) return false;
    return (!text || `${email.subject} ${email.sender} ${email.summary || ''} ${email.body || ''}`.toLocaleLowerCase().includes(text))
      && (!category || category === 'all' || email.category === category)
      && (!date || dateKey(email.receivedAt, { timeZone }) === date)
      && (!['focus', 'focused', 'yes'].includes(focus) || focused)
      && (!['normal', 'unfocused', 'no'].includes(focus) || !focused);
  });
}

function comparison(before, next) {
  const was = new Set(before.emails.filter(email => focusFor(email, before.preferences, before.focusOverrides)).map(email => email.id));
  const added = [], removed = [];
  for (const email of next.emails) {
    const focused = focusFor(email, next.preferences, next.focusOverrides);
    if (focused && !was.has(email.id)) added.push(copy(email));
    if (!focused && was.has(email.id)) removed.push(copy(email));
  }
  return { next, added, removed };
}

export function previewCorrection(state, { ids = [], focus, scope = 'message' } = {}) {
  if (focus !== null && typeof focus !== 'boolean') throw new TypeError('请选择是否列为重点，或恢复默认。');
  if (!['message', 'category'].includes(scope)) throw new TypeError('不支持的纠正范围。');
  const next = copy(state);
  next.focusOverrides ||= {};
  next.preferences.categoryRules ||= {};
  const chosen = new Set(ids);
  for (const email of next.emails.filter(email => chosen.has(email.id))) {
    if (scope === 'message') {
      if (focus === null) delete next.focusOverrides[email.id];
      else next.focusOverrides[email.id] = focus;
    }
    else {
      if (focus === null) delete next.preferences.categoryRules[email.category];
      else next.preferences.categoryRules[email.category] = focus;
      delete next.focusOverrides[email.id];
    }
  }
  return comparison(state, next);
}

export function previewPreferences(state, preferences) {
  const next = copy(state);
  next.preferences = { ...next.preferences, ...copy(preferences), categoryRules: copy(preferences.categoryRules ?? next.preferences.categoryRules ?? {}) };
  return comparison(state, next);
}

// Keep the latest provider value separately so removing a correction uses today's suggestion.
export function applyMailEdits(state) {
  for (const mail of state.emails) {
    const edit = state.mailEdits?.[mail.id];
    if (edit?.category || mail.suggestedCategory) {
      mail.suggestedCategory ||= mail.category || '其他';
      mail.category = edit?.category || mail.suggestedCategory;
    }
    if (edit?.participation) mail.participation = edit.participation;
    else delete mail.participation;
    if (typeof edit?.requiresAction==='boolean' || own(mail,'suggestedAction')) {
      if (!own(mail,'suggestedAction')) mail.suggestedAction=mail.requiresAction;
      mail.requiresAction=edit?.requiresAction ?? mail.suggestedAction;
    }
  }
  return state;
}

// All intervals are half-open. Only completed inbox scans establish coverage.
export function recordCoverage(intervals = [], since, until) {
  const start = since ? Date.parse(since) : 0, end = Date.parse(until);
  if (!Number.isFinite(start) || !Number.isFinite(end) || end <= start) return intervals;
  const merged = [];
  for (const [a,b] of [...intervals,[start,end]].sort((a,b)=>a[0]-b[0])) {
    const last = merged.at(-1);
    if (last && a <= last[1]) last[1] = Math.max(last[1],b);
    else merged.push([a,b]);
  }
  return merged;
}

export function coverageGaps(intervals = [], now = Date.now()) {
  const gaps = intervals.slice(1).map(([start],i)=>[intervals[i][1],start]);
  const last = intervals.at(-1), recentStart = Number(now)-7*86400000;
  if (last && last[1]<recentStart) gaps.push([last[1],recentStart]);
  return gaps;
}

const normalizedTitle = title => String(title || '').toLocaleLowerCase().replace(/[\s\p{P}\p{S}]/gu, '');
const validTime = value => typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:\d{2})$/.test(value) && Number.isFinite(Date.parse(value));
const validDateOnly = value => typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value) && Number.isFinite(Date.parse(value + 'T00:00:00Z')) && new Date(value + 'T00:00:00Z').toISOString().slice(0, 10) === value;
const overlap = (left = [], right = []) => left.some(id => right.includes(id));
const hash = text => { let value = 2166136261; for (const ch of text) value = Math.imul(value ^ ch.charCodeAt(0), 16777619); return (value >>> 0).toString(36); };

/** Merge a successful scan. Local task status, personal reminders and overrides survive. */
export function mergeAnalysis(state, analysis, originalEmails = []) {
  const next = copy(state);
  const provider = analysis.analysisProvider || 'model';
  const analyzedIds = new Set(originalEmails.map(email => email.id));
  // A successful model pass replaces untouched local candidates for this batch.
  // Confirmed, completed, ignored or edited tasks are user records and survive.
  if (provider === 'model' && analyzedIds.size && Array.isArray(analysis.tasks)) {
    next.tasks = next.tasks.filter(task => !(task.analysisProvider === 'local' && task.status === 'pending'
      && task.needsConfirmation === true && !task.manualTitle && !task.manualDeadline && !task.reminderAt && !task.pinned && !task.snoozeUntil
      && Array.isArray(task.sourceIds) && task.sourceIds.length && task.sourceIds.every(id => analyzedIds.has(id))));
  }
  const mails = new Map(next.emails.map(email => [email.id, email]));
  for (const source of originalEmails) {
    if (!source?.id) continue;
    mails.set(source.id, { ...mails.get(source.id), ...copy(source) });
  }
  for (const result of analysis.emails || []) {
    const email = mails.get(result.id);
    if (!email) continue;
    for (const field of ['category', 'summary', 'reason']) if (typeof result[field] === 'string') email[field] = result[field];
    if (typeof result.category === 'string') email.suggestedCategory = result.category;
    if (typeof result.nextStep === 'string') email.nextStep = result.nextStep;
    else delete email.nextStep;
    email.analysisProvider = result.analysisProvider || analysis.analysisProvider || 'model';
    const parsingZone = result.analysisTimeZone || email.analysisTimeZone || analysis.timeZone;
    if (typeof parsingZone === 'string') {
      try { email.analysisTimeZone = new Intl.DateTimeFormat('en', { timeZone: parsingZone }).resolvedOptions().timeZone; } catch { /* Keep the previous interpretation when a provider returns an invalid zone. */ }
    }
    if (typeof result.requiresAction === 'boolean') email.suggestedAction = email.requiresAction = result.requiresAction;
    if (own(labels, result.urgency)) email.urgency = result.urgency;
    if (typeof result.focus === 'boolean') {
      if (!own(email, 'baselineFocus')) email.baselineFocus = Boolean(email.focus);
      email.analysisPreferenceKey = preferenceKey(state.preferences);
      email.analysisBaseKey = JSON.stringify(basePreferenceParts(state.preferences));
      email.focus = result.focus;
      email.analysisFocusText = effectiveFocusText(state.preferences);
      email.analysisRoles = sortedRoles(state.preferences.roles);
      email.analysisCategoryRules = activeRules(state.preferences.categoryRules);
    }
    if (typeof result.evidence === 'string') email.evidence = email.body?.includes(result.evidence) ? result.evidence : '';
  }
  next.emails = [...mails.values()].sort((a, b) => (Date.parse(b.receivedAt) || 0) - (Date.parse(a.receivedAt) || 0));
  applyMailEdits(next);
  const refreshed = new Set();
  for (const result of analysis.tasks || []) {
    if (!result?.title?.trim() || !Array.isArray(result.sourceIds)) continue;
    const sourceIds = [...new Set(result.sourceIds.filter(id => mails.has(id)))];
    if (!sourceIds.length) continue;
    let existing = next.tasks.find(task => task.id === result.id && (task.manualTitle || normalizedTitle(task.title) === normalizedTitle(result.title)) && overlap(task.sourceIds, sourceIds));
    existing ||= next.tasks.find(task => (normalizedTitle(task.title) === normalizedTitle(result.title) || (task.manualTitle && normalizedTitle(task.originalTitle) === normalizedTitle(result.title))) && overlap(task.sourceIds, sourceIds));
    if (!existing && result.assignment?.quote) {
      const matches = next.tasks.filter(task => task.assignment?.quote === result.assignment.quote
        && task.assignment.audience === result.assignment.audience && overlap(task.sourceIds, sourceIds) && !refreshed.has(task.id));
      const siblings = analysis.tasks.filter(t => t.assignment?.quote === result.assignment.quote && t.assignment.audience === result.assignment.audience && overlap(t.sourceIds, sourceIds));
      if (matches.length === 1 && siblings.length === 1) existing = matches[0];
    }
    if (!existing) {
      // Providers may rename both the task and its ID. Use a shared source clause
      // and a unique action type, keeping sibling actions in the same mail distinct.
      const kinds=actionKinds(result.title);
      const clause=result.assignment?.quote || result.actionEvidence || result.deadlineEvidence;
      if (kinds.length===1 && clause) {
        const sameAction=t=>actionKinds(t.actionEvidence || t.originalTitle || t.title).includes(kinds[0]) && overlap(t.sourceIds,sourceIds);
        const siblings=analysis.tasks.filter(sameAction);
        const matches=next.tasks.filter(t=>!refreshed.has(t.id) && sameAction(t)
          && [t.actionEvidence,t.assignment?.quote,t.deadlineEvidence].some(q=>q && (clause.includes(q) || q.includes(clause))));
        if (siblings.length===1 && matches.length===1) existing=matches[0];
      }
    }
    const roleFields = result.assignment ? { assignment: copy(result.assignment), assignmentRoles: sortedRoles(state.preferences.roles), assignmentContext: preferenceKey(state.preferences) } : {};
    const dueAt = validTime(result.dueAt) ? result.dueAt : null;
    const dateOnly = validDateOnly(result.dateOnly) ? result.dateOnly : null;
    if (existing) {
      refreshed.add(existing.id);
      existing.suggestedTitle = result.title.trim();
      if (result.actionEvidence) existing.actionEvidence = result.actionEvidence;
      if (provider === 'model') {
        if (!result.assignment) delete existing.assignment;
        Object.assign(existing, roleFields);
        if (!existing.manualTitle) existing.title = result.title.trim();
      }
      if (existing.manualDeadline) {
        existing.suggestedDueAt = dueAt;
        existing.suggestedDateOnly = dueAt ? null : dateOnly;
      } else {
        if (dueAt && existing.dueAt && dueAt !== existing.dueAt) existing.previousDueAt = existing.dueAt;
        else if (!existing.previousDueAt && validTime(result.previousDueAt)) existing.previousDueAt = result.previousDueAt;
        existing.dueAt = dueAt || existing.dueAt || null;
        if (dueAt) existing.dateOnly = null;
        else if (dateOnly) { existing.dateOnly = dateOnly; existing.dueAt = null; }
      }
      if (!own(existing, 'needsConfirmation') && typeof result.needsConfirmation === 'boolean') existing.needsConfirmation = result.needsConfirmation;
      existing.analysisProvider = result.analysisProvider || analysis.analysisProvider || 'model';
      if (typeof result.deadlineEvidence === 'string' && sourceIds.some(id => mails.get(id)?.body?.includes(result.deadlineEvidence))) existing[existing.manualDeadline ? 'suggestedDeadlineEvidence' : 'deadlineEvidence'] = result.deadlineEvidence;
      existing.sourceIds = [...new Set([...existing.sourceIds, ...sourceIds])];
      // Human-controlled completion, reminders and titles intentionally survive re-analysis.
    } else {
      let id = typeof result.id === 'string' && result.id ? result.id : `task-${hash(sourceIds.join('|') + result.title)}`;
      if (next.tasks.some(task => task.id === id)) id = `${id}-${hash(sourceIds.join('|') + result.title)}`;
      refreshed.add(id);
      next.tasks.push({ id, ...roleFields, title: result.title.trim(), actionEvidence:result.actionEvidence || '', dueAt, dateOnly: dueAt ? null : dateOnly, status: 'pending', sourceIds,
        previousDueAt: validTime(result.previousDueAt) ? result.previousDueAt : null, reminderAt: null,
        needsConfirmation: result.needsConfirmation !== false, analysisProvider: result.analysisProvider || analysis.analysisProvider || 'model',
        deadlineEvidence: typeof result.deadlineEvidence === 'string' && sourceIds.some(id => mails.get(id)?.body?.includes(result.deadlineEvidence)) ? result.deadlineEvidence : '' });
    }
  }
  // Remove obsolete candidates only when their provider reanalysed the whole source set.
  // Keep personal edits, confirmations and every out-of-scope item.
  if (['local','model'].includes(provider) && analyzedIds.size && Array.isArray(analysis.tasks)) {
    next.tasks = next.tasks.filter(t => refreshed.has(t.id) || t.analysisProvider !== provider ||
      t.status !== 'pending' || !t.needsConfirmation || t.manualTitle || t.manualDeadline || t.reminderAt || t.pinned || t.snoozeUntil ||
      !t.sourceIds?.length || t.sourceIds.some(id => !analyzedIds.has(id)));
  }
  if (typeof analysis.summary === 'string') {
    next.summary = analysis.summary;
    next.summaryPreferences = preferenceKey(state.preferences);
  }
  next.analysisProvider = analysis.analysisProvider || 'model';
  next.lastSyncAt = validTime(analysis.analyzedAt) ? analysis.analyzedAt : new Date().toISOString();
  next.lastBatchIds = [...new Set(originalEmails.map(email => email.id))];
  return next;
}

export const urgencyLabel = urgency => labels[urgency] || labels.gray;
export function formatDate(value, { time = true, timeZone = 'Asia/Shanghai', year = false } = {}) {
  if (!value) return '时间待确认';
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) { const [fullYear, month, day] = value.split('-'); return `${year ? fullYear + '年' : ''}${Number(month)}月${Number(day)}日`; }
  const date = new Date(value);
  if (!Number.isFinite(date.getTime())) return '时间待确认';
  return new Intl.DateTimeFormat('zh-CN', { timeZone, ...(year ? { year: 'numeric' } : {}), month: 'long', day: 'numeric', ...(time ? { hour: '2-digit', minute: '2-digit', hourCycle: 'h23' } : {}) }).format(date);
}

/** History contains field patches, never snapshots of a mailbox. */
export const makeHistory = () => ({ past: [], future: [] });
const equal = (left, right) => JSON.stringify(left) === JSON.stringify(right);
const snapshot = (object, key) => own(object, key) ? { exists: true, value: copy(object[key]) } : { exists: false };
function fieldChanges(before, after, target, id) {
  return [...new Set([...Object.keys(before || {}), ...Object.keys(after || {})])].filter(key => !equal(snapshot(before, key), snapshot(after, key)))
    .map(key => ({ target, id, key, before: snapshot(before, key), after: snapshot(after, key) }));
}
export function commit(history, before, after, label = '修改') {
  const changes = fieldChanges(before.focusOverrides, after.focusOverrides, 'focusOverrides');
  changes.push(...fieldChanges(before.mailEdits,after.mailEdits,'mailEdits'));
  changes.push(...fieldChanges(before.preferences.feedbackRules,after.preferences.feedbackRules,'feedbackRules'));
  for (const key of ['roles', 'roleGoals', 'focusText', 'focusUntil', 'setupSeen', 'timeZone']) if (!equal(snapshot(before.preferences, key), snapshot(after.preferences, key)))
    changes.push({ target: 'preferences', key, before: snapshot(before.preferences, key), after: snapshot(after.preferences, key) });
  changes.push(...fieldChanges(before.preferences.categoryRules, after.preferences.categoryRules, 'categoryRules'));
  const oldTasks = new Map(before.tasks.map(task => [task.id, task]));
  const newTasks = new Map(after.tasks.map(task => [task.id, task]));
  for (const id of new Set([...oldTasks.keys(), ...newTasks.keys()])) {
    const oldTask = oldTasks.get(id), newTask = newTasks.get(id);
    if (oldTask && newTask) {
      const fields=fieldChanges(oldTask, newTask, 'task', id);
      if(fields.some(f=>f.key==='manualDeadline'))for(const key of ['dueAt','dateOnly']){
        if(!fields.some(f=>f.key===key))fields.push({target:'task',id,key,before:snapshot(oldTask,key),after:snapshot(newTask,key)});
      }
      changes.push(...fields);
    }
    else changes.push({ target: 'taskEntity', id, before: oldTask ? { exists: true, value: copy(oldTask) } : { exists: false }, after: newTask ? { exists: true, value: copy(newTask) } : { exists: false } });
  }
  if (!changes.length) return copy(history);
  return { past: [...copy(history.past), { id: `${Date.now()}-${hash(label + JSON.stringify(changes))}`, label, at: new Date().toISOString(), changes }].slice(-50), future: [] };
}

function applyChanges(state, changes, direction) {
  const next = copy(state);
  const restored=new Map();
  for(const field of changes.filter(f=>f.target==='task' && ['manualDeadline','manualTitle'].includes(f.key))){
    const task=next.tasks.find(t=>t.id===field.id);
    if(task && equal(snapshot(task,field.key),field[direction==='before'?'after':'before'])){
      const flags=restored.get(field.id)||{};flags[field.key]=Boolean(field[direction].value);restored.set(field.id,flags);
    }
  }
  for (const change of changes) {
    const desired = change[direction], expected = change[direction === 'before' ? 'after' : 'before'];
    if (change.target === 'taskEntity') {
      const index = next.tasks.findIndex(task => task.id === change.id);
      const current = index >= 0 ? { exists: true, value: next.tasks[index] } : { exists: false };
      // A newer scan may have altered this task; do not delete/replace that newer record.
      if (!equal(current, expected)) continue;
      if (desired.exists && index >= 0) next.tasks[index] = copy(desired.value);
      else if (desired.exists) next.tasks.push(copy(desired.value));
      else if (index >= 0) next.tasks.splice(index, 1);
      continue;
    }
    let target;
    if (change.target === 'task') target = next.tasks.find(task => task.id === change.id);
    else if (change.target === 'feedbackRules') target = next.preferences.feedbackRules ||= {};
    else if (change.target === 'categoryRules') target = next.preferences.categoryRules ||= {};
    else target = next[change.target] ||= {};
    const flags=change.target==='task' && restored.get(change.id);
    const restoringManual=flags && (flags.manualTitle && change.key==='title' || flags.manualDeadline && ['dueAt','dateOnly'].includes(change.key));
    if (!target || (!restoringManual && !equal(snapshot(target, change.key), expected))) continue;
    if (desired.exists) target[change.key] = copy(desired.value);
    else delete target[change.key];
  }
  for (const task of next.tasks) {
    const flags=restored.get(task.id);
    if (flags?.manualDeadline===false && own(task,'suggestedDueAt')) {
      task.dueAt=task.suggestedDueAt; task.dateOnly=task.suggestedDateOnly;
      if (own(task,'suggestedDeadlineEvidence')) task.deadlineEvidence=task.suggestedDeadlineEvidence;
    }
    if (flags?.manualTitle===false && task.suggestedTitle) task.title=task.suggestedTitle;
  }
  return applyMailEdits(next);
}
export function undo(state, history) {
  const entry = history.past.at(-1);
  if (!entry) return { state: copy(state), history: copy(history), label: '' };
  return { state: applyChanges(state, entry.changes, 'before'), history: { past: copy(history.past.slice(0, -1)), future: [...copy(history.future), copy(entry)] }, label: entry.label };
}
export function redo(state, history) {
  const entry = history.future.at(-1);
  if (!entry) return { state: copy(state), history: copy(history), label: '' };
  return { state: applyChanges(state, entry.changes, 'after'), history: { past: [...copy(history.past), copy(entry)], future: copy(history.future.slice(0, -1)) }, label: entry.label };
}
