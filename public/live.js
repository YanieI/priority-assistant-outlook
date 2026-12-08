/** Local, conservative helpers for real mail. No sample clock, remote calls or generated facts. */
import { focusFor } from './core.js';

const DAY = 86_400_000;
const pad = value => String(value).padStart(2, '0');
const validDate = value => value != null && Number.isFinite(new Date(value).getTime());
const hash = text => { let value = 2166136261; for (const char of text) value = Math.imul(value ^ char.charCodeAt(0), 16777619); return (value >>> 0).toString(36); };

export function resolvedTimeZone(timeZone = 'Asia/Shanghai') {
  try { return new Intl.DateTimeFormat('en', { timeZone }).resolvedOptions().timeZone; }
  catch { return 'Asia/Shanghai'; }
}
export function zonedParts(value, timeZone = 'Asia/Shanghai') {
  if (!validDate(value)) return null;
  const parts = new Intl.DateTimeFormat('en-CA', { timeZone: resolvedTimeZone(timeZone), year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' }).formatToParts(new Date(value));
  return Object.fromEntries(parts.filter(part => ['year', 'month', 'day', 'hour', 'minute', 'second'].includes(part.type)).map(part => [part.type, Number(part.value)]));
}
function ymd(parts) { return `${parts.year}-${pad(parts.month)}-${pad(parts.day)}`; }
function calendarValid(parts) {
  const value = new Date(Date.UTC(parts.year, parts.month - 1, parts.day));
  return value.getUTCFullYear() === parts.year && value.getUTCMonth() + 1 === parts.month && value.getUTCDate() === parts.day;
}
function shiftDate(parts, days) {
  const date = new Date(Date.UTC(parts.year, parts.month - 1, parts.day + days));
  return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() };
}
/** Resolve wall time to an instant without assuming the execution host's timezone. */
export function zonedInstant(parts, timeZone = 'Asia/Shanghai') {
  if (!calendarValid(parts) || parts.hour < 0 || parts.hour > 23 || parts.minute < 0 || parts.minute > 59) return null;
  const wall = Date.UTC(parts.year, parts.month - 1, parts.day, parts.hour, parts.minute);
  let timestamp = wall;
  for (let attempt = 0; attempt < 4; attempt++) {
    const local = zonedParts(timestamp, timeZone);
    const localWall = Date.UTC(local.year, local.month - 1, local.day, local.hour, local.minute, local.second);
    const next = timestamp + wall - localWall;
    if (next === timestamp) break;
    timestamp = next;
  }
  const check = zonedParts(timestamp, timeZone);
  if (['year', 'month', 'day', 'hour', 'minute'].some(key => check[key] !== parts[key])) return null;
  // Ambiguous daylight-saving wall times require a human or explicit timezone offset.
  if ([-1, 1].some(direction => {
    const alternate = zonedParts(timestamp + direction * 3_600_000, timeZone);
    return ['year', 'month', 'day', 'hour', 'minute'].every(key => alternate[key] === parts[key]);
  })) return null;
  return new Date(timestamp).toISOString();
}
function numberFromChinese(value) {
  if (/^\d+$/.test(value)) return Number(value);
  const digits = { 零: 0, 〇: 0, 一: 1, 二: 2, 两: 2, 三: 3, 四: 4, 五: 5, 六: 6, 七: 7, 八: 8, 九: 9 };
  if (value === '十') return 10;
  if (value.includes('十')) { const [tens, units] = value.split('十'); return (tens ? digits[tens] : 1) * 10 + (units ? digits[units] : 0); }
  return digits[value];
}
function clockMatches(text) {
  const pattern = /(上午|下午|晚上|中午|凌晨|早上)?\s*(\d{1,2})[:：](\d{2})\s*(am\b|pm\b)?|(?:(上午|下午|晚上|中午|凌晨|早上)\s*)?([零〇一二两三四五六七八九十\d]{1,3})\s*[点时](?:(半|一刻|三刻)|([零〇一二两三四五六七八九十\d]{1,3})\s*分?)?|\b(\d{1,2})\s*(am|pm)\b/gi;
  return [...text.matchAll(pattern)].map(match => {
    const period = match[1] || match[5] || '';
    let hour = numberFromChinese(match[2] || match[6] || match[9]);
    const minute = match[3] != null ? Number(match[3]) : match[7] === '半' ? 30 : match[7] === '一刻' ? 15 : match[7] === '三刻' ? 45 : match[8] ? numberFromChinese(match[8]) : 0;
    const meridiem=(match[4] || match[10] || '').toLowerCase();
    if(meridiem)hour=hour>=1 && hour<=12 ? hour%12+(meridiem==='pm'?12:0) : NaN;
    if (['下午', '晚上'].includes(period) && hour < 12) hour += 12;
    if (period === '中午' && hour < 11) hour += 12;
    if (['上午', '凌晨', '早上'].includes(period) && hour === 12) hour = 0;
    return { index: match.index, length: match[0].length, hour, minute, text: match[0] };
  }).filter(match => Number.isInteger(match.hour) && match.hour >= 0 && match.hour <= 23 && Number.isInteger(match.minute) && match.minute >= 0 && match.minute <= 59);
}
function dateMatches(text, receivedAt, timeZone) {
  const base = zonedParts(receivedAt, timeZone);
  const matches = [];
  const pattern = /(?:(\d{4})\s*年\s*)?(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]?|(\d{4})[-/](\d{1,2})[-/](\d{1,2})|(今天|明天|后天|今晚|明早)|(本|这|下)?(?:周|星期|礼拜)([一二三四五六日天])/g;
  for (const match of text.matchAll(pattern)) {
    let parts;
    if (match[2] || match[5]) {
      const month = Number(match[2] || match[5]), day = Number(match[3] || match[6]);
      let year = Number(match[1] || match[4]) || base?.year;
      if (!year) continue;
      if (!match[1] && !match[4] && base.month >= 11 && month <= 2) year++;
      if (!match[1] && !match[4] && base.month <= 2 && month >= 11 && /去年|原定|上次|已于/.test(text.slice(Math.max(0, match.index - 10), match.index))) year--;
      parts = { year, month, day };
    } else if (base && match[7]) parts = shiftDate(base, { 今天: 0, 今晚: 0, 明天: 1, 明早: 1, 后天: 2 }[match[7]]);
    else if (base && match[9]) {
      const target = '一二三四五六日'.indexOf(match[9] === '天' ? '日' : match[9]);
      const dayOfWeek = (new Date(Date.UTC(base.year, base.month - 1, base.day)).getUTCDay() + 6) % 7;
      const delta = match[8] === '下' ? 7 - dayOfWeek + target : match[8] ? target - dayOfWeek : (target - dayOfWeek + 7) % 7;
      parts = shiftDate(base, delta);
    }
    if (parts && calendarValid(parts)) matches.push({ ...parts, index: match.index, length: match[0].length, text: match[0] });
  }
  const months=['January','February','March','April','May','June','July','August','September','October','November','December'];
  const monthDay=/\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{1,2})(?:st|nd|rd|th)?\b(?:,?\s+(\d{4})\b)?/gi;
  for(const match of text.matchAll(monthDay)){
    const month=months.findIndex(name=>name.toLowerCase()===match[1].toLowerCase())+1;
    const year=Number(match[3]) || (base && base.year+Number(base.month>=11 && month<=2));
    const parts={year,month,day:Number(match[2])};
    if(year && calendarValid(parts))matches.push({...parts,index:match.index,length:match[0].length,text:match[0]});
  }
  return matches.sort((a,b)=>a.index-b.index);
}

/** The returned date is fixed against the received timestamp, never against today's clock. */
export function extractDeadline(text, { receivedAt, timeZone = 'Asia/Shanghai' } = {}) {
  const dates = dateMatches(String(text), receivedAt, timeZone);
  const clocks = clockMatches(String(text));
  if (!dates.length) return { dueAt: null, dateOnly: null, previousDueAt: null, evidence: '', ambiguous: clocks.length > 0 };
  const rescheduled = /提前|推迟|改为|改至|调整为|调整至|变更为/.test(text);
  const unique = new Set(dates.map(ymd));
  if (unique.size > 1 && !rescheduled) return { dueAt: null, dateOnly: null, previousDueAt: null, evidence: text, ambiguous: true };
  const selectedDate = dates.at(-1);
  if (!clocks.length) return { dueAt: null, dateOnly: ymd(selectedDate), previousDueAt: null, evidence: selectedDate.text, ambiguous: false };
  if (clocks.length > 1 && !rescheduled) return { dueAt: null, dateOnly: ymd(selectedDate), previousDueAt: null, evidence: text, ambiguous: true };
  const selectedClock = clocks.at(-1);
  const dueAt = zonedInstant({ ...selectedDate, ...selectedClock }, timeZone);
  const oldClock = rescheduled && clocks.length > 1 ? clocks[0] : null;
  const oldDate = rescheduled && dates.length > 1 ? dates[0] : selectedDate;
  const previousDueAt = oldClock ? zonedInstant({ ...oldDate, ...oldClock }, timeZone) : null;
  return { dueAt, dateOnly: dueAt ? null : ymd(selectedDate), previousDueAt, evidence: text, ambiguous: !dueAt };
}

const deadlineCue = /截止|最迟|不得晚于|最后期限|\b(?:ddl|deadline|no later than|due (?:date|by|on))\b|\bdue\s+(?=\w{3,9}\s+\d|20\d{2}[-/])|(?:提交|报名|回复|上传|缴费|确认|完成).{0,45}(?:之前|前)(?!后)|(?:之前|前)(?:[，、, ]|完成|务必|请|须)*(?:提交|报名|回复|上传|缴费|确认)|\b(?:submit|apply|register|respond|reply|upload|pay)\b.{0,70}\bby\b/i;
function explicitDeadlineClause(clause) {
  return deadlineCue.test(clause) && !/另行通知|时间待定|暂无截止|无截止|取消截止|no deadline|deadline\s+tbd/i.test(clause)
    && (!/(?:原|此前|过去)(?:定|计划的)?截止/.test(clause) || /改为|改至|调整|延长|推迟|提前|变更/.test(clause));
}
export function mailDeadlines(mail, tasks = [], timeZone = 'Asia/Shanghai') {
  const body=String(mail.body || '');
  const parsing={receivedAt:mail.receivedAt,timeZone:mail.analysisTimeZone || timeZone};
  const dates=new Map();
  const add=({dueAt,dateOnly})=>{
    if(dueAt || dateOnly)dates.set(dueAt?new Date(dueAt).toISOString():dateOnly,{dueAt,dateOnly});
  };
  for(const task of tasks){
    if(!task.sourceIds?.includes(mail.id))continue;
    const evidence=task.manualDeadline?task.suggestedDeadlineEvidence || task.deadlineEvidence:task.deadlineEvidence;
    if(!evidence || !body.includes(evidence) || !explicitDeadlineClause(evidence))continue;
    add(extractDeadline(evidence,parsing));
  }
  for(const clause of `${mail.subject || ''}\n${body}`.split(/[。！？；;\r\n]+/)){
    if(!explicitDeadlineClause(clause))continue;
    add(extractDeadline(clause,parsing));
  }
  // A date-only mention and a full timestamp on that same local day are duplicates.
  for(const deadline of dates.values())if(deadline.dueAt)dates.delete(dateKeyFor(deadline.dueAt,parsing.timeZone));
  return [...dates.values()].sort((a,b)=>(a.dueAt || a.dateOnly).localeCompare(b.dueAt || b.dateOnly));
}

function dateKeyFor(value, timeZone) {
  if (/^\d{4}-\d{2}-\d{2}$/.test(String(value))) return value;
  const parts = zonedParts(value, timeZone);
  return parts ? ymd(parts) : '';
}
export function taskTiming(task, { now = new Date(), timeZone = 'Asia/Shanghai' } = {}) {
  const completed = task.status === 'done';
  const ignored = task.status === 'ignored';
  const dueAt = validDate(task.dueAt) ? task.dueAt : null;
  const dateKey = dueAt ? dateKeyFor(dueAt, timeZone) : dateKeyFor(task.dateOnly, timeZone);
  const today = dateKeyFor(now, timeZone);
  const relativeDay = dateKey && today ? Math.round((Date.parse(dateKey + 'T00:00:00Z') - Date.parse(today + 'T00:00:00Z')) / DAY) : null;
  const remainingMs = dueAt ? Date.parse(dueAt) - new Date(now).getTime() : null;
  const overdue = !completed && !ignored && (dueAt ? remainingMs < 0 : relativeDay != null && relativeDay < 0);
  if (ignored) return { code: 'green', label: '已忽略', completed: false, ignored: true, overdue: false, dateKey, relativeDay, remainingMs };
  if (completed) return { code: 'green', label: '已完成', completed, overdue: false, dateKey, relativeDay, remainingMs };
  if (overdue) return { code: 'red', label: '已逾期', completed, overdue, dateKey, relativeDay, remainingMs };
  if (dueAt) return { code: remainingMs <= 24 * 3_600_000 ? 'red' : remainingMs <= 3 * DAY ? 'yellow' : 'green', label: remainingMs <= 24 * 3_600_000 ? '现在看' : remainingMs <= 3 * DAY ? '需安排' : '暂无迫近', completed, overdue, dateKey, relativeDay, remainingMs };
  if (dateKey) return { code: 'gray', label: relativeDay === 0 ? '今天 · 时间待确认' : '时间待确认', completed, overdue, dateKey, relativeDay, remainingMs: null };
  return { code: 'gray', label: '日期待确认', completed, overdue: false, dateKey: '', relativeDay: null, remainingMs: null };
}
export function taskDateLabel(task, options = {}) {
  const info = taskTiming(task, options), timeZone = resolvedTimeZone(options.timeZone);
  if (!info.dateKey) return validDate(task.reminderAt) ? `个人提醒 ${new Intl.DateTimeFormat('zh-CN', { timeZone, month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).format(new Date(task.reminderAt))}` : '日期未提供 · 待确认';
  const date = task.dueAt ? new Intl.DateTimeFormat('zh-CN', { timeZone, year: 'numeric', month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).format(new Date(task.dueAt)) : `${info.dateKey} · 时间待确认`;
  return `${date}${info.overdue ? ' · 已逾期' : info.relativeDay === 0 ? ' · 今天' : info.relativeDay === 1 ? ' · 明天' : ''}`;
}
export function evaluateUrgency(email, tasks = [], options = {}) {
  const related = tasks.filter(task => Array.isArray(task.sourceIds) && task.sourceIds.includes(email.id));
  const pending = related.filter(task => !['done', 'ignored'].includes(task.status));
  if (related.length && !pending.length) return { code: 'green', label: related.every(task => task.status === 'ignored') ? '已忽略' : '事项已处理', overdue: false, reason: '关联事项均已由你标记完成或忽略。' };
  if (pending.length) {
    const timings = pending.map(task => taskTiming(task, options));
    const rank = { red: 0, gray: 1, yellow: 2, green: 3 };
    timings.sort((a, b) => rank[a.code] - rank[b.code] || (a.remainingMs ?? Infinity) - (b.remainingMs ?? Infinity));
    const chosen = timings[0];
    return { code: chosen.code, label: chosen.label, overdue: chosen.overdue, reason: chosen.overdue ? '已过原文提取的期限，仍未标记完成；请核查是否需要处理。' : '根据邮件事项的固定期限与当前时间重新计算。' };
  }
  if (email.analysisProvider === 'local' || email.analysisProvider === 'model') {
    const uncertain = email.requiresAction === true || (email.requiresAction !== false && email.urgency !== 'green');
    return { code: uncertain ? 'gray' : 'green', label: uncertain ? '需确认' : '暂无明确待办', overdue: false, reason: uncertain ? '尚无可核查的未完成事项期限，需要对照原文确认。' : '没有已核实的未完成期限。' };
  }
  return { code: 'gray', label: '尚待分析', overdue: false, reason: '此邮件尚未完成分析。' };
}

function classify(text) {
  if (/征稿|学术会议|\bcall\s+for\s+papers\b|\b(?:academic|scientific|research)\s+(?:conference|symposium)\b|\b(?:acm|ieee)\s+conference\b|\bconference\s+(?:papers?|proceedings|submissions?)\b|\bsymposium\b/i.test(text)) return '学术会议';
  if (/面试|求职|招聘|实习|\b(?:job\s+offer|offer\s+letter|employment\s+offer|offer\s+of\s+employment|interviews?|recruit(?:ment|ing|er|ers)?|internships?)\b/i.test(text)) return '求职';
  if (/助教|教学|答疑|授课|学生提问/i.test(text) && !/课程作业|提交作业/.test(text)) return '教学';
  if (/课程|作业|考试|选课|学分|assignment|course|exam/i.test(text)) return '课程';
  if (/科研|课题|组会|导师|论文|研究|调研|research|lab meeting/i.test(text)) return '科研';
  if (/学院|校园|开放日|活动|讲座|workshop|event/i.test(text.replace(/[帐账]户活动|账号活动|帐号活动|\baccount activity\b/gi,''))) return '学院活动';
  return '其他';
}
function actionSentences(body) {
  const boundaries=/(?<=[。！？!?；;\n])|(?<=\.)\s+(?=[A-Z])|[，,]\s*(?=但(?:是)?|不过|然而|无需|无须|不必|不需要|but\b)|(?:但是|但|不过|然而|\bbut\b)\s*(?=请|务必|须|仍须|必须|please\b|you must\b)|(?<=(?:无需|无须)回复)[，,]\s*(?=请|务必)/i;
  return body.split(boundaries).map(sentence=>sentence.trim()).filter(sentence => {
    if (/无需|无须|不必|不需要|不要求|请勿|不要|不得|仅供参考|供.*参考|自愿|感兴趣|欢迎|可选|optional|no action (?:is )?required|no (?:need to|reply (?:is )?required)|do not|don't|if interested/i.test(sentence)) return false;
    return /(?:请|务必|须|需要|截止|deadline|please|\bmust\b|\brequired to\b).*(?:提交|回复|确认|参加|准备|完成|交付|缴纳|办理|上传|集合|发布|submit|reply|attend|confirm|publish)|(?:提交|回复|确认|参加|上传).*(?:截止|之前|前)|(?:会议|组会|面试).*(?:提前|推迟|改为|调整为|调整至)/i.test(sentence);
  }).slice(0, 10);
}

function supplementalDeadline(body, { receivedAt, timeZone }) {
  // A project start date, quoted history or signature date is not a task deadline.
  const candidates = [...body.matchAll(/[^。！？\n]+[。！？]?/g)].map(match => match[0].trim())
    .filter(sentence => /截止(?:日期|时间|日|到|至|为|是|：|:)|(?:提交|回复|集合|会议|组会|面试)(?:的)?(?:时间|日期)(?:是|为|：|:)/.test(sentence))
    .filter(sentence => !/另行通知|待定|尚未|未定|取消/.test(sentence));
  return candidates.length === 1 ? extractDeadline(candidates[0], { receivedAt, timeZone }) : null;
}

function actionParts(sentence) {
  const pieces = sentence.split(/(?:，|,|；|;|并且|并|以及|和|及|同时|\band\b)\s*(?=(?:请|须|且|于|在|按时|及时|在此之前|务必|提交|上传|回复|确认|签到|报名|submit|reply|confirm))/i);
  const verb = /提交|上传|回复|确认|签到|报名|\bsubmit|\breply|\bconfirm/i;
  return pieces.length>1 && pieces.every(piece=>verb.test(piece)) ? pieces : [sentence];
}

export function analyzeLocally(emails, preferences = {}, { now = new Date(), timeZone = 'Asia/Shanghai' } = {}) {
  const tasks = [], results = [];
  for (const email of emails) {
    const body = String(email.body || ''), subject = String(email.subject || '（无主题）');
    const parsingTimeZone = resolvedTimeZone(email.analysisTimeZone || timeZone);
    const category = classify(`${subject}\n${body}`), sentences = actionSentences(body);
    const actions = sentences.flatMap(sentence=>actionParts(sentence).map(part=>({part,sentence})));
    let reason = '本地规则按关键词整理，不是 AI 判断；请核对原文。';
    for (const {part,sentence} of actions) {
      let deadline = extractDeadline(part, { receivedAt: email.receivedAt, timeZone: parsingTimeZone });
      if (part!==sentence && !deadline.dueAt && !deadline.dateOnly && /(?:前|之前)\s*(?:回复|提交|上传)/.test(sentence.split(part)[0])
        && !/另行|另于|另在|待定/.test(part)) deadline=extractDeadline(sentence.split(part)[0],{receivedAt:email.receivedAt,timeZone:parsingTimeZone});
      if (!deadline.dueAt && !deadline.dateOnly && actions.length === 1 && !/另行通知|待定|尚未|未定/.test(sentence)) {
        deadline = supplementalDeadline(body, { receivedAt: email.receivedAt, timeZone: parsingTimeZone }) || deadline;
      }
      const title = actions.length === 1 ? subject : part.replace(/[。！？]$/, '').slice(0, 100);
      tasks.push({ id: `local-${hash(email.id + '|' + title)}`, title, actionEvidence:part, dueAt: deadline.dueAt, dateOnly: deadline.dateOnly, previousDueAt: deadline.previousDueAt, sourceIds: [email.id], needsConfirmation: true, analysisProvider: 'local', deadlineEvidence: deadline.evidence, status: 'pending' });
    }
    if (actions.length) reason += '已发现行动用语，生成待核查事项；是否与你有关仍需你确认。';
    else reason += '未发现足够明确的必做行动，未自动创建待办。';
    if (email.bodyTruncated) reason += '正文已截断，未覆盖剩余内容。';
    const summary = (sentences[0] || body.split(/\r?\n/).map(line => line.trim()).find(line => line.length > 5) || subject).slice(0, 200);
    const result = { id: email.id, category, summary, evidence: sentences[0] || '', reason, focus: focusFor({subject,body,sender:email.sender,category,summary,focus:actions.length>0}, {...preferences,feedbackRules:{}}), urgency: 'gray', requiresAction: actions.length > 0, analysisProvider: 'local', analysisTimeZone: parsingTimeZone };
    result.urgency = evaluateUrgency(result, tasks, { now, timeZone }).code;
    results.push(result);
  }
  const dueCount = tasks.filter(task => task.dueAt).length, uncertainCount = tasks.filter(task => !task.dueAt).length;
  return { summary: `本地整理了 ${emails.length} 封真实邮件，识别出 ${tasks.length} 项待核查行动${dueCount ? `，其中 ${dueCount} 项含明确日期和时刻` : ''}${uncertainCount ? `，${uncertainCount} 项时间需要确认` : ''}。请对照原文确认；这不是模型分析结果。`, emails: results, tasks, analysisProvider: 'local', analyzedAt: new Date(now).toISOString(), timeZone: resolvedTimeZone(timeZone) };
}
