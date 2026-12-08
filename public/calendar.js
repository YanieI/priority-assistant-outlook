/** Local iCalendar export only. Importing the resulting file is a separate user action. */
import { zonedInstant } from './live.js';

const DAY = 86_400_000;
const encoder = new TextEncoder();
const validDay = value => typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)
  && Number.isFinite(Date.parse(`${value}T00:00:00Z`)) && new Date(`${value}T00:00:00Z`).toISOString().slice(0, 10) === value;
function instant(value) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?(?:Z|[+-]\d{2}:\d{2})$/.test(value) || !validDay(value.slice(0, 10))) return null;
  const parsed = Date.parse(value);
  return Number.isFinite(parsed) ? parsed : null;
}
const utc = value => new Date(value).toISOString().replace(/[-:]/g, '').replace(/\.\d{3}Z$/, 'Z');
const escapeText = value => String(value ?? '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '')
  .replace(/\\/g, '\\\\').replace(/\r\n|\r|\n/g, '\\n').replace(/;/g, '\\;').replace(/,/g, '\\,');
function fold(line) {
  let result = '', current = '', bytes = 0;
  for (const character of line) {
    const length = encoder.encode(character).length;
    if (bytes + length > 75) { result += current + '\r\n'; current = ' '; bytes = 1; }
    current += character; bytes += length;
  }
  return result + current;
}
function stableUid(task) {
  const identity = String(task.id || `${[...(task.sourceIds || [])].sort().join('|')}|${task.originalTitle || task.title}`);
  let first = 2166136261, second = 2246822519;
  for (const byte of encoder.encode(identity)) {
    first = Math.imul(first ^ byte, 16777619);
    second = Math.imul(second ^ byte, 3266489917);
  }
  return `pa-${(first >>> 0).toString(16).padStart(8, '0')}${(second >>> 0).toString(16).padStart(8, '0')}@priority-assistant.local`;
}

export function taskToIcs(task, { now = new Date(), timeZone = 'Asia/Shanghai' } = {}) {
  if (!task || typeof task.title !== 'string' || !task.title.trim()) throw new Error('事项缺少标题，无法导出。');
  if (task.needsConfirmation !== false) throw new Error('请先核查并确认事项，再导出日历文件。');
  if (task.status === 'ignored') throw new Error('已忽略的事项不能导出，请先恢复事项。');
  const stamp = new Date(now).getTime();
  if (!Number.isFinite(stamp)) throw new Error('当前时间无效，无法生成日历文件。');
  const due = instant(task.dueAt), day = validDay(task.dateOnly) ? task.dateOnly : null;
  if (task.dueAt && due === null) throw new Error('事项时间无效，必须提供带时区的明确日期和时刻。');
  if (due === null && !day) throw new Error('事项还没有明确日期，请先补充日期。');
  const title = task.title.trim();
  const lines = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Priority Assistant//Calendar Export//ZH', 'CALSCALE:GREGORIAN', 'BEGIN:VEVENT', `UID:${stableUid(task)}`, `DTSTAMP:${utc(stamp)}`];
  let start = due;
  if (due !== null) lines.push(`DTSTART:${utc(due)}`, `DTEND:${utc(due + 30 * 60_000)}`);
  else {
    const nextDay = new Date(Date.parse(`${day}T00:00:00Z`) + DAY).toISOString().slice(0, 10);
    const [year, month, date] = day.split('-').map(Number);
    const midnight = zonedInstant({ year, month, day: date, hour: 0, minute: 0 }, timeZone);
    start = midnight ? Date.parse(midnight) : null;
    lines.push(`DTSTART;VALUE=DATE:${day.replace(/-/g, '')}`, `DTEND;VALUE=DATE:${nextDay.replace(/-/g, '')}`);
  }
  lines.push(`SUMMARY:${escapeText(title)}`, `DESCRIPTION:${escapeText(due !== null ? '由优先助手导出。日期已由你确认；日历时长默认 30 分钟，不代表原邮件指定的持续时间。' : '由优先助手导出。原事项只确认了日期，没有指定时刻，因此保存为全天事项。')}`, 'TRANSP:TRANSPARENT');
  if (task.reminderAt) {
    const reminder = instant(task.reminderAt);
    if (reminder === null || start === null || reminder >= start) throw new Error('个人提醒必须是明确时刻，并早于事项开始；全天事项需早于当天零点。');
    lines.push('BEGIN:VALARM', 'ACTION:DISPLAY', `TRIGGER;VALUE=DATE-TIME:${utc(reminder)}`, `DESCRIPTION:${escapeText(title)}`, 'END:VALARM');
  }
  lines.push('END:VEVENT', 'END:VCALENDAR');
  return lines.map(fold).join('\r\n') + '\r\n';
}
