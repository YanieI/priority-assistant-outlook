import { zonedParts, zonedInstant, resolvedTimeZone } from './live.js';

const dateText = parts => `${String(parts.year).padStart(4,'0')}-${String(parts.month).padStart(2,'0')}-${String(parts.day).padStart(2,'0')}`;
function shifted(parts,days) {
  const date=new Date(Date.UTC(parts.year,parts.month-1,parts.day+days));
  return {year:date.getUTCFullYear(),month:date.getUTCMonth()+1,day:date.getUTCDate()};
}
function calendarDate(value) {
  if(typeof value!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(value))throw new Error('请选择完整的开始和结束日期。');
  const [year,month,day]=value.split('-').map(Number),parts={year,month,day};
  if(year<100 || year>9998 || dateText(shifted(parts,0))!==value)throw new Error('所选日期无效，请重新选择。');
  return parts;
}
export function rangeDateDefaults({now=new Date(),timeZone='Asia/Shanghai'}={}) {
  const today=zonedParts(now,timeZone);if(!today)throw new Error('当前时间无效，无法确定导入范围。');
  return {startDate:dateText(shifted(today,-6)),endDate:dateText(today)};
}
/** Calendar dates are inclusive in the UI; the API upper bound is exclusive. */
export function mailRangeBounds(selection={}, {now=new Date(),timeZone='Asia/Shanghai'}={}) {
  const range=selection.range || '7d';
  if(range==='all')return {range,since:null,until:null};
  if(range==='7d') {
    const current=new Date(now).getTime();if(!Number.isFinite(current))throw new Error('当前时间无效，无法确定最近 7 天。');
    return {range,since:new Date(current-7*24*60*60*1000).toISOString(),until:null};
  }
  if(range!=='custom')throw new Error('请选择最近 7 天、自选日期或全部历史。');
  const start=calendarDate(selection.startDate),end=calendarDate(selection.endDate);
  if(selection.endDate<selection.startDate)throw new Error('结束日期不能早于开始日期。');
  const zone=resolvedTimeZone(timeZone);
  const since=zonedInstant({...start,hour:0,minute:0},zone),until=zonedInstant({...shifted(end,1),hour:0,minute:0},zone);
  if(!since || !until)throw new Error('所选日期边界在当前时区存在夏令时歧义，请调整日期或时区。');
  return {range,since,until};
}
export function selectMailRange(emails,bounds) {
  if(bounds.range==='all')return {emails,excluded:0,unknownDates:0};
  const since=Date.parse(bounds.since),until=bounds.until?Date.parse(bounds.until):Infinity;
  let excluded=0,unknownDates=0;
  const selected=emails.filter(email=>{
    const received=Date.parse(email.receivedAt);
    if(!Number.isFinite(received)){unknownDates++;return false;}
    if(received<since || received>=until){excluded++;return false;}return true;
  });
  return {emails:selected,excluded,unknownDates};
}
