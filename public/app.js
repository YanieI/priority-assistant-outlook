import { createState, preferenceKey, taskBucket, focusFor, filteredEmails, previewCorrection, previewPreferences, mergeAnalysis, makeHistory, commit, undo, redo, formatDate, dateKey } from './core.js';
import { visibleTasks, effectiveFocusText, effectiveRules, ruleMatch, appliedRule, applyMailEdits, recordCoverage, coverageGaps, localProfileFocus } from './core.js';
import { analyzeLocally, evaluateUrgency, mailDeadlines, taskTiming, taskDateLabel, zonedParts, zonedInstant, resolvedTimeZone } from './live.js';
import { readCurrentMail, accountIdentity, matchesOriginal, outlookMessageLink, displayOutlookMessage } from './office.js';
import { taskToIcs } from './calendar.js';
import { loadWorkspace, saveWorkspace, replaceInboxCache } from './storage.js';
import { parseMailFile } from './mail-import.js';
import { mailRangeBounds, rangeDateDefaults, selectMailRange } from './mail-range.js';
import { rolesFromText, roleListText, addRole, removeRole, suggestIdentitiesLocally, identityRequest, confidenceLabel, sanitizeFeedback, recordFeedback, dropFeedback, accountHints, verifyCandidates, identityInputIssue } from './identity.js';
import { renderSummaryBody, renderSummaryMetrics } from './summary-format.js';

const $ = s => document.querySelector(s);
const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const clone = value => structuredClone(value);
const params = new URLSearchParams(location.search);
const demo = params.get('mode') === 'demo';
const requestedHost = params.get('host') === 'outlook';
const categories = ['课程','教学','科研','求职','学术会议','学院活动','其他'];
const systemZone = resolvedTimeZone(Intl.DateTimeFormat().resolvedOptions().timeZone);
let source = demo ? 'demo' : 'outlook', account = 'unconnected', state, history;
let page = 'overview', taskStatus = 'pending', taskMode = 'list', taskAudience = 'mine';
const audienceLabels = { mine:'与我有关', check:'归属待确认', reference:'其他角色参考' };
let filters = {query:'',category:'',focus:'all',date:''}, selected = new Set();
let service = null, officeReady = false, officeReading = false, officeAutoUpdate = false, hostMessage = requestedHost ? '正在连接 Outlook…' : '请从 Outlook 中打开加载项';
let error = '', busy = '', job = null, loginFlow = null, operation = 0, officeSequence = 0;
let analysisError = '';
let preview = null, previewLabel = '', previewContext = '', revision = 0, analysisConsent = null, analysisOwner = null, toastTimer, demoData = null;
let prefsDraft = null, taskEditContext = '', identityTyped = null;
let summaryScope='7d', summaryDay='', categoryScope=null;
let workspaceVersion=0, workspaceLoading=false, workspaceUsable=false, workspaceReady=Promise.resolve(), saveState='已保存', saveSequence=0, emailLimit=50;
const localAnalysisVersion=4;
let ruleDraft=null, ruleContext='';
let inboxSession=null, inboxRunning=false, inboxStarting=false, inboxPaused=false, autoSync=false, syncTimer=null, importRunning=false;
let inboxRangeChoice='7d', inboxStartDate='', inboxEndDate='', inboxDatesInitialized=false;
let importRangeChoice='7d', importStartDate='', importEndDate='';
let connectionView='all', mailConfigSaving=false, modelCheckRunning=false;
let restoreSequence=0, restoringLogin=false;

const button = (action, text, extra = '') => `<button data-action="${action}" ${extra}>${text}</button>`;
const empty = (title, detail = '') => `<div class="empty"><strong>${esc(title)}</strong>${esc(detail)}</div>`;
const opts = () => ({now:new Date(),timeZone:state.preferences.timeZone || systemZone});
const date = value => formatDate(value,{timeZone:opts().timeZone,year:true});
const key = value => dateKey(value,{timeZone:opts().timeZone});
const focused = email => focusFor(email,state.preferences,state.focusOverrides);
const mails = () => {const ids=state.lastReadIds&&new Set(state.lastReadIds);return ids?state.emails.filter(e=>ids.has(e.id)):state.emails;};
const storageKey = (kind=source,identity=account) => `priority-assistant-v2-${demo?'demo-':''}${kind}-${encodeURIComponent(identity)}`;
const contextKey = () => `${source}|${account}|${operation}|${revision}`;
function rangeFields(prefix,range,startDate,endDate,disabled=false) {
  const lock=disabled?'disabled':'';
  return `<div class="field"><label for="${prefix}-range">读取时间范围</label><select id="${prefix}-range" ${lock}>${[['7d','最近 7 天'],['custom','自选日期'],['all','全部历史']].map(([value,label])=>`<option value="${value}" ${range===value?'selected':''}>${label}</option>`).join('')}</select></div><div id="${prefix}-date-fields" ${range==='custom'?'':'hidden'}><div class="row"><div class="field grow"><label for="${prefix}-start-date">开始日期</label><input type="date" id="${prefix}-start-date" value="${esc(startDate)}" ${lock}></div><div class="field grow"><label for="${prefix}-end-date">结束日期（含当天）</label><input type="date" id="${prefix}-end-date" value="${esc(endDate)}" ${lock}></div></div></div><p class="small muted">最近 7 天按当前时间向前计算。自选日期按 ${esc(opts().timeZone)} 计算，包含开始和结束当天。</p>`;
}
function inboxRangeFields() {
  if(!inboxDatesInitialized){({startDate:inboxStartDate,endDate:inboxEndDate}=rangeDateDefaults(opts()));inboxDatesInitialized=true;}
  return rangeFields('inbox',inboxRangeChoice,inboxStartDate,inboxEndDate,Boolean(busy||officeReading||inboxStarting));
}
const rangeLabel = range => range==='all'?'全部历史':range==='custom'?'自选日期':'最近 7 天';
function load(kind, identity = 'unconnected', {preferImports=false}={}) {
  if($('#dialog').open)closeModal();
  void stopInbox();
  summaryScope=demo?'current':'7d';summaryDay='';categoryScope=null;
  source=kind;account=identity;taskAudience='mine';operation++;revision++;selected.clear();prefsDraft=null;identityTyped=null;error='';analysisError='';emailLimit=50;
  filters={query:'',category:'',focus:'all',date:''};
  const token=++workspaceVersion,partition=storageKey();workspaceLoading=true;workspaceUsable=false;
  state=createState({source,emails:demo&&kind==='demo'?clone(demoData.demoEmails):[],tasks:demo&&kind==='demo'?clone(demoData.demoTasks):[]});
  state.preferences.timeZone=systemZone;history=makeHistory();
  workspaceReady=(async()=>{
    try {
      let saved;
      if(preferImports && kind==='outlook' && identity!=='unconnected'){
        const imported=await loadWorkspace(storageKey('import',identity));
        if(token!==workspaceVersion)return false;
        if(imported?.state.source==='import' && imported.state.emails.length){
          source='import';
          saved=imported;
        }
      }
      saved ??= await loadWorkspace(partition,{initial:{state,history}});
      if(token!==workspaceVersion)return false;
      if(saved){state=saved.state;history=saved.history;}
      if(source==='graph' && !state.inboxCoverage && state.inboxSyncedAt && !state.coverageNote && state.inboxRange){
        const end=Date.parse(state.inboxSyncedAt), bounds=state.inboxRangeBounds || {};
        if(Number.isFinite(end) && (state.inboxRange!=='custom' || (bounds.since && bounds.until))){
          const from=state.inboxRange==='7d'?new Date(end-7*86400000).toISOString():bounds.since;
          state.inboxCoverage=recordCoverage([],from,new Date(Math.min(end,bounds.until?Date.parse(bounds.until):end)).toISOString());
        }
      }
      if(source==='outlook')state.lastReadIds=[];
      if(source==='import')state.lastReadIds=state.emails.map(email=>email.id);
      state.preferences.timeZone=resolvedTimeZone(state.preferences.timeZone || systemZone);
      if(demo)state.emails.forEach(e=>e.analysisProvider='demo');
      workspaceUsable=true;saveState='已保存';
      const outdated=!demo && saved && state.emails.filter(mail=>mail.analysisProvider==='local' && (mail.localAnalysisVersion||0)<localAnalysisVersion);
      if(outdated?.length){
        const batch=outdated.map(mail=>({...mail,localAnalysisVersion}));
        const updated=mergeAnalysis(state,analyzeLocally(batch,state.preferences,opts()),batch);
        // Retain the mailbox view, the most recent model report and its scope.
        state.emails=updated.emails;state.tasks=updated.tasks;
        await persist();
      }
      return token===workspaceVersion;
    } catch(err){if(token===workspaceVersion){error=err.message;saveState='存储不可用';}return false;}
    finally {if(token===workspaceVersion){workspaceLoading=false;if(preferImports)render();}}
  })();
  return workspaceReady;
}
function updateSaveLabel(){const el=$('#save-status');if(el)el.textContent=saveState;}
async function restoreCurrentWorkspace(){const token=workspaceVersion,ready=await workspaceReady;if(token!==workspaceVersion)return false;return ready || await load(source,account);}
async function persist() {
  if(!workspaceUsable){error='尚未成功恢复邮箱缓存，未覆盖已有数据。请重新读取后重试。';saveState='存储不可用';updateSaveLabel();toast(error);return false;}
  const partition=storageKey(),token=workspaceVersion,sequence=++saveSequence;
  saveState='正在保存…';updateSaveLabel();
  try {
    await saveWorkspace(partition,{state,history},merged=>{
      if(token!==workspaceVersion || sequence!==saveSequence)return false;
      const currentSelection=state.lastReadIds;
      state=merged.state;history=merged.history;revision++;
      if(source==='outlook')state.lastReadIds=currentSelection;
      render();return true;
    });
    if(token===workspaceVersion && sequence===saveSequence){saveState='已保存';updateSaveLabel();}
    return true;
  } catch(err){
    if(token===workspaceVersion && sequence===saveSequence){
      if(err.code==='STORAGE_CONFLICT'){
        const oldSource=source,oldAccount=account;
        const currentSelection=state.lastReadIds;
        const loaded=load(oldSource,oldAccount),reloadToken=workspaceVersion;
        if(!await loaded || reloadToken!==workspaceVersion)return false;
        if(oldSource==='outlook')state.lastReadIds=currentSelection;
        error=err.message+'已载入先保存的版本，请核对后重做本次修改。';render();toast(error);
      }else{saveState='保存失败';error=err.message;updateSaveLabel();toast(error);}
    }
    return false;
  }
}
function change(next,label) {const token=workspaceVersion;history=commit(history,state,next,label);state=next;revision++;render();void persist().then(ok=>{if(ok&&token===workspaceVersion)toast(label);});}
function toast(text) { const el=$('#toast'); el.textContent=text; el.classList.add('visible'); clearTimeout(toastTimer); toastTimer=setTimeout(()=>el.classList.remove('visible'),4500); }
function mailTiming(email) {
  const linked=visibleTasks(state).filter(task=>task.sourceIds?.includes(email.id));
  const forUser=linked.filter(task=>taskBucket(task,state.preferences)!=='reference');
  if(linked.length && !forUser.length)return {code:'green',label:'其他角色参考',reason:'原文中的行动分工指向其他角色。'};
  return evaluateUrgency(email,forUser,opts());
}
function badge(timing) { return `<span class="badge ${timing.code}">${esc(timing.label)}</span>`; }
function deadlinesFor(email) { return mailDeadlines(email,state.tasks,opts().timeZone); }
function deadlineMarkup(email) {
  const deadlines=deadlinesFor(email);
  if(!deadlines.length)return '';
  const entries=deadlines.map(({dueAt,dateOnly})=>`<li><strong>截止</strong> <time datetime="${esc(dueAt || dateOnly)}">${esc(date(dueAt || dateOnly))}</time></li>`);
  return `<ul class="mail-deadlines" aria-label="原文明确的截止时间">${entries.join('')}</ul>`;
}
function provider(email) { return email.analysisProvider==='model'?'模型建议 · 请核查':email.analysisProvider==='demo'?'示例判断':'本地提取 · 请核查'; }
function navIcon(id) {
  const paths={
    overview:'<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/>',
    categories:'<path d="M3 6a2 2 0 012-2h5l2 3h7a2 2 0 012 2v10a2 2 0 01-2 2H5a2 2 0 01-2-2Z"/>',
    tasks:'<rect x="5" y="5" width="14" height="16" rx="2"/><rect x="9" y="2" width="6" height="4" rx="1"/><path d="M8 11h8m-8 4h6"/>',
    preferences:'<path d="M2 7h6m6 0h8M2 17h10m6 0h4"/><circle cx="11" cy="7" r="3"/><circle cx="15" cy="17" r="3"/>'
  };
  return `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true">${paths[id]}</svg>`;
}
function render() {
  const oldPage=$('#page');
  const samePage=oldPage?.dataset?.page===page;
  const scroll=samePage?(oldPage.scrollTop || 0):0;
  const winScroll=samePage && typeof window.scrollY==='number'?window.scrollY:0;
  const openSections=samePage?Array.from(document.querySelectorAll('#page details[open]')).map(el=>el.className):[];
  document.body.className=`standalone live-app ${requestedHost?'outlook':''}`;
  $('#app').innerHTML=`<div class="workspace"><main class="assistant">
    <header class="assistant-header"><div class="brand-icon" aria-hidden="true">P</div><div class="grow brand-copy"><h1>优先助手</h1><span class="status ${busy?'busy':''}">${demo?'示例模式':source==='graph'?'收件箱已连接':source==='import'?'导入邮件':officeReady?'Outlook 已连接':'等待连接'}</span></div><button class="connection-btn" data-action="connections" aria-label="连接与 API 设置">${navIcon('preferences')}<span>连接设置</span></button></header>

    <nav class="nav" aria-label="助手导航">${[['overview','概览'],['categories','分类'],['tasks','待办'],['preferences','偏好']].map(([id,label])=>`<button data-page="${id}" class="${page===id?'active':''}" ${page===id?'aria-current="page"':''}>${navIcon(id)}${label}</button>`).join('')}</nav>
    <div class="utility"><button class="text-btn" data-action="history">最近修改${history.past.length?' · '+history.past.length:''}</button><button class="text-btn" data-action="help">帮助与快捷键</button></div>
    <div class="page" id="page" data-page="${page}" tabindex="-1">${pageContent()}</div>
    <footer class="footer"><span>${demo?'示例与真实邮箱分开保存':source==='graph'?'收件箱 · '+rangeLabel(state.inboxRange):source==='import'?'导入邮件 · '+mails().length+' 封':'Outlook 当前邮件'}</span><span id="save-status">${esc(saveState)} · 本浏览器</span></footer>
  </main></div>`;
  for(const detail of document.querySelectorAll('#page details'))if(openSections.includes(detail.className))detail.open=true;
  const nextPage=$('#page');
  if(nextPage){
    if(scroll && typeof nextPage.scrollTo==='function')nextPage.scrollTo({top:scroll,behavior:'instant'});
    nextPage.scrollTop=scroll;
  }
  if(winScroll && typeof window.scrollTo==='function')window.scrollTo({top:winScroll,behavior:'instant'});
}
function clockText() { return new Intl.DateTimeFormat('zh-CN',{timeZone:opts().timeZone,year:'numeric',month:'long',day:'numeric',weekday:'short',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).format(new Date()); }
function pageContent() {
  return `${workspaceLoading?'<div class="notice">正在恢复本地邮箱数据…</div>':''}${demo?'<div class="notice warning">这是独立示例模式。真实入口不含示例邮件；邮件内容和日期取自 V1.9 教学案例。</div>':''}
  ${restoringLogin?'<div class="notice" role="status">正在恢复邮箱登录…</div>':''}
  ${error || analysisError?`<div class="notice error error-banner" role="alert">${esc(error || analysisError)}<div>${button('dismiss-error','关闭提示','class="text-btn"')}</div></div>`:''}
  ${busy?`<div class="notice working" role="status">${esc(busy)}${job?button('cancel-analysis','取消分析','class="text-btn"'):inboxRunning?button('pause-inbox','暂停读取','class="text-btn"'):''}</div>`:''}
  ${officeReading?'<div class="notice working" role="status">正在读取当前邮件，请稍候…</div>':''}
  ${state.coverageNote?`<div class="notice warning">${esc(state.coverageNote)}</div>`:''}
  ${({overview:overviewPage,categories:categoriesPage,tasks:tasksPage,preferences:preferencesPage}[page])()}`;
}
function onboarding() { return `<section class="card onboarding"><h3>在 Outlook 里处理真实邮件</h3><p>${esc(hostMessage)}</p><p class="small muted">打开邮件，再从“应用”中选择“优先助手”。加载项会读取当前邮件，在本机整理分类和待核查事项。</p><div class="row wrap">${button('read-current','读取当前邮件',officeReady?'':'disabled')}${button('connections','连接与 API 设置')}</div>${!officeReady?'<p class="small"><a href="/manifest.xml" download="manifest.xml">下载加载项清单</a> · <a href="https://aka.ms/olksideload" target="_blank" rel="noopener noreferrer">Outlook 加载项管理</a></p>':''}<p class="small muted">未配置模型也能读取与核查。模型只在你主动点击分析后接收邮件。</p></section>`; }
function summaryMails() {
  const batch=mails();
  if(summaryScope==='current' || source==='outlook')return batch;
  if(summaryScope==='day')return batch.filter(mail=>mail.receivedAt && key(mail.receivedAt)===summaryDay);
  return selectMailRange(batch,mailRangeBounds({range:'7d'},opts())).emails;
}
function feedbackKey(batch) {
  return JSON.stringify(batch.map(m=>[m.id,state.focusOverrides[m.id]??null,state.mailEdits?.[m.id]||null]).filter(row=>row[1]!==null||row[2]).sort(([a],[b])=>a.localeCompare(b)));
}
function modelPreferences(prefs) {
  return {roles:prefs.roles,roleGoals:prefs.roleGoals,focusText:effectiveFocusText(prefs),categoryRules:prefs.categoryRules,timeZone:prefs.timeZone};
}
function modelMail(mail) {
  const rule=appliedRule(mail,state.preferences), edit=state.mailEdits?.[mail.id];
  const feedback={};
  const focus=state.focusOverrides[mail.id] ?? rule?.focus;
  if(typeof focus==='boolean')feedback.focus=focus;
  if(edit?.participation)feedback.participation=edit.participation;
  if(edit?.category)feedback.category=edit.category;
  if(typeof edit?.requiresAction==='boolean')feedback.requiresAction=edit.requiresAction;
  return Object.keys(feedback).length?{...mail,userFeedback:feedback}:mail;
}
function scopeLabel() {
  return source==='outlook'?'Outlook 当前邮件':summaryScope==='day'?summaryDay:summaryScope==='current'?'当前读取范围':'最近 7 天';
}
function sourceActions() {
  if(demo)return '';
  const switchAction=source==='import'?button('read-current','查看当前邮件',!officeReady||busy?'disabled':''):button('show-import','查看已导入邮件',busy?'disabled':'');
  return `<details class="source-controls"><summary>邮件来源与导入</summary><div class="controls-body">
    <p class="small muted">${esc(source==='import'?'已导入邮件':source==='graph'?'已连接收件箱':'Outlook 当前邮件')} · ${mails().length} 封</p>
    <div class="row wrap">${switchAction}${source==='graph'?button('read-current','读取 Outlook 选中的邮件',!officeReady||busy?'disabled':''):''}${button('import-dialog','导入历史邮件',busy?'disabled':'')}</div>
    ${inboxRangeFields()}<div class="row wrap">${button('graph-read','读取收件箱',busy||officeReading||inboxStarting?'disabled':'')}
    ${source==='graph'&&inboxSession&&!inboxSession.complete&&!inboxRunning?button('resume-inbox','继续读取'):''}
    ${source==='graph'&&inboxSession?.complete?button('toggle-sync',autoSync?'暂停自动同步':'开启自动同步',busy?'disabled':''):''}
    ${source==='graph'||source==='outlook'?button('refresh',source==='graph'?'立即同步':'重新读取',busy?'disabled':''):''}</div>
    ${source==='graph'&&state.emails.length?button('clear-inbox-cache','清空本地邮件数据',busy||officeReading||inboxStarting?'disabled':'class="text-btn"'):''}
    ${source==='graph'&&state.inboxAutoReadPaused&&!state.emails.length?button('restore-inbox-cache','恢复清空前的本地数据',busy?'disabled':'class="text-btn"'):''}
    </div></details>`;
}
function localOverview(batch,pending) {
  if(!batch.length)return '';
  const visible=new Set(batch.map(mail=>mail.id));
  const eligible=pending.filter(task=>task.sourceIds?.some(id=>visible.has(id)));
  const sorted=eligible.map(task=>({task,timing:taskTiming(task,opts())})).sort((a,b)=>{
    const rank=t=>t.relativeDay===0?0:t.overdue?1:t.dateKey?2:3;
    return rank(a.timing)-rank(b.timing)||(a.task.dueAt||a.timing.dateKey||'').localeCompare(b.task.dueAt||b.timing.dateKey||'');
  });
  if(sorted.length)return sorted.slice(0,3).map(({task})=>`${task.title}（${taskDateLabel(task,opts())}）`).join('；');
  const highlighted=batch.filter(focused);
  return (highlighted.length?highlighted:batch).slice(0,2).map(e=>(e.summary||e.subject||'').slice(0,140)).join('；');
}
function setupPrompt() {
  const prefs=state.preferences;
  if(workspaceLoading || prefs.setupSeen || prefs.roles?.length || prefs.focusText || (!demo && account==='unconnected'))return '';
  return '<section class="card setup-prompt"><h3>最近你关注什么？</h3><p>可填写近期关注、身份和结束日期。</p><div class="row wrap">'+button('setup','设置近期关注','class="primary"')+button('skip-setup','稍后设置','class="text-btn"')+'</div></section>';
}
function options(entries,value) {
  return entries.map(([id,label])=>'<option value="'+esc(id)+'" '+(id===value?'selected':'')+'>'+esc(label)+'</option>').join('');
}
function taskSourceDate(task) {
  const dates=state.emails.filter(m=>task.sourceIds?.includes(m.id)).map(m=>key(m.receivedAt)).filter(Boolean);
  return '原邮件 · '+([...new Set(dates)].join('、') || '收到日期未知');
}
function localInput(value) {
  const fields=localFields(value);
  return fields.date?fields.date+'T'+fields.time:'';
}
function coverageMarkup(batch) {
  const count=batch.filter(m=>m.analysisProvider==='model').length;
  const dates=batch.map(m=>key(m.receivedAt)).filter(Boolean).sort();
  const folder=source==='graph'?'Outlook 收件箱':source==='import'?'导入文件（原文件夹覆盖未知）':source==='outlook'?'Outlook 当前邮件（仅当前选中项）':'示例邮件';
  const intervals=state.inboxCoverage || [];
  const ranges=source==='graph'?coverageGaps(intervals):[];
  const intervalText=([a,b])=>(a===0?'全部历史起点':date(new Date(a)))+' 至 '+date(new Date(b-1));
  const scan=source==='graph'?(intervals.length?'已核实的扫描区间 · '+intervals.map(intervalText).join('、'):'尚无可核实的完整扫描记录'):'只统计已读取的邮件，邮箱其余区间未检查';
  return '<section class="card"><h3>检查范围</h3><p>'+esc(folder)+' · '+esc(scopeLabel())+' · '+batch.length+' 封</p><p class="small">收到日期 · '+esc(dates.length?dates[0]+' 至 '+dates.at(-1):'暂无已知日期')+'<br>可复用分析 · '+count+' 封 · 待模型分析 · '+(batch.length-count)+' 封</p><p class="small muted">'+esc(scan)+'</p>'+ranges.map(gap=>'<p class="notice warning">漏扫区间 · '+esc(intervalText(gap))+' '+button('prepare-gap','选择此区间补扫','data-id="'+gap.join(',')+'"')+'</p>').join('')+'</section>';
}
function receivedGroups(batch) {
  const groups=new Map();
  for(const mail of batch){
    const day=key(mail.receivedAt)||'日期未知';
    if(!groups.has(day))groups.set(day,[]);
    groups.get(day).push(mail);
  }
  if(!groups.size)return '';
  return '<details class="received-groups"><summary>按收到日期查看摘要</summary>'+[...groups].sort(([a],[b])=>b.localeCompare(a)).map(([day,items])=>'<section><h4>'+esc(day)+' · '+items.length+' 封</h4>'+items.slice(0,3).map(m=>'<p>'+button('reason',esc(m.subject),'class="text-btn" data-id="'+esc(m.id)+'"')+'<br>'+esc(m.summary||'尚待整理')+'</p>').join('')+(items.length>3?button('received-day','查看这一天的全部邮件','data-id="'+esc(day)+'"'):'')+'</section>').join('')+'</details>';
}
function receivedSpan(batch) {
  const days=batch.map(m=>key(m.receivedAt)).filter(Boolean).sort();
  return days.length?days[0]+' 至 '+days.at(-1):'收到日期未知';
}
function workflowFilters() {
  return '<div class="segmented" aria-label="处理状态">'+[['action','需行动'],['check','待确认'],['deadline','有截止'],['all','全部']].map(([id,label])=>'<button data-workflow="'+id+'" aria-pressed="'+((filters.workflow||'all')===id)+'" class="'+((filters.workflow||'all')===id?'active':'')+'">'+label+'</button>').join('')+'</div><div class="field"><label for="workflow-kind">行动类型</label><select id="workflow-kind">'+options([['','全部行动'],...['回复','提交','参加','确认','报名'].map(v=>[v,v])],filters.kind||'')+'</select></div>';
}
function summaryStats(scopeBatch) {
  if(!scopeBatch.length)return null;
  const ids=new Set(scopeBatch.map(mail=>mail.id));
  const open=visibleTasks(state).filter(t=>!['done','ignored'].includes(t.status) && t.sourceIds?.some(id=>ids.has(id)));
  const mine=open.filter(t=>taskBucket(t,state.preferences)==='mine').length;
  const check=open.filter(t=>taskBucket(t,state.preferences)==='check').length;
  const urgent=scopeBatch.filter(m=>mailTiming(m).code==='red').length;
  const focus=scopeBatch.filter(focused).length;
  return {total:scopeBatch.length,mine,check,urgent,focus};
}
function overviewPage() {
  const batch=summaryMails(), highlights=batch.filter(focused);
  const open=visibleTasks(state).filter(t=>!['done','ignored'].includes(t.status) && taskBucket(t,state.preferences)!=='reference');
  const pending=open.filter(t=>taskBucket(t,state.preferences)==='mine');
  const checkToday=open.filter(t=>taskBucket(t,state.preferences)==='check' && taskTiming(t,opts()).relativeDay===0);
  const reminders=open.filter(t=>t.snoozeUntil && Date.parse(t.snoozeUntil)<=Date.now());
  const unassigned=open.filter(t=>taskBucket(t,state.preferences)==='check').length;
  const due=pending.filter(t=>taskTiming(t,opts()).relativeDay===0).sort((a,b)=>(a.dueAt||'9999').localeCompare(b.dueAt||'9999'));
  const saved=state.lastModelSummary;
  const savedHere=saved && (source!=='outlook'||saved.ids?.includes(batch[0]?.id));
  const currentProfile=preferenceKey(state.preferences);
  const sameScope=savedHere && matchesSavedSummary(saved,batch);
  const knownText=state.analysisProvider==='model' && state.summaryPreferences===currentProfile && batch.length===mails().length && !savedHere && batch.length===state.lastBatchIds?.length && batch.every(m=>state.lastBatchIds.includes(m.id))?state.summary:'';
  const summary=sameScope?saved.summary:knownText||localOverview(batch,pending);
  const summarySource=sameScope?'模型汇总':state.analysisProvider==='model'&&knownText?'模型汇总':'本地整理';
  const summaryTime=sameScope?`更新于 ${date(saved.at)}`:state.lastSyncAt?`更新于 ${date(state.lastSyncAt)}`:`范围 · ${scopeLabel()}`;
  const days=[...new Set(mails().filter(m=>m.receivedAt).map(m=>key(m.receivedAt)))].sort().reverse();
  const sourceName=source==='import'?'已导入邮件':source==='outlook'?'Outlook 当前邮件':source==='graph'?'收件箱':'示例邮件';
  return `${setupPrompt()}<div class="row between page-heading"><h2>邮件概览</h2>${button('refresh-summary','刷新汇总',busy||officeReading||!batch.length?'disabled':'')}</div>
    <section class="summary"><div class="summary-head"><h3>本次汇总 · ${batch.length} 封邮件</h3><span class="summary-source-tag">${esc(summarySource)}</span></div>
    ${renderSummaryMetrics(summaryStats(batch))}
    ${renderSummaryBody(summary,{variant:'overview',emptyText:batch.length?'可刷新汇总以提取重点和行动。':'所选范围没有邮件。'})}
    <details class="range-disclosure"><summary>查看范围与收到日期</summary><p>${esc(sourceName)} · ${esc(scopeLabel())}</p><p class="small muted">当地时间 <span id="today-clock">${esc(clockText())}</span> · ${esc(opts().timeZone)}</p>
    ${source==='outlook'?'':`<label for="summary-scope">汇总范围</label><select id="summary-scope">${[['7d','最近 7 天'],['current','当前读取范围'],...(days.length?[['day','指定收到日期']]:[])].map(([v,l])=>`<option value="${v}" ${summaryScope===v?'selected':''}>${l}</option>`).join('')}</select>
    ${summaryScope==='day'?`<label for="summary-day">收到日期</label><select id="summary-day">${days.map(d=>`<option ${d===summaryDay?'selected':''}>${esc(d)}</option>`).join('')}</select>`:''}`}
    ${batch.length?button('local-analysis','本地重新整理','class="text-btn"'):''}</details>
    <div class="summary-foot"><small>${esc(summaryTime)}</small>${savedHere?button('last-summary','查看上次汇总','class="text-btn"'):''}</div>
    ${(savedHere && saved.preferencesKey!==currentProfile || !savedHere && state.analysisProvider==='model' && state.summaryPreferences!==currentProfile)?'<p class="summary-stale-note">重点标记已按当前偏好更新。需要按当前角色重新判断时，可打开上次汇总并选择重新分析。</p>':''}</section>
    ${!mails().length?onboarding()+sourceActions():''}
    <div class="section-heading"><h3>今天要处理 <span class="count">${due.length}</span></h3><button class="text-btn" data-action="all-tasks">全部待办</button></div>
    ${due.length?`<div class="today-list">${due.map(t=>`<button data-action="task-detail" data-id="${esc(t.id)}"><b>${t.dueAt?esc(localFields(t.dueAt).time):'时间待确认'}</b><span>${esc(t.title)}<small>${esc(taskSourceDate(t))}</small></span><span aria-hidden="true">›</span></button>`).join('')}</div>`:empty('今天没有已确认归属的到期事项','其余事项可在待办中查看。')}
    ${checkToday.length?'<h4>今天截止 · 归属待确认</h4>'+checkToday.map(t=>'<p>'+button('task-detail',esc(t.title),'class="text-btn" data-id="'+esc(t.id)+'"')+' · '+esc(taskSourceDate(t))+'</p>').join(''):''}
    ${reminders.length?'<h4>稍后提醒已到</h4>'+reminders.map(t=>button('task-detail',esc(t.title),'data-id="'+esc(t.id)+'"')).join(''):''}
    ${unassigned?button('unassigned-tasks',`核查归属待确认的事项（${unassigned}）`,'class="text-btn"'):''}
    ${coverageMarkup(batch)}${batch.some(mail=>deadlinesFor(mail).length)?button('all-deadlines','查看有明确截止的邮件','class="text-btn"'):''}${receivedGroups(batch)}${legend()}<div class="section-heading"><h3>重点邮件 <span class="count">${highlights.length}</span></h3>${button('all-focused','查看全部重点','class="text-btn"')}</div>
    ${highlights.slice(0,3).map(e=>emailCard(e)).join('')||empty('这个范围暂无重点邮件','可到分类页查看全部邮件，或在偏好中设置关注内容。')}
    ${mails().length?sourceActions():''}`;
}
function legend() { return `<details class="legend"><summary>四色标记说明 <small>颜色与文字表示紧迫程度</small></summary><p>红：24 小时内或逾期；黄：3 天内；绿：没有迫近的已知期限；灰：时间或行动仍需确认。紧迫程度每分钟更新，页面重新可见时立即更新。</p><p>“重点”代表个人关注，独立于期限。本地提取与模型建议都需要对照原文核查。</p></details>`; }
function emailCard(email,selectable=false) {
  const timing=mailTiming(email);
  return `<article data-mail-id="${esc(email.id)}" class="email-card ${timing.code}"><div class="row between wrap"><div class="row">${selectable?`<input type="checkbox" data-select="${esc(email.id)}" ${selected.has(email.id)?'checked':''} aria-label="选择 ${esc(email.subject)}">`:''}<span class="category">${esc(email.category || '其他')}</span>${state.tasks.some(t=>t.previousDueAt&&t.sourceIds.includes(email.id))?'<span class="source-pill">已改期</span>':''}${focused(email)?'<span class="star">★ 重点</span>':''}</div>${badge(timing)}</div><h4>${esc(email.subject)}</h4>${deadlineMarkup(email)}<p>${esc(email.summary || email.body?.slice(0,160))}</p><div class="small muted">${esc(email.sender)} · ${esc(date(email.receivedAt))}</div><p class="small muted">${provider(email)}</p><div class="actions">${openSourceControl(email,'在 Outlook 定位原件')}${button('reason','判断依据',`class="text-btn" data-id="${esc(email.id)}"`)}${button('edit-mail','纠正这封邮件',`class="text-btn" data-id="${esc(email.id)}"`)}</div></article>`;
}
function categoriesPage() {
  const batch=categoryScope?mails().filter(m=>categoryScope.has(m.id)):mails();
  const list=filteredEmails({...state,emails:batch},{...filters,timeZone:opts().timeZone}).filter(mail=>filters.workflow!=='deadline' || deadlinesFor(mail).length);
  const visibleIds=new Set(list.slice(0,emailLimit).map(mail=>mail.id));
  for(const id of selected)if(!visibleIds.has(id))selected.delete(id);
  return `<span class="section-label">邮件查阅</span><h2>按分类，找回邮件</h2><p class="page-subtitle">${esc(source==='graph'?'Outlook 收件箱':source==='import'?'已导入文件':source==='demo'?'示例邮件':'Outlook 当前邮件')} · ${categoryScope?'概览所选范围':'当前读取范围'} · ${batch.length} 封邮件${batch.length?' · '+esc(receivedSpan(batch)):''}</p>${workflowFilters()}${legend()}<input class="search" id="mail-search" type="search" aria-label="搜索邮件" placeholder="搜索标题、发件人或摘要" value="${esc(filters.query)}"><div class="filters">${[['all','全部邮件'],['focused','重点邮件']].map(([id,label])=>`<button class="chip ${filters.focus===id?'active':''}" data-focus-filter="${id}" aria-pressed="${filters.focus===id}">${label}</button>`).join('')}</div><div class="filters">${['全部',...categories].map(c=>`<button class="chip ${(filters.category || '全部')===c?'active':''}" data-category="${c==='全部'?'':c}" aria-pressed="${(filters.category || '全部')===c}">${c}</button>`).join('')}</div><div class="row between wrap"><select class="select" id="filter-date" aria-label="收到日期"><option value="">全部日期</option>${[...new Set(batch.map(e=>key(e.receivedAt)).filter(Boolean))].sort().reverse().map(d=>`<option ${filters.date===d?'selected':''}>${d}</option>`).join('')}</select>${button('batch','批量纠正'+(selected.size?' · '+selected.size:''),selected.size?'':'disabled')}</div><p class="small muted">共 ${list.length} 封 · ${button('clear-filters','清除筛选','class="text-btn"')}</p>${list.slice(0,emailLimit).map(e=>emailCard(e,true)).join('') || empty('暂无符合条件的邮件','先读取真实邮件，或调整筛选条件。')}${list.length>emailLimit?button('more-mails',`再显示 50 封（已显示 ${emailLimit} / ${list.length}）`):''}`;
}
function currentGoal(task) {
  return task.assignmentContext===preferenceKey(state.preferences) ? task.assignment?.goalRole || '' : '';
}
function assignmentAdvice(task) {
  if (task.needsConfirmation === false && task.assignment?.match !== 'mine') return '你已核对这项行动与你有关。';
  if (task.assignmentContext !== preferenceKey(state.preferences)) return '';
  return task.assignment?.advice || '';
}
function taskStateLabel(task) { return taskBucket(task,state.preferences)==='reference'?'仅供参考':({pending:'待处理',done:'已完成',ignored:'已忽略'})[task.status||'pending']; }
function taskStatusActions(task) {
  const bucket=taskBucket(task,state.preferences);
  const args=`data-id="${esc(task.id)}"`;
  const confirmMine=bucket!=='mine'?button('task-confirm-mine','与我有关',`class="confirm-mine-btn" ${args}`):'';
  if(bucket==='reference')return confirmMine?`<div class="task-status-actions">${confirmMine}</div>`:'';
  if(task.status==='ignored')return `<div class="task-status-actions">${button('task-ignore','恢复待处理',args)}</div>`;
  return `<div class="task-status-actions">${button('task-ignore','忽略事项',`class="text-btn" ${args}`)}${button('task-toggle',task.status==='done'?'恢复待处理':'标记完成',args)}${confirmMine}</div>`;
}
function taskCard(task) {
  const timing=taskTiming(task,opts()), audience=taskBucket(task,state.preferences);
  const status=audience==='reference'?'仅供参考':task.needsConfirmation?'待核查':'已核查';
  const args=`class="text-btn" data-id="${esc(task.id)}"`;
  return `<article data-task-id="${esc(task.id)}" class="task-card ${task.status==='done'?'done':''}">
    <div class="row between wrap"><span class="badge ${timing.code}">${esc(timing.label)}</span><span class="source-pill">${status}</span></div>
    <h4>${esc(task.title)}</h4>
    <p class="small"><strong>${audienceLabels[audience]}</strong>${task.assignment?.audience?' · '+esc(task.assignment.audience):''}${currentGoal(task)?' · 符合'+esc(currentGoal(task))+'的需求':''}</p>
    <div class="task-date">${taskStatus==='all'?esc(taskStateLabel(task))+' · ':''}${esc(taskDateLabel(task,opts()))}${task.previousDueAt?` · 原 ${esc(localFields(task.previousDueAt).time)}`:''}</div>
    <p class="small muted">${task.manualDeadline?'你设置的日期 · ':''}${task.sourceIds.length} 封来源邮件${task.previousDueAt?' · 有改期记录':''}</p>
    <div class="task-actions">${task.snoozeUntil?`<span class="small">${Date.parse(task.snoozeUntil)>Date.now()?'稍后提醒':'提醒已到'} · ${esc(date(task.snoozeUntil))}</span>`:''}${button('pin-task',task.pinned?'取消置顶':'置顶',args)}${button('task-detail','详情与核查',args)}${taskStatusActions(task)}</div>
  </article>`;
}
function timelineItem(task) {
  const args='class="text-btn" data-id="'+esc(task.id)+'"';
  const when=task.dueAt?localFields(task.dueAt).time:task.dateOnly?'仅日期':'待确认';
  return '<article class="timeline-item" data-task-id="'+esc(task.id)+'"><div class="timeline-time">'+esc(when)+'</div><div>'+button('task-detail',esc(task.title),args)+'<p class="small muted">'+(taskStatus==='all'?esc(taskStateLabel(task))+' · ':'')+esc(audienceLabels[taskBucket(task,state.preferences)])+(task.previousDueAt?' · 原 '+esc(date(task.previousDueAt)):'')+(task.pinned?' · 已置顶':'')+'</p>'+taskStatusActions(task)+'</div></article>';
}
function tasksPage() {
  const statuses=[['pending','待处理'],['done','已完成'],['ignored','已忽略'],['all','全部']];
  const candidates=visibleTasks(state).filter(t=>taskStatus==='all'||(t.status||'pending')===taskStatus);
  const counts={mine:0,check:0,reference:0};
  for(const task of candidates)counts[taskBucket(task,state.preferences)]++;
  const tasks=candidates.filter(t=>{
    const bucket=taskBucket(t,state.preferences);
    return taskAudience==='active'?bucket!=='reference':bucket===taskAudience;
  });
  const groups=new Map();
  for(const task of tasks){
    if(task.pinned && taskMode==='list')continue;
    const day=taskTiming(task,opts()).dateKey||'';
    if(!groups.has(day))groups.set(day,[]);
    groups.get(day).push(task);
  }
  const sections=[...groups].sort(([a],[b])=>a.localeCompare(b)).map(([day,items])=>{
    items.sort((a,b)=>(Date.parse(a.dueAt)||0)-(Date.parse(b.dueAt)||0));
    return `<section class="task-group ${taskMode==='timeline'?'timeline-group':''}"><h4>${esc(day||'时间待确认')}</h4>${items.map(taskMode==='timeline'?timelineItem:taskCard).join('')}</section>`;
  }).join('');
  return `<span class="section-label">助手内部事项</span><h2>每件事，都有着落</h2><p class="page-subtitle">持续保留已保存事项，随时核查来源。</p>
    <div class="segmented">${[['list','清单'],['timeline','时间线']].map(([v,l])=>`<button data-task-mode="${v}" class="${taskMode===v?'active':''}" aria-pressed="${taskMode===v}">${l}</button>`).join('')}</div>
    <div class="segmented">${statuses.map(([v,l])=>`<button data-task-status="${v}" class="${taskStatus===v?'active':''}" aria-pressed="${taskStatus===v}">${l}</button>`).join('')}</div>
    <div class="field"><label for="task-audience">行动归属</label><select id="task-audience">${[['active','我的和待确认',counts.mine+counts.check],['mine',audienceLabels.mine,counts.mine],['check',audienceLabels.check,counts.check],['reference',audienceLabels.reference,counts.reference]].map(([v,l,n])=>`<option value="${v}" ${v===taskAudience?'selected':''}>${l}（${n}）</option>`).join('')}</select></div>
    <p class="small muted">${taskAudience==='reference'?audienceLabels.reference:statuses.find(([s])=>s===taskStatus)[1]} · ${tasks.length} 项</p>
    ${taskAudience==='mine' && counts.check?button('unassigned-tasks',`核查归属待确认（${counts.check}）`,'class="text-btn"'):''}
    ${taskMode==='list' && tasks.some(t=>t.pinned)?`<section class="task-group"><h4>已置顶</h4>${tasks.filter(t=>t.pinned).map(taskCard).join('')}</section>`:''}${sections||(!tasks.length?empty('这里没有事项','汇总后，邮件中的明确行动会出现在这里。'):'')}`;
}
function relatedMarkup(draft) {
  const saved=state.preferences;
  const dirty=preferenceKey(draft)!==preferenceKey(saved) || (draft.focusText||'')!==(saved.focusText||'') || (draft.focusUntil||'')!==(saved.focusUntil||'');
  const active=Boolean(draft.roles?.length || effectiveFocusText(draft) || effectiveRules(draft).some(rule=>rule.focus) || Object.values(draft.categoryRules||{}).some(v=>v===true));
  const matches=active?summaryMails().filter(m=>focusFor(m,draft,state.focusOverrides)):[];
  return `<div class="section-heading"><h3>相关邮件 <span class="count">${matches.length}</span></h3></div>
    <p class="small muted">${dirty?'预览 · 尚未保存':'按当前重点展示'} · ${esc(scopeLabel())}</p>
    ${matches.length?matches.map(m=>`<article class="related-row"><strong>${esc(m.subject)}</strong>${badge(m)}<p>${esc(m.summary||m.evidence||'')}</p>${openSourceControl(m,'在 Outlook 定位原件')}</article>`).join(''):empty('暂无匹配邮件','写下关注内容，或调整已有规则。')}`;
}
function adviceMarkup() {
  const goalMailIds=new Set(state.tasks.filter(t=>t.status==='pending' && currentGoal(t)).flatMap(t=>t.sourceIds));
  const emails=summaryMails().filter(focused).sort((a,b)=>Number(goalMailIds.has(b.id))-Number(goalMailIds.has(a.id)));
  return emails.slice(0,4).map(m=>{
    const related=state.tasks.filter(t=>t.sourceIds?.includes(m.id) && taskBucket(t,state.preferences)!=='reference');
    const open=related.filter(t=>!['done','ignored'].includes(t.status));
    const pending=open.find(t=>currentGoal(t)) || open.find(t=>taskBucket(t,state.preferences)==='mine') || open[0];
    const fresh=m.analysisPreferenceKey===preferenceKey(state.preferences);
    const advice=pending?(!pending.manualDeadline&&!pending.manualTitle&&assignmentAdvice(pending)) || `${audienceLabels[taskBucket(pending,state.preferences)]} · ${pending.title}（${taskDateLabel(pending,opts())}）`:related.length?'关联事项已处理，可回看原通知。':(fresh&&m.nextStep)||'可查看原文中的要求和适用对象。';
    return `<article class="advice-card"><h4>${esc(m.subject)}</h4><p>${esc(advice)}</p>${openSourceControl(m,'在 Outlook 查看依据邮件')}</article>`;
  }).join('')||empty('暂无重点邮件建议','可先刷新汇总，或保存与你有关的关注内容。');
}
function rolesFromInput(value) {
  return rolesFromText(value);
}
function roleGoalFields(roles, goals) {
  return roles.map((role,i)=>`<div class="field"><label for="role-goal-${i}">${esc(role)} · 任务需求</label><textarea id="role-goal-${i}" data-role-goal="${esc(role)}" maxlength="500" placeholder="希望助手优先帮你处理什么？">${esc(Object.hasOwn(goals||{},role)?goals[role]:'')}</textarea></div>`).join('');
}
function roleChips(roles) {
  return `<div class="role-chips" id="role-chips">${roles.map(role=>`<span class="role-chip">${esc(role)}<button class="chip-x" data-action="remove-role" data-id="${esc(role)}" aria-label="移除身份 ${esc(role)}">×</button></span>`).join('')}</div>`;
}
function identityAccount() {
  const address=accountIdentity(window.Office) || (/@/.test(account||'')?account:'');
  return {address:address || '',displayName:service?.mail?.displayName || (source==='graph'?account:'')};
}
function identitySourceLabel(saved) {
  if(!saved)return '';
  return `${saved.source==='model'?'模型建议':'本地规则'} · ${saved.sampled||0} 封样本 · ${date(saved.at)}`;
}
function identitySuggestionMarkup() {
  const saved=state.identitySuggestions, feedback=sanitizeFeedback(state.preferences.identityFeedback);
  const hints=accountHints(identityAccount());
  const cards=(saved?.candidates||[]).map(c=>`<article class="identity-card" data-identity-role="${esc(c.role)}">
    <div class="row between wrap"><strong>${esc(c.role)}</strong><span class="badge ${c.confidence==='high'?'green':c.confidence==='medium'?'yellow':'gray'}">${esc(confidenceLabel(c.confidence))}</span></div>
    <p>${esc(c.reason || '依据原文判断，请核对后再采用。')}</p>
    ${c.evidence?.length?`<ul class="identity-evidence">${c.evidence.map(item=>{const mail=state.emails.find(m=>m.id===item.mailId);return `<li>${esc(item.quote)}<small>${esc(mail?mail.subject+' · '+date(mail.receivedAt):'样本邮件')}</small></li>`;}).join('')}</ul>`:'<p class="small muted">这条建议没有附带原文依据，请谨慎采用。</p>'}
    <div class="row wrap identity-actions">${button('adopt-identity','采用','data-id="'+esc(c.role)+'"')}${button('reject-identity','不准确','data-id="'+esc(c.role)+'"')}${button('rename-identity','改写成…','data-id="'+esc(c.role)+'"')}</div>
  </article>`).join('');
  const notice=saved?.notice?`<p class="notice warning">${esc(saved.notice)}</p>`:'';
  const noCandidates=saved && !cards?empty('这次没有得到可核实的身份','可以手动填写身份，或补充更多邮件样本后再试。'):'';
  const feedbackList=feedback.length?`<details class="identity-feedback-history"><summary>已保存的身份反馈 · ${feedback.length} 条</summary>${feedback.slice().reverse().map(item=>`<div class="feedback-row"><span>${esc(item.verdict==='rejected'?'不准确':item.verdict==='renamed'?'改写成「'+(item.toRole||'')+'」':'已采用')} · ${esc(item.role)}</span>${item.at?`<small>${esc(date(item.at))}</small>`:''}${button('undo-identity-feedback','撤销这条反馈','class="text-btn" data-id="'+esc(item.id)+'"')}</div>`).join('')}<p class="small muted">“不准确”和“改写成”会随下次推断一起发给模型，避免再次给出同样的建议。</p></details>`:'';
  return `<section class="identity-panel" id="identity-suggest">
    <div class="row between wrap"><h4>助手对身份的推断</h4>${saved?`<span class="source-pill">${esc(identitySourceLabel(saved))}</span>`:''}</div>
    <p class="small muted">身份只由你输入决定；下列建议采用前请核对原文。${demo?'这是示例模式，身份推断使用本地规则，不连接任何模型接口。':service?.model?.available?'将抽取最多 16 封样本邮件（主题、发件人、正文前 1200 字）交给已配置的模型。':'未配置模型时使用本地关键词规则，结果仅供核对。'}</p>
    ${hints.length?`<ul class="identity-hints">${hints.map(hint=>`<li>${esc(hint.text)}</li>`).join('')}</ul>`:''}
    ${notice}${cards}${noCandidates}
    <div class="row wrap">${button('suggest-identity',saved?'重新推断身份':'从邮件推断身份',busy?'disabled':'')}${saved&&cards?button('clear-identity','清除这些建议','class="text-btn"'):''}</div>
    ${feedbackList}
  </section>`;
}
function identitySaveText(draft) {
  const saved=state.preferences;
  const changed=preferenceKey({...saved,roles:draft.roles,roleGoals:draft.roleGoals})!==preferenceKey(saved);
  return changed?`当前输入尚未保存 · 已保存的是「${(saved.roles||[]).join('、')||'无'}」`:'已保存 · 邮件重点按当前身份与需求自动更新。';
}
function preferencesPage() {
  const saved=state.preferences, draft=prefsDraft||saved;
  const draftRoles=identityTyped!=null?rolesFromInput(identityTyped):(draft.roles||[]), savedRoles=saved.roles||[];
  const identityIssue=identityInputIssue(identityTyped ?? roleListText(draftRoles));
  const dirty=draftRoles.join('|')!==savedRoles.join('|');
  return `<span class="section-label">个性化设置</span><h2>让重点，贴近你的关注</h2><p class="page-subtitle">设置身份、近期关注和从邮件反馈中保存的规则。</p>
    <details class="profile-box" open><summary><span><strong>身份背景</strong><small>已保存 · ${esc(savedRoles.join('、')||'尚未设置')}</small></span><b>编辑背景</b></summary><div class="field"><label for="roles">你实际承担的身份（直接输入）</label><input id="roles" maxlength="500" value="${esc(identityTyped!=null?identityTyped:roleListText(draftRoles))}" placeholder="例如：数据库系统课程的学生，实验室组会报告人" aria-describedby="roles-help"><p id="roles-help" class="small muted">这里直接写下你的身份，不需要从列表中选择。多个身份用逗号分隔，输入后按回车可以逐个确认。</p></div>${roleChips(draftRoles)}<div id="role-goal-fields">${roleGoalFields(draftRoles,draft.roleGoals)}</div>${identityIssue?`<p class="notice error" role="alert">${esc(identityIssue)}</p>`:''}<p id="identity-save-state" class="small muted" role="status">${esc(identitySaveText({...draft,roles:draftRoles}))}</p><p class="small muted">输入时可在下方预览相关邮件；保存后立即更新邮件重点。手动标记和长期规则仍优先生效。模型摘要可在概览另行刷新。</p>${button('save-preferences','保存并更新重点','class="primary"')}</details>
    ${identitySuggestionMarkup()}
    <section class="focus-panel"><div class="row between"><h3>当前重点</h3><span class="source-pill">${saved.focusText?'已保存':'尚未设置'}</span></div>
    <p>${esc(saved.focusText||'你还没有保存关注内容。')}</p><div class="field"><label for="focus-text">你希望重点关注什么？</label>
    <textarea id="focus-text" maxlength="3000" placeholder="例如：关注学院活动和数据库作业">${esc(draft.focusText||'')}</textarea></div>
    <div class="field"><label for="focus-until">关注结束日期（选填，含当天）</label><input type="date" id="focus-until" value="${esc(draft.focusUntil||'')}"></div>${saved.focusUntil?`<p>${effectiveFocusText(saved)?'有效至':'关注状态 · 已到期或未填写'} ${esc(saved.focusUntil)} ${button('focus-impact','查看到期影响','class="text-btn"')}</p>`:''}<div class="row wrap">${button('save-preferences','保存当前重点','class="primary"')}${button('discard-preferences','取消修改')}${button('clear-focus','清空输入','class="text-btn"')}</div></section>
    <div class="section-heading"><h3>助手建议</h3></div><p class="small muted">基于已保存的重点邮件</p>${adviceMarkup()}
    <section id="related-mail">${relatedMarkup(draft)}</section>
    ${ruleList()}<details class="source-controls"><summary>长期重点规则与时区</summary><div class="controls-body">
    ${categories.map(c=>`<div class="rule-row"><span>${c}</span><select data-rule="${c}" aria-label="${c}重点规则">${[['auto','自动判断'],['yes','列为重点'],['no','不列为重点']].map(([v,l])=>`<option value="${v}" ${(draft.categoryRules[c]===true?'yes':draft.categoryRules[c]===false?'no':'auto')===v?'selected':''}>${l}</option>`).join('')}</select></div>`).join('')}
    <div class="field"><label for="time-zone">显示与解析时区</label><input id="time-zone" value="${esc(draft.timeZone||systemZone)}"></div>${button('preview-preferences','预览并保存规则')}</div></details>`;
}
function modal(title,body,footer='') { $('#dialog-content').innerHTML=`<div class="dialog-head"><h2 id="dialog-title">${esc(title)}</h2><button class="icon-btn" data-action="close" aria-label="关闭弹窗">×</button></div><div class="dialog-body">${body}</div><div class="dialog-foot">${footer || button('close','关闭')}</div>`; if(!$('#dialog').open)$('#dialog').showModal(); }
function closeModal() { $('#dialog').close(); preview=null; analysisConsent=null; ruleDraft=null; }
function sourceEvidence(email,taskId) {
  const task=taskId && state.tasks.find(t=>t.id===taskId && t.sourceIds.includes(email.id));
  const quote=task && [task.assignment?.quote,task.deadlineEvidence,task.actionEvidence].find(s=>s && email.body?.includes(s));
  return quote && email.body?.includes(quote) ? quote : email.evidence && email.body?.includes(email.evidence) ? email.evidence : '';
}
function originalArgs(id,taskId) {
  return `data-id="${esc(id)}" data-source-task="${esc(taskId||'')}"`;
}
function openSourceControl(email,label,taskId) {
  const link=outlookMessageLink(email.originalLink || email.webLink);
  if(link && !demo && !officeReady)return `<a class="text-btn" target="_blank" rel="noopener noreferrer" href="${esc(link)}">${esc(label)}</a>`;
  return button('original',esc(demo && !taskId?'查看示例原文':label),`class="text-btn" ${originalArgs(email.id,taskId)}`);
}
function lookupOriginal(email,taskId,notice='') {
  const args=originalArgs(email.id,taskId);
  const query=email.subject && email.subject!=='（无主题）' ? 'subject:"'+email.subject.replace(/["\r\n]+/g,' ').trim()+'"' : (email.senderAddress || email.sender || '');
  const quote=sourceEvidence(email,taskId);
  modal('在 Outlook 定位原件',`<h3>${esc(email.subject)}</h3><p class="small muted">${esc(email.sender)} · ${esc(date(email.receivedAt))}</p>
    <p>${esc(notice||'这条记录还没有 Outlook 原件链接。复制下面的搜索词，粘贴到 Outlook 顶部搜索框并按回车，再按发件人和日期选择原件。')}</p>
    <label for="source-query">Outlook 搜索词</label><input id="source-query" readonly value="${esc(query)}">
    ${button('copy-query','复制搜索词','class="text-btn"')} <a href="https://outlook.cloud.microsoft/mail/" target="_blank" rel="noopener noreferrer">打开 Outlook 邮箱</a>
    ${quote?`<h4>要定位的原句</h4><p class="evidence">${esc(quote)}</p>${button('copy-evidence','复制原句',args)}<p class="small muted">打开 Outlook 原件后，可按 Ctrl+F 粘贴原句查找。</p>`:''}
    <div class="field"><label for="original-link">关联 Outlook 原件</label><p class="small muted">在邮箱中打开这封邮件，把该邮件的地址粘贴在这里。保存后可直接打开。</p>
    <input id="original-link" type="url" autocomplete="off" value="${esc(outlookMessageLink(email.originalLink||email.webLink))}" placeholder="粘贴 Outlook 网页中的邮件地址"></div>
    <p id="source-link-feedback" role="status"></p>`,(officeReady?button('original','在 Outlook 打开原邮件',args+' class="primary"'):'')+button('local-copy','查看本地副本',args)+button('save-original-link','保存原件链接',args)+button('close','关闭'));
}
async function locateOriginal(id,taskId) {
  const email=state.emails.find(m=>m.id===id);
  if(!email)return;
  if(demo){showOriginal(id,taskId);return;}
  const token=contextKey(), host=window.Office, hostAccount=accountIdentity(host);
  const current=()=>token===contextKey() && accountIdentity(host)===hostAccount;
  const direct=outlookMessageLink(email.originalLink||email.webLink);
  // The embedded add-in always tries the native mailbox API first. A Graph
  // workspace's account is a hash; it must never be compared to an email address.
  if(!officeReady){if(direct){window.open(direct,'_blank','noopener,noreferrer');return;}lookupOriginal(email,taskId);return;}
  if(source==='graph'){
    try{await getStatus();}catch{if(current())lookupOriginal(email,taskId,'无法检查邮箱连接，请稍后重试。');return;}
    if(!current())return;
  }
  const sameMailbox=hostAccount && (source==='graph'
    ? service?.mail?.accountKey===account && service?.mail?.mailboxAddress===hostAccount
    : hostAccount===account);
  if(!sameMailbox){lookupOriginal(email,taskId,'这封邮件属于另一个邮箱。请在对应的 Outlook 邮箱中打开助手后重试。');return;}
  let itemId=sameMailbox && email.officeId;
  if(!itemId && sameMailbox && source==='import'){
    const cached=await loadWorkspace(storageKey('outlook',account),{track:false}).catch(()=>null);
    if(token!==contextKey() || accountIdentity(host)!==account)return;
    const candidates=new Map((cached?.state?.source==='outlook'?cached.state.emails:[]).filter(m=>m.officeId && matchesOriginal(email,m)).map(m=>[m.officeId,m]));
    const current=host.context.mailbox.item;
    if(current?.itemId && !candidates.has(current.itemId) && (current.internetMessageId && current.internetMessageId===email.internetMessageId || current.subject===email.subject)){
      const live=await readCurrentMail(host).catch(()=>null);
      if(token!==contextKey() || accountIdentity(host)!==account)return;
      if(live && matchesOriginal(email,live))candidates.set(live.officeId,live);
    }
    if(candidates.size===1)itemId=candidates.keys().next().value;
  }
  if(!itemId && source==='graph'){
    try {
      toast('正在定位 Outlook 原邮件…');
      const resolved=await api('/api/mail/original',{id:email.id,accountKey:account});
      if(!current())return;
      if(resolved.accountKey!==account || resolved.mailboxAddress!==hostAccount)throw new Error('邮箱账号已切换，请回到原邮箱后重试。');
      itemId=resolved.itemId;
    } catch(err){if(current())lookupOriginal(email,taskId,err.message || 'Outlook 暂时无法定位原邮件，请稍后重试。');return;}
  }
  if(!current())return;
  if(!itemId){lookupOriginal(email,taskId);return;}
  const visibleItem=host.context.mailbox.item;
  const alreadyVisible=visibleItem?.itemId===itemId || Boolean(email.internetMessageId && visibleItem?.internetMessageId===email.internetMessageId);
  try {if(!alreadyVisible)await displayOutlookMessage(host,itemId);}
  catch {if(current())lookupOriginal(email,taskId,'Outlook 未能打开原邮件，请确认原件仍在当前邮箱后重试。');return;}
  if(!current())return;
  closeModal();
  if(alreadyVisible)toast('原邮件已在 Outlook 阅读窗格中显示。');
  if(source==='import' && email.officeId!==itemId){email.officeId=itemId;revision++;await persist();}
}
async function saveOriginalLink(id,taskId) {
  const email=state.emails.find(m=>m.id===id);
  if(!email)return;
  const link=outlookMessageLink($('#original-link').value.trim());
  if(!link){$('#source-link-feedback').textContent='请打开具体邮件后复制它的 Outlook 地址。收件箱首页或搜索页无法定位单封邮件。';return;}
  const previous=email.originalLink, previousTime=email.originalLinkUpdatedAt;
  email.originalLink=link;
  email.originalLinkUpdatedAt=Date.now();
  revision++;
  const token=contextKey();
  const saved=await persist();
  if(token!==contextKey())return;
  if(!saved){
    if(previous)email.originalLink=previous;else delete email.originalLink;
    if(previousTime)email.originalLinkUpdatedAt=previousTime;else delete email.originalLinkUpdatedAt;
    $('#source-link-feedback').textContent='链接保存失败，请保留此窗口后重试。';
    return;
  }
  render();
  modal('已关联 Outlook 原件',`<p>${esc(email.subject)}</p>${openSourceControl(email,'在 Outlook 打开原件',taskId)}`,button('source-options','重新关联',originalArgs(id,taskId))+button('close','关闭'));
}
async function copySourceText(value) {
  if(!value)return;
  try {await navigator.clipboard.writeText(value);toast('已复制');}
  catch {modal('复制定位文字',`<p>选中文字后按 Ctrl+C 复制。</p><textarea id="copy-source-text" readonly>${esc(value)}</textarea>`);$('#copy-source-text').select();}
}
function showOriginal(id,taskId) {
  const email=state.emails.find(e=>e.id===id); if(!email)return;
  const evidence=sourceEvidence(email,taskId);
  const start=evidence ? email.body.indexOf(evidence) : -1;
  const body=start<0?esc(email.body):esc(email.body.slice(0,start))+`<mark id="source-evidence" tabindex="-1">${esc(evidence)}</mark>`+esc(email.body.slice(start+evidence.length));
  modal(demo?'示例邮件原文':'邮件本地副本',`<h3>${esc(email.subject)}</h3><p class="muted small">${esc(email.sender)} · ${esc(date(email.receivedAt))}</p>${email.receivedAtSource==='office-created'?'<p class="small muted">相对日期以 Outlook 提供的邮件创建时间为基准，请核对转发邮件中的原始日期。</p>':''}${email.receivedAtSource==='import-header'?`<p class="small muted">来自 ${esc(email.importFilename)}；时间取自原始邮件 Date 头，并非导入时间。</p>`:''}${email.warnings?.length?`<ul class="small muted">${email.warnings.map(w=>`<li>${esc(w)}</li>`).join('')}</ul>`:''}${email.bodyTruncated?`<div class="notice warning">仅显示前 20,000 字符，请在${email.source==='import'?'原始 EML/MBOX 文件':' Outlook '}中核查完整邮件。</div>`:''}<div class="mail-body">${body}</div>`,`${start>=0?button('locate-evidence','定位副本中的依据'):''}${!demo?openSourceControl(email,'在 Outlook 定位原件',taskId):''}${button('close','关闭')}`);
}
function focusReason(email) {
  if(typeof state.focusOverrides[email.id]==='boolean')return '按你对这封邮件的单独纠正。';
  const learned=appliedRule(email,state.preferences);
  if(learned)return `反馈规则「${learned.keywords}」 · ${ruleMatch(learned,email).reason}`;
  if(typeof state.preferences.categoryRules[email.category]==='boolean')return `按你保存的「${email.category}」分类规则。`;
  const text=effectiveFocusText(state.preferences);
  if(text && focusFor(email,state.preferences)!==focusFor(email,{...state.preferences,focusText:''}))return `近期关注会改变这封的重点判断 · ${text}`;
  if(email.analysisProvider==='model' && email.analysisPreferenceKey===preferenceKey(state.preferences))return '模型结合原文给出的判断，具体依据见下方理由。';
  const local=localProfileFocus(email,state.preferences);
  if(local.active)return local.reason;
  return provider(email);
}
function showReason(id) {
  const email=state.emails.find(e=>e.id===id);if(!email)return;
  const timing=mailTiming(email),args=`class="text-btn" data-id="${esc(id)}"`;
  const assignments=visibleTasks(state).filter(t=>t.sourceIds.includes(id));
  const actions=assignments.map(t=>`<p>${button('task-detail',esc(t.title),`class="text-btn" data-id="${esc(t.id)}"`)} · ${audienceLabels[taskBucket(t,state.preferences)]}<br>${esc(taskDateLabel(t,opts()))}${t.manualDeadline?' · 你设置的日期':''}${t.deadlineEvidence?`<br>${t.manualDeadline?'原文中的安排':'期限原句'} · ${esc(t.deadlineEvidence)}`:t.assignment?.quote?`<br>行动原句 · ${esc(t.assignment.quote)}`:''}</p>`).join('');
  modal(focused(email)?'为什么列为重点？':'邮件判断依据',`<h3>${esc(email.subject)}</h3>${badge(timing)}${deadlineMarkup(email)}<p>${esc(timing.reason)}</p><h4>参与意愿</h4><p>${esc(participationLabel(email))}</p><h4>重点判断来源</h4><p>${esc(focusReason(email))}</p>
    ${email.reason && (!email.analysisPreferenceKey || email.analysisPreferenceKey===preferenceKey(state.preferences))?`<p>${esc(email.reason)}</p>`:'<p>可刷新汇总查看当前身份的判断。</p>'}<h4>原文依据</h4><p class="evidence">${esc(email.evidence||'尚无可定位的依据，请核查原文。')}</p>${actions?'<h4>这封邮件的行动分工</h4>'+actions:''}`,
    openSourceControl(email,'在 Outlook 核查原件')+(!demo?button('source-options','原件定位选项',originalArgs(id)): '')+(sourceEvidence(email)?button('copy-evidence','复制依据原句',originalArgs(id)): '')+button('edit-mail','纠正这封邮件',args)+button('learn-rule','记住这次反馈',args)+button('view-preferences','查看当前重点与规则')+button('close','关闭'));
}
function participationLabel(mail) {
  return mail.participation==='yes'?'你已确认参与':mail.participation==='no'?'你已确认不参与':'是否由你参与，待确认';
}
function selectField(id,label,entries,value) {
  return '<div class="field"><label for="'+id+'">'+esc(label)+'</label><select id="'+id+'">'+options(entries,value)+'</select></div>';
}
function mailEditor(id) {
  const mail=state.emails.find(m=>m.id===id);if(!mail)return;
  const edit=state.mailEdits?.[id]||{}, args='data-id="'+esc(id)+'"';
  const tri=[['auto','使用当前建议'],['yes','是'],['no','否']];
  const asChoice=v=>typeof v==='boolean'?(v?'yes':'no'):'auto';
  const linked=state.tasks.filter(t=>t.sourceIds.includes(id));
  taskEditContext=contextKey();
  modal('纠正这封邮件','<h3>'+esc(mail.subject)+'</h3><p>当前判断 · '+esc(mail.category||'其他')+' · '+(focused(mail)?'重点':'普通')+' · '+esc(participationLabel(mail))+'</p>'+
    selectField('edit-focus','列为个人重点',tri,asChoice(state.focusOverrides[id]))+
    selectField('edit-category','主题分类',[['','使用当前建议'],...categories.map(c=>[c,c])],edit.category||'')+
    selectField('edit-participation','我是否参与',[['','尚待确认'],['yes','我要参与／申请'],['no','我不参与']],edit.participation||'')+
    selectField('edit-action','邮件是否要求行动',tri,asChoice(edit.requiresAction))+
    '<h4>行动和截止时间</h4>'+linked.map(t=>'<p>'+button('edit-mail-task',esc(t.title),originalArgs(id,t.id))+' · '+esc(taskDateLabel(t,opts()))+'</p>').join('')+
    button('new-task','从这封邮件建立待办',args)+'<p class="small muted">打开待办时会保存本封修改。保存后可在“最近修改”撤销。</p>',
    button('close','取消')+button('save-mail-edit','仅保存本封',args)+button('save-and-learn','保存本封并预演规则',args));
}
function saveMailEdit(id) {
  if(taskEditContext!==contextKey())throw new Error('邮件已更新，请重新打开纠正窗口。');
  const next=clone(state),edit={},focus=$('#edit-focus').value,action=$('#edit-action').value;
  if(focus==='auto')delete next.focusOverrides[id];else next.focusOverrides[id]=focus==='yes';
  if($('#edit-category').value)edit.category=$('#edit-category').value;
  if($('#edit-participation').value)edit.participation=$('#edit-participation').value;
  if(action!=='auto')edit.requiresAction=action==='yes';
  next.mailEdits||={};
  if(Object.keys(edit).length)next.mailEdits[id]=edit;else delete next.mailEdits[id];
  closeModal();change(applyMailEdits(next),'已保存单封纠正');
}
function newTask(id) {
  const mail=state.emails.find(m=>m.id===id);if(!mail)return;
  taskEditContext=contextKey();
  modal('从邮件建立待办','<p>来源 · '+esc(mail.subject)+'</p><div class="field"><label for="new-task-title">待办名称</label><input id="new-task-title" maxlength="300" value="'+esc(mail.subject)+'"></div><div class="field"><label for="new-task-date">截止日期（选填）</label><input type="date" id="new-task-date"></div><div class="field"><label for="new-task-time">截止时间（选填）</label><input type="time" id="new-task-time"></div>',button('close','取消')+button('create-mail-task','保存为我的待办','data-id="'+esc(id)+'"'));
}
function createMailTask(id) {
  if(taskEditContext!==contextKey())throw new Error('邮件已变化，请重新建立待办。');
  const title=$('#new-task-title').value.trim(),day=$('#new-task-date').value,time=$('#new-task-time').value;
  if(!title || (time&&!day))throw new Error('请填写名称；指定时刻时还需选择日期。');
  const next=clone(state);
  next.tasks.push({id:'manual-'+crypto.randomUUID(),title,dueAt:day&&time?parseWall(day,time):null,dateOnly:day&&!time?day:null,
    status:'pending',manualTitle:true,manualDeadline:true,needsConfirmation:false,sourceIds:[id],analysisProvider:'manual'});
  closeModal();change(next,'已从邮件建立待办');
}
function ruleState(rule) {
  if(rule.status==='paused')return '已暂停';
  if(rule.status==='disabled')return '已停用';
  return rule.until && rule.until<key(new Date())?'已到期':'生效中';
}
function ruleList() {
  const rules=Object.values(state.preferences.feedbackRules||{}).sort((a,b)=>b.updated-a.updated);
  if(!rules.length)return '<section class="card"><h3>反馈规则</h3><p class="small muted">在单封邮件的纠正窗口选择“保存本封并预演规则”，即可在这里管理。</p></section>';
  return '<section class="card"><h3>反馈规则</h3>'+rules.map(r=>{
    const args='class="text-btn" data-id="'+esc(r.id)+'"';
    return '<article class="related-row"><strong>'+esc(r.keywords)+' · '+ruleState(r)+'</strong><p>'+esc(ruleConditions(r))+'</p><p class="small">来自 '+esc(r.sourceSubject)+' · 有效至 '+esc(r.until||'长期')+'</p>'+
      button('edit-rule','修改并预演',args)+button('rule-impact','查看影响',args)+(r.status==='active'?button('pause-rule','暂停',args):button('resume-rule','恢复',args))+(r.status!=='disabled'?button('disable-rule','停用',args):'')+'</article>';
  }).join('')+'</section>';
}
function ruleConditions(r) {
  return [r.action||'全部行动',r.contains?'原文含“'+r.contains+'”':'不限原文短语',r.personal?'仅已确认本人参与':'不限参与状态',r.sender?'仅 '+r.sender:'全部发件人',r.focus?'列为重点':'不列为重点'].join(' · ');
}
function openRule(mailId,ruleId) {
  const existing=ruleId && state.preferences.feedbackRules?.[ruleId],mail=state.emails.find(m=>m.id===(existing?.sourceId || mailId));
  if(!mail && !existing)return;
  ruleContext=contextKey();
  ruleDraft=existing?clone(existing):{id:crypto.randomUUID(),sourceId:mailId,sourceSubject:mail.subject,sourceSender:mail.sender,keywords:'',action:'',sender:'',personal:false,until:'',focus:focused(mail),status:'active'};
  ruleForm();
}
function ruleForm() {
  const r=ruleDraft;if(!r)return;
  modal('预演反馈规则','<p>源邮件 · '+esc(r.sourceSubject)+'</p><div class="field"><label for="learn-words">主题词（多个用逗号分隔，命中任一）</label><input id="learn-words" maxlength="180" value="'+esc(r.keywords)+'" placeholder="例如：资助，奖学金"></div>'+
    selectField('learn-action','所需行动',[['','不限'],...['回复','提交','参加','确认','报名'].map(v=>[v,v])],r.action)+
    '<div class="field"><label for="learn-contains">原文还须包含（选填）</label><input id="learn-contains" maxlength="120" value="'+esc(r.contains||'')+'" placeholder="例如：申请材料"></div>'+selectField('learn-personal','适用对象',[['all','不限参与状态'],['mine','仅我确认参与的邮件']],r.personal?'mine':'all')+
    selectField('learn-scope','发件人范围',[['all','全部发件人'],['sender','仅来源邮件的发件人']],r.sender?'sender':'all')+
    selectField('learn-focus','建议',[['yes','列为重点'],['no','不列为重点']],r.focus?'yes':'no')+
    '<div class="field"><label for="learn-until">有效至（选填，含当天）</label><input id="learn-until" type="date" value="'+esc(r.until)+'"></div>',button('close','取消')+button('preview-rule','预演影响'));
}
function previewRule() {
  if(!ruleDraft || ruleContext!==contextKey())throw new Error('邮件或规则已变化，请重新预演。');
  const keywords=$('#learn-words').value.trim();
  if(!keywords.split(/[,，、]/).some(w=>w.trim()))throw new Error('请先填写至少一个主题词。');
  Object.assign(ruleDraft,{keywords,action:$('#learn-action').value,contains:$('#learn-contains').value.trim(),personal:$('#learn-personal').value==='mine',sender:$('#learn-scope').value==='sender'?ruleDraft.sourceSender:'',
    focus:$('#learn-focus').value==='yes',until:$('#learn-until').value,status:'active',updated:Date.now()});
  if(ruleDraft.until && ruleDraft.until<key(new Date()))throw new Error('结束日期已经过去，请重新选择。');
  modal('规则预演 · 尚未生效',ruleExamples(ruleDraft),button('close','取消')+button('adjust-rule','调整条件再预演')+button('save-rule','确认保存规则'));
}
function ruleExamples(r, retrospective=false) {
  const prefs=state.preferences, base={...prefs,feedbackRules:{...prefs.feedbackRules}};
  if(retrospective)delete base.feedbackRules[r.id];
  const proposal={...prefs,feedbackRules:{...prefs.feedbackRules,[r.id]:{...r,status:'active',until:retrospective?'':r.until}}};
  const before=retrospective?proposal:prefs, after=retrospective?base:proposal;
  const groups={match:[],near:[],unknown:[]};
  for(const mail of state.emails){
    const match=ruleMatch(r,mail);if(match.kind==='outside')continue;
    const old=focusFor(mail,before,state.focusOverrides), next=focusFor(mail,after,state.focusOverrides);
    const ambiguous=/资格.{0,6}(?:未知|待定|待确认|待审核)|符合.{0,6}条件|如(?:果)?符合|eligible/i.test(mail.subject+' '+mail.body);
    const invitation=/讲座|宣讲|说明会|邀请|invitation/i.test(mail.subject);
    const bucket=match.kind==='match'?(ambiguous && mail.participation!=='yes'?'unknown':invitation?'near':'match'):match.kind;
    groups[bucket].push('<p><strong>'+esc(mail.subject)+'</strong><br>'+(old?'重点':'普通')+' → '+(next?'重点':'普通')+' · '+esc(match.reason)+(ambiguous?' · 资格需核实':'')+
      (invitation?' · 邀请类邮件，请核查是否误匹配':'')+(typeof state.focusOverrides[mail.id]==='boolean'?' · 本封人工重点优先':'')+'</p>');
  }
  return '<p>'+esc(ruleConditions(r))+'</p>'+[['match','应该匹配'],['near','容易误匹配'],['unknown','信息不足']].map(([k,l])=>'<details open><summary>'+l+' · '+groups[k].length+' 封</summary>'+(groups[k].join('')||'<p>当前邮件中没有此类样例。</p>')+'</details>').join('');
}
function updateRule(id,status) {
  const next=clone(state),rule=next.preferences.feedbackRules?.[id];if(!rule)return;
  if(status==='active' && rule.until && rule.until<key(new Date())){openRule(null,id);return;}
  rule.status=status;rule.updated=Date.now();prefsDraft=null;change(next,'已更新规则 · '+rule.keywords);
}
function showCorrection(ids) { selected=new Set(ids); modal('纠正个人重点',`<p>已选择 ${ids.length} 封邮件。期限与紧迫度不受此修改影响。</p><div class="field"><label for="correction-value">重点判断</label><select id="correction-value"><option value="yes">列为重点</option><option value="no">不列为重点</option><option value="auto">恢复自动判断</option></select></div><div class="field"><label for="correction-scope">应用范围</label><select id="correction-scope"><option value="message">仅所选邮件</option><option value="category">所选邮件所属分类及今后同类邮件</option></select></div>`,button('close','取消')+button('preview-correction','预览影响','class="primary"')); }
function showPreview(result,label) {
  const profile=result.next.preferences;
  const changed=preferenceKey(profile)!==preferenceKey(state.preferences);
  const roles=changed?(profile.roles||[]).map(role=>`<p><strong>${esc(role)}</strong>${Object.hasOwn(profile.roleGoals||{},role)?' · '+esc(profile.roleGoals[role]):''}</p>`).join(''):'';
  preview=result.next; previewLabel=label; previewContext=contextKey(); modal('确认修改影响',`${roles?'<h3>即将保存的身份与需求</h3>'+roles:''}<div class="change-counts"><div><strong>${result.added.length}</strong>新增重点</div><div><strong>${result.removed.length}</strong>取消重点</div></div>${[...result.added.map(e=>'＋ '+e.subject),...result.removed.map(e=>'－ '+e.subject)].map(t=>`<p>${esc(t)}</p>`).join('') || '<p>当前邮件的重点标记没有变化。新规则仍会保存。</p>'}<p class="small muted">保存后可在“最近修改”中撤销。</p>`,button('close','返回')+button('apply-preview','保存修改','class="primary"')); }
function readPreferences() {
  const timeZone=$('#time-zone').value.trim();
  try { new Intl.DateTimeFormat('en',{timeZone}); }
  catch { throw new Error('请输入有效时区，例如 Asia/Shanghai 或 Europe/London。'); }
  const categoryRules={};
  for(const el of document.querySelectorAll('[data-rule]')){
    if(el.value!=='auto')categoryRules[el.dataset.rule]=el.value==='yes';
  }
  const roles=rolesFromInput($('#roles').value);
  if(roles.some(role=>role.length>100))throw new Error('每个角色名称最多 100 字。');
  const goals=new Map(Object.entries((prefsDraft||state.preferences).roleGoals||{}));
  for(const el of document.querySelectorAll('[data-role-goal]'))goals.set(el.dataset.roleGoal,el.value.trim());
  const roleGoals=Object.fromEntries(roles.filter(role=>goals.get(role)).map(role=>[role,goals.get(role)]));
  return {...state.preferences,setupSeen:true,roles,roleGoals,focusText:$('#focus-text').value.trim(),focusUntil:$('#focus-until').value || '',categoryRules,timeZone};
}
function savePreferences() {
  const preferences=readPreferences(), result=previewPreferences(state,preferences);
  prefsDraft=null;identityTyped=null;
  change(result.next,`偏好已保存，重点已更新：新增 ${result.added.length} 封，取消 ${result.removed.length} 封`);
}
/** The input box is the source of truth for a draft, even before it is saved. */
function identityDraftRoles() {
  const typed=$('#roles');
  if(typed && page==='preferences')identityTyped=typed.value;
  if(identityTyped!=null)return rolesFromInput(identityTyped);
  return (prefsDraft||state.preferences).roles||[];
}
/** Read what the user has typed right now, before any action rewrites the box. */
function captureIdentityTyping() {
  const typed=$('#roles');
  if(typed && page==='preferences')identityTyped=typed.value;
}
function refreshIdentityFields() {
  if(page!=='preferences')return;
  const roles=identityDraftRoles();
  try{prefsDraft=readPreferences();}catch{/* An over-long or partially typed value is reported when saving. */}
  const chips=$('#role-chips'),goals=$('#role-goal-fields');
  if(chips)chips.outerHTML=roleChips(roles);
  if(goals)goals.innerHTML=roleGoalFields(roles,(prefsDraft||state.preferences).roleGoals);
  updateDraft();
}
/** Sample real mail, then let the model (or the local rules) propose identities. */
async function suggestIdentity() {
  const batch=summaryMails().length?summaryMails():mails();
  if(!batch.length){toast('当前范围没有邮件，先读取邮件再做身份推断。');return;}
  const roles=identityDraftRoles();
  const accountInfo=identityAccount();
  const request=identityRequest(batch,{...accountInfo,roles,feedback:state.preferences.identityFeedback||[]});
  let candidates=[],sourceKind='local',notice='';
  if(!demo && !busy)await getStatus();
  if(!demo && service?.model?.available){
    busy='正在根据邮件推断身份…';render();
    try {
      const result=await api('/api/identity/suggest',request);
      // Verify again in the browser: evidence must exist in the exact sample we sent.
      candidates=verifyCandidates({candidates:result.candidates},request);
      sourceKind='model';
      notice=result.notice || (candidates.length?'' : '模型没有给出可在原文中核实的身份建议；可手动填写身份。');
    } catch(err){
      notice=`模型推断未完成（${err.message}）已改用本地规则，仅供参考。`;
    } finally {busy='';}
  }
  if(sourceKind==='local'){
    candidates=suggestIdentitiesLocally(batch,{feedback:state.preferences.identityFeedback||[]});
    if(!candidates.length)notice=notice||'本地规则没有找到足够明确的身份线索；可以手动填写身份。';
  }
  const next=clone(state);
  next.identitySuggestions={source:sourceKind,candidates,at:new Date().toISOString(),sampled:request.emails.length,notice,
    ...(sourceKind==='model'?{model:service?.model?.model||'',account:accountInfo.address||''}:{})};
  change(next,sourceKind==='model'?'已更新模型身份建议':'已更新本地身份建议');
}
function rememberIdentityFeedback(verdict,role,toRole='') {
  const next=clone(state);
  next.preferences.identityFeedback=recordFeedback(next.preferences.identityFeedback,{id:'fb-'+crypto.randomUUID(),verdict,role,toRole,source:state.identitySuggestions?.source||'manual',at:new Date().toISOString()});
  return next;
}
/**
 * Feedback edits the draft box only; saving identities stays an explicit step, so
 * nothing the user has not confirmed is written into the saved profile.
 */
function applyIdentityFeedback(verdict,role) {
  const typedRoles=identityDraftRoles();
  const next=rememberIdentityFeedback(verdict,role);
  if(verdict==='adopted'){
    const goals={...(next.preferences.roleGoals||{})};
    const typedGoal=Array.from(document.querySelectorAll('[data-role-goal]')).find(el=>el.dataset.roleGoal===role)?.value.trim();
    if(typedGoal)goals[role]=typedGoal;
    const roles=addRole(typedRoles,role);
    next.preferences.roleGoals=Object.fromEntries(Object.entries(goals).filter(([name,goal])=>roles.includes(name)&&goal));
    identityTyped=roleListText(roles) || null;
  }else{
    identityTyped=roleListText(typedRoles) || null;
  }
  prefsDraft=null;
  change(next,verdict==='adopted'?`已把“${role}”填入身份，保存后生效`:`已记下“${role}”不准确，下次推断会避开`);
}
function openRenameIdentity(role) {
  modal('改写身份建议',`<p>当前建议 · <strong>${esc(role)}</strong></p><p class="small muted">写成你实际的身份，例如把“学生”改成“数据库系统课程的学生”。改写后的名称会替换这条建议，并告诉助手原来的说法不准确。</p><div class="field"><label for="rename-role">你的身份</label><input id="rename-role" maxlength="100" value="${esc(role)}" autocomplete="off"></div>`,button('close','取消')+button('save-rename-identity','保存并采用',`class="primary" data-id="${esc(role)}"`));
  $('#rename-role')?.focus();
}
function saveRenameIdentity(role) {
  const target=($('#rename-role')?.value||'').trim();
  if(!target)throw new Error('请写下你实际的身份，或取消本次改写。');
  if(target.length>100)throw new Error('每个身份最多 100 字。');
  if(target===role){closeModal();applyIdentityFeedback('adopted',role);return;}
  const typedRoles=identityDraftRoles();
  const next=rememberIdentityFeedback('renamed',role,target);
  const roles=addRole(typedRoles,target);
  next.preferences.roleGoals=Object.fromEntries(Object.entries(next.preferences.roleGoals||{}).filter(([name])=>roles.includes(name)));
  if(next.identitySuggestions){
    next.identitySuggestions={...next.identitySuggestions,candidates:(next.identitySuggestions.candidates||[]).map(c=>c.role===role?{...c,role:target,adopted:true}:c)};
  }
  prefsDraft=null;identityTyped=roleListText(roles) || null;closeModal();
  change(next,`已改写成“${target}”并填入身份，保存后生效`);
}
function undoIdentityFeedback(id) {
  const next=clone(state);
  const entry=(next.preferences.identityFeedback||[]).find(item=>item.id===id);
  next.preferences.identityFeedback=dropFeedback(next.preferences.identityFeedback||[],id);
  change(next,entry?`已撤销身份反馈 · ${entry.role}`:'已撤销身份反馈');
}
/**
 * Removing a saved identity edits the saved list and the box together. It never
 * promotes unconfirmed typing into a saved identity — that still needs 保存身份与需求.
 */
function removeIdentityRole(role) {
  const typed=$('#roles');
  const roles=removeRole(identityDraftRoles(),role);
  const savedRoles=removeRole(state.preferences.roles||[],role);
  if(typed)typed.value=roleListText(roles);
  const next=clone(state);
  next.preferences.roles=savedRoles;
  next.preferences.roleGoals=Object.fromEntries(Object.entries(next.preferences.roleGoals||{}).filter(([name])=>savedRoles.includes(name)));
  // An adopted record only describes a role you currently hold; drop the stale one.
  next.preferences.identityFeedback=sanitizeFeedback(next.preferences.identityFeedback||[]).filter(item=>item.verdict!=='adopted'||savedRoles.includes(item.role));
  prefsDraft=null;identityTyped=roleListText(roles) || null;
  change(next,`已移除身份 · ${role}`);
}
function localFields(value) { const p=zonedParts(value,opts().timeZone);return p?{date:`${p.year}-${String(p.month).padStart(2,'0')}-${String(p.day).padStart(2,'0')}`,time:`${String(p.hour).padStart(2,'0')}:${String(p.minute).padStart(2,'0')}`}:{date:'',time:''}; }
function parseWall(day,time) { if(!day)return null;const [year,month,d]=day.split('-').map(Number),[hour,minute]=time.split(':').map(Number);const result=zonedInstant({year,month,day:d,hour,minute},opts().timeZone);if(!result)throw new Error('该时刻在所选时区不存在或有夏令时歧义，请调整时间。');return result; }
function showTask(id) {
  const task=state.tasks.find(t=>t.id===id);if(!task)return;taskEditContext=contextKey();
  const fields=localFields(task.dueAt),reminder=localFields(task.reminderAt);
  modal('事项详情与核查',`<div class="notice">${esc(taskDateLabel(task,opts()))}${task.previousDueAt?'<br>原安排：'+esc(date(task.previousDueAt)):''}</div><h4>行动归属 · ${audienceLabels[taskBucket(task,state.preferences)]}</h4><p>${esc(task.assignment?.audience||'适用对象待核查')}${assignmentAdvice(task)?' · '+esc(assignmentAdvice(task)):''}</p>${task.assignment?.quote?`<blockquote class="evidence">${esc(task.assignment.quote)}</blockquote>`:''}<h4>来源邮件</h4>${task.sourceIds.map(id=>{const e=state.emails.find(e=>e.id===id);return e?`<div class="related-row">${openSourceControl(e,'在 Outlook 定位 · '+e.subject,task.id)}<small>${esc(e.sender)} · ${esc(date(e.receivedAt))}</small>${sourceEvidence(e,task.id)?`<p>${esc(sourceEvidence(e,task.id))}</p>${button('copy-evidence','复制依据原句',originalArgs(e.id,task.id))}`:''}${!demo?button('source-options','原件定位选项',originalArgs(e.id,task.id)):''}</div>`:'';}).join('')}<div class="field"><label for="task-title">事项名称</label><input id="task-title" maxlength="300" value="${esc(task.title)}"></div><div class="row"><div class="field grow"><label for="task-date">日期（可留空）</label><input type="date" id="task-date" value="${fields.date || task.dateOnly || ''}"></div><div class="field grow"><label for="task-time">时间（可留空）</label><input type="time" id="task-time" value="${fields.time}"></div></div><p class="small muted">时区 ${esc(opts().timeZone)}。原文只有日期时，可以保留时间为空；不要为补全界面猜测期限。</p><div class="field"><label for="task-reminder">个人日历提醒（可留空）</label><input id="task-reminder" type="datetime-local" value="${reminder.date?reminder.date+'T'+reminder.time:''}"></div><p class="small muted">有具体时刻时导出为从该时刻开始的 30 分钟日历事项；仅日期时导出全天事项。提醒需在 Outlook 导入后生效，助手关闭时不会自行通知。</p><div class="field"><label for="snooze-until">稍后提醒（在助手内查看）</label><input type="datetime-local" id="snooze-until" value="${esc(localInput(task.snoozeUntil))}"></div><label class="checkbox"><input type="checkbox" id="task-confirmed" ${task.needsConfirmation?'':'checked'}>我已核对原文，这项行动与我有关</label>`,button('task-ignore',task.status==='ignored'?'恢复待处理':'忽略事项',`data-id="${esc(id)}"`)+button('export-task','导出日历',`data-id="${esc(id)}"`)+button('save-task','保存核查',`class="primary" data-id="${esc(id)}"`));
}
function editedTask(id) {
  if(taskEditContext!==contextKey())throw new Error('事项已更新，请关闭并重新打开核查窗口，避免覆盖新的期限。');
  const task=clone(state.tasks.find(t=>t.id===id));const title=$('#task-title').value.trim();if(!title)throw new Error('请填写事项名称。');
  const day=$('#task-date').value,time=$('#task-time').value;if(time&&!day)throw new Error('请先选择日期，或清空时间。');
  const oldFields=localFields(task.dueAt), dateChanged=day!==(oldFields.date || task.dateOnly || '') || time!==oldFields.time;
  const dueAt=dateChanged?(day&&time?parseWall(day,time):null):(task.dueAt || null),dateOnly=dateChanged?(day&&!time?day:null):(task.dateOnly || null);
  if(title!==task.title){task.originalTitle ||= task.title;task.manualTitle=true;task.title=title;}
  if(dateChanged){task.manualDeadline=true;task.dueAt=dueAt;task.dateOnly=dateOnly;}
  const reminder=$('#task-reminder').value;task.reminderAt=reminder?parseWall(...reminder.split('T')):null;task.needsConfirmation=!$('#task-confirmed').checked;
  const snooze=$('#snooze-until').value;
  task.snoozeUntil=snooze?parseWall(...snooze.split('T')):null;
  return task;
}
function saveTask(id) {const task=editedTask(id),next=clone(state);next.tasks=next.tasks.map(t=>t.id===id?task:t);closeModal();change(next,'已保存事项核查');return task;}
function confirmTaskMine(id) {const next=clone(state),task=next.tasks.find(t=>t.id===id);if(!task)return;task.needsConfirmation=false;if(task.status==='ignored')task.status='pending';if($('#dialog').open)closeModal();change(next,'已确认与我有关');}
function toggleTask(id) {const next=clone(state),task=next.tasks.find(t=>t.id===id);if(!task)return;task.status=['done','ignored'].includes(task.status)?'pending':'done';change(next,task.status==='done'?'已标记完成':'已恢复待处理');}

async function api(path,body) {
  const modelCall=path==='/api/analyze' || path==='/api/model/test' || path==='/api/identity/suggest';
  const response=await fetch(path,{method:body===undefined?'GET':'POST',headers:body===undefined?{}:{'Content-Type':'application/json'},...(body===undefined?{}:{body:JSON.stringify(body)}),signal:AbortSignal.timeout(modelCall?135000:75000)});
  let data;try{data=await response.json();}catch{throw new Error('本地服务返回内容无法读取，请检查服务是否启动。');}
  if(!response.ok){const failure=new Error(data.error?.message || data.error || `请求失败（${response.status}）`);failure.status=response.status;failure.code=data.error?.code;failure.retryAfter=data.error?.retryAfter;throw failure;}return data;
}
async function getStatus() {try{service=await api('/api/status');}catch{service=null;}return service;}
async function connections(section='all') {if(demo){modal('示例模式', '<p>示例模式与真实邮箱隔离。请从 Outlook 中打开正式加载项后配置接口与读取真实邮件。</p>');return;}await getStatus();drawConnections(section);}
function mailSettingsBody() {
  const remembered=service?.mail?.rememberLogin;
  const note=remembered?(service.mail.savedLogin?'登录已加密保存在此 Windows 用户下。打开插件时会自动恢复并读取整个收件箱；断开登录会删除保存的凭据。':'登录后会在此 Windows 用户下加密保存。下次打开插件将自动恢复并读取整个收件箱。'):'此安装尚未启用记住登录，服务重启后需要重新登录。';
  return `<p class="notice">${note}</p>`+mailSettingsFields();
}
function mailSettingsFields() {
  return `<h3>连接收件箱以批量读取邮件</h3><p>优先助手已打开。读取 Outlook 当前邮件可直接使用加载项；批量读取收件箱还需要你们注册的 Microsoft 应用 Client ID、租户 ID，以及邮箱本人授予的 Mail.Read 权限。</p><p class="small muted">${service?.mail?.connected?'邮箱已连接，可以选择范围开始读取。':service?.mail?.configured?'应用配置已保存。请登录 Microsoft，完成此邮箱的读取授权。':'尚未配置 Microsoft 应用。请先按下面步骤获取 Client ID，再保存并登录。'}这里填写 Microsoft 邮箱应用信息，不需要模型 API Key。</p><div id="mail-settings-error" class="notice error" role="alert" hidden></div><details id="mail-registration-help" ${service?.mail?.configured?'':'open'}><summary>获取 Client ID 与连接步骤</summary><ol><li>打开 <a href="https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade" target="_blank" rel="noopener noreferrer">Microsoft Entra 应用注册</a>，选择你们已有的应用或新建应用；学校账号通常选择该学校的单租户应用。</li><li>在应用“概述”页复制<strong>应用程序（客户端）ID</strong>与<strong>目录（租户）ID</strong>，分别填入下面两个输入框。</li><li>在“身份验证”中启用“允许公共客户端流”。本插件使用设备代码登录，不需要客户端密钥。</li><li>添加 Microsoft Graph <strong>委托权限</strong> Mail.Read、User.Read、offline_access。</li><li>点击“保存邮箱配置”，再点“登录 Microsoft”，由邮箱本人完成授权。学校不允许自行注册或授权时，请联系管理员提供应用 ID 或批准访问。</li></ol></details><div class="field"><label for="mail-client">Microsoft 应用 Client ID</label><input id="mail-client" value="${esc(service?.mail?.clientId || '')}" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" maxlength="100" autocomplete="off" spellcheck="false" aria-describedby="mail-client-help"><p id="mail-client-help" class="small muted">应为应用“概述”页的 36 位 ID，格式为 8-4-4-4-12 位十六进制字符。上方仅示意格式，请复制你们自己的 ID；不是邮箱地址、应用名称或模型 API Key。</p></div><div class="field"><label for="mail-tenant">Tenant ID（目录／租户 ID）</label><input id="mail-tenant" value="${esc(service?.mail?.tenantId || 'common')}" placeholder="应用概述中的目录（租户）ID" autocomplete="off" aria-describedby="mail-tenant-help"><p id="mail-tenant-help" class="small muted">学校单租户应用请复制该学校的目录（租户）ID。只有应用支持相应账号类型时，才使用 common 或 organizations。</p></div><div class="row wrap">${button('save-mail','保存邮箱配置',busy||mailConfigSaving?'disabled':'')}${button('login-mail',service?.mail?.connected?'重新登录':'登录 Microsoft',service?.mail?.configured&&!busy?'':'disabled')}</div>${service?.mail?.connected?`<p>已连接 ${esc(service.mail.displayName)}</p><div class="row wrap">${button('graph-read-week','读取最近 7 天并同步',busy?'disabled':'')}${button('graph-read-all','读取全部历史并同步',busy?'disabled':'')}${button('disconnect-mail','断开登录',busy?'disabled':'')}</div>`:''}<p class="small muted">没有应用 Client ID 时，可以先读取 Outlook 当前邮件，或导入 EML/MBOX 文件。文件导入无需 Microsoft 应用授权。</p><p class="small muted">${service?.mail?.rememberLogin?'已启用记住登录：下次从 Outlook 打开助手时，会自动恢复并读取整个收件箱。':'默认读取最近 7 天。'}概览可选择自选日期或全部历史；面板可见时每 60 秒检查所选范围。</p>`;
}
/** Explain where the key lives; the field is empty because the key is never sent back. */
function keyStatusShort() {
  const key=service?.model?.key;
  if(key?.set)return `已保存密钥（末 4 位 ${key.last4}），留空即保留`;
  return '在这里输入，不需要发送到聊天';
}
function keyStatusDetail() {
  const key=service?.model?.key;
  if(key?.set){
    const when=key.savedAt?` · 保存于 ${date(key.savedAt)}`:'';
    return `本机已保存 ${key.length} 位密钥${when}，指纹 ${key.fingerprint}。输入框故意留空：密钥不会回传到页面，留空保存也等于沿用它。要确认它是否仍被服务商接受，点“检查密钥”。`;
  }
  return '尚未保存密钥。服务端不保留明文回显，保存后输入框会清空，这是正常的。';
}
async function checkModelKey() {
  const output=$('#model-check-result');if(!output || modelCheckRunning)return;
  const controls=Array.from(document.querySelectorAll('#dialog [data-action="test-model"],#dialog [data-action="sample-model"],#dialog [data-action="save-model"],#dialog [data-action="keycheck-model"],#sample-role'));
  modelCheckRunning=true;controls.forEach(el=>el.disabled=true);
  output.hidden=false;output.className='notice';output.textContent='正在向服务商核对密钥…最多等待 30 秒。';
  try {
    const result=await api('/api/model/keycheck',{});
    output.className=result.modelListed?'notice':'notice warning';
    output.textContent=`密钥有效。${result.message}（指纹 ${result.fingerprint}，可用模型 ${result.modelCount} 个）`;
    await getStatus();drawConnections(connectionView);
  } catch(err){
    output.className='notice error';
    output.textContent=err.message;
  } finally {modelCheckRunning=false;controls.forEach(el=>el.disabled=false);}
}
function showMailSettingsError(message,field='mail-client') {
  const notice=$('#mail-settings-error');if(notice){notice.textContent=message;notice.hidden=false;notice.scrollIntoView?.({block:'nearest'});}
  const help=$('#mail-registration-help');if(help)help.open=true;
  const input=$('#'+field);if(input){input.ariaInvalid='true';input.focus();}
}
async function saveMailSettings() {
  if(mailConfigSaving)return;
  const clientId=$('#mail-client').value.trim(),tenantId=$('#mail-tenant').value.trim() || 'common';
  if(!clientId){showMailSettingsError('尚未填写 Microsoft 应用 Client ID。请先打开“Microsoft Entra 应用注册”，在应用“概述”页复制“应用程序（客户端）ID”，粘贴到下方后再保存。');return;}
  if(!/^[a-fA-F0-9]{8}(?:-[a-fA-F0-9]{4}){3}-[a-fA-F0-9]{12}$/.test(clientId)){showMailSettingsError('Client ID 格式不正确。请复制应用“概述”页的“应用程序（客户端）ID”（36 位，8-4-4-4-12 格式），不要填写邮箱地址、应用名称、租户 ID 或模型 API Key。');return;}
  if(tenantId.length>120 || !/^[A-Za-z0-9.-]+$/.test(tenantId)){showMailSettingsError('租户 ID 格式不正确。请复制同一应用“概述”页的“目录（租户）ID”；学校单租户应用应使用该学校的租户 ID。','mail-tenant');return;}
  const section=connectionView,saveButton=$('[data-action="save-mail"]');mailConfigSaving=true;if(saveButton)saveButton.disabled=true;
  try {
    await api('/api/config/mail',{clientId,tenantId});
    if(source==='graph'){await load('graph');render();}
    await getStatus();mailConfigSaving=false;drawConnections(section);toast('邮箱配置已保存，请点击“登录 Microsoft”完成授权。');
  } catch(err){showMailSettingsError(err.message || '邮箱配置未保存。请核对应用“概述”中的客户端 ID 与租户 ID，再重试。',/TENANT/.test(err.code || '')?'mail-tenant':'mail-client');}
  finally{mailConfigSaving=false;if(saveButton)saveButton.disabled=false;}
}
function sampleAnalysisRequest(role) {
  const receivedAt=new Date().toISOString(), timeZone='Asia/Shanghai';
  const start=dateKey(receivedAt,{timeZone});
  const nextDay=days=>new Date(Date.parse(start+'T00:00:00Z')+days*86400000).toISOString().slice(0,10);
  const actions=[
    {role:'选课学生',verb:'提交',time:'17:00',day:nextDay(1),title:'实验报告'},
    {role:'课程助教',verb:'发布',time:'12:00',day:nextDay(2),title:'评分细则'}
  ];
  const goal=actions.find(a=>a.role===role);
  if(!goal)throw new Error('请选择示例角色。');
  const body=actions.map(a=>a.role+'须于'+a.day+' '+a.time+'前'+a.verb+a.title+'。').join('');
  const mail={id:'example-course-actions',subject:'实验课程通知',sender:'示例课程办公室',receivedAt,body};
  const request={emails:[mail],preferences:{roles:[role],roleGoals:{[role]:'优先安排'+goal.verb+goal.title+'的时间'},focusText:'',categoryRules:{},timeZone}};
  return {request,actions};
}
function sampleAnalysisResult(result,sample,role) {
  const original=sample.request.emails[0], mail=result.emails?.find(m=>m.id===original.id);
  const tasks=result.tasks || [];
  let passed=['课程','教学'].includes(mail?.category) && mail?.requiresAction===true && tasks.length===sample.actions.length;
  const rows=sample.actions.map(a=>{
    const own=a.role===role;
    const t=tasks.find(t=>t.sourceIds?.includes(original.id) && t.assignment?.quote?.includes(a.title) && t.title?.includes(a.title));
    if(!t){passed=false;return a.title+' · 未识别';}
    const {match,goalRole,quote,advice}=t.assignment;
    const grounded=quote && original.body.includes(quote);
    const dated=Date.parse(t.dueAt)===Date.parse(a.day+'T'+a.time+':00+08:00');
    if(!grounded || !dated || match!==(own?'mine':'reference') || (own && (goalRole!==role || !advice)))passed=false;
    return a.title+' · '+(audienceLabels[match]||'归属待确认')+' · '+(t.dueAt?formatDate(t.dueAt,{timeZone:'Asia/Shanghai'}):'期限待确认')+(grounded?' · 引句已核对':' · 缺少原文依据')+(own && advice?'。'+advice:'');
  });
  return {ok:passed,text:(passed?'示例分析通过':'示例已返回，部分结果需核查')+' · '+role+' · 分类 '+(mail?.category||'未知')+'\n'+rows.join('\n')};
}
async function checkSavedModel(kind) {
  const output=$('#model-check-result');if(!output || modelCheckRunning)return;
  const controls=Array.from(document.querySelectorAll('#dialog [data-action="test-model"],#dialog [data-action="sample-model"],#dialog [data-action="save-model"],#sample-role'));
  modelCheckRunning=true;controls.forEach(el=>el.disabled=true);
  output.hidden=false;output.className='notice';output.textContent=(kind==='sample'?'正在用虚构邮件核查分类、角色和期限。':'正在测试已保存接口。')+'本次最多等待模型 2 分钟。';
  try {
    if(kind==='sample'){
      const role=$('#sample-role').value,sample=sampleAnalysisRequest(role);
      const result=sampleAnalysisResult(await api('/api/analyze',sample.request),sample,role);
      output.textContent=result.text;output.className=result.ok?'notice':'notice warning';
    } else {
      await api('/api/model/test',{});output.textContent='连接测试成功，模型已返回文字。可继续用示例邮件验证分析效果。';
    }
  } catch(err){output.className='notice error';output.textContent=err.message;}
  finally{modelCheckRunning=false;controls.forEach(el=>el.disabled=false);}
}
function drawConnections(section='all') {
  connectionView=section==='mail'?'mail':'all';
  if(connectionView==='mail'){modal('连接 Microsoft 收件箱',`${!service?'<div class="notice error">本地服务未连接。请启动 start.cmd 后重试。</div>':''}${mailSettingsBody()}`,button('import-dialog','导入 EML/MBOX 文件')+button('close','关闭'));return;}
  const codex=service?.model?.provider==='codex';
  const providerControl=service?.model?.codexConfigured
    ? `<p class="small muted">${codex?'当前使用本机 Codex。推理使用本机已登录的 ChatGPT 账号。':'可使用本机已登录的 Codex 处理邮件。'}</p>${button('switch-model-provider',codex?'切回已保存的外部接口':'使用本机 Codex',busy||modelCheckRunning?'disabled':'')}`
    : '';
  modal('连接与 API 设置',`${!service?'<div class="notice error">本地服务未连接。请启动 start.cmd 后重试。</div>':''}<h3>模型接口</h3>${providerControl}<p class="small muted">兼容 Chat Completions 接口。只有主动分析时才发送邮件正文和偏好；密钥保存在本机服务中，不显示在页面。</p><div class="field"><label for="model-base">API Base URL</label><input id="model-base" type="url" ${codex?'readonly':''} value="${esc(service?.model?.baseUrl || '')}" placeholder="https://服务地址/v1" autocomplete="off"></div><div class="field"><label for="model-name">模型名称</label><input id="model-name" ${codex?'readonly':''} value="${esc(service?.model?.model || '')}" placeholder="服务商提供的模型 ID"></div><div class="field"><label for="model-key">API Key（留空保留已保存密钥）</label><input id="model-key" type="password" ${codex?'disabled':''} autocomplete="new-password" placeholder="${esc(keyStatusShort())}" aria-describedby="model-key-help"><p id="model-key-help" class="small muted">${esc(keyStatusDetail())}</p></div><div class="field"><label for="model-tokens">最大输出 token 数</label><input id="model-tokens" type="number" ${codex?'disabled':''} min="1024" max="32000" value="${service?.model?.maxTokens || 6000}"></div><p class="small muted">${service?.model?.available?'已保存接口配置。下面两个按钮区别是：「检查密钥」只向服务商核对密钥是否被接受，不生成文字、几乎不产生费用；「测试已保存接口」会真的让模型回答一句，能确认模型名和接口都可用。':'尚未就绪；本地整理仍可使用。'}</p><div class="row wrap">${button('save-model','保存模型配置',busy||codex?'disabled':'')}${button('keycheck-model','检查密钥',service?.model?.available&&!busy?'':'disabled')}${button('test-model','测试已保存接口',service?.model?.available&&!busy?'':'disabled')}</div><details class="model-sample"><summary>用示例邮件验证角色分析</summary><p>将一封虚构的课程通知和所选示例角色发送到上方已保存的模型接口，可能产生一次调用费用。测试结果仅在此处显示。</p>${selectField('sample-role','示例角色',[['选课学生','选课学生'],['课程助教','课程助教']],'选课学生')}${button('sample-model','发送示例并检查',service?.model?.available&&!busy?'':'disabled')}</details><p class="notice model-check-result" id="model-check-result" role="status" hidden></p><div class="divider"></div><details><summary>当前邮件与收件箱连接</summary><p>${esc(hostMessage)}</p>${button('read-current','读取当前邮件',officeReady&&!busy?'':'disabled')}${mailSettingsBody()}</details><div class="divider"></div><p class="small muted">本地缓存按邮箱账号分别保存。未配置模型时，不会把邮件发送给模型服务。日历导出需要你主动导入 Outlook。</p>`);
}
async function importMail(emails,kind,identity,coverage='') {
  operation++; revision++; if($('#dialog').open)closeModal();
  if(source!==kind || account!==identity){if(!await load(kind,identity))return;}else if(!await restoreCurrentWorkspace())return;
  const previous=new Map(state.emails.map(mail=>[mail.id,mail]));
  const normalized=emails.map(e=>({...e,id:String(e.id),subject:String(e.subject || '（无主题）'),body:Array.from(String(e.body || '')).slice(0,20000).join(''),bodyTruncated:Boolean(e.bodyTruncated || Array.from(String(e.body || '')).length>20000),analysisTimeZone:previous.get(String(e.id))?.analysisTimeZone || opts().timeZone,localAnalysisVersion}));
  const toAnalyze=normalized.filter(e=>needsLocalAnalysis(e,previous.get(e.id)));
  state=mergeAnalysis(state,toAnalyze.length?analyzeLocally(toAnalyze,state.preferences,opts()):{emails:[],tasks:[],summary:`已读取 ${normalized.length} 封缓存邮件。沿用已保存的分类与事项，请核对原文；本次未重新调用模型。`,analysisProvider:'cached'},normalized);
  state.lastReadIds=normalized.map(e=>e.id);state.coverageNote=coverage;
  if(toAnalyze.length && toAnalyze.length!==normalized.length)state.summary=`读取 ${normalized.length} 封邮件，其中 ${toAnalyze.length} 封新增或有变更，已在本地整理。已有核查与完成状态保留。`;
  await persist();render();
}
async function readOffice({preferImports=false}={}) {
  if(!officeReady){toast('请从 Outlook 的邮件中打开优先助手。');return;}
  const sequence=++officeSequence;officeReading=true;
  try {
    const identity=accountIdentity(window.Office);
    if(preferImports || source!=='outlook' || account!==(identity || 'unconnected')){
      const restoring=load('outlook',identity || 'unconnected',{preferImports});
      render();
      if(!await restoring)return;
    }else if(!await restoreCurrentWorkspace())return;
    if(sequence!==officeSequence || source!=='outlook' || accountIdentity(window.Office)!==identity)return;
    operation++;revision++;state.lastReadIds=[];state.coverageNote='';error='';hostMessage='正在读取当前邮件…';
    if($('#dialog').open)closeModal();render();
    if(!identity)throw new Error('Outlook 未提供邮箱账号，暂不缓存邮件。');
    const token=workspaceVersion;
    const email=await readCurrentMail(window.Office);if(sequence!==officeSequence || token!==workspaceVersion)return;
    if(job || analysisOwner)await cancelAnalysis();
    if(sequence!==officeSequence || accountIdentity(window.Office)!==identity || window.Office.context.mailbox.item?.itemId!==email.officeId)return;
    hostMessage=officeAutoUpdate?'已连接 Outlook，切换所选邮件会自动更新':'已连接 Outlook，可手动重新读取所选邮件';
    await importMail([email],'outlook',identity,email.bodyTruncated?'当前邮件正文超过 20,000 字符，仅整理前段。请在 Outlook 中查看完整内容。':'');
  } catch(err){if(sequence===officeSequence){hostMessage=err.message;error=err.message;render();}}
  finally{if(sequence===officeSequence){officeReading=false;render();}}
}
async function restoreInboxOnOpen() {
  if(demo || !requestedHost || !officeReady || source!=='outlook' || !workspaceUsable)return;
  const identity=accountIdentity(window.Office), token=workspaceVersion, attempt=++restoreSequence;
  if(!identity)return;
  const current=()=>attempt===restoreSequence && token===workspaceVersion && identity===accountIdentity(window.Office) && source==='outlook';
  try {
    const status=await getStatus();
    if(!current() || !status?.mail?.rememberLogin || (!status.mail.savedLogin && !status.mail.connected))return;
    restoringLogin=true;render();
    const restored=await api('/api/mail/restore',{});
    if(!current() || !restored.connected)return;
    if(restored.mailboxAddress!==identity){error='保存的登录与当前 Outlook 邮箱不同，请在连接设置中切换到当前邮箱。';return;}
    if(busy || officeReading || importRunning || $('#dialog').open || page==='preferences')return;
    if(restored.accountKey){
      const cached=await loadWorkspace(storageKey('graph',restored.accountKey),{track:false});
      if(!current() || busy || officeReading || importRunning || $('#dialog').open || page==='preferences')return;
      if(cached?.state.inboxAutoReadPaused){restoringLogin=false;await load('graph',restored.accountKey);render();return;}
    }
    restoringLogin=false;inboxRangeChoice='all';
    await readGraph('all');
  } catch(err){if(current())error=err.message;}
  finally {if(attempt===restoreSequence){restoringLogin=false;render();}}
}
async function stopInbox({preserveAuto=false}={}) {
  clearTimeout(syncTimer);if(!preserveAuto){autoSync=false;inboxPaused=true;}
  const old=inboxSession;inboxSession=null;if(inboxRunning){inboxRunning=false;busy='';}
  if(old)try{await api('/api/mail/read/cancel',{syncId:old.syncId,syncSecret:old.syncSecret});}catch{/* Server expiry also releases the session. */}
}
async function updateInboxCache(restore = false) {
  if (source!=='graph' || busy || officeReading || inboxStarting || (restore ? !state.inboxAutoReadPaused || state.emails.length : !state.emails.length)) return;
  const token=workspaceVersion, partition=storageKey();
  const emptyState={...createState({source:'graph'}),preferences:clone(state.preferences),lastReadIds:[],inboxAutoReadPaused:true};
  closeModal();
  busy=restore?'正在恢复本地邮件数据…':'正在清空本地邮件数据…';
  render();
  try {
    await stopInbox();
    if(token!==workspaceVersion)return;
    const snapshot=await replaceInboxCache(partition,restore?null:{state:emptyState,history:makeHistory()});
    if(token!==workspaceVersion)return;
    ({state,history}=snapshot);
    operation++;revision++;analysisError='';error='';saveState='已保存';
    analysisConsent=null;selected.clear();categoryScope=null;summaryScope='current';summaryDay='';inboxRangeChoice='7d';
    toast(restore?'已恢复清空前的本地邮件数据。':'本地邮件数据已清空，自动同步已暂停。');
  } finally {
    if(token===workspaceVersion){busy='';render();}
  }
}
function needsLocalAnalysis(mail,previous) {
  return !previous || ['subject','body','sender','receivedAt','conversationId'].some(field=>(mail[field]??null)!==(previous[field]??null))
    || Boolean(mail.bodyTruncated)!==Boolean(previous.bodyTruncated)
    || previous.analysisProvider==='local' && previous.localAnalysisVersion!==localAnalysisVersion;
}
function mergeMailPage(emails,removedIds=[]) {
  const existing=new Map(state.emails.map(e=>[e.id,e]));
  const normalized=emails.map(e=>({...e,id:String(e.id),subject:String(e.subject || '（无主题）'),analysisTimeZone:existing.get(e.id)?.analysisTimeZone || opts().timeZone,localAnalysisVersion}));
  const changed=normalized.filter(e=>needsLocalAnalysis(e,existing.get(e.id)));
  if(normalized.length)state=mergeAnalysis(state,changed.length?analyzeLocally(changed,state.preferences,opts()):{emails:[],tasks:[],analysisProvider:'cached'},normalized);
  const visible=new Set(state.lastReadIds || []);normalized.forEach(e=>visible.add(e.id));removedIds.forEach(id=>visible.delete(id));state.lastReadIds=[...visible];
  revision++;
}
async function readGraph(range='7d',{automatic=false,enableAuto=true,bounds:fixedBounds=null}={}) {
  if(busy || officeReading || inboxStarting)return;
  const expectedSession=automatic?inboxSession:null;
  if(automatic && (!autoSync || inboxPaused || !expectedSession || source!=='graph'))return;
  const bounds=fixedBounds || mailRangeBounds({range,startDate:inboxStartDate,endDate:inboxEndDate},opts());
  const request=range==='custom'?{range,since:bounds.since,until:bounds.until}:{range};
  inboxStarting=true;
  try {
  const before=contextKey();await getStatus();if(before!==contextKey()){if(automatic && autoSync && inboxSession===expectedSession)scheduleSync();return;}
  if(!service?.mail?.connected && service?.mail?.savedLogin){await api('/api/mail/restore',{});await getStatus();if(before!==contextKey())return;}
  if(automatic && (!autoSync || inboxPaused || inboxSession!==expectedSession))return;
  if(automatic && syncDeferred()){scheduleSync();return;}
  if(!service?.mail?.connected){if(automatic){autoSync=false;error='邮箱连接不可用，请重新连接后读取收件箱。';render();}else await connections('mail');return;}
  const identity=service.mail.accountKey;if(!identity)throw new Error('未获取邮箱身份，请重新登录。');
  if(automatic && (source!=='graph' || account!==identity)){await stopInbox();error='邮箱账号已变化，请重新读取收件箱。';render();return;}
  closeModal();const beforeStop=workspaceVersion;await stopInbox({preserveAuto:automatic});if(beforeStop!==workspaceVersion || (automatic && (!autoSync || inboxPaused)))return;
  if(source!=='graph' || account!==identity){if(!await load('graph',identity))return;}else if(!await restoreCurrentWorkspace())return;
  if(range==='all')summaryScope='current';
  const token=workspaceVersion;busy='正在连接收件箱…';error='';render();
  try {
    const started=await api('/api/mail/read/start',request);
    if(token!==workspaceVersion || source!=='graph' || account!==started.accountKey || (automatic && (!autoSync || inboxPaused))){void api('/api/mail/read/cancel',started).catch(()=>{});return;}
    inboxSession={...started,range,scanStart:new Date().toISOString(),bounds:clone(request),token,phase:'initial',complete:false};inboxPaused=false;autoSync=enableAuto;operation++;
    state.lastReadIds=[];state.inboxRange=range;state.inboxRangeBounds=clone(request);state.coverageNote='正在读取；列表尚未覆盖完整范围。';
    await drainInbox();
  } finally {if(token===workspaceVersion && !inboxRunning){busy='';render();}}
  } finally {inboxStarting=false;if(page==='overview')render();}
}
function syncDeferred() {return document.hidden || busy || officeReading || importRunning || workspaceLoading || $('#dialog').open || page==='preferences' || ['INPUT','TEXTAREA','SELECT'].includes(document.activeElement?.tagName);}
function scheduleSync() {
  clearTimeout(syncTimer);
  if(!autoSync || !inboxSession?.complete || source!=='graph')return;
  const scheduled=inboxSession;
  syncTimer=setTimeout(async()=>{
    if(!autoSync || inboxPaused || inboxSession!==scheduled || source!=='graph')return;
    if(syncDeferred()){scheduleSync();return;}
    try {
      if(scheduled.range==='all')await drainInbox();
      else await readGraph(scheduled.range,{automatic:true,bounds:scheduled.range==='custom'?scheduled.bounds:null});
    } catch(err){if(scheduled.token===workspaceVersion){autoSync=false;error=err.message;render();}}
  },60000);
}
async function drainInbox() {
  const session=inboxSession;if(!session || inboxRunning || session.token!==workspaceVersion)return;
  if(session.complete && session.range!=='all')return readGraph(session.range,{enableAuto:autoSync,bounds:session.range==='custom'?session.bounds:null});
  inboxRunning=true;inboxPaused=false;error='';clearTimeout(syncTimer);
  try {
    do {
      if(inboxPaused || inboxSession!==session || session.token!==workspaceVersion)return;
      busy=session.phase==='initial'?`正在读取收件箱 · 已保存 ${state.lastReadIds.length} 封`:'正在检查收件箱的新邮件与变更…';render();
      let data;
      for(let attempt=0;;attempt++) {
        try {data=await api(session.phase==='initial'?'/api/mail/read/page':'/api/mail/read/changes',{syncId:session.syncId,syncSecret:session.syncSecret,pageNumber:session.nextPage});break;}
        catch(err){if(err.status!==429 || attempt>=3)throw err;busy=`Microsoft 请求较频繁，${err.retryAfter || 5} 秒后重试同一页…`;render();await pause(Math.min(300,Math.max(1,err.retryAfter || 5))*1000);if(inboxPaused || inboxSession!==session || session.token!==workspaceVersion)return;}
      }
      if(inboxSession!==session || session.token!==workspaceVersion)return;
      if(data.accountKey!==account)throw new Error('邮箱账号已变化，本页未保存，请重新读取。');
      mergeMailPage(data.emails,data.removedIds);
      state.coverageNote=data.done?'':`读取尚未完成，已覆盖 ${state.lastReadIds.length} 封；可以暂停后继续。`;
      state.summary=`已读取 ${state.lastReadIds.length} 封${rangeLabel(session.range)}邮件。分类和事项在本机整理，请核查原文。`;
      if(data.done){
        const end=new Date().toISOString();
        const through=session.phase==='changes'?end:session.scanStart;
        const until=session.until && session.until<through?session.until:through;
        state.inboxCoverage=recordCoverage(state.inboxCoverage,session.since,until);
        state.inboxSyncedAt=end;
      }
      if(!await persist())throw new Error('本页未成功保存，读取已暂停。请处理存储问题后继续。');
      if(inboxSession!==session || session.token!==workspaceVersion)return;
      session.nextPage=data.nextPage;session.complete=data.done;
      if(data.done){session.phase=session.range==='all'?'changes':'complete';if(session.range==='all'&&!data.deltaReady)autoSync=false;render();break;}
    } while(!inboxPaused);
  } catch(err) {
    if(inboxSession===session && session.token===workspaceVersion){error=err.message;inboxPaused=true;autoSync=false;
      if([401,404,409,410].includes(err.status)){inboxSession=null;error+=' 请重新登录或重新读取收件箱。';}
    }
  } finally {
    if(session.token===workspaceVersion && (!inboxSession || inboxSession===session)){inboxRunning=false;busy='';render();scheduleSync();}
  }
}
function importDialog() {
  importRangeChoice='7d';({startDate:importStartDate,endDate:importEndDate}=rangeDateDefaults(opts()));
  modal('导入历史邮件',`<p>选择一个或多个 <strong>.eml</strong> 邮件文件，或 <strong>.mbox</strong> 邮件归档（每个文件最多 50 MB）。</p><input id="mail-files" type="file" multiple accept=".eml,.mbox" aria-label="选择邮件文件">${rangeFields('import',importRangeChoice,importStartDate,importEndDate)}<p class="small muted">按邮件原始日期筛选，重复文件不会重复添加。日期未知的邮件仅在“全部历史”范围导入。文件只在本浏览器解析和保存；附件不导入。PST/OST 暂不支持，请先转换为 EML 或 MBOX。</p><p class="small muted">导入记录独立保存，不会写回 Outlook，也不会自动发给模型。</p>`,button('show-import','查看已导入邮件')+button('close','取消')+button('import-files','开始导入','class="primary"'));
}
async function openImported() {
  const mailboxAccount=accountIdentity(window.Office);
  if(requestedHost && !mailboxAccount)throw new Error('正在等待 Outlook 提供当前邮箱账号，请稍后再打开已导入邮件。');
  const identity=mailboxAccount || 'local-user';
  if(source!=='import' || account!==identity){if(!await load('import',identity))return false;}else if(!await restoreCurrentWorkspace())return false;
  categoryScope=null;closeModal();render();return true;
}
async function importFiles() {
  const files=Array.from($('#mail-files')?.files || []);if(!files.length)throw new Error('请先选择 EML 或 MBOX 文件。');
  if(importRunning || busy)return;
  const bounds=mailRangeBounds({range:$('#import-range')?.value || importRangeChoice,startDate:$('#import-start-date')?.value || importStartDate,endDate:$('#import-end-date')?.value || importEndDate},opts());
  if(!await openImported())return;
  const token=workspaceVersion;importRunning=true;const warnings=[];let parsed=0,processed=0,added=0,failures=0,excluded=0,unknownDates=0;
  try {
    for(const file of files) {
      if(token!==workspaceVersion)return;
      busy=`正在解析 ${file.name}…`;render();
      let result;
      try {result=await parseMailFile(file,{onProgress:progress=>{if(token===workspaceVersion){busy=`正在解析 ${progress.filename} · ${progress.processed} / ${progress.total}`;const el=$('.notice.working');if(el)el.textContent=busy;}}});}
      catch(err){failures++;warnings.push(`${file.name}：${err.message}`);continue;}
      if(token!==workspaceVersion)return;warnings.push(...result.warnings);parsed+=result.emails.length;
      const selectedRange=selectMailRange(result.emails,bounds);excluded+=selectedRange.excluded;unknownDates+=selectedRange.unknownDates;
      for(let offset=0;offset<selectedRange.emails.length;offset+=50){
        if(token!==workspaceVersion)return;
        const chunk=selectedRange.emails.slice(offset,offset+50),known=new Set(state.emails.map(e=>e.id));added+=chunk.filter(e=>!known.has(e.id)).length;processed+=chunk.length;
        mergeMailPage(chunk);state.summary=`已保存 ${state.lastReadIds.length} 封导入邮件；分类与事项来自本地提取，请核查原文。`;state.coverageNote='';
        if(!await persist())throw new Error('导入暂停：本浏览器未能保存邮件。已经保存的部分仍可查看，重复导入会自动去重。');
        busy=`正在保存历史邮件 · 已处理 ${processed} 封`;render();await pause(0);
      }
    }
    if(token===workspaceVersion){state.importWarnings=warnings.slice(0,100);if(!await persist())throw new Error('邮件已处理，但导入提示未能保存，请处理存储问题后重试。');if(token!==workspaceVersion)return;modal('导入结果',`<p>已解析 ${parsed} 封；${rangeLabel(bounds.range)}范围内处理 ${processed} 封，新增 ${added} 封；已导入列表共 ${state.lastReadIds?.length || 0} 封。${failures?`${failures} 个文件未完成。`:''}</p><p>范围外跳过 ${excluded} 封；日期未知跳过 ${unknownDates} 封。${unknownDates?'如需导入日期未知的邮件，请重新选择“全部历史”。':''}</p>${warnings.length?`<p>有 ${warnings.length} 条提示：</p><ul>${warnings.slice(0,12).map(w=>`<li>${esc(w)}</li>`).join('')}</ul>${warnings.length>12?'<p>此处展示前 12 条。每封邮件的提示可在“查看本地副本”中查看。</p>':''}`:'<p>已完成本地整理，没有调用模型。</p>'}`);}
  } finally {importRunning=false;if(token===workspaceVersion){busy='';render();}}
}
function localAnalysis(batch=mails()) {
  if(officeReading){toast('请等待当前邮件读取完成。');return;}
  if(!batch.length){toast('请先读取邮件。');return;}
  const pending=demo?batch:batch.filter(mail=>mail.analysisProvider!=='model');
  if(!pending.length){toast('当前范围已保留模型分析结果。');return;}
  state=mergeAnalysis(state,analyzeLocally(pending,state.preferences,opts()),pending);
  revision++;persist();render();toast('本地整理已更新，请核查事项。');
}
function lastSummary() {
  const saved=state.lastModelSummary;
  if(!saved)return;
  const savedIds=new Set(saved.ids || []);
  const savedBatch=savedIds.size?state.emails.filter(mail=>savedIds.has(mail.id)):[];
  const metaParts=[
    saved.scope?`范围：${saved.scope}`:'',
    savedIds.size?`${savedIds.size} 封邮件`:'',
    saved.at?`生成于 ${date(saved.at)}`:'',
  ].filter(Boolean);
  const metaHtml=metaParts.length?`<div class="summary-modal-meta">${metaParts.map(part=>`<span>${esc(part)}</span>`).join('')}</div>`:'';
  const statsHtml=renderSummaryMetrics(summaryStats(savedBatch));
  const bodyHtml=renderSummaryBody(saved.summary,{variant:'modal',emptyText:'暂无可显示的汇总内容。'});
  modal('上次汇总',`${metaHtml}${statsHtml}<div class="summary-modal-body">${bodyHtml}</div>`,button('close','关闭')+button('repeat-summary','重新分析当前范围'));
}
function matchesSavedSummary(saved,batch) {
  const ids=new Set(saved.ids);
  return saved.scope===scopeLabel() && saved.preferencesKey===preferenceKey(state.preferences)
    && (saved.feedbackKey||'[]')===feedbackKey(batch) && ids.size===batch.length
    && batch.every(mail=>mail.analysisProvider==='model' && ids.has(mail.id));
}
function reusedReport(batch,reused) {
  const summaries=batch.slice(0,4).map(mail=>`${mail.subject} · ${mail.summary||'已保存分析'}`);
  const fresh=batch.length-reused;
  return [`复用 ${reused} 封已保存的分析${fresh?`，新分析 ${fresh} 封`:''}。`,...summaries].join('\n');
}
async function refreshSummary(force=false) {
  if(busy||officeReading)return;
  const batch=summaryMails();
  if(!batch.length){toast('所选范围没有邮件。');return;}
  if(demo){localAnalysis(batch);return;}
  await askAnalysis(batch,{scope:scopeLabel()},force);
}
async function askAnalysis(scopeMails=mails(), summaryRequest=null, force=false) {
  if(officeReading){toast('请等待当前邮件读取完成。');return;}
  if(busy)return;
  if(!scopeMails.length){toast('请先读取邮件。');return;}
  const batch=force?scopeMails:scopeMails.filter(mail=>mail.analysisProvider!=='model');
  analysisConsent=null;
  const reused=scopeMails.length-batch.length;
  if(!batch.length){
    if(summaryRequest && state.lastModelSummary && matchesSavedSummary(state.lastModelSummary,scopeMails))lastSummary();
    else modal('已保存的分析',`<div class="summary-modal-body">${renderSummaryBody(reusedReport(scopeMails,reused),{variant:'modal'})}</div>`,button('close','关闭')+(summaryRequest?button('repeat-summary','重新分析当前范围'):''));
    return;
  }
  const before=contextKey();
  await getStatus();
  if(officeReading || before!==contextKey() || summaryRequest && summaryRequest.scope!==scopeLabel())return;
  if(!service?.model?.available){await connections();return;}
  analysisConsent={summaryRequest,scopeIds:scopeMails.map(mail=>mail.id),reused,emails:clone(batch),modelInputs:batch.map(m=>clone(modelMail(m))),modelPreferences:clone(modelPreferences(state.preferences)),feedbackKey:feedbackKey(batch),profileKey:preferenceKey(state.preferences),preferences:clone(state.preferences),context:contextKey()};
  modal('将当前邮件交给模型分析',`${summaryRequest?`<p>汇总范围 · ${esc(summaryRequest.scope)}</p>`:''}${reused?`<p>复用 ${reused} 封已保存的分析。</p>`:''}<p>把 <strong>${batch.length} 封待分析邮件的正文、发件人、收到时间，以及已保存的角色、偏好和本封纠正</strong>发送到：</p><p><code>${esc(service.model.baseUrl)}</code></p><p>模型：${esc(service.model.model)}</p>${service.model.provider==='codex'?'<p>本机 Codex 会将分析请求提交给当前 ChatGPT 登录账号对应的 OpenAI 服务。</p>':''}<p class="small muted">分批分析和重试可能产生服务商费用。可随时取消后续分析；已经发出的请求无法收回。全部成功后才更新结果。</p>`,button('close','取消')+button('analyze','发送并分析','class="primary"'));
}
const pause=ms=>new Promise(resolve=>setTimeout(resolve,ms));
async function runAnalysis() {
  if(busy || officeReading)return;const consent=analysisConsent;if(!consent || consent.context!==contextKey())throw new Error('邮件或偏好已变化，请重新确认模型分析范围。');const original=consent.emails,generation=operation,owner={};closeModal();analysisOwner=owner;busy='正在启动模型分析…';
  if (error === analysisError) error = '';
  analysisError = '';
  render();
  const results=[];let processed=0;
  try {
    for(let offset=0;offset<original.length;offset+=500) {
      if(generation!==operation || analysisOwner!==owner)return;
      const group=original.slice(offset,offset+500);
      const started=await api('/api/analysis/start',{emails:consent.modelInputs.slice(offset,offset+500),preferences:consent.modelPreferences});
      const active={jobId:started.jobId,jobSecret:started.jobSecret};
      if(generation!==operation || analysisOwner!==owner){await api('/api/analysis/cancel',active);return;}job=active;
      while(job===active) {
        const update=await api('/api/analysis/status',active);if(job!==active || generation!==operation || analysisOwner!==owner){await api('/api/analysis/cancel',active);return;}
        if(update.status==='completed'){results.push({result:update.result,emails:group});processed+=group.length;break;}
        const completed=processed+(update.processedCount || 0);
        if(update.status==='failed')throw new Error(`模型分析在 ${completed} / ${original.length} 封处中断。${update.error?.message || update.error || '模型分析失败。'}`);
        if(update.status==='cancelled'){toast('已取消分析，之前的结果保留。');return;}
        const recovery=update.recovery==='split'?' · 正在缩小当前批次重试':update.recovery==='retry'?' · 正在重试当前批次':'';
        busy=`模型分析 · 已处理 ${completed} / ${original.length} 封${recovery}`;render();await pause(2000);
      }
    }
    if(generation!==operation || analysisOwner!==owner)return;
    if(feedbackKey(original)!==consent.feedbackKey || preferenceKey(state.preferences)!==consent.profileKey || JSON.stringify(state.preferences)!==JSON.stringify(consent.preferences))throw new Error('分析期间偏好已修改，旧结果未应用，请重新分析。');
    for(const item of results)state=mergeAnalysis(state,item.result,item.emails);
    if(results.length>1)state.summary=`已汇总 ${original.length} 封邮件。\n`+results.map(item=>item.result.summary).filter(Boolean).join('\n');
    if(consent.summaryRequest){
      const scopedIds=new Set(consent.scopeIds);
      const scope=state.emails.filter(mail=>scopedIds.has(mail.id));
      const summary=consent.reused?reusedReport(scope,consent.reused):state.summary;
      state.lastModelSummary={...consent.summaryRequest,feedbackKey:feedbackKey(scope),preferencesKey:preferenceKey(consent.preferences),ids:consent.scopeIds,summary,at:new Date().toISOString()};
    }
    revision++;if(await persist()&&generation===operation&&analysisOwner===owner)toast('模型分析完成，请核查建议与期限。');
  } catch (err) {
    if (generation===operation && analysisOwner===owner) analysisError=err.message || '模型分析失败，已保留之前的汇总。';
    throw err;
  } finally {if(analysisOwner===owner){analysisOwner=null;job=null;busy='';render();}}
}
async function cancelAnalysis() {const active=job;job=null;analysisOwner=null;busy='';render();if(active)await api('/api/analysis/cancel',active);}
async function startLogin() {
  if(loginFlow)return;const flow=await api('/api/mail/device/start',{});loginFlow=flow;
  const verification=new URL(flow.verificationUri);if(verification.protocol!=='https:' || !['microsoft.com','www.microsoft.com','login.microsoftonline.com'].includes(verification.hostname)){loginFlow=null;throw new Error('登录地址无法验证。');}
  modal('连接 Microsoft 邮箱',`<p>在 Microsoft 登录页输入以下一次性代码，检查并授权此应用读取邮件：</p><p class="device-code">${esc(flow.userCode)}</p><p><a href="${esc(verification.href)}" target="_blank" rel="noopener noreferrer">打开 Microsoft 登录页</a></p><p class="small muted">在 Microsoft 页面完成登录。本窗口会自动检测结果；代码约 ${Math.ceil(flow.expiresIn/60)} 分钟内有效。</p>`,button('cancel-login','取消登录'));
  let interval=flow.interval || 5;
  try {while(loginFlow===flow){await pause(interval*1000);if(loginFlow!==flow)return;const result=await api('/api/mail/device/poll',{flowId:flow.flowId,flowSecret:flow.flowSecret});if(loginFlow!==flow)return;if(result.status==='connected'){loginFlow=null;if(source==='graph' && account!==result.accountKey){await load('graph',result.accountKey);render();}await getStatus();if(service?.mail?.rememberLogin && accountIdentity(window.Office)===service.mail.mailboxAddress){closeModal();inboxRangeChoice='all';await readGraph('all');toast('邮箱已连接，正在使用自动恢复的收件箱。');}else{drawConnections(connectionView);toast('邮箱已连接，可读取最近 7 天、自选日期或全部历史。');}return;}if(result.status!=='pending')throw new Error(result.status==='expired'?'登录代码已过期，请重新登录。':'未完成邮箱授权。');interval=Math.max(5,result.retryAfter || flow.interval || 5);}}
  finally{if(loginFlow===flow)loginFlow=null;}
}
async function cancelLogin() {const flow=loginFlow;loginFlow=null;if(flow)await api('/api/mail/device/cancel',{flowId:flow.flowId,flowSecret:flow.flowSecret});closeModal();}
function initOffice() {
  if(!requestedHost || demo)return;
  const script=document.createElement('script');script.src='https://appsforoffice.microsoft.com/lib/1/hosted/office.js';
  script.onerror=()=>{hostMessage='无法加载 Outlook 组件，请检查网络后重新打开加载项。';error=hostMessage;render();};
  script.onload=()=>window.Office.onReady(info=>{
    if(info.host!==window.Office.HostType.Outlook){hostMessage='请在 Outlook 邮件内打开此加载项。';render();return;}
    officeReady=true;hostMessage='已连接 Outlook';
    const mailbox=window.Office.context.mailbox;
    let hostIdentity=accountIdentity(window.Office);
    void readOffice({preferImports:true}).then(()=>restoreInboxOnOpen());
    const manualRefresh=()=>{officeAutoUpdate=false;if(!officeReading)hostMessage='已连接；当前环境需手动重新读取所选邮件。';render();};
    try {
      if(!window.Office.context.requirements?.isSetSupported?.('Mailbox','1.5') || typeof mailbox.addHandlerAsync!=='function'){manualRefresh();return;}
      mailbox.addHandlerAsync(window.Office.EventType.ItemChanged,()=>{
        const identity=accountIdentity(window.Office);
        if(identity!==hostIdentity){hostIdentity=identity;restoreSequence++;restoringLogin=false;void readOffice({preferImports:true}).then(()=>restoreInboxOnOpen());return;}
        if(source!=='outlook')return;
        if(!mailbox.item){officeSequence++;officeReading=false;operation++;revision++;state.lastReadIds=[];hostMessage='请选择一封邮件，已保存待办仍保留。';if($('#dialog').open)closeModal();if(job || analysisOwner)void cancelAnalysis().catch(err=>{error=err.message;render();});render();return;}
        void readOffice();
      },result=>{if(result.status!==window.Office.AsyncResultStatus.Succeeded)manualRefresh();else{officeAutoUpdate=true;if(!officeReading)hostMessage='已连接 Outlook，切换所选邮件会自动更新';render();}});
    } catch {manualRefresh();}
  });document.head.append(script);
  setTimeout(()=>{if(!officeReady){hostMessage='等待 Outlook 连接。若在普通浏览器直接打开，请从邮件的“应用”入口启动。';render();}},15000);
}
function historyDialog() {modal('最近修改',`${history.past.slice(-20).reverse().map(item=>`<div class="history-row"><strong>${esc(item.label)}</strong><p>${esc(date(item.at))}</p></div>`).join('') || '<p>尚无手动修改。</p>'}<p class="small muted">撤销只恢复对应修改，不会抹去之后新读取的邮件。</p>`,button('undo','撤销上次',history.past.length?'':'disabled')+button('redo','重做',history.future.length?'':'disabled')+button('close','关闭'));}
async function action(name,id,taskId) {
  if(['read-current','show-import','import-dialog','login-mail','disconnect-mail','save-mail','graph-read','graph-read-all','graph-read-week'].includes(name)){restoreSequence++;restoringLogin=false;}
  if(workspaceLoading && !['close','help'].includes(name)){toast('正在恢复邮箱，请稍候。');return;}
  if(!workspaceUsable && !['close','help','connections','mail-settings','save-mail','save-model','switch-model-provider','test-model','login-mail','cancel-login','disconnect-mail'].includes(name)){if(!await restoreCurrentWorkspace()){render();toast(error);return;}}
  switch(name) {
    case 'close': if(loginFlow)await cancelLogin();else closeModal();break;
    case 'dismiss-error':error='';analysisError='';render();break;
    case 'connections':await connections();break;
    case 'mail-settings':await connections('mail');break;
    case 'refresh':if(!busy){if(demo)localAnalysis();else if(source==='graph'){if(inboxSession)await drainInbox();else await readGraph(state.inboxRange || '7d',{bounds:state.inboxRange==='custom'?state.inboxRangeBounds:null});}else if(source==='import')importDialog();else await readOffice();}break;
    case 'read-current':closeModal();await readOffice();break;
    case 'graph-read':await readGraph(inboxRangeChoice);break;
    case 'graph-read-week':inboxRangeChoice='7d';await readGraph('7d');break;
    case 'graph-read-all':inboxRangeChoice='all';await readGraph('all');break;
    case 'pause-inbox':inboxPaused=true;autoSync=false;clearTimeout(syncTimer);toast('将在当前页保存后暂停。');break;
    case 'resume-inbox':autoSync=true;await drainInbox();break;
    case 'toggle-sync':autoSync=!autoSync;inboxPaused=!autoSync;scheduleSync();render();break;
    case 'clear-inbox-cache':
      if(source==='graph' && state.emails.length && !busy && !officeReading && !inboxStarting)modal('清空本地邮件数据',`<p>清空此收件箱在优先助手中的 ${state.emails.length} 封本地邮件，以及相关汇总、待办和纠正记录。会暂停自动读取收件箱。仍可在 Outlook 查看原邮件。</p><p>重新读取邮件前，可在「邮件来源与导入」里恢复清空前的本地数据。</p>`,button('close','取消')+button('confirm-clear-inbox-cache','清空本地数据','class="primary"'));
      break;
    case 'confirm-clear-inbox-cache':await updateInboxCache();break;
    case 'restore-inbox-cache':await updateInboxCache(true);break;
    case 'import-dialog':if(!demo)importDialog();break;
    case 'show-import':if(!await openImported())break;
      // Both entry points open the complete list, including after a previous filter.
    case 'all-mails':categoryScope=null;page='categories';filters={query:'',category:'',focus:'all',date:''};selected.clear();emailLimit=50;render();$('#page').scrollTop=0;break;
    case 'import-files':await importFiles();break;
    case 'more-mails':emailLimit+=50;render();break;
    case 'local-analysis':localAnalysis(summaryMails());break;
    case 'refresh-summary':await refreshSummary();break;
    case 'last-summary':lastSummary();break;
    case 'repeat-summary':closeModal();await refreshSummary(true);break;
    case 'all-focused':categoryScope=new Set(summaryMails().map(m=>m.id));page='categories';filters={query:'',category:'',focus:'focused',date:''};selected.clear();emailLimit=50;render();$('#page').scrollTop=0;break;
    case 'all-deadlines':categoryScope=new Set(summaryMails().map(m=>m.id));page='categories';filters={query:'',category:'',focus:'all',date:'',workflow:'deadline'};selected.clear();emailLimit=50;render();$('#page').scrollTop=0;break;
    case 'ask-analysis':await askAnalysis();break;
    case 'analyze':await runAnalysis();break;
    case 'cancel-analysis':await cancelAnalysis();toast('已请求取消，之前的结果保留。');break;
    case 'login-mail':await startLogin();break;
    case 'cancel-login':await cancelLogin();break;
    case 'save-model':{
      const typedKey=$('#model-key').value.trim();
      await api('/api/config/model',{baseUrl:$('#model-base').value.trim(),model:$('#model-name').value.trim(),apiKey:typedKey,maxTokens:Number($('#model-tokens').value)});
      $('#model-key').value='';
      await getStatus();drawConnections();
      const saved=$('#model-check-result');
      if(saved){saved.hidden=false;saved.className='notice';saved.textContent=`配置已保存。${typedKey?'新密钥已写入本机 .env；':'密钥未改动；'}输入框已清空是正常的。可以点“检查密钥”确认服务商是否接受它。`;}
      break;
    }
    case 'switch-model-provider': {
      if(busy || modelCheckRunning || !service?.model?.codexConfigured)break;
      const provider=service.model.provider==='codex'?'external':'codex';
      await api('/api/config/model-provider',{provider});
      await connections(connectionView);
      toast(provider==='codex'?'已切换到本机 Codex。':'已切回已保存的外部接口。');
      break;
    }
    case 'test-model':await checkSavedModel('text');break;
    case 'keycheck-model':await checkModelKey();break;
    case 'sample-model':await checkSavedModel('sample');break;
    case 'save-mail':await saveMailSettings();break;
    case 'disconnect-mail':await api('/api/mail/disconnect',{});if(source==='graph'){await load('outlook');render();}await getStatus();drawConnections(connectionView);break;
    case 'original':await locateOriginal(id,taskId);break;
    case 'local-copy':showOriginal(id,taskId);break;
    case 'source-options':{const mail=state.emails.find(m=>m.id===id);if(mail)lookupOriginal(mail,taskId,mail.originalLink||mail.officeId||mail.webLink?'如果原件已移动，可以重新关联其 Outlook 邮件地址。':'');break;}
    case 'copy-query':await copySourceText($('#source-query').value);break;
    case 'copy-evidence':{const mail=state.emails.find(m=>m.id===id);if(mail)await copySourceText(sourceEvidence(mail,taskId));break;}
    case 'save-original-link':await saveOriginalLink(id,taskId);break;
    case 'reason':showReason(id);break;
    case 'locate-evidence':{const mark=$('#source-evidence');if(mark){mark.focus();mark.scrollIntoView({block:'center'});}break;}
    case 'view-preferences':closeModal();page='preferences';render();$('#page').scrollTop=0;break;
    case 'discard-preferences':prefsDraft=null;identityTyped=null;render();break;
    case 'suggest-identity':{
      const typed=$('#roles');
      if(typed){try{prefsDraft=readPreferences();}catch{prefsDraft=null;}}
      await suggestIdentity();break;
    }
    case 'adopt-identity':applyIdentityFeedback('adopted',id);break;
    case 'reject-identity':applyIdentityFeedback('rejected',id);break;
    case 'rename-identity':openRenameIdentity(id);break;
    case 'save-rename-identity':saveRenameIdentity(id);break;
    case 'undo-identity-feedback':undoIdentityFeedback(id);break;
    case 'remove-role':removeIdentityRole(id);break;
    case 'clear-identity':{const next=clone(state);delete next.identitySuggestions;change(next,'已清除身份建议');break;}
    case 'clear-focus':$('#focus-text').value='';updateDraft();$('#focus-text').focus();break;
    case 'focus-impact':{const prefs=state.preferences,without={...prefs,focusText:''},during={...prefs,focusUntil:''};const hits=state.emails.filter(m=>focusFor(m,during,state.focusOverrides)!==focusFor(m,without,state.focusOverrides));modal('近期关注到期的影响',hits.map(m=>'<p>'+esc(m.subject)+' · '+(focusFor(m,during,state.focusOverrides)?'重点':'普通')+' → '+(focusFor(m,without,state.focusOverrides)?'重点':'普通')+'</p>').join('')||'<p>当前保存的邮件中没有重点发生变化。</p>');break;}
    case 'setup':page='preferences';render();$('#focus-text').focus();break;
    case 'skip-setup':{const next=clone(state);next.preferences.setupSeen=true;change(next,'已跳过首次设置');break;}
    case 'received-day':{categoryScope=new Set(summaryMails().filter(m=>(key(m.receivedAt)||'日期未知')===id).map(m=>m.id));filters={};page='categories';render();break;}
    case 'prepare-gap':{const [a,b]=id.split(',').map(Number);inboxRangeChoice='custom';inboxStartDate=key(new Date(a));inboxEndDate=key(new Date(b-1));inboxDatesInitialized=true;render();const box=$('.source-controls');if(box)box.open=true;$('#inbox-start-date')?.focus();break;}
    case 'edit-mail':mailEditor(id);break;
    case 'save-mail-edit':case 'save-and-learn':saveMailEdit(id);if(name==='save-and-learn')openRule(id);break;
    case 'edit-mail-task':saveMailEdit(id);showTask(taskId);break;
    case 'new-task':saveMailEdit(id);newTask(id);break;
    case 'create-mail-task':createMailTask(id);break;
    case 'learn-rule':openRule(id);break;
    case 'edit-rule':openRule(null,id);break;
    case 'preview-rule':previewRule();break;
    case 'adjust-rule':ruleForm();break;
    case 'save-rule':{
      if(!ruleDraft || ruleContext!==contextKey())throw new Error('规则或邮件已更新，请重新预演。');
      const next=clone(state);next.preferences.feedbackRules||={};next.preferences.feedbackRules[ruleDraft.id]=clone(ruleDraft);
      closeModal();prefsDraft=null;change(next,'已保存反馈规则');break;
    }
    case 'rule-impact':{const rule=state.preferences.feedbackRules?.[id];if(rule)modal('规则影响 · '+ruleState(rule),'<p>对照启用与停用该规则时的重点建议。</p>'+ruleExamples(rule,true));break;}
    case 'pause-rule':updateRule(id,'paused');break;
    case 'disable-rule':updateRule(id,'disabled');break;
    case 'resume-rule':updateRule(id,'active');break;
    case 'pin-task':{const next=clone(state),task=next.tasks.find(t=>t.id===id);if(task){task.pinned=!task.pinned;change(next,task.pinned?'已置顶待办':'已取消置顶');}break;}
    case 'correct':showCorrection([id]);break;
    case 'batch':showCorrection([...selected]);break;
    case 'preview-correction':{const value=$('#correction-value').value;showPreview(previewCorrection(state,{ids:[...selected],focus:value==='auto'?null:value==='yes',scope:$('#correction-scope').value}),'已纠正重点');break;}
    case 'save-preferences':savePreferences();break;
    case 'preview-preferences':prefsDraft=readPreferences();showPreview(previewPreferences(state,prefsDraft),'已保存个人偏好');break;
    case 'apply-preview':{if(!preview)return;if(previewContext!==contextKey()){closeModal();throw new Error('邮件或待办已更新，请重新预览修改。');}const next=preview;closeModal();prefsDraft=null;identityTyped=null;change(next,previewLabel);break;}
    case 'clear-filters':categoryScope=null;filters={query:'',category:'',focus:'all',date:''};selected.clear();render();break;
    case 'all-tasks':taskStatus='all';taskAudience='mine';page='tasks';render();$('#page').scrollTop=0;break;
    case 'unassigned-tasks':taskStatus='pending';taskAudience='check';page='tasks';render();break;
    case 'task-detail':showTask(id);break;
    case 'task-confirm-mine':confirmTaskMine(id);break;
    case 'task-toggle':toggleTask(id);break;
    case 'save-task':saveTask(id);break;
    case 'task-ignore':{const next=clone(state),t=next.tasks.find(t=>t.id===id);if(!t)break;t.status=t.status==='ignored'?'pending':'ignored';if($('#dialog').open)closeModal();change(next,t.status==='ignored'?'已忽略事项':'已恢复事项');break;}
    case 'export-task':{const task=editedTask(id),ics=taskToIcs(task,opts());saveTask(id);const url=URL.createObjectURL(new Blob([ics],{type:'text/calendar;charset=utf-8'}));const a=document.createElement('a');a.href=url;a.download='优先助手-'+task.title.replace(/[\\/:*?"<>|\r\n]/g,'_').slice(0,60)+'.ics';a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);toast('日历文件已导出，请导入 Outlook 日历后启用提醒。');break;}
    case 'history':historyDialog();break;
    case 'undo':case 'redo':{const result=(name==='undo'?undo:redo)(state,history);state=result.state;history=result.history;prefsDraft=null;revision++;persist();render();historyDialog();break;}

    case 'help':modal('使用说明',`<p><strong>当前邮件：</strong>从 Outlook 的“应用”打开助手，自动读取选中邮件。固定面板后切换邮件会更新；也可以手动重新读取。</p><p><strong>真实时间：</strong>今天、逾期与紧迫程度自动更新。邮件的原始期限不会随日期移动；“明天”等表述按邮件时间解释。</p><p><strong>核查：</strong>本地规则只提取明确行动；模型和本地结果都可能需要纠正。打开原文，确认事项、日期和个人相关性。</p><p><strong>保存：</strong>完成、忽略、手动日期、重点规则按账号保存在本浏览器。换设备或清除浏览器存储后不会自动同步。</p><p><strong>日历：</strong>核查后导出 ICS 并主动导入 Outlook；不自动发送邮件、写入日历或在后台通知。</p><p><strong>历史与自动同步：</strong>点击“读取收件箱”，配置自己的 Microsoft 应用并登录授权。默认最近 7 天，也可自选起止日期或读取全部历史；读取完成后，页面可见时每 60 秒检查所选范围。最近 7 天随当前时间滚动，自选日期固定；可暂停自动同步，已保存数据保留。关闭后停止；启用记住登录后，从同一 Outlook 邮箱重新打开会自动恢复并读取整个收件箱。EML/MBOX 文件导入也默认最近 7 天，可自选日期或全部；日期未知的邮件仅在全部范围导入。每文件最多 50 MB，附件不导入。</p><p><strong>批量与模型：</strong>在设置中配置 Microsoft 应用或模型接口。模型只在点击“发送并分析”后接收数据。</p><p class="small muted">在助手内按 Alt+1 至 Alt+4 切换页面。焦点位于邮件或待办卡片时，Alt+O 打开来源；焦点位于待办卡片时，Alt+D 切换完成状态。本机服务需要保持运行；已设置开机自动启动时，无需每次手动打开 start.cmd。</p>`);break;
  }
}
document.addEventListener('click',async event=>{
  const el=event.target.closest('button');if(!el || el.disabled)return;
  try {
    if(el.dataset.page){if(page==='preferences'&&$('#roles')){try{prefsDraft=readPreferences();}catch{}}page=el.dataset.page;render();$('#page').scrollTop=0;return;}
    if(el.hasAttribute('data-category')){filters.category=filters.category===el.dataset.category?'':el.dataset.category;render();return;}
    if(el.dataset.focusFilter){filters.focus=filters.focus===el.dataset.focusFilter?'all':el.dataset.focusFilter;render();return;}
    if(el.dataset.taskStatus){taskStatus=taskStatus===el.dataset.taskStatus?'all':el.dataset.taskStatus;render();return;}
    if(el.dataset.workflow){filters.workflow=filters.workflow===el.dataset.workflow?'all':el.dataset.workflow;render();return;}
    if(el.dataset.taskMode){taskMode=el.dataset.taskMode;render();return;}
    if(el.dataset.action)await action(el.dataset.action,el.dataset.id,el.dataset.sourceTask);
  }catch(err){error=err.message || '操作未完成，请重试。';toast(error);render();}
});
function updateDraft() {
  if(page!=='preferences')return;
  try{prefsDraft=readPreferences();$('#related-mail').innerHTML=relatedMarkup(prefsDraft);const status=$('#identity-save-state');if(status)status.textContent=identitySaveText(prefsDraft);}catch{/* A partially typed time zone is validated on save. */}
}
function captureRangeInput(el) {
  if(el.id==='inbox-range' && ['7d','custom','all'].includes(el.value)){inboxRangeChoice=el.value;const fields=$('#inbox-date-fields');if(fields)fields.hidden=el.value!=='custom';}
  if(el.id==='inbox-start-date'){inboxStartDate=el.value;inboxDatesInitialized=true;}
  if(el.id==='inbox-end-date'){inboxEndDate=el.value;inboxDatesInitialized=true;}
  if(el.id==='import-range' && ['7d','custom','all'].includes(el.value)){importRangeChoice=el.value;const fields=$('#import-date-fields');if(fields)fields.hidden=el.value!=='custom';}
  if(el.id==='import-start-date')importStartDate=el.value;
  if(el.id==='import-end-date')importEndDate=el.value;
}
document.addEventListener('change',event=>{const el=event.target;captureRangeInput(el);
  if(el.id==='workflow-kind'){filters.kind=el.value;render();return;}
  if(el.id==='task-audience'){taskAudience=el.value;render();return;}
  if(el.id==='summary-scope'||el.id==='summary-day'){
    if(el.id==='summary-scope')summaryScope=el.value;else summaryDay=el.value;
    if(summaryScope==='day'&&!summaryDay)summaryDay=mails().filter(m=>m.receivedAt).map(m=>key(m.receivedAt)).sort().at(-1)||'';
    render();$('#page .range-disclosure').open=true;return;
  }
  if(el.dataset.rule)updateDraft();if(el.dataset.select){el.checked?selected.add(el.dataset.select):selected.delete(el.dataset.select);render();}if(el.id==='filter-date'){filters.date=el.value;render();}});
document.addEventListener('input',event=>{captureRangeInput(event.target);if(event.target.id==='roles'){const roles=rolesFromInput(event.target.value);const chips=$('#role-chips');if(chips)chips.outerHTML=roleChips(roles);updateDraft();$('#role-goal-fields').innerHTML=roleGoalFields(roles,prefsDraft?.roleGoals);}else if(event.target.hasAttribute?.('data-role-goal')||['focus-text','focus-until','time-zone'].includes(event.target.id))updateDraft();if(event.target.id==='mail-search'){const pos=event.target.selectionStart;filters.query=event.target.value;render();const input=$('#mail-search');input.focus();input.setSelectionRange(pos,pos);}});
// Enter commits a typed identity without submitting anything; the field stays editable.
document.addEventListener('keydown',event=>{if(event.target?.id!=='roles' || event.key!=='Enter' || event.isComposing)return;event.preventDefault();refreshIdentityFields();});
document.addEventListener('keydown',async event=>{
  if(!event.altKey || event.ctrlKey || event.metaKey || event.shiftKey || event.repeat || $('#dialog').open)return;
  if(/^[1-4]$/.test(event.key)){
    event.preventDefault();
    page=['overview','categories','tasks','preferences'][Number(event.key)-1];
    render();$('#page').focus();return;
  }
  const key=event.key.toLowerCase();
  if(!['o','d'].includes(key) || event.target.matches('textarea,select,input:not([type="checkbox"]),[contenteditable="true"]'))return;
  const card=event.target.closest('[data-mail-id],[data-task-id]');
  if(!card)return;
  const task=card.dataset.taskId && state.tasks.find(item=>item.id===card.dataset.taskId);
  if(key==='d' && !task)return;
  event.preventDefault();
  if(key==='d'){toggleTask(task.id);return;}
  if(task && task.sourceIds.length!==1){showTask(task.id);return;}
  try{await locateOriginal(task?task.sourceIds[0]:card.dataset.mailId,task?.id);}
  catch(err){toast(err.message || '无法打开来源邮件。');}
});
$('#dialog').addEventListener('cancel',()=>{ruleDraft=null;preview=null;analysisConsent=null;if(loginFlow)void cancelLogin().catch(err=>toast(err.message));});
function updateTime(){if(!state)return;const el=$('#today-clock');if(el)el.textContent=clockText();if(!$('#dialog').open && page!=='preferences' && !['INPUT','TEXTAREA','SELECT'].includes(document.activeElement?.tagName))render();}
// Replacing the pane on window focus detaches the button between pointerdown
// and click when the user moves from the Outlook reading pane into the add-in.
setInterval(updateTime,60000);document.addEventListener('visibilitychange',()=>{if(!document.hidden)updateTime();});
window.addEventListener('pagehide',()=>{clearTimeout(syncTimer);autoSync=false;if(inboxSession)navigator.sendBeacon('/api/mail/read/cancel',new Blob([JSON.stringify({syncId:inboxSession.syncId,syncSecret:inboxSession.syncSecret})],{type:'application/json'}));if(job)navigator.sendBeacon('/api/analysis/cancel',new Blob([JSON.stringify(job)],{type:'application/json'}));});
if(demo)demoData=await import('./demo.js');
await load(source,demo?'demo':'unconnected');render();void getStatus();initOffice();
