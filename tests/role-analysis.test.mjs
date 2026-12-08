import test from 'node:test';
import assert from 'node:assert/strict';
import { validateInput, validateAnalysis } from '../server.mjs';
import { createState, mergeAnalysis, taskBucket, preferenceKey, focusFor, previewPreferences, makeHistory, commit, undo } from '../public/core.js';

const poster = '参展同学请于11月27日17:00前提交海报。';
const checkIn = '志愿者请于11月28日09:00到服务台签到。';
const mail = { id:'test-notice', subject:'展会分工', sender:'测试组', body:poster+checkIn, receivedAt:'2026-11-26T01:00:00Z' };
const profile = { roles:['参展人'], roleGoals:{参展人:'优先处理海报交付'}, focusText:'', timeZone:'Asia/Shanghai' };
const report = { summary:'展会有两项分工。', emails:[{ id:mail.id, category:'学院活动', summary:'展会分工',
  focus:true, urgency:'yellow', requiresAction:true, evidence:poster, reason:'按角色处理。' }],
  tasks:[
    {id:'poster', title:'提交海报', sourceIds:[mail.id], dueAt:'2026-11-27T17:00:00+08:00',
      assignment:{scope:'role',audience:'参展同学',match:'mine',matchedRoles:['参展人'],goalRole:'参展人',quote:poster,advice:'先准备海报。'}},
    {id:'check-in', title:'服务台签到', sourceIds:[mail.id], dueAt:'2026-11-28T09:00:00+08:00',
      assignment:{scope:'role',audience:'志愿者',match:'reference',matchedRoles:[],quote:checkIn,advice:'由志愿者签到。'}}
  ] };
const verify = (result=report,preferences=profile,original=mail) =>
  validateAnalysis(result,validateInput({emails:[original],preferences}));

test('assigned actions retain source passages, distinct due times and only the matching role goal', () => {
  const {tasks}=verify();
  assert.deepEqual(tasks.map(t=>[t.assignment.match,t.assignment.goalRole,t.assignment.quote,t.dueAt]),
    [['mine','参展人',poster,report.tasks[0].dueAt],['reference','',checkIn,report.tasks[1].dueAt]]);
  const crossed=structuredClone(report);
  crossed.tasks[0].dueAt=report.tasks[1].dueAt;
  assert.equal(verify(crossed).tasks[0].dueAt,null);
  assert.throws(()=>verify(report,{...profile,roleGoals:{志愿者:'签到'}}),/角色/);
});
test('unsupported audience or evidence cannot turn a conditional action into a personal duty', () => {
  for(const change of [{quote:'伪造的正文'}, {audience:'未列出的对象'}, {matchedRoles:['策展人']}, {scope:'everyone'}]){
    const candidate=structuredClone(report);
    Object.assign(candidate.tasks[0].assignment,change);
    const {assignment}=verify(candidate).tasks[0];
    assert.equal(assignment.match,'check');
    assert.equal(assignment.advice,'');
    assert.equal(assignment.goalRole,'');
  }
  assert.deepEqual(verify(report,{roles:[]}).tasks.map(t=>t.assignment.match),['check','check']);
  const universal=structuredClone(report), quote='所有收件人请确认到场。';
  universal.tasks[0].assignment={scope:'everyone',audience:'所有收件人',match:'mine',matchedRoles:[],quote};
  assert.equal(verify(universal,{roles:[]},{...mail,body:mail.body+quote}).tasks[0].assignment.match,'mine');
});
test('reanalysis after a role switch keeps human decisions and updates role-specific tasks without duplicates', () => {
  let state=createState({emails:[mail]});
  state.preferences={...state.preferences,...profile};
  state=mergeAnalysis(state,verify(),[mail]);
  assert.deepEqual(state.tasks.map(t=>taskBucket(t,state.preferences)),['mine','reference']);
  const mine=state.tasks[0];
  mine.manualTitle=true; mine.title='我的海报'; mine.needsConfirmation=false;
  const volunteer={...profile,roles:['志愿者'],roleGoals:{志愿者:'核对地点'}};
  state=previewPreferences(state,volunteer).next;
  assert.deepEqual(state.tasks.map(t=>taskBucket(t,state.preferences)),['mine','check']);
  const result=structuredClone(report);
  for(const [i,t] of result.tasks.entries()){
    t.id+='-new'; t.title+='（展会）';
    t.assignment.match=i?'mine':'reference';
    t.assignment.matchedRoles=i?['志愿者']:[];
  }
  state=mergeAnalysis(state,verify(result,volunteer),[mail]);
  assert.equal(state.tasks.length,2);
  assert.equal(state.tasks[0].title,'我的海报');
  assert.deepEqual(state.tasks.map(t=>taskBucket(t,state.preferences)),['mine','mine']);
  assert.equal(taskBucket({needsConfirmation:true},state.preferences),'check');
});
test('changing a role goal invalidates cached focus and can be undone along with role edits', () => {
  let state=createState({emails:[mail]});
  state.preferences={...state.preferences,...profile};
  state=mergeAnalysis(state,verify(),[mail]);
  const next=previewPreferences(state,{...profile,roleGoals:{参展人:'只关注差旅报销'}}).next;
  assert.notEqual(preferenceKey(next.preferences),state.emails[0].analysisPreferenceKey);
  assert.equal(focusFor(next.emails[0],next.preferences),false);
  assert.equal(focusFor(next.emails[0],next.preferences,{[mail.id]:true}),true);
  const restored=undo(next,commit(makeHistory(),state,next)).state;
  assert.deepEqual(restored.preferences.roleGoals,profile.roleGoals);
  assert.equal(focusFor(restored.emails[0],restored.preferences),true);
});

test('changing interests from research to activities immediately updates saved and future mail without changing tasks',()=>{
  const research={id:'research',category:'科研',subject:'课题组组会',body:'请准备论文讨论。',focus:true};
  const event={id:'event',category:'学院活动',subject:'校园音乐会',body:'欢迎报名参加。',focus:false};
  const before=createState({emails:[research,event],tasks:[{id:'task',sourceIds:['research'],status:'done',dueAt:'2026-12-01T00:00:00Z',needsConfirmation:false}]});
  before.preferences.roles=['科研'];
  const result=previewPreferences(before,{roles:['活动']});
  assert.deepEqual(result.added.map(mail=>mail.id),['event']);
  assert.deepEqual(result.removed.map(mail=>mail.id),['research']);
  assert.deepEqual(result.next.tasks,before.tasks);
  assert.equal(focusFor({...event,id:'new-event',subject:'艺术展览'},result.next.preferences),true);
  assert.equal(focusFor({...research,id:'new-research'},result.next.preferences),false);
});

test('role goals narrow the local match and never turn an interested reader into an assigned participant',()=>{
  const research={id:'r',category:'科研',subject:'实验室通知',body:'周五举行组会。'};
  const other={id:'o',category:'科研',subject:'科研通知',body:'请填写年度统计表。'};
  assert.equal(focusFor(research,{roles:['科研'],roleGoals:{科研:'优先处理组会通知'}}),true);
  assert.equal(focusFor(other,{roles:['科研'],roleGoals:{科研:'优先处理组会通知'}}),false);
  assert.equal(focusFor(research,{roles:['科研'],roleGoals:{科研:'只关注论文投稿'}}),false);
  const state=mergeAnalysis({...createState({emails:[mail]}),preferences:profile},verify(),[mail]);
  const next=previewPreferences(state,{...profile,roleGoals:{参展人:'只关注签到'}}).next;
  assert.equal(focusFor(next.emails[0],next.preferences),true);
  assert.equal(taskBucket(next.tasks.find(t=>t.assignment.audience==='志愿者'),next.preferences),'reference');
});

test('local cached focus follows the current profile while manual choices and matching model results retain priority',()=>{
  const prefs={roles:['活动']};
  const cached=mergeAnalysis({...createState({emails:[{id:'event',category:'学院活动',subject:'音乐会',body:'欢迎参加。'}]}),preferences:prefs},
    {analysisProvider:'local',emails:[{id:'event',focus:false}]},[]).emails[0];
  assert.equal(focusFor(cached,prefs),true);
  assert.equal(focusFor(cached,prefs,{event:false}),false);
  assert.equal(focusFor(cached,{...prefs,categoryRules:{学院活动:false}}),false);
  assert.equal(focusFor({...cached,analysisProvider:'model'},prefs),false);
});

test('a named course does not broaden to all courses and inactive role goals do not affect focus',()=>{
  const prefs={roles:['数据库系统课程的学生'],roleGoals:{活动:'只关注音乐会'}};
  assert.equal(focusFor({id:'db',category:'课程',subject:'数据库作业'},prefs),true);
  assert.equal(focusFor({id:'math',category:'课程',subject:'线性代数考试'},prefs),false);
  assert.equal(focusFor({id:'event',category:'学院活动',subject:'音乐会'},prefs),false);
});

test('an interest in activities excludes account activity notices while keeping campus invitations',()=>{
  const security={id:'security',category:'其他',subject:'检测到 Microsoft 帐户的新登录',body:'如果不是你本人，请查看帐户活动。'};
  const event={id:'concert',category:'学院活动',subject:'音乐学院专场音乐会',body:'欢迎参加演出。'};
  for(const prefs of [{roles:['活动']},{focusText:'关注学院活动'},{roles:['学生'],roleGoals:{学生:'优先关注活动'}}]){
    assert.equal(focusFor(security,prefs),false);
    assert.equal(focusFor({...security,category:'学院活动',analysisProvider:'local'},prefs),false);
    assert.equal(focusFor(event,prefs),true);
  }
});
