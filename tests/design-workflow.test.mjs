import test from 'node:test';
import assert from 'node:assert/strict';
import { analyzeLocally } from '../public/live.js';
import { createState, focusFor, filteredEmails, applyMailEdits, mergeAnalysis, recordCoverage,
  coverageGaps, ruleMatch, effectiveRules, effectiveFocusText, makeHistory, commit, undo, redo } from '../public/core.js';
import { validateInput, validateAnalysis } from '../server.mjs';

const mail={id:'application',subject:'资助申请',sender:'资助办',body:'请于2026年9月20日17:00前回复并提交申请材料。',receivedAt:'2026-09-10T02:00:00Z'};
const options={now:new Date('2026-09-20T01:00:00Z'),timeZone:'Asia/Shanghai'};
const rule={id:'grant',keywords:'资助',action:'提交',contains:'材料',personal:true,focus:true,status:'active',updated:1};
const asState=()=>mergeAnalysis(createState(),analyzeLocally([mail],{},options),[mail]);
const day=86400000, iso=n=>new Date(n*day).toISOString();

test('coverage retains the three missed days across scans until both halves of a backfill complete',()=>{
  let ranges=recordCoverage([],iso(1),iso(8));
  assert.deepEqual(coverageGaps(ranges,18*day),[[8*day,11*day]]);
  ranges=recordCoverage(ranges,iso(11),iso(18));
  ranges=recordCoverage(ranges,iso(12),iso(19));
  assert.deepEqual(coverageGaps(ranges,19*day),[[8*day,11*day]]);
  ranges=recordCoverage(ranges,iso(9),iso(11));
  assert.deepEqual(coverageGaps(ranges,19*day),[[8*day,9*day]]);
  assert.deepEqual(coverageGaps(recordCoverage(ranges,iso(8),iso(9)),19*day),[]);
});
test('confirmed participation, lecture counterexamples, unknown eligibility and inclusive local expiry',()=>{
  const prefs={feedbackRules:{grant:rule},timeZone:'Asia/Shanghai'};
  const participating={...mail,participation:'yes',focus:false};
  const invitation={...mail,subject:'资助讲座',body:'欢迎参加讲座。',focus:false};
  assert.equal(ruleMatch({...rule,personal:false,action:'',contains:''},invitation).kind,'match');
  assert.equal(ruleMatch(rule,invitation).kind,'near');
  assert.equal(ruleMatch(rule,mail).kind,'unknown');
  assert.equal(focusFor(participating,prefs),true);
  assert.equal(focusFor(participating,{feedbackRules:{grant:{...rule,status:'paused'}}}),false);
  assert.equal(focusFor(participating,{feedbackRules:{}},{[mail.id]:true}),true);
  const temporary={...prefs,focusText:'奖学金',focusUntil:'2026-09-20',feedbackRules:{grant:{...rule,until:'2026-09-20'}}};
  assert.equal(effectiveRules(temporary,new Date('2026-09-20T15:59:59Z')).length,1);
  assert.equal(effectiveRules(temporary,new Date('2026-09-20T16:00:00Z')).length,0);
  assert.equal(effectiveFocusText(temporary,new Date('2026-09-20T16:00:00Z')),'');
});
test('two actions count as one email, completing one remains stable across local and renamed model results',()=>{
  let state=asState();
  assert.equal(state.tasks.length,2);
  for(const kind of ['回复','提交'])assert.equal(filteredEmails(state,{kind,workflow:'action'}).length,1);
  const reply=state.tasks.find(t=>t.title.includes('回复'));
  reply.status='done';
  state=mergeAnalysis(state,analyzeLocally([mail],{},options),[mail]);
  assert.equal(filteredEmails(state,{kind:'回复'}).length,0);
  assert.equal(filteredEmails(state,{kind:'提交'}).length,1);
  const model={emails:[],tasks:['回复资助办','提交申请材料'].map((title,i)=>({id:'model-'+i,title,sourceIds:[mail.id],assignment:{scope:'unclear',quote:mail.body}}))};
  state=mergeAnalysis(state,model,[mail]);
  assert.equal(state.tasks.length,2);
  assert.equal(state.tasks.find(t=>t.title==='回复资助办').status,'done');
  assert.equal(state.tasks.find(t=>t.title==='提交申请材料').status,'pending');
});
test('field correction survives a subsequent model category and undo uses the latest suggestion',()=>{
  const before=asState(), next=structuredClone(before);
  next.mailEdits={[mail.id]:{category:'教学',requiresAction:false,participation:'yes'}};
  applyMailEdits(next);
  const history=commit(makeHistory(),before,next,'单封纠正');
  const newer=mergeAnalysis(next,{emails:[{id:mail.id,category:'科研',requiresAction:true}],analysisProvider:'model'},[mail]);
  assert.equal(newer.emails[0].category,'教学');
  assert.equal(filteredEmails(newer,{workflow:'action'}).length,0);
  const reverted=undo(newer,history);
  assert.equal(reverted.state.emails[0].category,'科研');
  assert.equal(reverted.state.emails[0].requiresAction,true);
  assert.equal(redo(reverted.state,reverted.history).state.emails[0].category,'教学');
});
test('model input keeps only explicit message feedback and date evidence is grounded in a source sentence',()=>{
  const input=validateInput({emails:[{...mail,userFeedback:{participation:'yes',focus:false,unrelated:'omit'}}]});
  assert.deepEqual(input.emails[0].userFeedback,{participation:'yes',focus:false});
  const result=validateAnalysis({summary:'申请',emails:[{id:mail.id,category:'其他',summary:'提交材料',evidence:'提交申请材料',reason:'有期限',focus:true,urgency:'red'}],
    tasks:[{id:'submit',title:'提交材料',sourceIds:[mail.id],dueAt:'2026-09-20T09:00:00Z'}]},input);
  assert.equal(result.tasks[0].deadlineEvidence,mail.body);
});

test('undo a manual deadline after reanalysis and redo restores the exact personal date',()=>{
  const old=asState(),next=structuredClone(old);
  const task=next.tasks[0];
  task.manualDeadline=true;task.dueAt=null;task.dateOnly='2026-10-05';
  const h=commit(makeHistory(),old,next,'人工日期');
  const newer=mergeAnalysis(next,{tasks:[{id:task.id,title:task.title,sourceIds:[mail.id],dueAt:'2026-10-08T01:00:00Z'}]});
  const restored=undo(newer,h);
  assert.equal(restored.state.tasks[0].dueAt,'2026-10-08T01:00:00Z');
  const again=redo(restored.state,restored.history);
  assert.equal(again.state.tasks[0].dateOnly,'2026-10-05');
  assert.equal(again.state.tasks[0].dueAt,null);
});
