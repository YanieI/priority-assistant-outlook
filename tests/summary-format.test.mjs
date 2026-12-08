import test from 'node:test';
import assert from 'node:assert/strict';
import { parseSummary, renderSummaryBody, renderSummaryMetrics } from '../public/summary-format.js';

test('multi-batch summary extracts prioritized highlights and folds full batch details', () => {
  const raw = [
    '第 1 批：本批共12封邮件，暂无必须立即完成的个人义务。其余均为系统通知与常规资讯。',
    '第 2 批：本批12封邮件，需本人优先处理：1. 12月9日09:19参加HCI最终展示并完成2分钟演示；2. 12月18日17:00前提交最终报告。待确认事项：学院志愿者招募需核实报名状态。',
    '第 3 批：本批共12封邮件，本人需处理：周四前回复导师确认组会时间。其他分工：助教需于周五汇总成绩。',
    '第 4 批：本批共8封邮件均为账单与广告，无需行动。',
  ].join('\n');

  const parsed = parseSummary(raw);
  assert.equal(parsed.mode, 'batches');
  assert.equal(parsed.batches.length, 4);

  const overviewHtml = renderSummaryBody(raw, { variant: 'overview' });
  assert.match(overviewHtml, /summary-points/);
  assert.match(overviewHtml, /本人行动/);
  // Actionable points from batches 2 and 3 come before low-priority filler from batch 1.
  const firstItem = overviewHtml.match(/<li class="summary-point[^"]*">([\s\S]*?)<\/li>/)?.[1] || '';
  assert.match(firstItem, /HCI最终展示/);
  assert.match(overviewHtml, /展开分批详情（共 4 批）/);
  assert.match(overviewHtml, /第 1 批/);
  assert.match(overviewHtml, /第 4 批/);

  const modalHtml = renderSummaryBody(raw, { variant: 'modal' });
  assert.match(modalHtml, /核心要点（从 4 批汇总中提炼）/);
  assert.match(modalHtml, /展开完整分批记录（共 4 批）/);
  // Top-level visible highlight list stays compact (<= 4 items before <details>).
  const beforeDetails = modalHtml.split('<details')[0];
  assert.equal((beforeDetails.match(/<li class="summary-point/g) || []).length, 4);
});

test('long single-batch prose splits by section and numbered points and folds overflow cleanly', () => {
  const raw = '本批共10封邮件。本人需优先处理：1. 提交HCI最终报告（12月18日17:00前）；2. 准备周三09:19最终展示；3. 回复王老师确认周会时间；4. 完成线上笔试测评。待确认事项：学院助教面试安排需核实是否入围。其余为学院讲座与系统提醒，无需操作。';

  const overviewHtml = renderSummaryBody(raw, { variant: 'overview' });
  const beforeDetails = overviewHtml.split('<details')[0];
  assert.equal((beforeDetails.match(/<li class="summary-point/g) || []).length, 3);
  assert.match(overviewHtml, /展开其余 3 条内容/);
  assert.match(overviewHtml, /待确认/);
  assert.match(overviewHtml, /参考\/其他/);
  // Semicolon-separated trailing filler must not inherit the 本人行动 tag.
  assert.doesNotMatch(overviewHtml, /summary-tag is-mine">本人行动<\/span><\/div><p[^>]*>其余为学院讲座/);
});

test('reused saved report renders structured mail titles and summaries', () => {
  const raw = [
    '复用 5 封已保存的分析，新分析 1 封。',
    'Final Project 发布 · 请于12月18日17:00前提交最终报告与PPT。',
    '周三组会调整 · 导师将组会调整至周四上午10:00，请回复确认。',
    '图书馆系统维护 · 周六凌晨暂停借阅系统，无需操作。',
    '学术讲座通知 · 周五下午举行人机交互前沿讲座。',
  ].join('\n');

  const parsed = parseSummary(raw);
  assert.equal(parsed.mode, 'reused');
  assert.equal(parsed.lead, '复用 5 封已保存的分析，新分析 1 封。');
  assert.equal(parsed.items.length, 4);
  assert.equal(parsed.items[0].title, 'Final Project 发布');

  const overviewHtml = renderSummaryBody(raw, { variant: 'overview' });
  assert.match(overviewHtml, /summary-point-title">Final Project 发布/);
  assert.match(overviewHtml, /展开其余 1 条内容/);

  const modalHtml = renderSummaryBody(raw, { variant: 'modal' });
  assert.doesNotMatch(modalHtml, /<details/);
});

test('short single-sentence summary stays clean without extra disclosure or XSS', () => {
  const html = renderSummaryBody('请优先准备自己的海报 <script>alert(1)</script>', { variant: 'overview' });
  assert.match(html, /class="summary-plain"/);
  assert.doesNotMatch(html, /<script>/);
  assert.doesNotMatch(html, /<details/);
});

test('decimal numbers and dates inside text are never falsely split as numbered items', () => {
  const raw = '1. 请查看 v0.7.1 发布说明并在 12.09 前反馈；2. 09:19 开始展示。';
  const parsed = parseSummary(raw);
  assert.equal(parsed.items.length, 2);
  assert.match(parsed.items[0].text, /v0\.7\.1/);
  assert.match(parsed.items[0].text, /12\.09/);
});

test('summary metrics strip renders scannable badges and omits zero optional counts', () => {
  const html = renderSummaryMetrics({ total: 12, mine: 3, check: 1, urgent: 2, focus: 4 });
  assert.match(html, /紧急 <strong>2<\/strong>/);
  assert.match(html, /需我处理 <strong>3<\/strong>/);
  assert.match(html, /待确认 <strong>1<\/strong>/);
  assert.match(html, /重点 <strong>4<\/strong>/);

  const calm = renderSummaryMetrics({ total: 5, mine: 0, check: 0, urgent: 0, focus: 0 });
  assert.match(calm, /需我处理 <strong>0<\/strong>/);
  assert.doesNotMatch(calm, /紧急/);
  assert.doesNotMatch(calm, /待确认/);
});
