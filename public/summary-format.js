const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

const BATCH_LINE_RE = /^(?:第\s*(\d+)\s*批|Batch\s*(\d+))\s*[：:]\s*(.*)$/i;
const HEADER_LEAD_RE = /^(?:已汇总\s*\d+\s*封邮件[。.]?|复用\s*\d+\s*封已保存的分析[^。\n]*[。.]?)$/;
const BOILERPLATE_PREFIX_RE = /^(?:本批(?:共|包含|共有|内)?\s*\d+\s*封邮件(?:中)?|本次(?:共)?(?:汇总|分析)\s*\d+\s*封邮件(?:中)?|当前(?:范围)?(?:共)?\s*\d+\s*封邮件(?:中)?)\s*[，,。:：]?\s*/;

const TAG_PATTERNS = [
  {
    kind: 'mine',
    label: '本人行动',
    priority: 0,
    re: /^(?:本人(?:需(?:要)?(?:优先)?(?:处理|完成|关注)|行动|待办|优先(?:事项|处理|行动)?|任务)|需(?:要)?本人(?:优先)?(?:处理|完成|行动|关注)|优先(?:处理|行动|事项|关注)|重点(?:行动|待办|事项)|紧急(?:事项|待办|行动)|与我有关|Action\s+required|Your\s+actions?|My\s+actions?|Priority\s+actions?|High\s+priority)\s*(?:包括|如下|为|有)?\s*[：:]\s*/i,
  },
  {
    kind: 'check',
    label: '待确认',
    priority: 1,
    re: /^(?:待确认(?:事项)?|归属待确认(?:事项)?|需(?:要)?(?:核实|确认)(?:事项)?|To\s+confirm|Needs?\s+confirmation|To\s+verify)\s*(?:包括|如下|为|有)?\s*[：:]\s*/i,
  },
  {
    kind: 'other',
    label: '参考/其他',
    priority: 3,
    re: /^(?:其他分工|其他角色(?:分工|参考)?|仅供参考|其他(?:邮件|通知|事项|内容)|其余(?:邮件|通知|内容|事项)?|一般资讯|无需(?:行动|操作)|Other\s+roles?|For\s+reference|FYI|No\s+action|Others?)\s*(?:包括|如下|为|有|多为|包含)?\s*[：:]\s*/i,
  },
];

const INLINE_SECTION_RE = /(?:^|[。！？；;\n])\s*(?=(?:(?:本人(?:需(?:要)?(?:优先)?(?:处理|完成|关注)|行动|待办|优先(?:事项|处理|行动)?|任务)|需(?:要)?本人(?:优先)?(?:处理|完成|行动|关注)|优先(?:处理|行动|事项|关注)|重点(?:行动|待办|事项)|紧急(?:事项|待办|行动)|与我有关|待确认(?:事项)?|归属待确认(?:事项)?|需(?:要)?(?:核实|确认)(?:事项)?|其他分工|其他角色(?:分工|参考)?|仅供参考|其他(?:邮件|通知|事项|内容)|其余(?:邮件|通知|内容|事项)?|一般资讯|无需(?:行动|操作)|Action\s+required|Your\s+actions?|My\s+actions?|Priority\s+actions?|To\s+confirm|Needs?\s+confirmation|Other\s+roles?|For\s+reference)\s*(?:包括|如下|为|有|多为|包含)?\s*[：:]|(?:其余(?:邮件|通知|内容|事项)?|其他(?:邮件|通知|内容))(?:多?为|均?为|包含|仅|无需|无须)))/gi;

const LOW_PRIORITY_RE = /^(?:其余|其他(?:邮件|通知|内容)?|一般资讯|暂无|无(?:需|紧急|明显|必须|明确|立即可?)|本批(?:共?\d+封邮件)?(?:暂无|无|均?为(?:常规|一般|广告|系统|订阅|通知)))/;

function splitOutsideParens(text, delimiters) {
  const parts = [];
  let depth = 0;
  let current = '';
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '(' || ch === '（' || ch === '[' || ch === '【') depth++;
    else if ((ch === ')' || ch === '）' || ch === ']' || ch === '】') && depth > 0) depth--;
    if (depth === 0 && delimiters.includes(ch)) {
      const next = text[i + 1] || '';
      const isAsciiPeriod = ch === '.';
      if (!isAsciiPeriod || /\s/.test(next)) {
        if (current.trim()) parts.push(current.trim());
        current = '';
        continue;
      }
    }
    current += ch;
  }
  if (current.trim()) parts.push(current.trim());
  return parts;
}

function splitNumberedItems(text) {
  const trimmed = text.trim();
  if (!trimmed) return [];
  const markerRe = /(?:(?:^|[。；;：\s])\s*(?:\(\d{1,2}\)|\d{1,2}[、)）]|\d{1,2}\.(?!\d))|[（]\d{1,2}[）]|[①②③④⑤⑥⑦⑧⑨⑩])\s*/g;
  const matches = [...trimmed.matchAll(markerRe)];
  if (matches.length < 2) return [trimmed];
  const segments = [];
  const lead = trimmed.slice(0, matches[0].index).trim().replace(/[：:；;，,。]+$/, '');
  if (lead) segments.push(lead);
  for (let i = 0; i < matches.length; i++) {
    const start = matches[i].index + matches[i][0].length;
    const end = i + 1 < matches.length ? matches[i + 1].index : trimmed.length;
    const item = trimmed.slice(start, end).trim().replace(/^[，,；;。]+/, '').replace(/[；;]+$/, '');
    if (item) segments.push(item);
  }
  return segments.length ? segments : [trimmed];
}

function splitProseSegment(text) {
  const cleaned = text.trim().replace(/^[-•·*]\s+/, '').trim();
  if (!cleaned) return [];
  const numbered = splitNumberedItems(cleaned);
  const items = [];
  for (const seg of numbered) {
    const semiParts = splitOutsideParens(seg, ['；', ';']);
    for (const part of semiParts) {
      const normalized = part.trim().replace(/^[，,；;]+/, '').replace(/[；;]+$/, '');
      if (!normalized) continue;
      if (normalized.length > 85) {
        const sentences = splitOutsideParens(normalized, ['。', '！', '？']);
        if (sentences.length > 1) {
          for (const sentence of sentences) {
            const s = sentence.trim();
            if (s) items.push(s.endsWith('。') || /[!?！？]$/.test(s) ? s : `${s}。`);
          }
          continue;
        }
      }
      items.push(normalized);
    }
  }
  return items;
}

function classifyChunk(chunk) {
  const trimmed = chunk.trim();
  for (const spec of TAG_PATTERNS) {
    const match = trimmed.match(spec.re);
    if (match) {
      const rest = trimmed.slice(match[0].length).trim();
      if (rest) return { kind: spec.kind, label: spec.label, priority: spec.priority, body: rest };
    }
  }
  const low = LOW_PRIORITY_RE.test(trimmed);
  return { kind: low ? 'other' : 'general', label: low ? '参考/其他' : '', priority: low ? 3 : 2, body: trimmed };
}

function stripBoilerplate(text) {
  const trimmed = text.trim();
  const stripped = trimmed.replace(BOILERPLATE_PREFIX_RE, '').trim();
  return stripped.length >= 6 ? stripped : trimmed;
}

function extractPointsFromText(rawText, batchLabel = '') {
  const text = stripBoilerplate(rawText);
  if (!text) return [];
  const sectionStarts = [];
  INLINE_SECTION_RE.lastIndex = 0;
  let match;
  while ((match = INLINE_SECTION_RE.exec(text)) !== null) {
    const offset = match.index + match[0].length;
    if (sectionStarts.at(-1) !== offset) sectionStarts.push(offset);
    if (match[0].length === 0) INLINE_SECTION_RE.lastIndex = match.index + 1;
  }
  const rawSections = [];
  if (sectionStarts.length) {
    const prefix = text.slice(0, sectionStarts[0]).trim().replace(/[。；;，,]+$/, '');
    if (prefix) rawSections.push(prefix);
    for (let i = 0; i < sectionStarts.length; i++) {
      const start = sectionStarts[i];
      const end = i + 1 < sectionStarts.length ? sectionStarts[i + 1] : text.length;
      const chunk = text.slice(start, end).trim().replace(/^[。！？；;\s]+/, '');
      if (chunk) rawSections.push(chunk);
    }
  } else {
    rawSections.push(text);
  }

  const points = [];
  for (const section of rawSections) {
    const info = classifyChunk(section);
    const pieces = splitProseSegment(info.body);
    for (const piece of pieces) {
      const cleanPiece = piece.trim();
      if (!cleanPiece) continue;
      const sub = classifyChunk(cleanPiece);
      const hasExplicitSubTag = sub.kind !== 'general' && sub.body !== cleanPiece;
      if (hasExplicitSubTag) {
        points.push({ kind: sub.kind, label: sub.label, priority: sub.priority, text: sub.body, batchLabel });
      } else if (LOW_PRIORITY_RE.test(cleanPiece)) {
        points.push({ kind: 'other', label: '参考/其他', priority: 3, text: cleanPiece, batchLabel });
      } else {
        points.push({ kind: info.kind, label: info.label, priority: info.priority, text: cleanPiece, batchLabel });
      }
    }
  }
  return points;
}

function clipText(text, maxChars) {
  const chars = Array.from(text.trim());
  if (chars.length <= maxChars) return { text: text.trim(), clipped: false };
  const slice = chars.slice(0, maxChars).join('');
  const breakIdx = Math.max(slice.lastIndexOf('。'), slice.lastIndexOf('；'), slice.lastIndexOf('，'), slice.lastIndexOf(','), slice.lastIndexOf(' '));
  const cleanCut = breakIdx >= Math.floor(maxChars * 0.55) ? slice.slice(0, breakIdx) : slice;
  return { text: `${cleanCut.replace(/[，,；;：:\s]+$/, '')}…`, clipped: true };
}

export function parseSummary(rawText) {
  const normalized = String(rawText ?? '').replace(/\r\n?/g, '\n').trim();
  if (!normalized) return { mode: 'empty', lead: '', items: [], batches: [] };

  const lines = normalized.split('\n').map(line => line.trim()).filter(Boolean);
  let lead = '';
  let contentLines = lines;

  if (lines.length > 1 && HEADER_LEAD_RE.test(lines[0])) {
    lead = lines[0];
    contentLines = lines.slice(1);
  }

  // Case 1: Reused saved analysis report (`复用 N 封已保存的分析` + `Subject · Summary` rows)
  if (lead.startsWith('复用') && contentLines.every(line => line.includes(' · '))) {
    const items = contentLines.map(line => {
      const idx = line.indexOf(' · ');
      return {
        kind: 'mail',
        label: '',
        priority: 2,
        title: line.slice(0, idx).trim(),
        text: line.slice(idx + 3).trim(),
        batchLabel: '',
      };
    });
    return { mode: 'reused', lead, items, batches: [] };
  }

  // Case 2: Multi-batch model summary (`第 1 批：...`, `第 2 批：...`)
  const batches = [];
  const seenBatchNums = new Set();
  let currentBatch = null;
  for (const line of contentLines) {
    const m = line.match(BATCH_LINE_RE);
    if (m) {
      const rawNum = m[1] || m[2];
      const displayNum = seenBatchNums.has(rawNum) ? String(batches.length + 1) : rawNum;
      seenBatchNums.add(displayNum);
      currentBatch = { label: `第 ${displayNum} 批`, raw: m[3].trim(), lines: m[3].trim() ? [m[3].trim()] : [] };
      batches.push(currentBatch);
    } else if (currentBatch) {
      currentBatch.lines.push(line);
      currentBatch.raw = currentBatch.lines.join('\n');
    }
  }

  if (batches.length >= 2) {
    const parsedBatches = batches.map(batch => {
      const points = batch.lines.flatMap(line => extractPointsFromText(line, batch.label));
      return {
        label: batch.label,
        raw: batch.raw,
        points: points.length ? points : [{ kind: 'general', label: '', priority: 2, text: batch.raw, batchLabel: batch.label }],
      };
    });
    const allPoints = parsedBatches.flatMap(batch => batch.points);
    return { mode: 'batches', lead, items: allPoints, batches: parsedBatches };
  }

  // Case 3: Single batch / local overview / plain text (possibly multi-line)
  const singleLines = batches.length === 1 ? batches[0].lines : contentLines;
  const items = singleLines.flatMap(line => extractPointsFromText(line));
  return { mode: 'single', lead, items, batches: [] };
}

function selectHighlights(items, maxItems) {
  const seen = new Set();
  const unique = [];
  for (const item of items) {
    const key = `${item.title || ''}|${item.text.replace(/\s+/g, '')}`;
    if (seen.has(key)) continue;
    seen.add(key);
    unique.push(item);
  }
  const ranked = unique.map((item, index) => ({ item, index })).sort((a, b) => a.item.priority - b.item.priority || a.index - b.index);
  const hasActionable = ranked.some(({ item }) => item.priority <= 2);
  const preferred = hasActionable ? ranked.filter(({ item }) => item.priority <= 2) : ranked;
  const picked = preferred.slice(0, maxItems);
  if (picked.length < maxItems && preferred.length < ranked.length) {
    const pickedSet = new Set(picked.map(entry => entry.index));
    for (const entry of ranked) {
      if (picked.length >= maxItems) break;
      if (!pickedSet.has(entry.index)) picked.push(entry);
    }
  }
  // Keep original reading order within same priority? Actually priority order (本人行动 -> 待确认 -> 一般 -> 参考) is easiest to scan.
  const pickedIndexes = new Set(picked.map(entry => entry.index));
  const highlights = picked.map(entry => entry.item);
  const remaining = unique.filter((_, index) => !pickedIndexes.has(index));
  return { highlights, remaining, totalUnique: unique.length };
}

function renderPointHtml(item, { maxChars = 110, showBatch = false } = {}) {
  const clipped = maxChars > 0 ? clipText(item.text, maxChars) : { text: item.text, clipped: false };
  const tone = item.kind === 'mine' ? 'is-mine' : item.kind === 'check' ? 'is-check' : item.kind === 'other' ? 'is-other' : item.kind === 'mail' ? 'is-mail' : '';
  const badges = [];
  if (item.label) badges.push(`<span class="summary-tag ${tone}">${esc(item.label)}</span>`);
  if (showBatch && item.batchLabel) badges.push(`<span class="summary-batch-pill">${esc(item.batchLabel)}</span>`);
  const head = badges.length ? `<div class="summary-point-head">${badges.join('')}</div>` : '';
  const title = item.title ? `<strong class="summary-point-title">${esc(item.title)}</strong>` : '';
  return {
    clipped: clipped.clipped,
    html: `<li class="summary-point ${tone}">${head}${title}<p class="summary-point-text">${esc(clipped.text)}</p></li>`,
  };
}

export function renderSummaryMetrics(stats) {
  if (!stats || !stats.total) return '';
  const pills = [];
  if (stats.urgent > 0) pills.push(`<span class="summary-metric is-urgent">紧急 <strong>${stats.urgent}</strong></span>`);
  pills.push(`<span class="summary-metric ${stats.mine > 0 ? 'is-mine' : ''}">需我处理 <strong>${stats.mine}</strong></span>`);
  if (stats.check > 0) pills.push(`<span class="summary-metric is-check">待确认 <strong>${stats.check}</strong></span>`);
  if (stats.focus > 0) pills.push(`<span class="summary-metric is-focus">重点 <strong>${stats.focus}</strong></span>`);
  return `<div class="summary-metrics" aria-label="汇总统计">${pills.join('')}</div>`;
}

export function renderSummaryBody(rawText, { variant = 'overview', emptyText = '' } = {}) {
  const parsed = parseSummary(rawText);
  if (parsed.mode === 'empty') {
    return emptyText ? `<p class="summary-empty">${esc(emptyText)}</p>` : '';
  }

  const isModal = variant === 'modal';
  const maxItems = isModal ? 4 : 3;
  const maxChars = isModal ? 120 : 95;
  const leadHtml = parsed.lead ? `<p class="summary-lead">${esc(parsed.lead)}</p>` : '';

  // Simple short single-sentence summary: render cleanly without list chrome.
  if (parsed.mode === 'single' && parsed.items.length === 1 && !parsed.items[0].label && Array.from(parsed.items[0].text).length <= maxChars) {
    return `${leadHtml}<p class="summary-plain">${esc(parsed.items[0].text)}</p>`;
  }

  if (parsed.mode === 'batches') {
    const { highlights, remaining } = selectHighlights(parsed.items, maxItems);
    const renderedHighlights = highlights.map(item => renderPointHtml(item, { maxChars, showBatch: true }));
    const anyClipped = renderedHighlights.some(r => r.clipped);
    const heading = isModal ? `<p class="summary-section-title">核心要点（从 ${parsed.batches.length} 批汇总中提炼）</p>` : '';
    const listHtml = `<ul class="summary-points">${renderedHighlights.map(r => r.html).join('')}</ul>`;
    if (!remaining.length && !anyClipped && parsed.batches.length < 3) {
      return `${leadHtml}${heading}${listHtml}`;
    }
    const batchesHtml = parsed.batches.map(batch => {
      const itemsHtml = batch.points.map(point => {
        const tag = point.label ? `<span class="summary-inline-tag ${point.kind === 'mine' ? 'is-mine' : point.kind === 'check' ? 'is-check' : 'is-other'}">${esc(point.label)}</span> ` : '';
        return `<li>${tag}${esc(point.text)}</li>`;
      }).join('');
      return `<section class="summary-batch"><h4 class="summary-batch-head">${esc(batch.label)}</h4><ul class="summary-batch-list">${itemsHtml}</ul></section>`;
    }).join('');
    const disclosureLabel = isModal ? `展开完整分批记录（共 ${parsed.batches.length} 批）` : `展开分批详情（共 ${parsed.batches.length} 批）`;
    return `${leadHtml}${heading}${listHtml}<details class="summary-more"><summary>${esc(disclosureLabel)}</summary><div class="summary-more-body">${batchesHtml}</div></details>`;
  }

  // Single-batch or reused report
  const { highlights, remaining } = parsed.mode === 'reused'
    ? { highlights: parsed.items.slice(0, maxItems), remaining: parsed.items.slice(maxItems) }
    : selectHighlights(parsed.items, maxItems);

  const renderedHighlights = highlights.map(item => renderPointHtml(item, { maxChars }));
  const anyClipped = renderedHighlights.some(r => r.clipped);
  const heading = isModal && (remaining.length > 0 || anyClipped || parsed.items.length > 1)
    ? `<p class="summary-section-title">${parsed.mode === 'reused' ? '已保存邮件摘要' : '核心要点'}</p>` : '';
  const listHtml = `<ul class="summary-points">${renderedHighlights.map(r => r.html).join('')}</ul>`;

  if (!remaining.length && !anyClipped) {
    return `${leadHtml}${heading}${listHtml}`;
  }

  const fullItemsHtml = (anyClipped ? parsed.items : remaining).map(item => renderPointHtml(item, { maxChars: 0 }).html).join('');
  const toggleText = anyClipped
    ? `展开完整汇总（共 ${parsed.items.length} 条）`
    : `展开其余 ${remaining.length} 条内容`;
  return `${leadHtml}${heading}${listHtml}<details class="summary-more"><summary>${esc(toggleText)}</summary><div class="summary-more-body"><ul class="summary-points">${fullItemsHtml}</ul></div></details>`;
}
