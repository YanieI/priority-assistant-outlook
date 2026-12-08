/** Local EML/MBOX reader. No DOM, network, external libraries or attachment execution. */
export const MAX_MAIL_FILE_BYTES = 50 * 1024 * 1024;
const BODY_CHARACTERS = 20_000;
const MAX_HEADERS = 256 * 1024;
const encoder = new TextEncoder();
const warn = (warnings, message) => { if (!warnings.includes(message)) warnings.push(message); };
const clean = value => String(value).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '');
function binary(bytes) {
  let value = '';
  for (let offset = 0; offset < bytes.length; offset += 8192) value += String.fromCharCode(...bytes.subarray(offset, offset + 8192));
  return value;
}
const bytesOf = value => Uint8Array.from(value, character => character.charCodeAt(0));
function inputBytes(value) {
  if (typeof value === 'string') return encoder.encode(value);
  if (value instanceof Uint8Array) return value;
  throw new Error('邮件内容必须是文字或 Uint8Array 字节。');
}
function headersOf(raw, strict = true) {
  if (raw.startsWith('\r\n') || raw.startsWith('\n')) { const bodyStart = raw.startsWith('\r\n') ? 2 : 1; return { headers: new Map(), body: raw.slice(bodyStart), bodyStart }; }
  const delimiter = /\r?\n\r?\n/.exec(raw);
  if (!delimiter || delimiter.index > MAX_HEADERS) throw new Error('邮件头缺少结束空行，或邮件头超过 256 KiB。');
  const headers = new Map(); let previous = null;
  const text = raw.slice(0, delimiter.index).replace(/\r\n/g, '\n');
  for (const line of text.split('\n')) {
    if (/^[ \t]/.test(line) && previous) { const values = headers.get(previous); values[values.length - 1] += ' ' + line.trim(); continue; }
    const match = /^([A-Za-z0-9!#$%&'*+.^_`|~-]+):[ \t]*(.*)$/.exec(line);
    if (!match) { if (strict) throw new Error('邮件头格式无效；请导出原始 EML 文件。'); return null; }
    previous = match[1].toLowerCase();
    if (!headers.has(previous)) headers.set(previous, []);
    headers.get(previous).push(match[2]);
  }
  return { headers, body: raw.slice(delimiter.index + delimiter[0].length), bodyStart: delimiter.index + delimiter[0].length };
}
const first = (headers, key) => headers.get(key)?.[0] || '';
function decodeBase64(value, warnings) {
  const text = value.replace(/[ \t\r\n]/g, '');
  if (!/^[A-Za-z0-9+/]*={0,2}$/.test(text) || text.length % 4 === 1 || /=[^=]/.test(text)) { warn(warnings, 'Base64 编码无效，相关内容未解码。'); return null; }
  try {
    if (text.length % 4) warn(warnings, 'Base64 缺少标准填充，已补全可确定的填充位。');
    return bytesOf(atob(text + '='.repeat((4 - text.length % 4) % 4)));
  } catch { warn(warnings, 'Base64 编码无效，相关内容未解码。'); return null; }
}
function decodeQuotedPrintable(value, warnings, header = false) {
  const source = header ? value.replace(/_/g, ' ') : value;
  const output = [];
  for (let index = 0; index < source.length; index++) {
    if (source[index] === '=') {
      if (!header && source[index + 1] === '\n') { index++; continue; }
      if (!header && source.slice(index + 1, index + 3) === '\r\n') { index += 2; continue; }
      if (/^[\da-f]{2}$/i.test(source.slice(index + 1, index + 3))) { output.push(parseInt(source.slice(index + 1, index + 3), 16)); index += 2; continue; }
      warn(warnings, 'Quoted-printable 中有无效转义，已保留原字符供核查。');
    }
    output.push(source.charCodeAt(index) & 255);
  }
  return new Uint8Array(output);
}
function decodeCharset(bytes, charset, warnings) {
  let label = (charset || 'utf-8').trim().toLowerCase();
  if (label === 'utf8') label = 'utf-8';
  if (['us-ascii', 'ascii'].includes(label) && bytes.some(value => value > 127)) {
    warn(warnings, '声明为 ASCII 的内容含非 ASCII 字节，仅尝试可验证的 UTF-8。'); label = 'utf-8';
  }
  let decoder;
  try { decoder = new TextDecoder(label, { fatal: true }); }
  catch { warn(warnings, `不支持字符集 ${clean(label).slice(0, 60)}，相关内容未解码。`); return null; }
  try { return decoder.decode(bytes); }
  catch { warn(warnings, `字符集 ${clean(label).slice(0, 60)} 的字节序列无效，相关内容未解码。`); return null; }
}
function rawHeaderText(value, warnings) {
  if (!/[\x80-\xff]/.test(value)) return value;
  const decoded = decodeCharset(bytesOf(value), 'utf-8', warnings);
  return decoded === null ? value : decoded;
}
function decodeHeader(value, warnings) {
  const pattern = /=\?([^?\s]+)\?([bq])\?([^?]*)\?=/gi;
  let result = '', last = 0, previousEncoded = false;
  for (const match of value.matchAll(pattern)) {
    const gap = value.slice(last, match.index);
    result += previousEncoded && /^\s*$/.test(gap) ? '' : rawHeaderText(gap, warnings);
    const bytes = match[2].toLowerCase() === 'b' ? decodeBase64(match[3], warnings) : decodeQuotedPrintable(match[3], warnings, true);
    result += bytes === null ? match[0] : decodeCharset(bytes, match[1], warnings) ?? match[0];
    last = match.index + match[0].length; previousEncoded = true;
  }
  result += rawHeaderText(value.slice(last), warnings);
  return clean(result).replace(/[\r\n]+/g, ' ').trim();
}
function contentType(value, defaultType = 'text/plain') {
  const type = value.split(';', 1)[0].trim().toLowerCase() || defaultType, parameters = {};
  for (const match of value.matchAll(/;\s*([a-z0-9*_-]+)\s*=\s*(?:"((?:\\.|[^"\\])*)"|([^;]*))/gi)) parameters[match[1].toLowerCase()] = (match[2] ?? match[3]).replace(/\\(.)/g, '$1').trim();
  return { type, parameters };
}
function transferBytes(body, encoding, warnings) {
  switch (encoding.trim().toLowerCase()) {
    case '': case '7bit': case '8bit': case 'binary': return bytesOf(body);
    case 'base64': return decodeBase64(body, warnings);
    case 'quoted-printable': return decodeQuotedPrintable(body, warnings);
    default: warn(warnings, `不支持正文传输编码 ${clean(encoding).slice(0, 60)}，相关正文未解码。`); return null;
  }
}
const entities = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', ensp: ' ', emsp: ' ', ndash: '–', mdash: '—', hellip: '…', copy: '©', reg: '®', trade: '™', bull: '•', middot: '·', times: '×', colon: ':', Tab: '\t', NewLine: '\n' };
function decodeEntities(text) {
  return text.replace(/&(#x[\da-f]+|#\d+|[a-z][a-z0-9]+);/gi, (whole, entity) => {
    if (entity[0] !== '#') return entities[entity] ?? whole;
    const value = entity[1].toLowerCase() === 'x' ? parseInt(entity.slice(2), 16) : Number(entity.slice(1));
    return value > 0 && value <= 0x10ffff && !(value >= 0xd800 && value <= 0xdfff) ? String.fromCodePoint(value) : '\uFFFD';
  });
}
/** Tokenize markup as data only: no browser document, resource fetch or script evaluation. */
function htmlText(html, warnings) {
  const hidden = new Set(['head', 'script', 'style', 'template', 'noscript', 'iframe', 'object', 'svg', 'math']);
  const blocks = new Set(['br', 'p', 'div', 'li', 'tr', 'td', 'th', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'hr', 'pre', 'blockquote', 'ul', 'ol', 'table', 'section']);
  const suppressed = []; let result = '', index = 0;
  while (index < html.length) {
    if (html.startsWith('<!--', index)) { const end = html.indexOf('-->', index + 4); index = end < 0 ? html.length : end + 3; continue; }
    if (html[index] !== '<') { const end = html.indexOf('<', index); const next = end < 0 ? html.length : end; if (!suppressed.length) result += html.slice(index, next); index = next; continue; }
    let end = index + 1, quote = '';
    for (; end < html.length; end++) { const character = html[end]; if (quote) { if (character === quote) quote = ''; } else if (character === '"' || character === "'") quote = character; else if (character === '>') break; }
    if (end === html.length) { warn(warnings, 'HTML 标记不完整，未解析剩余标记。'); break; }
    const tag = html.slice(index, end + 1), match = /^<(\/?)([a-z][a-z0-9:-]*)\b/i.exec(tag);
    if (!match) { if (!suppressed.length && !/^<!|^<\?/.test(tag)) result += tag; index = end + 1; continue; }
    const name = match[2].toLowerCase(), closing = Boolean(match[1]);
    if (hidden.has(name)) {
      if (!closing && !/\/\s*>$/.test(tag)) suppressed.push(name);
      else if (closing) { const position = suppressed.lastIndexOf(name); if (position >= 0) suppressed.splice(position); }
    } else if (!suppressed.length && blocks.has(name)) result += '\n';
    index = end + 1;
  }
  if (suppressed.length) warn(warnings, 'HTML 隐藏元素未完整闭合，相关内容未导入。');
  return clean(decodeEntities(result)).replace(/[ \t]+\n/g, '\n').replace(/\n[ \t]+/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
function multipartSections(body, boundary, warnings) {
  if (!boundary || boundary.length > 200 || /[\r\n]/.test(boundary)) { warn(warnings, 'MIME 分段边界缺失或无效，未猜测正文。'); return []; }
  const marker = '--' + boundary, sections = []; let start = null, position = 0, closed = false;
  while (position <= body.length) {
    const lineEnd = body.indexOf('\n', position), end = lineEnd < 0 ? body.length : lineEnd;
    const line = body.slice(position, end).replace(/\r$/, '').replace(/[ \t]+$/, '');
    if (line === marker || line === marker + '--') {
      if (start !== null) sections.push(body.slice(start, position).replace(/\r?\n$/, ''));
      if (line === marker + '--') { closed = true; break; }
      start = end + 1;
    }
    if (lineEnd < 0) break;
    position = end + 1;
  }
  if (!closed) { warn(warnings, 'MIME 分段未完整结束，请核对原文件。'); if (start !== null) sections.push(body.slice(start)); }
  return sections;
}
function readPart(headers, body, warnings, stats, depth = 0) {
  if (depth > 16 || ++stats.parts > 2000) { warn(warnings, 'MIME 嵌套或分段数量超过支持上限，剩余内容未导入。'); return null; }
  const content = contentType(first(headers, 'content-type'));
  const disposition = contentType(first(headers, 'content-disposition'), 'inline');
  if (disposition.type === 'attachment' || Object.keys(disposition.parameters).some(name => /^filename(?:\*|$)/.test(name)) || content.parameters.name) { stats.attachments++; return null; }
  if (content.type === 'multipart/encrypted') { warn(warnings, '邮件正文已加密，请先在原邮件客户端解密后再导出。'); return null; }
  if (content.type.startsWith('multipart/')) {
    const parts = multipartSections(body, content.parameters.boundary, warnings).map(section => {
      try { const part = headersOf(section); return readPart(part.headers, part.body, warnings, stats, depth + 1); }
      catch { warn(warnings, '有 MIME 分段的头部无效，该分段未导入。'); return null; }
    }).filter(Boolean);
    if (content.type === 'multipart/alternative') return parts.find(part => part.format === 'plain' && part.text.trim()) || parts.find(part => part.text.trim()) || parts[0] || null;
    return parts.length ? { format: parts.every(part => part.format === 'plain') ? 'plain' : 'mixed', text: parts.map(part => part.text).filter(Boolean).join('\n\n') } : null;
  }
  if (!['text/plain', 'text/html'].includes(content.type)) { stats.attachments++; return null; }
  const bytes = transferBytes(body, first(headers, 'content-transfer-encoding'), warnings);
  if (bytes === null) return null;
  if (!content.parameters.charset && bytes.some(value => value > 127)) warn(warnings, '正文未声明字符集，仅按可验证的 UTF-8 解码。');
  const decoded = decodeCharset(bytes, content.parameters.charset || 'utf-8', warnings);
  if (decoded === null) return null;
  return { format: content.type === 'text/plain' ? 'plain' : 'html', text: content.type === 'text/html' ? htmlText(decoded, warnings) : clean(decoded).replace(/\r\n?/g, '\n').trim() };
}
function senderFrom(headers, warnings) {
  const values = headers.get('from') || headers.get('sender') || [];
  if (!values.length) { warn(warnings, '缺少发件人邮件头，未补造发件人。'); return { sender: '', senderAddress: '' }; }
  const raw = values.join(', '), angles = [...raw.matchAll(/<([^<>\r\n]+)>/g)];
  const bare = [...raw.matchAll(/[^\s<>(),;:"]+@[^\s<>(),;:"]+/g)];
  const address = angles.length === 1 ? angles[0][1].trim() : angles.length === 0 && bare.length === 1 ? bare[0][0] : '';
  if (!address || !/^[^\s<>@]+@[^\s<>@]+$/.test(address) || values.length !== 1) { warn(warnings, '发件人地址无法唯一确认，保留原邮件头供核查。'); return { sender: decodeHeader(raw, warnings), senderAddress: '' }; }
  let display = angles.length ? raw.slice(0, angles[0].index).trim() : raw.replace(address, '').trim().replace(/^\((.*)\)$/, '$1');
  if (display.startsWith('"') && display.endsWith('"')) display = display.slice(1, -1).replace(/\\(.)/g, '$1');
  return { sender: decodeHeader(display, warnings) || address, senderAddress: address };
}
function headerDate(headers, warnings) {
  const dates = headers.get('date');
  if (!dates || dates.length !== 1) { warn(warnings, '日期邮件头缺失或重复，日期保留未知。'); return null; }
  const value = dates[0].replace(/\([^)]*\)/g, '').trim();
  const match = /^(?:(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun),?\s+)?(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+(\d{4})\s+(\d{2}):(\d{2})(?::(\d{2}))?\s+([+-]\d{4}|UT|UTC|GMT|Z)$/i.exec(value);
  if (!match) { warn(warnings, '日期邮件头无法可靠解析（需明确年份与时区），日期保留未知。'); return null; }
  const day = Number(match[1]), month = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].indexOf(match[2].toLowerCase()), year = Number(match[3]);
  const hour = Number(match[4]), minute = Number(match[5]), second = Number(match[6] || 0), zone = match[7];
  const zoneHour = /^[+-]/.test(zone) ? Number(zone.slice(1, 3)) : 0, zoneMinute = /^[+-]/.test(zone) ? Number(zone.slice(3)) : 0;
  const calendar = new Date(Date.UTC(year, month, day));
  if (year < 1000 || calendar.getUTCFullYear() !== year || calendar.getUTCMonth() !== month || calendar.getUTCDate() !== day || hour > 23 || minute > 59 || second > 59 || zoneHour > 23 || zoneMinute > 59) { warn(warnings, '日期邮件头含无效日期或时刻，日期保留未知。'); return null; }
  const offset = (zoneHour * 60 + zoneMinute) * (zone[0] === '-' ? -1 : 1);
  return new Date(Date.UTC(year, month, day, hour, minute, second) - offset * 60_000).toISOString();
}

export async function parseEml(input, filename = 'message.eml') {
  const bytes = inputBytes(input);
  if (!bytes.length) throw new Error('邮件文件为空。');
  if (bytes.length > MAX_MAIL_FILE_BYTES) throw new Error('单个邮件文件不能超过 50 MiB，请分卷导出。');
  const raw = binary(bytes).replace(/^\xef\xbb\xbf/, ''), warnings = [];
  const parsed = headersOf(raw);
  if (!['from', 'sender', 'to', 'date', 'subject', 'message-id'].some(name => parsed.headers.has(name))) throw new Error('未发现有效邮件头；此文件不是可识别的 EML 邮件。');
  const subject = decodeHeader(first(parsed.headers, 'subject'), warnings), sender = senderFrom(parsed.headers, warnings), receivedAt = headerDate(parsed.headers, warnings);
  const stats = { parts: 0, attachments: 0 }, part = readPart(parsed.headers, parsed.body, warnings, stats);
  if (stats.attachments) warn(warnings, `${stats.attachments} 个附件或非正文部分未导入。`);
  const characters = Array.from(part?.text || '');
  if (!characters.length) warn(warnings, '没有可可靠提取的文字正文，请在原邮件客户端核查。');
  const bodyTruncated = characters.length > BODY_CHARACTERS;
  if (bodyTruncated) warn(warnings, '正文超过 20,000 字符，仅导入前 20,000 字符。');
  const canonical = raw.replace(/\r\n?/g, '\n').replace(/\n*$/, '\n');
  if (!globalThis.crypto?.subtle) throw new Error('当前环境不支持本地安全摘要，请通过 HTTPS 或 localhost 打开助手后导入。');
  const digest = await globalThis.crypto.subtle.digest('SHA-256', bytesOf(canonical));
  const id = 'import:' + [...new Uint8Array(digest)].map(value => value.toString(16).padStart(2, '0')).join('');
  const internetMessageId = first(parsed.headers,'message-id').trim();
  return { id, subject, ...sender, receivedAt, receivedAtSource: 'import-header', body: characters.slice(0, BODY_CHARACTERS).join(''), bodyTruncated, source: 'import', importFilename: String(filename), warnings,
    ...(parsed.headers.get('message-id')?.length === 1 && /^<[^<>\s@]+@[^<>\s@]+>$/.test(internetMessageId) && internetMessageId.length <= 998 ? { internetMessageId } : {}) };
}

const envelope = /^From \S+\s+(?:(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)\s+)?(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{1,2}\s+\d{2}:\d{2}(?::\d{2})?\s+(?:(?:[A-Z]{1,5}|[+-]\d{4})\s+)?\d{4}(?:\s+remote from \S+)?\s*$/;
function mboxMessages(raw, warnings) {
  const starts = []; let position = 0;
  while (position < raw.length) {
    const lineEnd = raw.indexOf('\n', position), end = lineEnd < 0 ? raw.length : lineEnd;
    const line = raw.slice(position, end).replace(/\r$/, '');
    if (envelope.test(line)) {
      try {
        const parsed = headersOf(raw.slice(end + 1, end + 1 + MAX_HEADERS + 4), false);
        const known = parsed && ['from', 'sender', 'to', 'date', 'subject', 'message-id'].filter(name => parsed.headers.has(name));
        if (known?.length >= 2) starts.push({ envelope: position, message: end + 1, body: end + 1 + parsed.bodyStart, headers: parsed.headers });
        else warn(warnings, '有类似 From 信封的正文行，但后面没有完整邮件头，未将其拆分。');
      } catch { warn(warnings, '有类似 From 信封的行无法确认邮件头，未将其拆分。'); }
    }
    if (lineEnd < 0) break;
    position = end + 1;
  }
  if (!starts.length) throw new Error('未找到可靠的 MBOX 信封边界；请导出标准 MBOX 或单独的 EML 文件。');
  if (raw.slice(0, starts[0].envelope).trim()) warn(warnings, '首封 MBOX 邮件之前的非邮件内容未导入。');
  const messages = [];
  for (let index = 0; index < starts.length; index++) {
    const entry = starts[index], lengthHeader = first(entry.headers, 'content-length');
    let end = starts[index + 1]?.envelope ?? raw.length;
    if (lengthHeader) {
      if (entry.headers.get('content-length').length !== 1) throw new Error('MBOX Content-Length 重复，无法可靠确认邮件边界。');
      if (!/^\d+$/.test(lengthHeader) || Number(lengthHeader) > raw.length - entry.body) throw new Error('MBOX Content-Length 边界无效，请从原客户端重新导出。');
      end = entry.body + Number(lengthHeader);
      while (starts[index + 1] && starts[index + 1].envelope < end) index++;
      const next = starts[index + 1]?.envelope ?? raw.length;
      if (raw.slice(end, next).trim()) throw new Error('MBOX Content-Length 与信封边界不一致，未猜测邮件分隔。');
    }
    const message = raw.slice(entry.message, end);
    const parsed = headersOf(message);
    // mboxrd removes one quoting level, including >>From → >From.
    messages.push(message.slice(0, parsed.bodyStart) + parsed.body.replace(/(^|\n)>(>*From )/g, '$1$2'));
  }
  return messages;
}

export async function parseMailFile(file, { onProgress } = {}) {
  const filename = typeof file?.name === 'string' ? file.name : 'message.eml';
  if (Number(file?.size) > MAX_MAIL_FILE_BYTES) throw new Error(`${filename} 超过单文件 50 MiB 上限，请分卷导出。`);
  if (typeof file?.arrayBuffer !== 'function') throw new Error('无法读取所选文件，请重新选择本地 EML 或 MBOX 文件。');
  const bytes = new Uint8Array(await file.arrayBuffer());
  if (!bytes.length) throw new Error(`${filename} 是空文件。`);
  if (bytes.length > MAX_MAIL_FILE_BYTES) throw new Error(`${filename} 超过单文件 50 MiB 上限，请分卷导出。`);
  const warnings = [], emails = [], seen = new Set();
  const raw = binary(bytes), firstLine = raw.slice(0, raw.indexOf('\n') < 0 ? raw.length : raw.indexOf('\n')).replace(/\r$/, '');
  const isMbox = /\.mbox$/i.test(filename) || envelope.test(firstLine);
  const messages = isMbox ? mboxMessages(raw, warnings) : [null];
  onProgress?.({ processed: 0, total: messages.length, filename });
  for (let index = 0; index < messages.length; index++) {
    try {
      const email = await parseEml(isMbox ? bytesOf(messages[index]) : bytes, filename);
      if (seen.has(email.id)) warn(warnings, '归档中重复的同一封邮件已合并。');
      else { seen.add(email.id); emails.push(email); }
      for (const message of email.warnings) warn(warnings, messages.length > 1 ? `第 ${index + 1} 封：${message}` : message);
    } catch (error) {
      if (!isMbox) throw error;
      warn(warnings, `第 ${index + 1} 封未导入：${error.message}`);
    }
    onProgress?.({ processed: index + 1, total: messages.length, filename });
  }
  if (!emails.length) throw new Error('文件中没有可导入的有效邮件。' + (warnings[0] ? ' ' + warnings[0] : ''));
  return { emails, warnings };
}
