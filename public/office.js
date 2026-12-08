/** Read-only Office.js adapter; accepts a host object for deterministic testing. */
const BODY_LIMIT = 20_000;
const error = message => new Error(message);

export function accountIdentity(Office) {
  const email = Office?.context?.mailbox?.userProfile?.emailAddress;
  return typeof email === 'string' && email.trim() ? email.trim().toLowerCase() : null;
}

export function readCurrentMail(Office, { timeoutMs = 15_000 } = {}) {
  const reading = new Promise((resolve, reject) => {
    const mailbox = Office?.context?.mailbox, item = mailbox?.item;
    const messageType = Office?.MailboxEnums?.ItemType?.Message || 'message';
    if (!item || item.itemType !== messageType || typeof item.subject !== 'string' || typeof item.itemId !== 'string' || !item.itemId) {
      reject(error('请在 Outlook 阅读窗口中选择一封已保存的邮件。')); return;
    }
    if (typeof item.body?.getAsync !== 'function') { reject(error('当前 Outlook 环境不能读取这封邮件的正文。')); return; }
    const officeId = item.itemId, account = accountIdentity(Office);
    if (!account) { reject(error('无法识别当前 Outlook 邮箱账号，未读取邮件。')); return; }
    const created = item.dateTimeCreated == null ? NaN : new Date(item.dateTimeCreated).getTime();
    // MessageRead exposes creation time, not Graph's receivedDateTime. Never replace missing dates with now.
    const snapshot = {
      id: `office:${officeId}`, officeId, subject: item.subject,
      ...(item.internetMessageId ? { internetMessageId: item.internetMessageId } : {}),
      sender: typeof item.from?.displayName === 'string' ? item.from.displayName : String(item.from?.emailAddress || ''),
      senderAddress: typeof item.from?.emailAddress === 'string' ? item.from.emailAddress : '',
      receivedAt: Number.isFinite(created) ? new Date(created).toISOString() : null,
      receivedAtSource: Number.isFinite(created) ? 'office-created' : 'unknown'
    };
    try {
      item.body.getAsync(Office?.CoercionType?.Text || 'text', result => {
        try {
          if (Office?.context?.mailbox?.item?.itemId !== officeId || accountIdentity(Office) !== account) {
            reject(error('读取期间已切换邮件或邮箱，请重新读取当前邮件。')); return;
          }
          if (result?.status !== (Office?.AsyncResultStatus?.Succeeded || 'succeeded')) {
            reject(error(result?.error?.message || 'Outlook 未能读取正文，请稍后重试。')); return;
          }
          if (typeof result.value !== 'string') { reject(error('Outlook 返回了无法识别的邮件正文。')); return; }
          const characters = Array.from(result.value);
          resolve({ ...snapshot, body: characters.slice(0, BODY_LIMIT).join(''), bodyTruncated: characters.length > BODY_LIMIT });
        } catch (failure) { reject(failure); }
      });
    } catch (failure) { reject(error(failure?.message || 'Outlook 正文读取失败。')); }
  });
  let timeout;
  const deadline = new Promise((_, reject) => { timeout = setTimeout(() => reject(error('Outlook 读取超时，请重新选择邮件后重试。')), timeoutMs); });
  return Promise.race([reading, deadline]).finally(() => clearTimeout(timeout));
}

const officialHosts = new Set(['outlook.cloud.microsoft','outlook.office.com','outlook.office365.com','outlook.live.com']);

/** Canonicalize links to a *specific message*. Drop tracking, redirects and unrelated parameters. */
export function outlookMessageLink(value) {
  if (typeof value !== 'string' || value.length > 6500) return '';
  let url;
  try { url = new URL(value); } catch { return ''; }
  if (url.protocol !== 'https:' || !officialHosts.has(url.hostname) || url.username || url.password || url.port) return '';
  const validId = id => typeof id === 'string' && /^[A-Za-z0-9+/_=-]{12,2048}$/.test(id);
  const match = url.pathname.match(/^\/mail\/(?:\d+\/)?(?:(?:(?:inbox|sentitems|drafts|deleteditems|junkemail|archive|search|snoozed|folders\/[^/]+)\/)?id|deeplink\/read)\/([^/]+)\/?$/i);
  if (match) {
    try { if (validId(decodeURIComponent(match[1]))) return url.origin + url.pathname; } catch { /* Invalid escape. */ }
    return '';
  }
  if (/^\/(?:owa\/?|mail\/(?:\d+\/)?deeplink\/read\/?)$/i.test(url.pathname)) {
    const id = url.searchParams.get('ItemID') || url.searchParams.get('ItemId') || url.searchParams.get('itemid');
    if (validId(id)) {
      const link = new URL(url.pathname,url.origin);
      link.searchParams.set('ItemID',id);
      if (/^\/owa/i.test(url.pathname)) { link.searchParams.set('exvsurl','1'); link.searchParams.set('viewmodel','ReadMessageItem'); }
      return link.href;
    }
  }
  return '';
}

const normalized = text => String(text || '').normalize('NFKC').replace(/\s+/gu,' ').trim();
export function matchesOriginal(imported, original) {
  if (imported.internetMessageId && original.internetMessageId) return imported.internetMessageId === original.internetMessageId;
  if (!normalized(imported.subject) || normalized(imported.subject) !== normalized(original.subject)) return false;
  const addr = mail => normalized(mail.senderAddress).toLowerCase();
  const senderMatches = addr(imported) && addr(original) ? addr(imported) === addr(original)
    : normalized(imported.sender) && normalized(imported.sender) === normalized(original.sender);
  const elapsed = Math.abs(Date.parse(imported.receivedAt) - Date.parse(original.receivedAt));
  if (!senderMatches || !(elapsed < 60000)) return false;
  const a = normalized(imported.body), b = normalized(original.body);
  return a.length > 0 && (a === b || (Math.min(a.length,b.length) >= 100 && (a.startsWith(b) || b.startsWith(a))));
}

export function displayOutlookMessage(Office, id, { timeoutMs = 15000 } = {}) {
  const mailbox = Office?.context?.mailbox;
  const supportsAsync = Office?.context?.requirements?.isSetSupported?.('Mailbox','1.9');
  if (supportsAsync && typeof mailbox?.displayMessageFormAsync === 'function') {
    return new Promise((resolve,reject) => {
      const timer=setTimeout(()=>reject(new Error('Outlook 打开原邮件超时，请稍后重试。')),timeoutMs);
      try { mailbox.displayMessageFormAsync(id,result => {
        clearTimeout(timer);
        if (result?.status === (Office.AsyncResultStatus?.Succeeded || 'succeeded')) resolve();
        else reject(new Error('Outlook 未能打开这封邮件，原件可能已移动或删除。'));
      }); } catch(failure) { clearTimeout(timer);reject(failure); }
    });
  }
  if (typeof mailbox?.displayMessageForm !== 'function') throw new Error('当前环境无法按邮件标识打开原件。');
  mailbox.displayMessageForm(id);
}
