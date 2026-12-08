import { spawn } from 'node:child_process';
import { access, mkdir, readFile, rename, unlink, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { randomUUID } from 'node:crypto';

// Tokens travel through a private stdin/stdout pipe, never command arguments,
// environment variables or log files. DPAPI binds the ciphertext to this user.
export function windowsProtect(data, decrypt = false) {
  if (process.platform !== 'win32') return Promise.reject(new Error('Windows credential protection is unavailable.'));
  const method = decrypt ? 'Unprotect' : 'Protect';
  const script = `$ErrorActionPreference='Stop'; try { Add-Type -AssemblyName System.Security; $b=[Convert]::FromBase64String([Console]::In.ReadToEnd()); $e=[Text.Encoding]::UTF8.GetBytes('PriorityAssistant.MailSession.v1'); $r=[Security.Cryptography.ProtectedData]::${method}($b,$e,[Security.Cryptography.DataProtectionScope]::CurrentUser); [Console]::Out.Write([Convert]::ToBase64String($r)) } catch { [Console]::Error.Write('Credential protection failed.'); exit 1 }`;
  return new Promise((resolve, reject) => {
    const child = spawn(join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'),
      ['-NoProfile', '-NonInteractive', '-Command', script], { windowsHide: true, stdio: ['pipe', 'pipe', 'pipe'] });
    let output = '', settled = false;
    const finish = (error, value) => { if (settled) return; settled = true; clearTimeout(timer); error ? reject(error) : resolve(value); };
    const timer = setTimeout(() => { child.kill(); finish(new Error('Credential protection timed out.')); }, 15000);
    child.on('error', () => finish(new Error('Credential protection is unavailable.')));
    child.stdin.on('error', () => finish(new Error('Credential protection failed.')));
    child.stdout.on('data', chunk => { output += chunk; if (output.length > 1_000_000) { child.kill(); finish(new Error('Credential protection output is invalid.')); } });
    child.stderr.resume();
    child.on('close', code => {
      if (code !== 0 || !output || !/^[A-Za-z0-9+/=]+$/.test(output)) return finish(new Error('Credential protection failed.'));
      finish(null, Buffer.from(output, 'base64'));
    });
    child.stdin.end(Buffer.from(data).toString('base64'));
  });
}

export function createProtectedSessionStore(root, { protect = windowsProtect } = {}) {
  const directory = join(root, '.local'), path = join(directory, 'mail-session.dpapi');
  let pending = Promise.resolve();
  const serialize = operation => {
    const result = pending.then(operation);
    pending = result.catch(() => {});
    return result;
  };
  return {
    exists: () => serialize(async () => { try { await access(path); return true; } catch (error) { if (error.code === 'ENOENT') return false; throw error; } }),
    load: () => serialize(async () => {
      let encrypted;
      try { encrypted = await readFile(path); } catch (error) { if (error.code === 'ENOENT') return null; throw error; }
      if (encrypted.length > 1_000_000) throw new Error('Saved credential is invalid.');
      const plaintext = await protect(encrypted, true);
      try { return JSON.parse(plaintext.toString('utf8')); } finally { plaintext.fill(0); }
    }),
    save: value => {
      const plaintext = Buffer.from(JSON.stringify(value));
      return serialize(async () => {
        const temporary = `${path}.${randomUUID()}.tmp`;
        try {
          const encrypted = await protect(plaintext, false);
          await mkdir(directory, { recursive: true });
          await writeFile(temporary, encrypted, { mode: 0o600, flag: 'wx' });
          await rename(temporary, path);
        } finally { plaintext.fill(0); await unlink(temporary).catch(error => { if (error.code !== 'ENOENT') throw error; }); }
      });
    },
    clear: () => serialize(async () => { try { await unlink(path); } catch (error) { if (error.code !== 'ENOENT') throw error; } })
  };
}
