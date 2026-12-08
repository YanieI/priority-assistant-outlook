import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';

// Dependency-free consistency checks. This is not Microsoft's XSD/store validator.
const root = new URL('../', import.meta.url);
const xml = await readFile(new URL('manifest.xml', root), 'utf8');
assert.match(xml, /xsi:type="MailApp"/);
assert.match(xml, /<Id>[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}<\/Id>/i);
assert.match(xml, /<Permissions>ReadItem<\/Permissions>/);
assert.match(xml, /<Rule xsi:type="ItemIs" ItemType="Message" FormType="Read"\s*\/>/);
assert.match(xml, /VersionOverridesV1_0/);
assert.match(xml, /VersionOverridesV1_1/);
assert.match(xml, /<SupportsPinning>true<\/SupportsPinning>/);
assert.equal((xml.match(/<VersionOverrides\b/g) || []).length, 2);
assert.equal((xml.match(/<\/VersionOverrides>/g) || []).length, 2);
const resources = [...xml.matchAll(/<Resources>([\s\S]*?)<\/Resources>/g)].map(m => m[1]);
assert.equal(resources.length, 2, 'Each override needs its own resources');
for (const section of resources) {
  const ids = [...section.matchAll(/\bid="([^"]+)"/g)].map(m => m[1]);
  assert.equal(ids.length, new Set(ids).size, 'Duplicate resource ID in an override');
  for (const [, id] of xml.matchAll(/\bresid="([^"]+)"/g)) assert(ids.includes(id), `Missing ${id}`);
}
for (const [, value] of xml.matchAll(/DefaultValue="(https?:[^"]+)"/g)) {
  const url = new URL(value.replaceAll('&amp;', '&'));
  assert.equal(url.protocol, 'https:', 'Outlook resources must use HTTPS');
  assert.equal(url.origin, 'https://127.0.0.1:3210');
  const local = url.pathname === '/' ? 'index.html' : url.pathname.slice(1);
  const bytes = await readFile(new URL(`public/${local}`, root));
  if (local.endsWith('.png')) {
    assert.equal(bytes.subarray(0, 8).toString('hex'), '89504e470d0a1a0a');
    const expected = Number(local.match(/icon-(\d+)\.png$/)[1]);
    assert.equal(bytes.readUInt32BE(16), expected);
    assert.equal(bytes.readUInt32BE(20), expected);
  }
}
console.log(`Manifest resource checks passed: ${fileURLToPath(new URL('manifest.xml', root))}`);
console.log('Includes ReadItem, read-message activation, version fallbacks, pinning and existing icon resources.');
console.log('Still required: Microsoft schema validation and real Outlook sideload/client verification.');
