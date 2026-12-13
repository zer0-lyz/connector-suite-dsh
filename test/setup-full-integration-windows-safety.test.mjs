// Read-only safety guard: this test never accesses a certificate store.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';

test('Windows real-certificate integration remains explicitly disabled without ownership tracking', async () => {
  const source = await readFile(new URL('./setup-full-integration-windows.test.mjs', import.meta.url), 'utf8');
  assert.match(source, /skip:\s*['"]安全阻碍：runSetup 未返回精确创建的证书及存储清单/);
  assert.doesNotMatch(source, /listThumbprints|beforeThumbprints|pruneScript/);
  assert.doesNotMatch(source, /SystemCertificates\\\\Root\\\\Certificates|\.Remove\s*\(\s*\$certificate\s*\)/i);
});
