import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, relative, isAbsolute } from 'node:path';
import { installWpsAddin, resolveWpsPaths } from '../setup.js';

test('retained WPS entries remove deleted keys from namelist without losing loaded state', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'connector-wps-namelist-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  const dir = resolveWpsPaths(home).wpsJsaddons;
  const rel = relative(home, dir);
  assert.ok(rel && !rel.startsWith('..') && !isAbsolute(rel), 'fixture must remain inside temporary home');
  await mkdir(dir, { recursive: true });
  const base = 'http://127.0.0.1:40260';
  const data = {};
  for (const section of ['et', 'wps']) {
    const name = `connector_suite_dsh_${section}_binding_v1`;
    data[section] = {
      namelist: section === 'et' ? 'other;kept;old;duplicate' : 'other;old;duplicate',
      other: { name: 'unrelated', path: 'unchanged' },
      kept: { name, path: base, enable: true, isload: true, mode: 2, md5: 'loaded' },
      old: { name, path: 'http://127.0.0.1:11111' },
      duplicate: { name, path: base },
    };
  }
  const authPath = join(dir, 'authaddin.json');
  await writeFile(authPath, JSON.stringify(data));
  const result = await installWpsAddin({ home, wpsAddinUrl: base });
  assert.equal(result.ok, true);
  const updated = JSON.parse(await readFile(authPath, 'utf8'));
  for (const section of ['et', 'wps']) {
    assert.equal(updated[section].namelist, 'other;kept');
    assert.deepEqual(updated[section].kept, data[section].kept);
    assert.deepEqual(updated[section].other, data[section].other);
    assert.equal(Object.hasOwn(updated[section], 'old'), false);
    assert.equal(Object.hasOwn(updated[section], 'duplicate'), false);
  }
  const again = await installWpsAddin({ home, wpsAddinUrl: base });
  assert.equal(again.ok, true);
  assert.equal(again.authChanged, false);
});
