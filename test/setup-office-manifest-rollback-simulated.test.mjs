import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, writeFile, readFile, rm, symlink, unlink } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { rollbackOfficeManifestIfUnchanged } from '../setup.js';

test('清单回滚只处理仍为本次写入内容的普通文件', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'office-rollback-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const target = join(dir, 'manifest.xml');
  for (const before of [null, 'old']) {
    const item = { dir, target, before };
    await writeFile(target, 'installed');
    await rollbackOfficeManifestIfUnchanged(item, 'installed');
    if (before === null) await assert.rejects(readFile(target), { code: 'ENOENT' });
    else assert.equal(await readFile(target, 'utf8'), before);
    await writeFile(target, 'third-party');
    await assert.rejects(rollbackOfficeManifestIfUnchanged(item, 'installed'), /跳过回滚/);
    assert.equal(await readFile(target, 'utf8'), 'third-party');
    await unlink(target);
    await assert.rejects(rollbackOfficeManifestIfUnchanged(item, 'installed'), { code: 'ENOENT' });
  }
  if (process.platform !== 'win32') {
    const foreign = join(dir, 'foreign');
    await writeFile(foreign, 'installed');
    await symlink(foreign, target);
    await assert.rejects(rollbackOfficeManifestIfUnchanged({ dir, target, before: null }, 'installed'), /跳过回滚/);
    assert.equal(await readFile(foreign, 'utf8'), 'installed');
  }
});
