import test from 'node:test';
import assert from 'node:assert/strict';
import { writeOfficeRegistryValue, restoreOfficeRegistryValue } from '../setup.js';

// No PowerShell or registry access: this fake checks the actual script contract and
// models state transitions at the read/check boundary.
function fakeRegistry(initial) {
  let value = initial;
  return {
    get value() { return value; },
    set value(v) { value = v; },
    runner: async (lines) => {
      const s = lines.join('\n');
      assert.match(s, /GetValueKind\(\$name\)/);
      assert.match(s, /\[StringComparison\]::Ordinal/);
      const field = (name) => {
        const match = s.match(new RegExp(`\\$${name} = '((?:''|[^'])*)'`));
        assert.ok(match, name);
        return match[1].replace(/''/g, "'");
      };
      if (s.includes('$expectedExists =')) {
        assert.ok(s.indexOf('注册表在写入前已变化') < s.indexOf('New-ItemProperty'));
        const expected = s.includes('$expectedExists = $true') ? field('expected') : null;
        if (value !== expected) return { ok: false, conflict: true, reason: '注册表在写入前已变化，拒绝覆盖' };
        value = field('value');
        return { ok: true };
      }
      assert.ok(s.indexOf('跳过回滚') < s.indexOf('Remove-ItemProperty') || s.indexOf('跳过回滚') < s.indexOf('New-ItemProperty'));
      const previous = s.includes('$previousExists = $true') ? field('previous') : null;
      if (value === previous) return { ok: true, unchanged: true };
      if (value !== field('installed')) return { ok: false, conflict: true, reason: '注册表已被其他操作修改，跳过回滚' };
      value = previous;
      return { ok: true };
    },
  };
}

const key = 'HKCU:\\fake';
const installed = 'C:\\new.xml';
test('写前发现新增或替换，拒绝覆盖', async () => {
  for (const previous of [null, 'C:\\old.xml']) {
    const fake = fakeRegistry('C:\\other.xml');
    const result = await writeOfficeRegistryValue(key, installed, previous, fake.runner);
    assert.equal(result.conflict, true);
    assert.equal(fake.value, 'C:\\other.xml');
  }
});
test('仅本次值仍在时恢复原值或删除，外部修改和删除均保留', async () => {
  for (const previous of [null, 'C:\\old.xml']) {
    const fake = fakeRegistry(previous);
    assert.equal((await writeOfficeRegistryValue(key, installed, previous, fake.runner)).ok, true);
    assert.equal((await restoreOfficeRegistryValue(key, previous, installed, fake.runner)).ok, true);
    assert.equal(fake.value, previous);
    for (const changed of ['C:\\other.xml', ...(previous === null ? [] : [null])]) {
      fake.value = changed;
      assert.equal((await restoreOfficeRegistryValue(key, previous, installed, fake.runner)).ok, false);
      assert.equal(fake.value, changed);
    }
  }
});
test('执行器失败不伪装成功', async () => {
  const fail = async () => ({ invocationFailed: true, reason: 'unavailable' });
  assert.equal((await writeOfficeRegistryValue(key, installed, null, fail)).ok, false);
  assert.equal((await restoreOfficeRegistryValue(key, null, installed, fail)).ok, false);
});
