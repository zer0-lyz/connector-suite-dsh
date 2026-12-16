// 0.2.6 起非商业许可定稿：条款生效文本、历史 MIT 保留、README 披露与版本号一致。
// 版本断言跟着 package.json 走（当前 0.2.8）；许可条款的生效版本仍是 v0.2.6，不要跟着改。
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';

const read = (p) => readFile(new URL(`../${p}`, import.meta.url), 'utf8');

test('LICENSE 是已定稿的非商业条款（不是候选稿），保留历史 MIT 声明', async () => {
  const [license, legacy, pkgText, readme] = await Promise.all([
    read('LICENSE'), read('LICENSE-MIT-LEGACY'), read('package.json'), read('README.md'),
  ]);
  const pkg = JSON.parse(pkgText);
  // 正式条款：不得残留候选稿/未生效标记。
  assert.doesNotMatch(license, /候选稿|尚未正式发布|不应作为已经正式生效/);
  // 个人非商业免费 + 三类商业授权用途。
  assert.match(license, /个人非商业许可/);
  assert.match(license, /企业或其他组织的内部使用/);
  assert.match(license, /为客户提供服务时使用/);
  assert.match(license, /商业分发/);
  assert.match(license, /事先获得许可方明确的书面商业授权/);
  // 历史 MIT 权利不被回溯撤销。
  assert.match(license, /不撤销、替换或限制任何人先前依据 MIT/);
  assert.match(license, /LICENSE-MIT-LEGACY/);
  assert.match(legacy, /MIT License/);
  assert.match(legacy, /Copyright \(c\) 2026 zer0y/);
  // 打包清单与元数据。
  assert.ok(pkg.files.includes('LICENSE-MIT-LEGACY'));
  assert.equal(pkg.license, 'SEE LICENSE IN LICENSE');
  assert.equal(pkg.version, '0.2.8');
  // README 必须清楚披露许可（市场要求：安装前可见）。
  assert.match(readme, /个人非商业免费/);
  assert.match(readme, /商业授权/);
});
