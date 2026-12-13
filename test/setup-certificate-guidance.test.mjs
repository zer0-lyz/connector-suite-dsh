import test from 'node:test';
import assert from 'node:assert/strict';
import { untrustedCertificateGuidance } from '../setup.js';

test('未信任证书提供 SHA-1 指纹与恢复步骤但不暴露私钥', () => {
  const output = untrustedCertificateGuidance('/tmp/root.cer', { rootThumbprint: '0123456789ABCDEF', generated: true, privateKey: 'SECRET' }).join('\n');
  assert.match(output, /SHA-1.*0123456789ABCDEF/);
  assert.match(output, /重新运行完整配置/);
  assert.match(output, /重启 DSH/);
  assert.doesNotMatch(output, /SECRET/);
  const mac = untrustedCertificateGuidance('/tmp/root.cer', {}, 'darwin').join('\n');
  assert.match(mac, /当前平台未提供独立根证书 SHA-1 指纹/);
  assert.match(mac, /钥匙串访问.*SHA-256/);
  assert.match(mac, /独立可信渠道/);
  assert.match(mac, /本身不能证明证书可信/);
  assert.doesNotMatch(mac, /未能获取，请勿盲目信任/);
  assert.match(untrustedCertificateGuidance('C:\\root.cer', {}, 'win32').join('\n'), /未能获取独立根证书 SHA-1 指纹，请勿盲目信任/);
});
