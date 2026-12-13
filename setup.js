// 一键配置：把原来安装器里的三步（证书、Office 加载项清单、WPS 加载项注册）搬进插件。
// 设计原则：
//   1. 幂等。重复执行不产生副作用，已是目标状态就报告"无需改动"。
//   2. 校验目标并备份需要覆盖的内容；跨步骤或跨进程失败可能留下部分结果，必须如实报告。
//   3. 只写本机用户目录并尝试登录钥匙串信任；如需额外授权则提示用户。
//   4. Office 目标固定绑定本插件的本机 HTTPS 地址，WPS 目标须由调用入口验证。
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';
import { createHash } from 'node:crypto';
import { homedir } from 'node:os';
import { join, basename, dirname, resolve, isAbsolute } from 'node:path';
import { existsSync, realpathSync } from 'node:fs';
import { mkdir, readFile, writeFile, copyFile, readdir, rename, mkdtemp, unlink, chmod, rm, lstat } from 'node:fs/promises';

const run = promisify(execFile);

// 插件自己提供加载项页面和接口，所以这两个默认地址必须是插件自己的固定端口，
// 不能是原版后台的（40116 / 3891）。WPS 加载项是普通 http 页面，不需要 https。
const DEFAULT_OFFICE_BASE_URL = 'https://localhost:40261';
const DEFAULT_WPS_ADDIN_URL = 'http://127.0.0.1:40260';

// 清单里可能残留的历史服务地址。随插件分发的那份清单已经是插件端口，
// 但用户机器上旧版本写进去的清单、以及测试用的样例清单仍是原版地址，
// 所以写入前对每个已知地址都改一遍，而不是只认一个。
const LEGACY_OFFICE_BASE_URLS = [
  'https://localhost:40116',
  'http://127.0.0.1:40115',
];

/**
 * 按主目录算出所有目标位置。
 * 主目录可以覆盖（测试时指向临时目录），这样真实写入逻辑也能离线验证。
 */
function resolveWpsPaths(home) {
  home ||= homedir();
  return {
    home,
    wpsJsaddons: join(home, 'Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons'),
    wpsBackupRoot: join(home, 'Library/Application Support/Connector Suite/backups/wps-jsaddons'),
  };
}

export function resolvePaths(home) {
  const explicitHome = home !== undefined;
  home ||= homedir();
  const override = !explicitHome && process.env.CONNECTOR_SUITE_DSH_CERT_DIR;
  if (override && !isAbsolute(override)) throw new Error('CONNECTOR_SUITE_DSH_CERT_DIR 必须为绝对路径');
  const certDir = override ? resolve(override) : join(home, '.local/share/connector-suite-dsh/certs');
  const legacy = resolve(home, '.local/share/office-connector');
  let ancestor = certDir;
  while (!existsSync(ancestor) && dirname(ancestor) !== ancestor) ancestor = dirname(ancestor);
  const canonical = resolve(realpathSync(ancestor), certDir.slice(ancestor.length).replace(/^\/+/, ''));
  let legacyAncestor = legacy;
  while (!existsSync(legacyAncestor) && dirname(legacyAncestor) !== legacyAncestor) legacyAncestor = dirname(legacyAncestor);
  const canonicalLegacy = resolve(realpathSync(legacyAncestor), legacy.slice(legacyAncestor.length).replace(/^\/+/, ''));
  if (canonical === canonicalLegacy || canonical.startsWith(`${canonicalLegacy}/`)) throw new Error('拒绝使用旧版 Office Connector 证书目录');
  const dedicatedPath = join(home, '.local/share/connector-suite-dsh');
  let dedicatedAncestor = dedicatedPath;
  while (!existsSync(dedicatedAncestor) && dirname(dedicatedAncestor) !== dedicatedAncestor) dedicatedAncestor = dirname(dedicatedAncestor);
  const dedicatedRoot = resolve(realpathSync(dedicatedAncestor), dedicatedPath.slice(dedicatedAncestor.length).replace(/^\/+/, ''));
  if (canonical !== join(dedicatedRoot, 'certs')) throw new Error('证书目录必须为本插件专属 certs 目录，不得指向其他路径');
  return {
    home,
    certDir,
    certBackupRoot: join(home, 'Library/Application Support/Connector Suite/backups/office-certs'),
    officeWef: [
      join(home, 'Library/Containers/com.microsoft.Excel/Data/Documents/wef'),
      join(home, 'Library/Containers/com.microsoft.Word/Data/Documents/wef'),
    ],
    wpsJsaddons: join(home, 'Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons'),
    wpsBackupRoot: join(home, 'Library/Application Support/Connector Suite/backups/wps-jsaddons'),
  };
}

const OFFICE_ID = 'd3b27f09-502e-4677-a0e9-906c2b135de5';
const OFFICE_FILE = 'connector-suite-dsh.xml';

const stamp = () => new Date().toISOString().replace(/[:.]/g, '-');
const shortStamp = () => new Date().toISOString().replace(/[-:T]/g, '').slice(0, 12);

/** 执行外部命令，失败不抛，返回 { ok, stdout, stderr, code }。 */
async function tryRun(cmd, args, opts = {}) {
  try {
    const { stdout, stderr } = await run(cmd, args, { encoding: 'utf8', ...opts });
    return { ok: true, stdout: stdout ?? '', stderr: stderr ?? '', code: 0 };
  } catch (error) {
    return { ok: false, stdout: error.stdout ?? '', stderr: error.stderr ?? String(error?.message || error), code: error.code ?? 1 };
  }
}

async function backupFile(path, backupDir) {
  if (!existsSync(path)) return false;
  await mkdir(backupDir, { recursive: true });
  const target = join(backupDir, basename(path));
  if (existsSync(target)) return false;
  await copyFile(path, target);
  return true;
}

// ───────────────────────── 第 1 步：证书 ─────────────────────────

const CERT_FILES = ['localhost-key.pem', 'localhost.pem', 'office-connector-rootCA-key.pem', 'office-connector-rootCA.pem'];

/** 检查证书是否齐全、私钥与证书是否配对、证书链是否有效、是否快过期。 */
async function inspectCert(home, certDir) {
  const dir = certDir || resolvePaths(home).certDir;
  const key = join(dir, 'localhost-key.pem');
  const cert = join(dir, 'localhost.pem');
  const caKey = join(dir, 'office-connector-rootCA-key.pem');
  const caCert = join(dir, 'office-connector-rootCA.pem');

  if (!CERT_FILES.every((f) => existsSync(join(dir, f)))) return { state: 'missing' };

  const pubOfKey = await tryRun('openssl', ['pkey', '-in', key, '-pubout']);
  const pubOfCert = await tryRun('openssl', ['x509', '-in', cert, '-pubkey', '-noout']);
  if (!pubOfKey.ok || !pubOfCert.ok) return { state: 'invalid', reason: '无法读取证书或私钥' };

  const keyHash = createHash('sha256').update(pubOfKey.stdout).digest('hex');
  const certHash = createHash('sha256').update(pubOfCert.stdout).digest('hex');
  if (keyHash !== certHash) return { state: 'invalid', reason: 'localhost 私钥与证书不配对' };

  const caPubKey = await tryRun('openssl', ['pkey', '-in', caKey, '-pubout']);
  const caPubCert = await tryRun('openssl', ['x509', '-in', caCert, '-pubkey', '-noout']);
  if (!caPubKey.ok || !caPubCert.ok) return { state: 'invalid', reason: '无法读取根证书' };
  if (createHash('sha256').update(caPubKey.stdout).digest('hex') !== createHash('sha256').update(caPubCert.stdout).digest('hex')) {
    return { state: 'invalid', reason: '根证书私钥与证书不配对' };
  }

  const chain = await tryRun('openssl', ['verify', '-CAfile', caCert, cert]);
  if (!chain.ok) return { state: 'invalid', reason: '证书链校验失败' };

  // 86400 秒内过期视为不可用
  for (const [label, file] of [['根证书', caCert], ['localhost 证书', cert]]) {
    const fresh = await tryRun('openssl', ['x509', '-checkend', '86400', '-noout', '-in', file]);
    if (!fresh.ok) return { state: 'invalid', reason: `${label}已过期或 24 小时内过期` };
  }

  const trusted = await tryRun('security', ['verify-cert', '-c', cert, '-p', 'ssl', '-s', 'localhost']);
  return { state: trusted.ok ? 'ready' : 'untrusted', reason: trusted.ok ? null : '系统尚未信任该证书' };
}

const OWNED_CERT_ENTRIES = new Set([...CERT_FILES, 'localhost.csr', 'localhost-openssl.cnf', 'localhost-v3.ext', 'office-connector-rootCA.srl']);

/** 检查目标证书目录是否为非符号链接目录，且仅含本插件自有普通文件。 */
async function verifyOwnedCertDir(dir) {
  let st;
  try { st = await lstat(dir); } catch (e) { if (e?.code === 'ENOENT') return { exists: false, ok: true }; throw e; }
  if (st.isSymbolicLink() || !st.isDirectory()) return { exists: true, ok: false, reason: '证书目录为符号链接或非目录，拒绝替换' };
  const entries = await readdir(dir, { withFileTypes: true });
  for (const entry of entries) {
    if (!OWNED_CERT_ENTRIES.has(entry.name) || entry.isSymbolicLink() || !entry.isFile()) {
      return { exists: true, ok: false, reason: '证书目录包含非本插件文件，拒绝替换目录' };
    }
  }
  return { exists: true, ok: true };
}

/** 生成根证书和 localhost 证书。已有且有效时跳过。 */
async function ensureCertMaterial(home) {
  const paths = resolvePaths(home);
  const dir = paths.certDir;
  const before = await inspectCert(home);
  if (before.state === 'ready' || before.state === 'untrusted') return { generated: false, state: before.state };
  const preCheck = await verifyOwnedCertDir(dir);
  if (!preCheck.ok) return { generated: false, state: 'error', reason: preCheck.reason };
  await mkdir(dirname(dir), { recursive: true, mode: 0o700 });
  const stage = await mkdtemp(join(dirname(dir), '.connector-suite-cert-'));
  await chmod(stage, 0o700);
  try {
  const key = join(stage, 'localhost-key.pem');
  const cert = join(stage, 'localhost.pem');
  const caKey = join(stage, 'office-connector-rootCA-key.pem');
  const caCert = join(stage, 'office-connector-rootCA.pem');
  const csr = join(stage, 'localhost.csr');
  const conf = join(stage, 'localhost-openssl.cnf');
  const ext = join(stage, 'localhost-v3.ext');

  await writeFile(conf, `[req]\ndefault_bits = 2048\nprompt = no\ndefault_md = sha256\ndistinguished_name = dn\n\n[dn]\nCN = localhost\n`);
  await writeFile(ext, `[v3_req]\nsubjectAltName = @alt_names\nkeyUsage = digitalSignature, keyEncipherment\nextendedKeyUsage = serverAuth\nbasicConstraints = CA:FALSE\n\n[alt_names]\nDNS.1 = localhost\nIP.1 = 127.0.0.1\nIP.2 = ::1\n`);

  const steps = [
    ['openssl', ['req', '-x509', '-nodes', '-days', '3650', '-newkey', 'rsa:2048', '-keyout', caKey, '-out', caCert, '-subj', '/CN=Connector Suite Office Local Root CA']],
    ['openssl', ['genrsa', '-out', key, '2048']],
    ['openssl', ['req', '-new', '-key', key, '-out', csr, '-config', conf]],
    ['openssl', ['x509', '-req', '-days', '825', '-in', csr, '-CA', caCert, '-CAkey', caKey, '-CAcreateserial', '-out', cert, '-extfile', ext, '-extensions', 'v3_req']],
  ];
  for (const [cmd, args] of steps) {
    const r = await tryRun(cmd, args);
    if (!r.ok) return { generated: false, state: 'error', reason: `${cmd} 失败：${r.stderr.trim().slice(0, 200)}` };
  }

  await chmod(caKey, 0o600); await chmod(key, 0o600);
  await chmod(caCert, 0o644); await chmod(cert, 0o644);

  const after = await inspectCert(home, stage);
  if (after.state === 'invalid' || after.state === 'missing') return { generated: true, state: 'error', reason: `生成后校验未通过：${after.reason || '材料缺失'}` };
  // 再次核验目标目录状态，缩短 TOCTOU 窗口并在移入隔离备份目录后二次校验。
  const reCheck = await verifyOwnedCertDir(dir);
  if (!reCheck.ok) return { generated: false, state: 'error', reason: reCheck.reason };
  let backupDir = null;
  if (reCheck.exists) {
    await mkdir(paths.certBackupRoot, { recursive: true, mode: 0o700 });
    const backupHolder = await mkdtemp(join(paths.certBackupRoot, 'previous-'));
    await chmod(backupHolder, 0o700);
    backupDir = join(backupHolder, 'certs');
    await rename(dir, backupDir);
    const postMoveCheck = await verifyOwnedCertDir(backupDir);
    if (!postMoveCheck.ok) {
      await rename(backupDir, dir);
      await rm(backupHolder, { recursive: true, force: true });
      return { generated: false, state: 'error', reason: postMoveCheck.reason };
    }
  }
  try { await rename(stage, dir); }
  catch (error) { if (backupDir && !existsSync(dir)) await rename(backupDir, dir); throw error; }
  return { generated: true, state: after.state, backupDir };
  } finally { await rm(stage, { recursive: true, force: true }); }
}

/** 尝试在登录钥匙串里信任根证书。不代劳需要管理员密码的动作。 */
async function trustCert(home) {
  const paths = resolvePaths(home);
  const caCert = join(paths.certDir, 'office-connector-rootCA.pem');
  const loginKeychain = join(paths.home, 'Library/Keychains/login.keychain-db');
  const r = await tryRun('security', ['add-trusted-cert', '-d', '-r', 'trustRoot', '-k', loginKeychain, caCert]);
  const verify = await tryRun('security', ['verify-cert', '-c', join(paths.certDir, 'localhost.pem'), '-p', 'ssl', '-s', 'localhost']);
  if (verify.ok) return { ok: true, method: 'login-keychain' };
  return {
    ok: false,
    method: null,
    reason: r.ok ? '登录钥匙串信任不足' : `登录钥匙串写入失败：${r.stderr.trim().slice(0, 200)}`,
    needsAdmin: true,
  };
}

// ───────────────────────── 第 2 步：Office 加载项清单 ─────────────────────────

const ADDIN_ID_RE = /<Id>\s*([^<]+)\s*<\/Id>/i;

/** 把清单里的服务地址换成目标地址。清单只改地址，其余原样保留。 */
export function rewriteManifestBase(text, fromBase, toBase) {
  if (fromBase === toBase) return text;
  const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return text.replace(new RegExp(esc(fromBase), 'g'), toBase);
}

/**
 * 把清单里的服务地址统一换成目标地址。
 * 逐个改写会在改写链上串味（40116 → 40261 → 40260），所以合成一个正则一次替换完。
 */
function applyManifestBase(text, toBase) {
  const bases = [...new Set([DEFAULT_OFFICE_BASE_URL, ...LEGACY_OFFICE_BASE_URLS])]
    .filter((base) => base && base !== toBase);
  if (!bases.length) return text;
  const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // 长的排前面，避免短地址先吃掉长地址的前缀。
  const pattern = bases.sort((a, b) => b.length - a.length).map(esc).join('|');
  return text.replace(new RegExp(pattern, 'g'), toBase);
}

export async function installOfficeManifest({ manifestText, officeBaseUrl = DEFAULT_OFFICE_BASE_URL, home, dryRun = false }) {
  const p = resolvePaths(home);
  let u; try { u = new URL(officeBaseUrl); } catch { u = null; }
  if (!u || u.protocol !== 'https:' || u.hostname !== 'localhost' || Number(u.port || 443) !== 40261 || u.username || u.password || u.pathname !== '/' || u.search || u.hash) return { ok: false, reason: 'Office 地址必须为 https://localhost:40261' };
  const matches = [...String(manifestText || '').matchAll(/<Id>\s*([^<]+)\s*<\/Id>/gi)];
  if (matches.length !== 1 || !/^[0-9a-f-]{36}$/i.test(matches[0][1].trim())) return { ok: false, reason: '清单 Id 无效或不唯一' };
  const text = applyManifestBase(manifestText.replace(matches[0][0], `<Id>${OFFICE_ID}</Id>`), officeBaseUrl);
  const results = [];
  // Preflight all locations before modifying any of them. Never move or overwrite foreign manifests.
  for (const dir of p.officeWef) {
    const target = join(dir, OFFICE_FILE);
    const files = existsSync(dir) ? await readdir(dir) : [];
    for (const file of files.filter((f) => f.toLowerCase().endsWith('.xml'))) {
      const existingPath = join(dir, file);
      try {
        const st = await lstat(existingPath);
        if (st.isSymbolicLink() || !st.isFile()) return { ok: false, reason: `拒绝读取符号链接或非普通文件：${existingPath}`, written: [] };
      } catch (error) { if (error?.code !== 'ENOENT') throw error; else continue; }
      const existing = await readFile(existingPath, 'utf8');
      const id = ADDIN_ID_RE.exec(existing)?.[1]?.trim();
      if (file !== OFFICE_FILE && id?.toLowerCase() === OFFICE_ID) return { ok: false, reason: `独立加载项 Id 已被其他清单占用：${file}` };
      if (file === OFFICE_FILE && id?.toLowerCase() !== OFFICE_ID) return { ok: false, reason: `目标清单不属于本插件：${file}` };
    }
    const before = await readOptional(target);
    results.push({ dir, target, before, changed: before !== text });
  }
  const written = [];
  const applied = [];
  async function rollbackOfficeManifests() {
    const rolledBack = [];
    const rollbackErrors = [];
    for (const prev of applied.reverse()) {
      try {
        if (prev.before !== null) await atomicWpsWrite(prev.dir, prev.target, prev.before);
        else await unlink(prev.target);
        rolledBack.push(prev.target);
      } catch (err) {
        rollbackErrors.push({ target: prev.target, reason: err.message });
      }
    }
    return { rolledBack, rollbackErrors };
  }
  if (!dryRun) for (const item of results) {
    if (!item.changed) continue;
    try {
      await mkdir(item.dir, { recursive: true });
      try {
        if ((await lstat(item.target)).isSymbolicLink()) {
          const rb = await rollbackOfficeManifests();
          return { ok: false, reason: `拒绝覆盖符号链接清单：${item.target}`, written: rb.rollbackErrors.length ? written : [], ...rb };
        }
      } catch (e) { if (e?.code !== 'ENOENT') throw e; }
      if (await readOptional(item.target) !== item.before) {
        const rb = await rollbackOfficeManifests();
        return { ok: false, reason: 'Office 清单在配置期间已变化', written: rb.rollbackErrors.length ? written : [], ...rb };
      }
      if (item.before !== null) {
        const backup = await mkdtemp(join(item.dir, 'connector-suite-dsh-backup-'));
        await writeFile(join(backup, OFFICE_FILE), item.before, { flag: 'wx' });
      }
      await atomicWpsWrite(item.dir, item.target, text);
      applied.push(item);
      written.push(item.target);
    } catch (error) {
      const rb = await rollbackOfficeManifests();
      return { ok: false, reason: `Office 清单写入失败：${error.message}`, written: rb.rollbackErrors.length ? written : [], ...rb };
    }
  }
  return { ok: true, addinId: OFFICE_ID, written, results: results.map(({before, target, ...r}) => r) };
}

// ───────────────────────── 第 3 步：WPS 加载项注册 ─────────────────────────

const WPS_DEFS = {
  wps: { name: 'connector_suite_dsh_wps_binding_v1', type: 'wps' },
  et: { name: 'connector_suite_dsh_et_binding_v1', type: 'et' },
};
const normalizeWpsUrl = (url) => String(url || '').replace(/\/+$/, '');
const isOwnedWpsEntry = (name) => Object.values(WPS_DEFS).some((def) => name === def.name);
const xmlEscape = (text) => text.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const xmlUnescape = (text) => text.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/** 生成 authaddin.json 里某个加载项的键：名称与地址的 sha256 前 32 位。 */
export const wpsItemKey = (name, url) => createHash('sha256').update(`${name}|${url}`).digest('hex').slice(0, 32);

// 系统 xmllint 验证完整 XML；拒绝 DTD/实体声明，避免读取外部资源。
async function validWpsXml(text) {
  if (/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(text)) return false;
  return new Promise((resolve) => {
    let child;
    try { child = spawn('/usr/bin/xmllint', ['--nonet', '--noout', '-'], { stdio: ['pipe', 'ignore', 'ignore'] }); }
    catch { resolve(false); return; }
    let settled = false;
    const finish = (ok) => { if (!settled) { settled = true; clearTimeout(timer); resolve(ok); } };
    const timer = setTimeout(() => { child.kill(); finish(false); }, 5000);
    child.on('error', () => finish(false));
    child.on('close', (code) => finish(code === 0));
    child.stdin.on('error', () => finish(false));
    child.stdin.end(text);
  });
}
async function readOptional(path) {
  try {
    const st = await lstat(path);
    if (st.isSymbolicLink() || !st.isFile()) throw new Error(`拒绝读取符号链接或非普通文件：${path}`);
    return await readFile(path, 'utf8');
  } catch (error) { if (error.code === 'ENOENT') return null; throw error; }
}
async function atomicWpsWrite(dir, path, text) {
  await mkdir(dir, { recursive: true });
  let mode = 0o600;
  try {
    const st = await lstat(path);
    if (st.isSymbolicLink() || !st.isFile()) throw new Error(`拒绝替换符号链接或非普通文件：${path}`);
    mode = st.mode & 0o7777;
  } catch (error) { if (error.code !== 'ENOENT') throw error; }
  const temp = join(dir, `.connector-suite-${basename(path)}-${process.pid}-${Math.random().toString(36).slice(2)}.tmp`);
  try { await writeFile(temp, text, { flag: 'wx', mode }); await chmod(temp, mode); await rename(temp, path); }
  finally { await unlink(temp).catch(() => {}); }
}

// 写入前先完整解析和备份；无法判断所有权或格式损坏时保留原文并停止。
export async function installWpsAddin({ wpsAddinUrl, home, testHooks, dryRun = false }) {
  const p = resolveWpsPaths(home);
  const dir = p.wpsJsaddons;
  const base = normalizeWpsUrl(wpsAddinUrl);
  if (!base) return { ok: false, reason: 'WPS 加载项地址为空' };
  const iconUrl = `${base}/images/connector.svg`;
  const publishPath = join(dir, 'publish.xml');
  const authPath = join(dir, 'authaddin.json');
  const publishBefore = await readOptional(publishPath);
  const authBefore = await readOptional(authPath);
  let publish = publishBefore ?? '<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n</jsplugins>\n';
  if (!/<jsplugins(?:\s[^>]*)?>/.test(publish) || !/<\/jsplugins>\s*$/.test(publish) || !(await validWpsXml(publish))) {
    return { ok: false, reason: 'publish.xml 格式无法识别，未修改' };
  }
  let data;
  try {
    data = authBefore === null ? {} : JSON.parse(authBefore);
    if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Error();
    for (const section of ['wps', 'et']) {
      if (data[section] !== undefined && (!data[section] || typeof data[section] !== 'object' || Array.isArray(data[section]))) throw new Error();
      if (data[section]?.namelist !== undefined && typeof data[section].namelist !== 'string') throw new Error();
    }
  } catch {
    return { ok: false, reason: 'authaddin.json 格式无法识别，未修改' };
  }
  // 仅更新本插件独立名称；原版和其他加载项保持原样。
  publish = publish.replace(/^[ \t]*<jspluginonline\b[^>]*\/>(?:\r?\n)?/gm, (entry) => {
    const attr = (name) => { const m = new RegExp(`\\b${name}\\s*=\\s*(["'])(.*?)\\1`).exec(entry); return m ? xmlUnescape(m[2]) : ''; };
    return isOwnedWpsEntry(attr('name'), attr('url'), base) ? '' : entry;
  });
  // 不能安全识别的同名条目（例如行内或非自闭合 XML）拒绝操作，避免重复注册。
  if (Object.values(WPS_DEFS).some((def) => publish.includes(def.name))) {
    return { ok: false, reason: 'publish.xml 存在无法安全更新的同名入口，未修改' };
  }
  const entries = Object.values(WPS_DEFS).map((d) =>
    `    <jspluginonline type="${d.type}" image="${xmlEscape(iconUrl)}" name="${d.name}" debug="" icon="${xmlEscape(iconUrl)}" enable="enable" install="null" imageUrl="${xmlEscape(iconUrl)}" url="${xmlEscape(base)}/"/>`).join('\n');
  const publishAfter = publish.replace(/<\/jsplugins>\s*$/, `${entries}\n</jsplugins>\n`);
  if (!(await validWpsXml(publishAfter))) return { ok: false, reason: '生成的 publish.xml 格式无效，未修改' };
  for (const section of ['et', 'wps']) {
    const sec = data[section] ??= { namelist: '' };
    const removed = new Set();
    for (const [key, item] of Object.entries(sec)) {
      if (key !== 'namelist' && item && typeof item === 'object' && isOwnedWpsEntry(item.name, item.path, base)) {
        removed.add(key);
        delete sec[key];
      }
    }
    const def = WPS_DEFS[section];
    const key = wpsItemKey(def.name, base);
    if (Object.hasOwn(sec, key)) return { ok: false, reason: `authaddin.json 的 ${section} 键冲突，未修改` };
    sec[key] = { enable: true, icon: iconUrl, image: iconUrl, imageUrl: iconUrl,
      isload: false, md5: '', mode: 1, name: def.name, path: base };
    const current = String(sec.namelist || '').split(';').filter(Boolean).filter((k) => !removed.has(k) && k !== key);
    sec.namelist = [...current, key].join(';');
  }
  const authAfter = `${JSON.stringify(data, null, 4)}\n`;
  const publishChanged = publishAfter !== publishBefore;
  const authChanged = authAfter !== authBefore;
  if (!publishChanged && !authChanged) return { ok: true, dir, backupDir: null, publishChanged, authChanged };
  if (dryRun) return { ok: true, dir, backupDir: null, publishChanged, authChanged, dryRun: true };
  await mkdir(dir, { recursive: true });
  await mkdir(p.wpsBackupRoot, { recursive: true });
  const backupDir = await mkdtemp(join(p.wpsBackupRoot, `${shortStamp()}-`));
  // 按读取快照备份，不能把并发修改后的文件误当成原始备份。
  if (publishChanged && publishBefore !== null) await writeFile(join(backupDir, 'publish.xml'), publishBefore, { flag: 'wx', mode: 0o600 });
  if (authChanged && authBefore !== null) await writeFile(join(backupDir, 'authaddin.json'), authBefore, { flag: 'wx', mode: 0o600 });
  const files = [
    { path: publishPath, before: publishBefore, after: publishAfter, changed: publishChanged, written: false },
    { path: authPath, before: authBefore, after: authAfter, changed: authChanged, written: false },
  ];
  try {
    for (const file of files) {
      if (!file.changed) continue;
      if (testHooks?.beforeWrite) await testHooks.beforeWrite(basename(file.path));
      // 每次写入前重验两个文件，避免覆盖已观察到的并发变更。
      for (const current of files) {
        if (await readOptional(current.path) !== (current.written ? current.after : current.before)) {
          throw new Error(`${basename(current.path)} 在配置期间已变化`);
        }
      }
      await atomicWpsWrite(dir, file.path, file.after);
      file.written = true;
    }
  } catch (error) {
    const rollbackErrors = [];
    for (const file of files.filter((f) => f.written).reverse()) {
      try {
        // 外部已经修改过则绝不回滚覆盖它，保留备份供手工处理。
        if (await readOptional(file.path) !== file.after) { rollbackErrors.push(`${basename(file.path)} 已被外部修改`); continue; }
        if (file.before === null) await unlink(file.path);
        else await atomicWpsWrite(dir, file.path, file.before);
      } catch (e) { rollbackErrors.push(`${basename(file.path)}: ${e.message}`); }
    }
    return { ok: false, dir, backupDir, publishChanged: false, authChanged: false,
      reason: `WPS 配置未完成：${error.message}${rollbackErrors.length ? `；回滚未完成：${rollbackErrors.join('；')}` : '；已回滚本次写入'}` };
  }
  return { ok: true, dir, backupDir, publishChanged, authChanged };
}

// ───────────────────────── 总入口 ─────────────────────────

/**
 * 执行一次配置。
 * @param opts.officeBaseUrl  Office 加载项页面与接口的地址
 * @param opts.wpsAddinUrl    WPS 加载项页面地址
 * @param opts.manifestText   Office 加载项清单内容
 * @param opts.dryRun         只检查不写入
 */
async function runSetupUnlocked(opts = {}) {
  if (process.platform !== 'darwin') return { ok: false, code: 'UNSUPPORTED_PLATFORM', reason: '本配置仅支持 macOS' };
  const officeBaseUrl = opts.officeBaseUrl || DEFAULT_OFFICE_BASE_URL;
  const wpsAddinUrl = opts.wpsAddinUrl || DEFAULT_WPS_ADDIN_URL;
  const dryRun = opts.dryRun === true;
  if (opts.scope !== 'wps') {
    let u; try { u = new URL(officeBaseUrl); } catch { u = null; }
    if (!u || u.protocol !== 'https:' || u.hostname !== 'localhost' || Number(u.port || 443) !== 40261 || u.username || u.password || u.pathname !== '/' || u.search || u.hash)
      return { ok: false, code: 'OFFICE_REGISTRATION_TARGET_MISMATCH', reason: 'Office 地址必须为 https://localhost:40261' };
  }
  const steps = [];
  const manual = [];
  const paths = opts.scope === 'wps' ? resolveWpsPaths(opts.home) : resolvePaths(opts.home);

  // WPS-only 必须在任何证书或 Office 检查前返回。
  if (opts.scope === 'wps') {
    const p = paths;
    if (dryRun) {
      const r = await installWpsAddin({ home: opts.home, wpsAddinUrl, dryRun: true });
      steps.push({ step: 'WPS 加载项', changed: false, ok: r.ok, note: r.ok ? `预检通过：${p.wpsJsaddons}` : r.reason });
    } else {
      const r = await installWpsAddin({ wpsAddinUrl, home: opts.home });
      steps.push({ step: 'WPS 加载项', changed: Boolean(r.publishChanged || r.authChanged), ok: r.ok, note: r.ok ? `publish.xml ${r.publishChanged ? '已更新' : '无需改动'}，authaddin.json ${r.authChanged ? '已更新' : '无需改动'}` : r.reason });
      if (r.ok) manual.push('完全退出 WPS 再重新打开，在"工具 → 开发工具 → 加载项"里启用');
    }
    return { ok: !steps.some((s) => s.ok === false), scope: 'wps', dryRun, wpsAddinUrl, steps, manual };
  }

  // Validate both shared-host targets before any certificate or registration writes.
  const officePreflight = await installOfficeManifest({ manifestText: opts.manifestText, officeBaseUrl, home: opts.home, dryRun: true });
  const wpsPreflight = await installWpsAddin({ wpsAddinUrl, home: opts.home, dryRun: true });
  if (!officePreflight.ok || !wpsPreflight.ok) return { ok: false, dryRun, steps: [
    { step: 'Office 预检', ok: officePreflight.ok, note: officePreflight.reason || '通过' },
    { step: 'WPS 预检', ok: wpsPreflight.ok, note: wpsPreflight.reason || '通过' },
  ], manual };
  // 1. 证书
  const certBefore = await inspectCert(opts.home);
  if (dryRun) {
    steps.push({ step: '证书', changed: false, state: certBefore.state, note: certBefore.reason || '检查完成' });
    if (certBefore.state === 'untrusted' || certBefore.state === 'missing' || certBefore.state === 'invalid') {
      manual.push('证书需要重新生成并信任');
    }
  } else if (certBefore.state === 'ready') {
    steps.push({ step: '证书', changed: false, state: 'ready', note: '已就绪且已被系统信任' });
  } else {
    const material = await ensureCertMaterial(opts.home);
    if (material.state === 'error') {
      steps.push({ step: '证书', changed: false, ok: false, state: 'error', note: material.reason });
      manual.push(`证书生成失败：${material.reason}`);
    } else if (material.state === 'ready') {
      steps.push({ step: '证书', changed: material.generated, state: 'ready', note: material.generated ? '已生成并已被信任' : '已就绪' });
    } else {
      const trust = await trustCert(opts.home);
      if (trust.ok) {
        steps.push({ step: '证书', changed: true, state: 'ready', note: '已在登录钥匙串中信任' });
      } else {
        steps.push({ step: '证书', changed: material.generated, ok: false, state: 'untrusted', note: trust.reason });
        manual.push(`请检查并手动信任独立根证书：${join(paths.certDir, 'office-connector-rootCA.pem')}`);
      }
    }
  }

  if (!dryRun && steps.some((s) => s.ok === false)) return { ok: false, dryRun, officeBaseUrl, wpsAddinUrl, steps, manual };

  // 2. Office 清单
  if (!opts.manifestText) {
    steps.push({ step: 'Office 加载项', changed: false, ok: false, note: '缺少清单内容' });
  } else if (dryRun) {
    steps.push({ step: 'Office 加载项', changed: false, note: `将写入 ${paths.officeWef.length} 个目录，地址 ${officeBaseUrl}` });
  } else {
    const r = await installOfficeManifest({ manifestText: opts.manifestText, officeBaseUrl, home: opts.home });
    steps.push({ step: 'Office 加载项', changed: r.ok ? r.results.some((x) => x.changed) : Boolean(r.written?.length), ok: r.ok, note: r.ok ? `清单 ${r.addinId} 已就位` : `${r.reason}${r.written?.length ? `；已写入 ${r.written.length} 处，未自动回滚` : ''}`, detail: r.ok ? r.results : { written: r.written || [] } });
    if (r.ok) manual.push('打开 Excel 或 Word，在"插入 → 加载项"里找到 Connector Suite DSH 并点信任');
  }

  if (!dryRun && steps.some((s) => s.ok === false)) return { ok: false, dryRun, officeBaseUrl, wpsAddinUrl, steps, manual };

  // 3. WPS 注册
  if (dryRun) {
    steps.push({ step: 'WPS 加载项', changed: false, note: `将写入 ${paths.wpsJsaddons}，地址 ${wpsAddinUrl}` });
  } else {
    const r = await installWpsAddin({ wpsAddinUrl, home: opts.home });
    steps.push({ step: 'WPS 加载项', changed: r.publishChanged || r.authChanged, ok: r.ok, note: r.ok ? `publish.xml ${r.publishChanged ? '已更新' : '无需改动'}，authaddin.json ${r.authChanged ? '已更新' : '无需改动'}` : r.reason });
    if (r.ok) manual.push('完全退出 WPS 再重新打开，在"工具 → 开发工具 → 加载项"里启用');
  }

  if (!dryRun) manual.push('证书生成或更新后，请重启插件或 DSH 以重新启动 HTTPS 监听；完成后再次检查状态。');
  const failed = steps.filter((s) => s.ok === false);
  return { ok: failed.length === 0, dryRun, officeBaseUrl, wpsAddinUrl, steps, manual };
}

// In-process serialization protects tool and panel entry points in this process.
let setupTail = Promise.resolve();
export function runSetup(opts = {}) {
  const result = setupTail.then(() => runSetupUnlocked(opts));
  setupTail = result.catch(() => {});
  return result;
}

/** 只检查当前状态，不做任何写入。给状态工具用。 */
export async function inspectSetup(opts = {}) {
  const p = opts.scope === 'wps' ? resolveWpsPaths(opts.home) : resolvePaths(opts.home);
  const wpsPublish = join(p.wpsJsaddons, 'publish.xml');
  const wpsAuth = join(p.wpsJsaddons, 'authaddin.json');
  let wpsRegistered = false;
  const wpsLoaded = { wps: false, et: false };
  if (existsSync(wpsPublish)) {
    try {
      const base = (opts.wpsAddinUrl || DEFAULT_WPS_ADDIN_URL).replace(/\/$/, '');
      const xml = await readOptional(wpsPublish);
      const valid = xml && await validWpsXml(xml);
      // 注册是否成立只看 publish.xml —— WPS 启动时读的就是它。
      // authaddin.json 是 WPS 自己的运行状态缓存：加载后它会把条目键换成自己生成的
      // 随机串、只保留当前用到的组件段、把 et 条目的 enable 写成 enable_dev。
      // 所以它不能当注册依据，只能用来报告"是否已加载"。
      wpsRegistered = Boolean(valid && ['et', 'wps'].every((section) => {
        const def = WPS_DEFS[section];
        const entries = [...xml.matchAll(/<jspluginonline\b[^>]*\/>/g)].filter(([entry]) =>
          entry.includes(`name="${def.name}"`) && entry.includes(`url="${xmlEscape(base)}/"`)
          && entry.includes(`type="${section}"`) && /\benable="enable(?:_dev)?"/.test(entry));
        return entries.length === 1;
      }));
      if (wpsRegistered && existsSync(wpsAuth)) {
        try {
          const data = JSON.parse(await readOptional(wpsAuth));
          for (const section of ['et', 'wps']) {
            const sec = data?.[section];
            if (!sec || typeof sec !== 'object') continue;
            const namelist = String(sec.namelist || '').split(';');
            wpsLoaded[section] = Object.entries(sec).some(([key, item]) => key !== 'namelist'
              && item && typeof item === 'object' && item.name === WPS_DEFS[section].name
              && item.path === base && item.enable === true && namelist.includes(key));
          }
        } catch { /* cache damage must not invalidate publish.xml registration */ }
      }
    } catch { wpsRegistered = false; }
  }
  const wps = { publishExists: existsSync(wpsPublish), authExists: existsSync(wpsAuth), registered: wpsRegistered, loaded: wpsLoaded };
  if (opts.scope === 'wps') return { scope: 'wps', wps };
  const cert = await inspectCert(opts.home);
  const expectedManifest = opts.manifestText ? applyManifestBase(opts.manifestText.replace(ADDIN_ID_RE, `<Id>${OFFICE_ID}</Id>`), opts.officeBaseUrl || DEFAULT_OFFICE_BASE_URL) : null;
  const office = await Promise.all(p.officeWef.map(async (dir) => ({
    dir,
    installed: expectedManifest !== null && (await readOptional(join(dir, OFFICE_FILE))) === expectedManifest,
  })));
  return { certificate: cert, office, wps };
}
