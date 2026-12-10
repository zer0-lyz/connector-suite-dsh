// 一键配置：把原来安装器里的三步（证书、Office 加载项清单、WPS 加载项注册）搬进插件。
// 设计原则：
//   1. 幂等。重复执行不产生副作用，已是目标状态就报告"无需改动"。
//   2. 每一步都先备份，失败不影响原状。
//   3. 只做本机用户目录内的写入，不碰系统级位置。需要管理员权限的动作不代劳，改为回报给用户。
//   4. 所有地址都从参数传入，不写死，方便以后把页面和接口搬进插件时改端口。
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';
import { createHash } from 'node:crypto';
import { homedir } from 'node:os';
import { join, basename } from 'node:path';
import { existsSync } from 'node:fs';
import { mkdir, readFile, writeFile, copyFile, readdir, rename, mkdtemp, unlink } from 'node:fs/promises';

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
export function resolvePaths(home = homedir()) {
  return {
    home,
    certDir: join(home, '.local/share/office-connector/certs'),
    certBackupRoot: join(home, 'Library/Application Support/Connector Suite/backups/office-certs'),
    officeWef: [
      join(home, 'Library/Containers/com.microsoft.Excel/Data/Documents/wef'),
      join(home, 'Library/Containers/com.microsoft.Word/Data/Documents/wef'),
    ],
    wpsJsaddons: join(home, 'Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons'),
    wpsBackupRoot: join(home, 'Library/Application Support/Connector Suite/backups/wps-jsaddons'),
  };
}

const paths = resolvePaths();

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
async function inspectCert() {
  const dir = paths.certDir;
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

/** 生成根证书和 localhost 证书。已有且有效时跳过。 */
async function ensureCertMaterial() {
  const dir = paths.certDir;
  await mkdir(dir, { recursive: true });
  const key = join(dir, 'localhost-key.pem');
  const cert = join(dir, 'localhost.pem');
  const caKey = join(dir, 'office-connector-rootCA-key.pem');
  const caCert = join(dir, 'office-connector-rootCA.pem');
  const csr = join(dir, 'localhost.csr');
  const conf = join(dir, 'localhost-openssl.cnf');
  const ext = join(dir, 'localhost-v3.ext');

  const before = await inspectCert();
  if (before.state === 'ready' || before.state === 'untrusted') return { generated: false, state: before.state };

  // 现有材料不完整或不匹配：整体挪到备份目录，避免新旧混用
  if (before.state === 'invalid') {
    const backupDir = join(paths.certBackupRoot, `${stamp()}-invalid`);
    await mkdir(backupDir, { recursive: true });
    for (const f of [...CERT_FILES, 'localhost.csr', 'office-connector-rootCA.srl']) {
      const p = join(dir, f);
      if (existsSync(p)) await rename(p, join(backupDir, f));
    }
  }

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

  await tryRun('chmod', ['600', caKey, key]);
  await tryRun('chmod', ['644', caCert, cert]);

  const after = await inspectCert();
  if (after.state === 'invalid' || after.state === 'missing') return { generated: true, state: 'error', reason: `生成后校验未通过：${after.reason || '材料缺失'}` };
  return { generated: true, state: after.state };
}

/** 尝试在登录钥匙串里信任根证书。不代劳需要管理员密码的动作。 */
async function trustCert() {
  const caCert = join(paths.certDir, 'office-connector-rootCA.pem');
  const loginKeychain = join(homedir(), 'Library/Keychains/login.keychain-db');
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

export async function installOfficeManifest({ manifestText, officeBaseUrl, home }) {
  const p = resolvePaths(home);
  const addinId = ADDIN_ID_RE.exec(manifestText)?.[1]?.trim();
  if (!addinId) return { ok: false, reason: '清单文件里找不到 <Id>' };
  const text = applyManifestBase(manifestText, officeBaseUrl);
  const results = [];

  for (const dir of p.officeWef) {
    await mkdir(dir, { recursive: true });
    const target = join(dir, 'office-connector.xml');
    const backupDir = join(dir, 'office-connector-backup', stamp());

    // 同 Id 的其它清单先挪走，避免 Office 报重复加载项
    const moved = [];
    for (const file of await readdir(dir)) {
      if (!file.toLowerCase().endsWith('.xml')) continue;
      const candidate = join(dir, file);
      if (candidate === target) continue;
      const candidateText = await readFile(candidate, 'utf8');
      if (ADDIN_ID_RE.exec(candidateText)?.[1]?.trim() !== addinId) continue;
      await mkdir(backupDir, { recursive: true });
      await rename(candidate, join(backupDir, basename(candidate)));
      moved.push(file);
    }

    const unchanged = existsSync(target) && (await readFile(target, 'utf8')) === text;
    if (unchanged && moved.length === 0) {
      results.push({ dir, changed: false, note: '已是目标状态' });
      continue;
    }
    if (!unchanged) {
      await backupFile(target, join(dir, 'office-connector-backup', stamp()));
      await writeFile(target, text);
    }
    results.push({ dir, changed: true, movedDuplicates: moved });
  }
  return { ok: true, addinId, results };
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
  try { return await readFile(path, 'utf8'); }
  catch (error) { if (error.code === 'ENOENT') return null; throw error; }
}
async function atomicWpsWrite(dir, path, text) {
  const temp = join(dir, `.connector-suite-${basename(path)}-${process.pid}-${Math.random().toString(36).slice(2)}.tmp`);
  try { await writeFile(temp, text, { flag: 'wx' }); await rename(temp, path); }
  finally { await unlink(temp).catch(() => {}); }
}

// 写入前先完整解析和备份；无法判断所有权或格式损坏时保留原文并停止。
export async function installWpsAddin({ wpsAddinUrl, home, testHooks }) {
  const p = resolvePaths(home);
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
export async function runSetup(opts = {}) {
  const officeBaseUrl = opts.officeBaseUrl || DEFAULT_OFFICE_BASE_URL;
  const wpsAddinUrl = opts.wpsAddinUrl || DEFAULT_WPS_ADDIN_URL;
  const dryRun = opts.dryRun === true;
  const steps = [];
  const manual = [];

  // WPS-only 必须在任何证书或 Office 检查前返回。
  if (opts.scope === 'wps') {
    const p = resolvePaths(opts.home);
    if (dryRun) {
      steps.push({ step: 'WPS 加载项', changed: false, note: `将写入 ${p.wpsJsaddons}，地址 ${wpsAddinUrl}` });
    } else {
      const r = await installWpsAddin({ wpsAddinUrl, home: opts.home });
      steps.push({ step: 'WPS 加载项', changed: Boolean(r.publishChanged || r.authChanged), ok: r.ok, note: r.ok ? `publish.xml ${r.publishChanged ? '已更新' : '无需改动'}，authaddin.json ${r.authChanged ? '已更新' : '无需改动'}` : r.reason });
      if (r.ok) manual.push('完全退出 WPS 再重新打开，在"工具 → 开发工具 → 加载项"里启用');
    }
    return { ok: !steps.some((s) => s.ok === false), scope: 'wps', dryRun, wpsAddinUrl, steps, manual };
  }

  // 1. 证书
  const certBefore = await inspectCert();
  if (dryRun) {
    steps.push({ step: '证书', changed: false, state: certBefore.state, note: certBefore.reason || '检查完成' });
    if (certBefore.state === 'untrusted' || certBefore.state === 'missing' || certBefore.state === 'invalid') {
      manual.push('证书需要重新生成并信任');
    }
  } else if (certBefore.state === 'ready') {
    steps.push({ step: '证书', changed: false, state: 'ready', note: '已就绪且已被系统信任' });
  } else {
    const material = await ensureCertMaterial();
    if (material.state === 'error') {
      steps.push({ step: '证书', changed: false, ok: false, state: 'error', note: material.reason });
      manual.push(`证书生成失败：${material.reason}`);
    } else if (material.state === 'ready') {
      steps.push({ step: '证书', changed: material.generated, state: 'ready', note: material.generated ? '已生成并已被信任' : '已就绪' });
    } else {
      const trust = await trustCert();
      if (trust.ok) {
        steps.push({ step: '证书', changed: true, state: 'ready', note: '已在登录钥匙串中信任' });
      } else {
        steps.push({ step: '证书', changed: material.generated, ok: false, state: 'untrusted', note: trust.reason });
        manual.push('证书需要管理员权限才能信任：在终端执行 sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain ~/.local/share/office-connector/certs/office-connector-rootCA.pem');
      }
    }
  }

  // 2. Office 清单
  if (!opts.manifestText) {
    steps.push({ step: 'Office 加载项', changed: false, ok: false, note: '缺少清单内容' });
  } else if (dryRun) {
    steps.push({ step: 'Office 加载项', changed: false, note: `将写入 ${paths.officeWef.length} 个目录，地址 ${officeBaseUrl}` });
  } else {
    const r = await installOfficeManifest({ manifestText: opts.manifestText, officeBaseUrl });
    steps.push({ step: 'Office 加载项', changed: r.ok ? r.results.some((x) => x.changed) : false, ok: r.ok, note: r.ok ? `清单 ${r.addinId} 已就位` : r.reason, detail: r.results });
    if (r.ok) manual.push('打开 Excel 或 Word，在"插入 → 加载项"里找到 Office Connector 并点信任');
  }

  // 3. WPS 注册
  if (dryRun) {
    steps.push({ step: 'WPS 加载项', changed: false, note: `将写入 ${paths.wpsJsaddons}，地址 ${wpsAddinUrl}` });
  } else {
    const r = await installWpsAddin({ wpsAddinUrl });
    steps.push({ step: 'WPS 加载项', changed: r.publishChanged || r.authChanged, ok: r.ok, note: r.ok ? `publish.xml ${r.publishChanged ? '已更新' : '无需改动'}，authaddin.json ${r.authChanged ? '已更新' : '无需改动'}` : r.reason });
    if (r.ok) manual.push('完全退出 WPS 再重新打开，在"工具 → 开发工具 → 加载项"里启用');
  }

  const failed = steps.filter((s) => s.ok === false);
  return { ok: failed.length === 0, dryRun, officeBaseUrl, wpsAddinUrl, steps, manual };
}

/** 只检查当前状态，不做任何写入。给状态工具用。 */
export async function inspectSetup(opts = {}) {
  const p = resolvePaths(opts.home);
  const wpsPublish = join(p.wpsJsaddons, 'publish.xml');
  const wpsAuth = join(p.wpsJsaddons, 'authaddin.json');
  let wpsRegistered = false;
  if (existsSync(wpsAuth)) {
    try {
      const data = JSON.parse(await readFile(wpsAuth, 'utf8'));
      const base = (opts.wpsAddinUrl || DEFAULT_WPS_ADDIN_URL).replace(/\/$/, '');
      wpsRegistered = ['et', 'wps'].every((s) => Object.values(data?.[s] || {}).some((item) => item?.name === WPS_DEFS[s].name && item.path === base));
    } catch { wpsRegistered = false; }
  }
  const wps = { publishExists: existsSync(wpsPublish), authExists: existsSync(wpsAuth), registered: wpsRegistered };
  if (opts.scope === 'wps') return { scope: 'wps', wps };
  const cert = await inspectCert();
  const office = p.officeWef.map((dir) => ({
    dir,
    installed: existsSync(join(dir, 'office-connector.xml')),
  }));
  return { certificate: cert, office, wps };
}
