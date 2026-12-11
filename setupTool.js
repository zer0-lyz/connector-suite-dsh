// 登记配置相关的工具：检查当前配置状态、执行一键配置。
// tools 服务用可选方式获取（ctx.get），拿不到就跳过，不影响插件其它部分。
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { runSetup, inspectSetup } from './setup.js';

const here = dirname(fileURLToPath(import.meta.url));

/** 读取随插件分发的 Office 加载项清单。面板接口和对话工具共用。 */
export async function loadManifestText() {
  try {
    return await readFile(join(here, 'assets', 'office', 'manifest.xml'), 'utf8');
  } catch {
    return null;
  }
}

/**
 * @param ctx    DSH 上下文
 * @param state  插件运行状态（与状态工具共用）
 * @param config 插件配置：officeBaseUrl / wpsAddinUrl
 */
// Registration must point at this process's successfully bound loopback listener.
export function checkWpsRegistrationTarget(state = {}, configuredUrl) {
  const target = configuredUrl || 'http://127.0.0.1:40260';
  let url;
  try { url = new URL(target); } catch { url = null; }
  const port = Number(state.fixedPort);
  const ready = Number.isInteger(port) && port > 0 && port <= 65535 && !state.fixedPortError;
  const valid = url && url.protocol === 'http:' && url.hostname === '127.0.0.1'
    && !url.username && !url.password && url.pathname === '/' && !url.search && !url.hash;
  if (!ready) return { ok: false, code: 'WPS_BRIDGE_NOT_READY', message: '本插件 WPS 端口未就绪或被占用，拒绝注册以免误连其他后台。' };
  if (!valid || Number(url.port || 80) !== port) return { ok: false, code: 'WPS_REGISTRATION_TARGET_MISMATCH', message: 'WPS 注册地址与本插件实际监听地址不一致，拒绝注册。' };
  return { ok: true };
}

export function registerSetupTools(ctx, state, config = {}) {
  let tools = null;
  try { tools = typeof ctx.get === 'function' ? ctx.get('tools') : null; } catch { tools = null; }
  if (!tools || typeof tools.register !== 'function') return () => {};

  const offs = [];

  offs.push(tools.register({
    name: 'connector_suite_wps_setup',
    isConcurrencySafe: () => false,
    description: '配置独立的 Connector Suite DSH WPS 加载项；保留旧加载项，不修改 Office 配置或证书。dryRun=true 只预览。',
    parameters: { type: 'object', properties: { dryRun: { type: 'boolean', description: '只预览，不写入' } }, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(args = {}) {
      const target = checkWpsRegistrationTarget(state, config.wpsAddinUrl);
      if (args.dryRun !== true && !target.ok) return { ok: false, error: target };
      const result = await runSetup({ scope: 'wps', wpsAddinUrl: config.wpsAddinUrl, dryRun: args.dryRun === true });
      if (!target.ok) result.wpsTargetWarning = target;
      state.lastSetupAt = new Date().toISOString();
      state.lastSetupOk = result.ok;
      return result;
    },
  }));

  offs.push(tools.register({
    name: 'connector_suite_setup_check',
    isConcurrencySafe: () => true,
    description: '检查 Connector Suite 的本机配置是否就绪：证书、Office 加载项清单、WPS 加载项注册。只读，不修改任何文件。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute() {
      const status = await inspectSetup({ wpsAddinUrl: config.wpsAddinUrl });
      const ready = status.certificate.state === 'ready'
        && status.office.every((x) => x.installed)
        && status.wps.registered;
      return { ...status, ready, note: ready ? '配置已就绪。' : '尚未配置完成，可运行 connector_suite_setup 执行一键配置。' };
    },
  }));

  offs.push(tools.register({
    name: 'connector_suite_setup',
    isConcurrencySafe: () => false,
    description: '一键配置 Connector Suite：生成并信任本机证书、写入 Office 加载项清单、注册 WPS 加载项。幂等，可重复执行；每一步都会先备份。',
    parameters: {
      type: 'object',
      properties: {
        dryRun: { type: 'boolean', description: '只检查不写入，用于预览将要做什么' },
      },
      additionalProperties: false,
    },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(args = {}) {
      const target = checkWpsRegistrationTarget(state, config.wpsAddinUrl);
      if (args.dryRun !== true && !target.ok) return { ok: false, error: target };
      const manifestText = await loadManifestText();
      if (!manifestText) {
        return { ok: false, error: '插件目录里找不到 assets/office/manifest.xml，无法写入 Office 加载项清单' };
      }
      const result = await runSetup({
        officeBaseUrl: config.officeBaseUrl,
        wpsAddinUrl: config.wpsAddinUrl,
        manifestText,
        dryRun: args.dryRun === true,
      });
      if (!target.ok) result.wpsTargetWarning = target;
      state.lastSetupAt = new Date().toISOString();
      state.lastSetupOk = result.ok;
      return result;
    },
  }));

  return () => { for (const off of offs) { try { off(); } catch {} } };
}
