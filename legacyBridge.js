// 插件自己的两个固定端口，以及"端口是否就绪"的探测。
//
// 绑定和文档读写现在都走插件自己的会话库（sessionStore / bindingStore），
// 不再经过本机另装的原版后台，所以 bindTools.js / documentTools.js / paneRoutes.js
// 都不再引用本文件。剩下还在用的只有两处：
//   - bindTools.js 取 bridgeIdForHost，给文档打上"属于哪一侧"的标记；
//   - statusTool.js 用 BRIDGES + probeBridge 做连通性展示。
//
// 之前那些对着 HTTP 后台读写文档的函数（列文档、绑对话、调工具）已经没有任何调用方，
// 而且它们不打访问标识，对着插件自己的端口会拿到 401，留着只会误导人当回退用，所以删掉了。
// 端口还是插件自己那两个：WPS 加载项走 http，Office 加载项只认 https。

import { request as httpsRequest } from 'node:https';
import { request as httpRequest } from 'node:http';

/**
 * 插件自己的两个固定端口：WPS 加载项走 http，Office 加载项只认 https。
 * base 是写死的默认地址（探活、清单里都按这个来）；scheme/host 拆出来，
 * 是因为端口号要等 index.js 真监听起来才知道，状态展示得用实际端口拼地址。
 */
export const BRIDGES = [
  {
    id: 'wps',
    label: 'WPS',
    scheme: 'http',
    host: '127.0.0.1',
    base: process.env.WPS_CONNECTOR_BRIDGE_URL || 'http://127.0.0.1:40260',
  },
  {
    id: 'office',
    label: 'Office',
    scheme: 'https',
    host: 'localhost',
    base: process.env.OFFICE_CONNECTOR_BRIDGE_URL || 'https://localhost:40261',
  },
];

function bridgeById(id) {
  return BRIDGES.find((bridge) => bridge.id === id) || null;
}

/** 原版后台的 host 取值：WPS 用 et/wpp，Office 用 Excel/Word。 */
export function bridgeIdForHost(host) {
  const text = String(host || '').toLowerCase();
  if (text === 'excel' || text === 'word' || text.startsWith('excel') || text.startsWith('word')) return 'office';
  return 'wps';
}

/**
 * 某个端口是否在服务。不抛错，返回布尔值。
 *
 * 这里不用 fetch：本机证书是自签的，fetch 会因为证书链不认而失败，
 * 结果就是插件明明在跑却报"不可达"。改用原生 http/https 并放行本机自签证书。
 */
export async function probeBridge(bridgeId) {
  const bridge = bridgeById(bridgeId);
  if (!bridge) return false;
  const client = bridge.base.startsWith('https:') ? httpsRequest : httpRequest;
  return new Promise((resolve) => {
    // 探 /api/health 而不是 /api/sessions：健康检查不需要访问标识，
    // 拿它探活才不会被自己的鉴权挡回去。
    const req = client(`${bridge.base}/api/health`, {
      method: 'GET',
      timeout: 3000,
      // 只对回环地址放行，别的地址仍然要求合法证书。
      rejectUnauthorized: !/^https:\/\/(localhost|127\.0\.0\.1)(:|$)/.test(bridge.base),
    }, (res) => {
      res.resume();
      resolve(res.statusCode === 200);
    });
    req.on('timeout', () => { req.destroy(); resolve(false); });
    req.on('error', () => resolve(false));
    req.end();
  });
}
