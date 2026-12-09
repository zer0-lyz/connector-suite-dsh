# Connector Suite · DSH 插件形态

在 DeepSeek Harness 进程内提供 Office / WPS 加载项的接口。装上插件后不需要独立后台程序、不需要开机自启任务、不需要额外安装运行环境。

## 安装后能做什么

装好插件，打开 Office 或 WPS 文档，DSH 里的助手就能读写表格和文档内容。

## 安装

### 方式一：插件市场（推荐）

在 DSH 的插件页搜索 `connector-suite` 安装，然后重启 DSH。

### 方式二：本地链接（开发用）

1. 在 profile 的 `package.json` 的 `dependencies` 里加一行：
   `"@local/connector-suite-dsh": "link:/本机插件目录绝对路径"`
2. 在 `cordis.patch.yml` 末尾追加：
   ```yaml
   - insert:
       - id: connector-suite-dsh
         name: '@local/connector-suite-dsh'
         config: {}
   ```
3. 重启 DSH。

## 首次使用要配置一次

插件登记了两个工具，在 DSH 对话里直接说就行：

| 你说 | 工具 | 做什么 |
|---|---|---|
| 检查连接器配置状态 | `connector_suite_setup_check` | 只读检查：证书、Office 加载项、WPS 加载项现在是什么状态 |
| 一键配置连接器 | `connector_suite_setup` | 写入 Office 加载项清单、注册 WPS 加载项，全部先备份 |
| 连接器插件状态 | `connector_suite_status` | 只读检查：插件是否加载、固定端口是否就绪、上次配置结果 |

配置是幂等的，重复执行不会产生副作用，已经是目标状态就报告"无需改动"。所有写入都在用户目录内，不碰系统位置；需要管理员权限的动作（信任证书）不会代劳，会把要执行的命令回报给你。

**仍需手动的一步**：Office 和 WPS 首次打开加载项时会弹出"信任此加载项"提示，必须点一次。这是 Office 和 WPS 的安全要求，任何插件都绕不开。

## 工作方式

插件在两个地方提供接口：

| 位置 | 地址 | 谁用 |
|---|---|---|
| 固定端口 | `http://127.0.0.1:40260/api/connector/*` | 加载项（地址固定，不受 DSH 端口变化影响） |
| DSH 端口 | `http://127.0.0.1:<DSH端口>/api/connector/*` | 调试用，DSH 每次启动端口会变 |

访问需要先握手拿标识：

```bash
# 1. 握手（无需标识）
curl http://127.0.0.1:40260/api/connector/handshake

# 2. 带标识访问
curl -H "x-connector-token: <上一步返回的 token>" \
     http://127.0.0.1:40260/api/connector/sessions
```

安全边界：只监听 `127.0.0.1`；跨站请求（`sec-fetch-site: cross-site`）直接拒绝；无标识或标识错误返回 401。

## 接口

| 接口 | 说明 |
|---|---|
| `GET /api/connector/health` | 存活检查 |
| `GET /api/connector/handshake` | 取访问标识 |
| `GET /api/connector/ping` | 连通检查 |
| `POST /api/connector/echo` | 回显测试 |
| `GET /api/connector/sessions` | 在线文档列表 |
| `POST /api/connector/sessions/register` | 加载项注册文档 |
| `GET|POST|DELETE /api/connector/sessions/{id}/binding` | 读写/解除项目绑定 |
| `POST /api/connector/sessions/{id}/heartbeat` | 加载项心跳（带当前选区） |
| `GET /api/connector/sessions/{id}/commands/next` | 加载项拉取待执行命令 |
| `POST /api/connector/commands/{id}/result` | 加载项回传执行结果 |
| `POST /api/connector/tools/{组}/{名}` | DSH 调用工具（134 条） |
| `GET /api/connector/tools/schema` | 工具清单 |
| `POST /api/connector/call` | 转发任意接口（仅限 `/api` 下） |
| `GET /api/connector/clipboard` | 读系统剪贴板 |
| `POST /api/connector/clipboard` | 写系统剪贴板 |
| `POST /api/connector/deepseek/sessions` | 按对话列出文档 |
| `POST /api/connector/deepseek/tool` | DSH 工具入口 |

接口路径、字段和错误码与原版后台程序一致，加载项不改代码即可切换。

## 配置项

| 配置项 | 默认值 | 说明 |
|---|---|---|
| `fixedPort` | `40260` | 加载项访问的固定端口 |
| `officeBaseUrl` | `https://localhost:40116` | Office 加载项页面地址 |
| `wpsAddinUrl` | `http://127.0.0.1:3891` | WPS 加载项页面地址 |

改端口或地址后重新执行一次 `connector_suite_setup`。

## 与原版的关系

原版（独立后台程序 + 开机自启 + 安装器）继续保留、照常可用，两边互不影响。插件和新旧后台共用同一份绑定文件，所以切换时文档的项目绑定不会丢；但不要让两边同时操作同一个文档。

## 已知限制

- DSH 没开的时候加载项用不了（接口在 DSH 进程内）
- 固定端口被占用时，加载项只能通过 DSH 端口访问，而 DSH 端口每次启动都会变
- 目前只在 macOS 上验证过；Windows 上证书和加载项注册路径不同，配置工具尚未适配

## 文件

| 文件 | 作用 |
|---|---|
| `index.js` | 入口：登记路由、固定端口、工具 |
| `routes.js` | 接口处理 + 固定端口监听 |
| `sessionStore.js` | 文档会话与命令队列 |
| `bindingStore.js` | 项目绑定读写 |
| `toolRunner.js` | 工具调用分发 |
| `clipboard.js` | 系统剪贴板读写 |
| `setup.js` | 一键配置实现 |
| `setupTool.js` | 配置工具 |
| `statusTool.js` | 状态查询工具 |
| `assets/shared/toolSchemas.js` | 134 条工具定义（随包分发） |
| `assets/office/manifest.xml` | Office 加载项清单模板 |
