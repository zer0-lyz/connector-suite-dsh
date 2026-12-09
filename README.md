# Connector Suite · DSH 插件形态（验证版）

把 Connector Suite 的加载项接口搬进 DeepSeek Harness 进程内，不再依赖独立后台程序。

## 这个版本做什么

- 在 DSH 自己的端口上登记 4 条接口（`/api/connector/health`、`handshake`、`ping`、`echo`）
- 同时占用一个固定端口（默认 40260），加载项永远访问这个固定端口，不用管 DSH 这次启动用的是哪个端口
- 登记一个状态查询工具 `connector_suite_status`，可在 DSH 对话里直接检查插件状态

## 与现有模式的关系

这是**独立的**新插件，不改动现有的两个连接器插件、三个后台程序和任何已安装的东西。
现有模式照常可用；这个插件开发失败也不会影响原版。

## 安装（本地链接方式）

1. 在 DSH 的 profile `package.json` 的 `dependencies` 里加一行：
   `"@local/connector-suite-dsh": "link:/Users/zer0y/Documents/deepseek-harness/workbench-plugins/connector-suite-dsh"`
2. 在 `cordis.patch.yml` 末尾追加：
   ```yaml
   - insert:
       - id: connector-suite-dsh
         name: '@local/connector-suite-dsh'
         config: {}
   ```
3. 重启 DSH。

## 验证

- 固定端口：`curl http://127.0.0.1:40260/api/connector/health`
- DSH 端口：`curl http://127.0.0.1:<DSH端口>/api/connector/health`
- 在 DSH 对话里让助手调用 `connector_suite_status`

## 配置

| 配置项 | 默认值 | 说明 |
|---|---|2---|
| fixedPort | 40260 | 加载项访问的固定端口 |

## 文件

| 文件 | 作用 |
|---|---|
| index.js | 入口：登记路由、固定端口、状态工具 |
| routes.js | 接口处理逻辑 + 固定端口监听（可离线测试） |
| statusTool.js | 状态查询工具 |
