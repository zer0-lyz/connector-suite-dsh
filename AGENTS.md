# AGENTS.md — 本仓库的工作约定

本文件是本仓库的常驻约定，任何 Agent 在本仓库工作前必须先读。

## 1. 分发方案（不可省略）

本项目采用**私有开发仓 + 公开分发仓 + 非商业许可**三件套：

| 角色 | 仓库 | 可见性 | 内容 |
|---|---|---|---|
| 开发仓 | `zer0-lyz/connector-suite-dsh` | **PRIVATE** | 全部源码 + 测试 + 文档 + CI |
| 分发仓 | `zer0-lyz/connector-suite-dsh-releases` | **PUBLIC** | 仅发行包内的可读源码与资源快照，不含开发历史 |
| 市场条目 | `awesome-dsh-plugin/awesome-dsh-plugin` | PUBLIC | `data/plugins/zer0-lyz__connector-suite-dsh-releases.yml` |

**分发仓是唯一的公开下载渠道。** npm 上没有发布过 `@local/connector-suite-dsh`（registry 返回 404），不要假设 npm 渠道存在。

### 硬性规则：版本升级必须同步分发仓

**任何一次版本号升级，提交 + tag 之后必须立刻完成分发同步，否则视为发布未完成。**

只做开发仓 commit/tag 而不同步分发仓 = 使用者装不到新版本，且公开渠道停留在带已知缺陷的旧版本。2026-12-15 的 v0.2.7 就漏了这一步（开发仓已 0.2.7，分发仓停在 0.2.6，缺失 `isExecutionResult` 与 `/pane/setup/trust` 两处修复），特此记录。

## 2. 分发同步的完整步骤

### 2.1 快照文件范围

分发仓快照 = 开发仓对应 commit 的文件树，**剔除**以下内容：

- `test/`（全部测试）
- `docs/`
- `.github/`（CI workflow）
- `.gitignore`、`.npmignore`
- 根目录的 `*.test.js`（`deepseekCatalog.test.js`、`xmlValidate.test.js`）
- `AGENTS.md`（本文件；开发仓的 Agent 约定，不在 `package.json` 的 `files` 里，不属于发行包）

其余文件**逐字节一致**（v0.2.6 时 52/53 一致，唯一例外是 `README.md`，见下）。

核对命令：

```bash
DEV=/Users/lin/Documents/deepseek-harness/plugins-src/connector-suite-dsh
git -C "$DEV" ls-tree -r --name-only <commit> | sort > /tmp/dev-files.txt
git -C /path/to/releases-clone ls-files | sort > /tmp/rel-files.txt
comm -23 /tmp/dev-files.txt /tmp/rel-files.txt   # 应只列出上面被剔除的文件
comm -13 /tmp/dev-files.txt /tmp/rel-files.txt   # 应为空
```

### 2.2 README.md 的特殊处理

分发仓的 `README.md` = 开发仓 `README.md` **在标题后插入一段发行仓说明**（开发仓没有这段）。同步时必须保留这段并把版本号、下载链接改成新版：

```markdown
> **发行仓库说明**：本仓库只包含发行包中的可读源码和资源，不含私有开发历史（开发仓库保持私有）。当前源码对应 **vX.Y.Z**，自该版本起适用个人非商业许可（见下方「许可 / License」与 [LICENSE](./LICENSE)）。
>
> 下载安装包：[vX.Y.Z](https://github.com/zer0-lyz/connector-suite-dsh-releases/releases/tag/vX.Y.Z) · [v0.2.4 历史测试包（MIT）](https://github.com/zer0-lyz/connector-suite-dsh-releases/releases/tag/v0.2.4)。v0.2.5 及更早版本依 MIT 发布，既有权利不受后续版本许可变更影响（历史 MIT 文本见 [LICENSE-MIT-LEGACY](./LICENSE-MIT-LEGACY)）。首次配置可能需要手动信任证书和加载项，请先在测试副本中使用。
```

### 2.3 LICENSE 不要跟着版本号改

`LICENSE` 里的「自 v0.2.6 起」和 `README.md` 里的「v0.2.6 起的新增材料适用上述条款」是**许可条款的生效版本**，不是当前版本号，升级版本时**不要改**。

`LICENSE` 与 `LICENSE-MIT-LEGACY` 两个文件在开发仓与分发仓之间必须逐字节一致。

### 2.4 版本号同步点

升级版本时以下位置必须全部同步（否则测试或宿主会读到旧值）：

| 文件 | 字段 |
|---|---|
| `package.json` | `"version"`（`routes.js` 的 `PRODUCT_VERSION` 唯一来源，面板与加载项「检查更新」都读它） |
| `assets/wps-addin/main.js` | `WPS_CONNECTOR_CLIENT_VERSION` |
| `assets/wps-addin/connectorSuiteUi.js` | `productVersion` |
| `assets/office-addin/connectorSuiteUi.js` | `productVersion` |
| `assets/wps-addin/pane.html` | 脚本 `?v=` 缓存标记 |
| `assets/wps-addin/runtime.html` | 脚本 `?v=` 缓存标记 |

**WPS 侧脚本内容变了就必须换缓存标记**，否则 WPS 宿主会读旧缓存。标记格式 `YYYYMMDD-dsh.N`（如 `20261215-dsh.4`）。

Office 侧的 `assets/office-addin/taskpane.js` 的 `OFFICE_CONNECTOR_CLIENT_VERSION` / `OFFICE_CONNECTOR_CLIENT_BUILD` 与 `assets/office-addin/taskpane.html` 的 `?v=` **历来独立于 package 版本**，不要顺手一起改。

测试断言同步点：`test/license.test.mjs`、`test/wps-product-identity.test.mjs`、`test/client-setup-ui.test.mjs`。

### 2.5 打包与上传 Release 资产

```bash
npm pack          # 产物名固定为 local-connector-suite-dsh-<version>.tgz
shasum -a 256 local-connector-suite-dsh-<version>.tgz
```

资产命名约定（沿用 v0.2.3/v0.2.4/v0.2.6）：`local-connector-suite-dsh-<version>.tgz`，上传到分发仓对应 tag 的 Release。

分发仓 tag 用轻量 tag 即可（历史 `v0.2.4`、`v0.2.6` 都是直接指向 commit 的轻量 tag，没有 tag 对象），commit 标题格式：`Publish v<version> distribution snapshot (noncommercial license)`。

### 2.6 更新市场条目

市场 listing 的 `tarball` 字段是**固定 URL**，指向分发仓 Release 资产，必须随版本更新：

```yaml
tarball: https://github.com/zer0-lyz/connector-suite-dsh-releases/releases/download/v<version>/local-connector-suite-dsh-<version>.tgz
```

改完提 PR 到 `awesome-dsh-plugin/awesome-dsh-plugin`。PR 需要 `workflow` scope 的 GitHub OAuth 授权（曾因缺 scope 被拦）。

### 2.7 发布前检查清单

- [ ] 开发仓 `node --test` 全绿（当前基线 168 tests / 154 pass / 0 fail / 14 skipped）
- [ ] `git diff --check` 干净
- [ ] 开发仓 commit + annotated tag 已推送
- [ ] 分发仓快照已同步，文件集合与内容核对通过
- [ ] 分发仓 README 的发行仓说明已更新到新版本
- [ ] tgz 已上传到分发仓 Release，匿名下载返回 HTTP 200
- [ ] 市场 listing `tarball` 已提 PR 更新
- [ ] 未在真实宿主验证的改动，要在 commit message 和对外说明里写明

## 3. 仓库内的其他约定

### 3.1 不要动这些文件

以下未跟踪文件是历史遗留，**不属于任何一次改动，不要删除、不要提交、不要格式化**：

- `__pycache__/`
- `http-bridge.ts`
- `restore-legacy-wps-v7.py`
- `test/restore-legacy-wps-v7-test.py`

### 3.2 打包产物不要提交

`npm pack` 生成的 `local-connector-suite-dsh-*.tgz` 未被 `.gitignore` 覆盖，会出现在 `git status` 未跟踪列表里。**只上传到 Release，不要 `git add`**。

### 3.3 保留旧插件

本项目是从旧的独立 WPS / Office 插件演进而来，旧插件必须保留，不要在修 bug 时顺手删除或改动。

### 3.4 测试不得触碰真实文档

代码测试只允许用 mock / 临时目录，**不得读写用户真实的 Office / WPS 文档和真实配置**。

### 3.5 Windows 脚本保持 BOM

`scripts/windows/connector-suite-cert.ps1` 必须以 UTF-8 BOM（`efbbbf`）开头，`test/windows-cert-script-encoding.test.mjs` 有断言。

### 3.6 提交范围要精确

提交时用 `git add <明确文件列表>`，不要 `git add -A` / `git add .`，避免把 3.1 / 3.2 的文件带进去。
