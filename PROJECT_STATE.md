# 款路资金分析项目交接

<!-- KUANLU-HANDOFF-BEGIN KL-20261210-01 -->

## 项目与版本

- 目标项目为 Codex「资金分析」，工作目录 `D:\codex\zjfx`。本次交接日期为 2026-12-10。
- 款路资金分析是从《不做笔录》拆出的独立 Electron 应用，当前迁入版本为 0.1.0。
- 来源目录为本机 `C:\Users\20200\.gemini\antigravity\scratch\kuanlu`。本次复制源码、锁文件、测试、随包资源与构建脚本，逐个核对 45 个文件的 SHA-256。
- 目标目录当前没有 Git 仓库。本次复制保留原目录。依赖目录 `node_modules`、生成目录 `dist`、用户数据库、真实账单和凭据未复制。

## 已完成与已验证

- 支持银行及支付流水导入、单笔及批量上下游追查、候选和断链提示、原始行回查、混同资金区间估算、汇款台账、复核和报表导出。
- 支持从《不做笔录》1.0.33 的备份与恢复页面导出密码保护的 `.kuanlu` 包，在款路中按记录 ID 去重导入。保留源应用的历史资金数据。
- 0.1.0 的 Windows x64 安装包此前已发布，下载入口 https://vps.20000903.xyz/kuanlu/ 。本次未修改发布服务。
- 已在目标目录执行 `npm test`，23 项全部通过。本次未在新目录重打安装包或重新验证桌面启动。

## 关键文件与续做入口

- `package.json`、`package-lock.json` 定义版本、命令与依赖。
- `main.cjs`、`preload.cjs` 和 `renderer.js` 管理 Electron 入口及前端桥接。资金分析核心在 `lib/bzl-zijin.js`。
- `lib/funds-store.cjs`、`lib/windows-key.cjs`、`lib/funds-transfer.cjs` 负责本地加密存储和迁移包。
- 开发启动可执行 `npm ci` 后运行 `npm start`。Windows 打包入口为 `npm run build:win`。使用合成流水验收，按后续用户要求继续。
- Codex 项目已有接手对话「迁移款路资金分析项目」。源对话和接手对话均保留，接手对话尚未核验本文件。

<!-- KUANLU-HANDOFF-END KL-20261210-01 -->
