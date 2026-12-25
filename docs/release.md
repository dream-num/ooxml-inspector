# Release Guide

本仓库采用「先发 Insider 自测 -> 再提升公网 -> 成功后打不可变 Tag」的发布流程，基于标准 `pnpm-workspace.yaml` 自动发现所有非 `private` 工作区包并按固定版本号统一发布（无需维护额外发布单元清单）。

## 发布通道说明（统一入口：`Release to Insider NPM`）

| 自动识别通道 | `version` 输入 | 允许分支 | 能否提升到公网 |
| :--- | :--- | :--- | :--- |
| **`candidate`**（`latest` / `rc` / `beta` / `alpha`） | 留空，或与 `package.json` 完全一致的正式/预发布 SemVer | `main` 或 `release/*` | **可以** |
| **`insiders`**（主线内测） | `X.Y.Z-insiders.<id>` | 仅 `main` | **禁止** |
| **`dev`**（功能联调） | `X.Y.Z-dev.<id>` | 非 `main` 分支 | **禁止** |

## 正式 / 预发布操作步骤

1. **升级代码版本号**：
   - 在 `main` 上手动触发 `Bump Release Version`（`.github/workflows/bump-version.yml`），输入精确目标 SemVer（如 `0.1.0-rc.1`、`0.1.1`、`0.2.0`）。
   - CI 会按 `pnpm-workspace.yaml` 自动发现全部公开包统一升版并创建自动合入 PR，等待合入 `main`。
2. **发布候选包到 Insider NPM**：
   - 手动触发 `Release to Insider NPM`（`.github/workflows/release.yml`），保持 `version` 留空（或填入与 `package.json` 一致的版本号）。
   - CI 会依次执行格式化/Lint、构建、类型检查、测试、发布前体检与打包，然后通过 OIDC 发布到内部 Insider NPM 并上传回执 Artifact（**此阶段不会创建 Git Tag**）。
3. **自测验证**：
   - 从 Insider NPM 安装该候选版本进行验证。
   - 若发现问题：撤回 Insider NPM 该版本槽位 -> 修复代码（保持同版本号；若 `main` 已合入无关提交则从原 commit 切 `release/X.Y.Z` 分支）-> 重新执行步骤 2。
4. **提升到公网 NPM**：
   - 自测通过后，在 `main` 上手动触发 `Promote Public NPM`（`.github/workflows/promote-public.yml`），填入目标版本号（如 `0.1.0`）。
   - CI 会校验回执与原始 `.tgz` 的 SHA-512 摘要一致，通过公开 Runner + npm OIDC Trusted Publisher（带 `--provenance`）推送到公网，并在发布成功后自动在对应 commit 上创建不可变 Tag `v<version>`。

## PR 阶段发布体检（`dream-num/release-actions/pack-npm-workspace@v1`）

每次 PR CI 都会自动验证以下约束：
- 基于 `pnpm-workspace.yaml` 发现的所有非 `private` 包保持统一的固定版本号；
- 每个公开包具备完整的 `repository`（匹配本仓库以支持 `--provenance`）、`publishConfig.access: "public"`、`files` 白名单，且无硬编码 `publishConfig.registry`；
- `pnpm pack` 产出的 tarball 包含全部 `exports` 目标文件，且不含未解析的 `workspace:*` 依赖。
