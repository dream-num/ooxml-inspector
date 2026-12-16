# Release Guide

本仓库采用「先发 Insider 自测 -> 再提升公网 -> 成功后打不可变 Tag」的发布流程。全部 5 个公开包作为同一个固定版本发布单元在 [`.github/release-units.json`](../.github/release-units.json) 中统一维护（新增未归属的公开包会在 PR CI 阶段自动拦截）。

## 发布通道说明（统一入口：`Release to Insider NPM`）

| `channel` 选择 | 允许分支 | 版本规则 | 能否提升到公网 |
| :--- | :--- | :--- | :--- |
| **`candidate`**（`latest` / `rc` / `beta` / `alpha`） | `main` 或 `release/*` | 严格使用 `package.json` 中的版本号，**禁止填写 override** | **可以** |
| **`insiders`**（主线内测） | 仅 `main` | 留空自动生成 `<X.Y.Z>-insiders.<YYYYMMDD>-<7sha>`，或通过 override 指定 | **禁止** |
| **`dev`**（功能联调） | 功能分支 | 留空自动生成 `<X.Y.Z>-dev.<branch>-<7sha>`，或通过 override 指定 | **禁止** |

## 正式 / 预发布操作步骤

1. **升级代码版本号**：
   - 在 `main` 上手动触发 `Bump Release Version`（`.github/workflows/bump-version.yml`），选择 `patch` / `minor` / `major`（仅限从稳定版升级）或 `custom` + 精确版本号（如 `0.1.0-rc.1` / `0.1.0`）。
   - 等待自动生成的版本 PR 合入 `main`。
2. **发布候选包到 Insider NPM**：
   - 手动触发 `Release to Insider NPM`（`.github/workflows/release.yml`），选择 `channel: candidate` 并保持 `ooxml_inspector_override` 为空。
   - CI 会依次执行格式化/Lint、类型检查、构建、测试、发布前体检与打包，然后通过 OIDC 发布到内部 Insider NPM 并上传回执 Artifact（**此阶段不会创建 Git Tag**）。
3. **自测验证**：
   - 从 Insider NPM 安装该候选版本进行验证。
   - 若发现问题：撤回 Insider NPM 该版本槽位 -> 修复代码（保持同版本号；若 `main` 已合入无关提交则从原 commit 切 `release/X.Y.Z` 分支）-> 重新执行步骤 2。
4. **提升到公网 NPM**：
   - 自测通过后，在 `main` 上手动触发 `Promote Public NPM`（`.github/workflows/promote-public.yml`），填入目标版本号（如 `0.1.0`）。
   - CI 会校验回执与原始 `.tgz` 的 SHA-512 摘要一致，通过公开 Runner + npm OIDC Trusted Publisher（带 `--provenance`）推送到公网，并在发布成功后自动在对应 commit 上创建不可变 Tag `v<version>`。

## PR 阶段发布体检（`scripts/check-release-readiness.mjs`）

每次 PR CI 都会自动验证以下约束：
- `.github/release-units.json` 覆盖所有非 `private` 工作区包，且同单元内版本号一致；
- 每个公开包具备完整的 `repository`（匹配本仓库以支持 `--provenance`）、`publishConfig.access: "public"`、`sideEffects`、`license`、`description`，且无硬编码 `publishConfig.registry`；
- 构建产物完整（所有 `exports` 目标文件存在）且 `pnpm pack` 产出的 tarball 不含未解析的 `workspace:*` 依赖、测试文件、文档或图片；
- 公开文档不泄露内部源或私有仓库链接。
