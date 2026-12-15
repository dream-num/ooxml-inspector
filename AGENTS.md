# ooxml-inspector 开发指引

面向程序化读取、单元测试、评测系统与导出检查的只读 OOXML 检查库（pnpm TypeScript monorepo）。

## 上下文指针（按触发分支读取）

- **术语与命名**：新增或修改公开类型、字段、文档前，读取 [CONTEXT.md](./CONTEXT.md) 并统一使用其中的规范词汇。
- **架构与包边界**：调整包划分、新增工作区包或推进下一阶段前，读取 [docs/design/architecture.md](./docs/design/architecture.md)。
- **XML 实现**：实现或修改 `@ooxml-inspector/xml`（`XmlDocument`、`XmlNode`、`XmlError`）前，读取 [docs/design/xml.md](./docs/design/xml.md)。
- **OPC 实现**：实现或修改 `@ooxml-inspector/opc`（ZIP 解包、OPC 路径、`[Content_Types].xml`、`.rels`、错误码）前，读取 [docs/design/opc.md](./docs/design/opc.md)。
- **XLSX 实现**：实现或修改 `@ooxml-inspector/xlsx`（代码分层、公开 API、错误码与实现顺序）前，读取 [docs/design/xlsx/README.md](./docs/design/xlsx/README.md)。
- **规范调研与规则验证**：核对或新增 OOXML / Excel 行为规则前，查阅 `docs/research/` 并加载 [.agents/skills/verify-ooxml-rule/SKILL.md](./.agents/skills/verify-ooxml-rule/SKILL.md) 完成规范核对与真实 Excel 样张验证；客观规范与实测事实统一记录在 `docs/research/`，与 `docs/design/` 代码设计解耦。

## 硬约束

- **按标准与领域严格划界**：每个包只承担对应标准或子规范的单一职责，保持严格单向依赖（`@ooxml-inspector/xml` 纯 W3C XML → `@ooxml-inspector/opc` 纯 ECMA-376 Part 2 → 上层共享规范如 DrawingML/MCE 与格式层 `xlsx` 等 → 顶层聚合）；格式包对外提供单入口封装。
- **统一 XML 底层**：全仓库仅 `@ooxml-inspector/xml` 直接封装 `saxes`，其余所有包通过 `@ooxml-inspector/xml` 读取 XML。
- **纯只读与轻依赖**：仅提供只读检查能力，采用纯 TypeScript 实现，底层只引入轻量纯 JS 库（如 `fflate`、`saxes`），避免原生编译依赖与写入/求值/渲染职责。
- **单模型 + `rawXml` 透传**：领域对象直接承载解析后的语义字段，并通过 `rawXml` 暴露底层 `XmlNode` / `XmlDocument`。
- **命名贴近 OOXML**：内部类型、变量与属性命名直接遵循 OOXML 规范术语；公开 API（`@public`）在主流库习惯与 OOXML 术语之间做权衡时优先贴近 OOXML，并在新增或修改公开命名前交由维护者 review。
- **最小公开导出面**：每个包的根入口 `src/index.ts` 只导出对应设计文档中约定的公开 API，且所有公开导出的类型、类与函数均显式标注 `@public` JSDoc 标签；内部实现与辅助函数保持包内私有，测试文件直接从对应内部模块路径导入。
- **第一阶段快速失败（fail-fast）**：遇到损坏 ZIP、路径穿越、重复条目、缺失 `[Content_Types].xml` 或畸形 XML 时直接抛出类型化错误，保留原始事实。
- **公开仓库卫生**：仓库内部设计文档、注释与测试说明使用中文，每个子包维护中英双语 `README.md`（英文）与 `README.zh-CN.md`（中文）；仅引用本仓库相对路径、公开包名与公开标准 URL，源码注释只客观描述当前行为，不写排期或阶段词。

## 推进与完成标准

- 按设计文档中的子模块顺序逐块实现；每完成一个小模块、补齐自构造单元测试且 `check`、`typecheck`、`test` 与 `build` 全部通过后，立即停下交由维护者 review，确认后再进入下一块。
