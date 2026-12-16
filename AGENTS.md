# ooxml-inspector 开发指引

面向程序化读取、单元测试、评测系统与导出检查的只读 OOXML 检查库（pnpm TypeScript monorepo）。

## 上下文指针（按触发分支读取）

- **术语与命名**：新增或修改公开类型、字段、文档前，读取 [CONTEXT.md](./CONTEXT.md) 并统一使用其中的规范词汇。
- **工程文档**：编写或自查 README、设计文档及开发者文档时使用 `writing-engineering-docs`。修改技能或 agent 指引时使用 `writing-for-agents`。缺少相应技能时，手动检查并说明检查方式。工程文档要对照完整章节与同级条目判断内容取舍，核实示例和事实依据。技能和指引要写清触发条件、执行步骤与完成标准。
- **架构与包边界**：调整包划分、新增工作区包或推进下一阶段前，读取 [docs/design/architecture.md](./docs/design/architecture.md)。
- **XML 实现**：实现或修改 `@ooxml-inspector/xml`（`readXml` / `readXmlBytes`、`XmlReader`、`XmlDocument`、`XmlNode`、`XmlError`）前，读取 [docs/design/xml.md](./docs/design/xml.md)。
- **OPC 实现**：实现或修改 `@ooxml-inspector/opc`（ZIP 解包、OPC 路径、`[Content_Types].xml`、`.rels`、错误码）前，读取 [docs/design/opc.md](./docs/design/opc.md)。
- **XLSX 实现**：实现或修改 `@ooxml-inspector/xlsx`（Part Model、Facade、XML Tree、错误码与实现顺序）前，读取 [docs/design/xlsx/README.md](./docs/design/xlsx/README.md)。
- **XLSX 样张**：新增、替换或移动样张前，先读[来源分类与命名规则](./packages/xlsx/tests/fixtures/README.md)。逐文件登记来源，人工修改或第三方生成的输入经 Excel 重存后仍须注明母本。提交前核对清单与文件一一对应，更新测试路径和文档链接。
- **规范调研与规则验证**：核对或新增 OOXML / Excel 行为规则前，查阅 `docs/research/` 并加载 [.agents/skills/verify-ooxml-rule/SKILL.md](./.agents/skills/verify-ooxml-rule/SKILL.md) 完成规范核对与真实 Excel 样张验证；客观规范与实测事实统一记录在 `docs/research/`，与 `docs/design/` 代码设计解耦。

## 硬约束

- **按标准与领域严格划界**：每个包只承担对应标准或子规范的单一职责，保持严格单向依赖（`@ooxml-inspector/xml` 纯 W3C XML → `@ooxml-inspector/opc` 纯 ECMA-376 Part 2 → 上层共享规范如 DrawingML/MCE 与格式层 `xlsx` 等 → 顶层聚合）；格式包对外提供单入口封装。
- **统一 XML 底层**：全仓库仅 `@ooxml-inspector/xml` 直接封装 `saxes`，其余所有包一律通过 `@ooxml-inspector/xml` 读取 XML。
- **纯只读与轻依赖**：仅提供只读检查能力，采用纯 TypeScript 实现，底层只引入轻量纯 JS 库（如 `fflate`、`saxes`），避免原生编译依赖与写入/求值/渲染职责。
- **流式解析直出纯数据 Part Model，仅 Part 级按需构建 XML Tree（`xmlDocument()`）**：所有 OPC 与格式解析器通过 `@ooxml-inspector/xml` 流式游标 API（`readXml` / `readXmlBytes`）直接构建纯只读数据对象，子元素对象一律不持有 `XmlNode`；仅在 Part 级对象（如 `ContentTypes`、`Workbook`、`Sheet`、`SharedStringsPart`、`StylesPart`）按需懒解析并缓存 `xmlDocument(): XmlDocument`。
- **Part Model 与 Facade 分离**：每个 XML Part 先按 OOXML 规范做 1:1 忠实只读翻译（保留缺失/显式声明差异，不做跨 Part 推断或继承覆盖）；跨 Part 解引用、样式继承层叠、主题色计算等高层语义能力作为 Facade 建立在 Part Model 内存对象之上。
- **命名贴近 OOXML**：内部类型、变量与属性命名直接遵循 OOXML 规范术语；公开 API（`@public`）优先贴近 OOXML，并在新增或修改公开命名前交由维护者 review。
- **最小公开导出面**：每个包的根入口 `src/index.ts` 只导出对应设计文档中约定的公开 API，且所有公开导出的类型、类与函数均显式标注 `@public` JSDoc 标签；内部实现与辅助函数保持包内私有，测试文件直接从对应内部模块路径导入。
- **第一阶段快速失败（fail-fast）**：遇到损坏 ZIP、路径穿越、重复条目、缺失 `[Content_Types].xml`、畸形 XML 或非法规范值时直接抛出类型化错误，保留原始事实。
- **公开仓库卫生**：仓库内部设计文档、注释与测试说明使用中文，每个子包维护中英双语 `README.md`（英文）与 `README.zh-CN.md`（中文）；仅引用本仓库相对路径、公开包名与公开标准 URL，源码注释只客观描述当前行为，不写排期或阶段词。
- **提交信息和 PR 标题使用英文**。PR 正文可按作者的语言偏好撰写。

## 推进与完成标准

- 按设计文档中的层级与子模块顺序自底向上逐块实现（`xml` → `opc` → `xlsx`）；每完成一个小模块、补齐自构造单元测试且 `check`、`typecheck`、`test` 与 `build` 全部通过后，立即停下交由维护者 review，确认后再进入下一块。

## PR 独立审查

1. **作者自查**。对照最新目标分支确认本次改动、适用规范与验证结果。PR 说明中写清范围、设计取舍、证据和未验证项。
2. **独立审查**。代码变更交给独立代码审查会话。凡涉及面向读者的工程文档，包括随代码修改的说明、研究记录和样张清单，另开会话使用 `review-engineering-docs` 审查文档，分别报告内容取舍与事实依据。仅改文档也执行该环节。技能不可用时，由独立审查者按仓库规范核对这两项并说明替代方式。
3. **隔离上下文**。由未参与实现的审查者从空白会话开始，各会话互不继承历史。工作流或技能预先选定，外部 PR 审查只传 PR 链接。作者自查、继承上下文的复核和 CI 均不能替代独立审查。
4. **交维护者确认**。作者逐条核实意见，修正后复核受影响的变更。列出审查版本、代码与文档各自的结论、未采纳原因和未完成项。未执行的审查明确标为未执行，合入前由维护者确认。
