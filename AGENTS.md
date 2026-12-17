# ooxml-inspector 开发指引

面向程序化读取、单元测试、评测系统与导出检查的只读 OOXML 检查库（pnpm TypeScript monorepo）。

## 上下文指针（按触发分支读取）

- **术语与命名**：新增或修改公开类型、字段、文档前，读取 [CONTEXT.md](./CONTEXT.md) 并统一使用其中的规范词汇。
- **架构与包边界**：调整包划分、新增工作区包、确定校验职责或推进下一阶段前，读取 [docs/design/architecture.md](./docs/design/architecture.md)。
- **XML 实现**：实现或修改 `@ooxml-inspector/xml`（`readXml` / `readXmlBytes`、`XmlReader`、`XmlDocument`、`XmlNode`、`XmlError`）前，读取 [docs/design/xml.md](./docs/design/xml.md)。
- **OPC 实现**：实现或修改 `@ooxml-inspector/opc`（ZIP 解包、OPC 路径、`[Content_Types].xml`、`.rels`、错误码）前，读取 [docs/design/opc.md](./docs/design/opc.md)。
- **XLSX 实现**：实现或修改 `@ooxml-inspector/xlsx`（Part Model、Facade、XML Tree、错误码与实现顺序）前，读取 [docs/design/xlsx/README.md](./docs/design/xlsx/README.md)。
- **XLSX 样张**：新增、替换或移动样张前，先读[来源分类与命名规则](./packages/xlsx/tests/fixtures/README.md)。逐文件登记来源，人工修改或第三方生成的输入经 Excel 重存后仍须注明母本。提交前核对清单与文件一一对应，更新测试路径和文档链接。
- **规范调研与规则验证**：核对、新增或修改 OOXML / Excel 行为规则，或在拆分 PR、迁移基线、重构时处理已有解析规则，均须查阅 `docs/research/` 并加载 [verify-ooxml-rule](./.agents/skills/verify-ooxml-rule/SKILL.md)，判断哪些证据可复用、哪些场景需补测。客观规范与实测事实记录在 `docs/research/`，与 `docs/design/` 的代码设计解耦。

## 硬约束

- **按标准与领域严格划界**：每个包只承担对应标准或子规范的单一职责，保持严格单向依赖（`@ooxml-inspector/xml` 纯 W3C XML → `@ooxml-inspector/opc` 纯 ECMA-376 Part 2 → 上层共享规范如 DrawingML/MCE 与格式层 `xlsx` 等 → 顶层聚合）；格式包对外提供单入口封装。
- **统一 XML 底层**：全仓库仅 `@ooxml-inspector/xml` 直接封装 `saxes`，其余所有包一律通过 `@ooxml-inspector/xml` 读取 XML。
- **纯只读与轻依赖**：仅提供只读检查能力，采用纯 TypeScript 实现，底层只引入轻量纯 JS 库（如 `fflate`、`saxes`），避免原生编译依赖与写入/求值/渲染职责。
- **流式解析直出纯数据 Part Model，仅 Part 级按需构建 XML Tree（`xmlDocument()`）**：所有 OPC 与格式解析器通过 `@ooxml-inspector/xml` 流式游标 API（`readXml` / `readXmlBytes`）直接构建纯只读数据对象，子元素对象一律不持有 `XmlNode`；仅在 Part 级对象（如 `ContentTypes`、`Workbook`、`Sheet`、`SharedStringsPart`、`StylesPart`）按需懒解析并缓存 `xmlDocument(): XmlDocument`。
- **Part Model** 忠实保留单个 Part 的声明，区分省略与显式值，只校验结构、值类型和局部声明约束。语义约束由 **Facade** 按需检查，包括引用目标是否有效、公式所指区域是否符合要求。跨 Part 解引用、样式继承与主题色计算也归 Facade。
- **命名贴近 OOXML**。内部类型、变量与属性命名直接遵循 OOXML 规范术语。公开 API（`@public`）优先贴近 OOXML，命名与契约变更按[推进与完成标准](#推进与完成标准)审阅。
- **保留 OOXML 原始表达**：Facade 暴露已有属性时，默认保留规范名称、值类型、编码、计量单位及省略状态。不得为方便调用自行转换枚举、重编码数值（如将 `textRotation` 的 `120` 改为 `-30`）、换算单位、归一化表示或补全默认值。派生语义优先通过独立且含义明确的 API 提供，并保留原始声明的查询入口。
- **语义转换须逐项确认**：公开 API 新增或改变语义转换、默认值策略或派生计算时，设计阶段须逐项说明原始表达、拟提供的表达、转换依据及必要性，经维护者逐项明确确认后再实施。整体方案获批、授权自主推进或已有类似先例均不能替代确认。按规范解析数据类型（如布尔值 `0`、`1`）和直接解引用（如按 `fontId` 查找字体）无需此项确认。
- **最小公开导出面**：每个包的根入口 `src/index.ts` 只导出对应设计文档中约定的公开 API，且所有公开导出的类型、类与函数均显式标注 `@public` JSDoc 标签；内部实现与辅助函数保持包内私有，测试文件直接从对应内部模块路径导入。
- 各层在职责范围内**快速失败（fail-fast）**，发现违规时立即抛出类型化错误。损坏的 ZIP、路径穿越、重复条目、缺失 `[Content_Types].xml` 和畸形 XML 在读取时即报错。保留可解析的原始声明，避免因语义问题拒绝整个 Part。
- **公开仓库卫生**：仓库内部设计文档、注释与测试说明使用中文，每个子包维护中英双语 `README.md`（英文）与 `README.zh-CN.md`（中文）；仅引用本仓库相对路径、公开包名与公开标准 URL，源码注释只客观描述当前行为，不写排期或阶段词。
- **提交信息和 PR 标题使用英文**。PR 正文可按作者的语言偏好撰写。

## 推进与完成标准

- 按设计文档中的层级和模块依赖关系自底向上实现，优先推进重要且依赖已满足的模块。
- 改变架构边界、引入或调整公共抽象、改变核心语义，或涉及难以逆转的设计决策时，先提交方案，待维护者确认后再实现受影响部分。公开 API 的语义转换、默认值策略和派生计算仍按上文「语义转换须逐项确认」执行。
- 其余沿用既有设计或仅涉及局部、可逆取舍的变更可自主实现。常规公开命名随 PR 审阅，在 PR 中说明关键取舍及依据。
- 每完成一个可独立审阅的模块，核对相对目标分支的完整差异，补齐自构造单元测试及适用的集成测试和文档，确保 `check`、`build`、`typecheck` 和 `test` 全部通过后提 PR。
- 等待审阅期间可继续推进其他独立模块。每个 PR 均须经维护者单独确认后才能合入。
