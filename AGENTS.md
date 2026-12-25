# ooxml-inspector 开发指引

只读 OOXML 检查库（纯 TypeScript pnpm monorepo），面向程序化读取、单元测试、评测系统与导出检查。

## 上下文指针（按触发分支读取）

- **术语与命名**：新增或修改公开类型、字段、文档前，读取 [CONTEXT.md](./CONTEXT.md)。
- **架构与包边界**：调整包划分、新增工作区包、界定分层职责或校验边界前，读取 [docs/design/architecture.md](./docs/design/architecture.md)。
- **XML 实现**：修改 `@ooxml-inspector/xml` 前，读取 [docs/design/xml.md](./docs/design/xml.md)。
- **OPC 实现**：修改 `@ooxml-inspector/opc` 前，读取 [docs/design/opc.md](./docs/design/opc.md)。
- **公式实现**：修改 `@ooxml-inspector/formula` 前，读取 [docs/design/formula.md](./docs/design/formula.md)。
- **DrawingML 实现**：修改 `@ooxml-inspector/drawingml` 前，读取 [docs/design/drawingml/README.md](./docs/design/drawingml/README.md)（按改动域继续读取 [main.md](./docs/design/drawingml/main.md) 或 [charts.md](./docs/design/drawingml/charts.md)）。
- **XLSX 实现**：修改 `@ooxml-inspector/xlsx` 前，读取 [docs/design/xlsx/README.md](./docs/design/xlsx/README.md)；修改 `src/parts/` 继续读取 `docs/design/xlsx/parts/` 对应专题，修改 `src/facade/` 继续读取 [facade/README.md](./docs/design/xlsx/facade/README.md) 及对应专题（`styles.md` / `formulas.md` / `drawing.md`）。
- **XLSX 样张**：新增、替换或移动测试样张前，读取 [样张来源与命名规则](./packages/xlsx/tests/fixtures/README.md)；提交前须通过清单一致性测试并同步相关测试与文档链接。
- **PPTX 实现**：修改 `@ooxml-inspector/pptx` 前，读取 [docs/design/pptx/README.md](./docs/design/pptx/README.md)（Facade 专项见 [facade.md](./docs/design/pptx/facade.md)）。
- **PPTX 样张**：新增、替换或移动 PPTX 测试样张前，读取 [PPTX 样张来源与命名规则](./packages/pptx/tests/fixtures/README.md)；提交前须通过清单一致性测试并同步相关测试与文档链接。
- **DOCX 实现**：修改 `@ooxml-inspector/docx` 前，读取 [docs/design/docx/README.md](./docs/design/docx/README.md)（Facade 专项见 [facade.md](./docs/design/docx/facade.md)）。
- **DOCX 样张**：新增、替换或移动 DOCX 测试样张前，读取 [DOCX 样张来源与命名规则](./packages/docx/tests/fixtures/README.md)；提交前须通过清单一致性测试并同步相关测试与文档链接。
- **规范调研与规则验证**：核对、新增或修改 OOXML / Excel / PowerPoint / Word 行为规则，或在拆分 PR、迁移基线、重构时处理已有解析规则前，查阅 [docs/research/README.md](./docs/research/README.md) 并加载 [verify-ooxml-rule](./.agents/skills/verify-ooxml-rule/SKILL.md)，判断哪些证据可复用、哪些场景需补测；客观事实入 `docs/research/`，代码设计入 `docs/design/`。
- **发版与打包**：升级版本、发布 Insider/公网包或排查发布体检前，读取 [docs/release.md](./docs/release.md)。

## 硬约束

- **按标准严格单向分层**：每个包只承担对应标准或子规范的单一职责，保持单向依赖（`xml` → `opc` → `drawingml` 等共享子规范 → `xlsx` 等格式包 → `ooxml-inspector` 总入口）；格式包对外提供单入口封装，详细边界见 [docs/design/architecture.md](./docs/design/architecture.md)。
- **统一 XML 底座与纯 TS 只读**：全仓库仅 `@ooxml-inspector/xml` 直接封装 `saxes`，其余包一律经 `@ooxml-inspector/xml` 读取 XML；保持纯 TypeScript 只读实现与轻量纯 JS 依赖（`fflate`、`saxes`），不引入原生编译依赖，不承担写入、求值或渲染职责。
- **流式直出 Part Model，Part 级按需 XML Tree**：OPC、DrawingML 与格式解析器统一经 `readXml` / `readXmlBytes` 流式产出纯只读数据对象，常规子元素不持有 `XmlNode`；仅在 Part 级对象按需懒解析并缓存 `xmlDocument(): XmlDocument`；Part 与已建模子元素的 `<extLst>` 中，未建模扩展以独立 `XmlNode` 无损保留。
- **分层职责与 fail-fast**：各层在职责范围内发现违规时立即抛出类型化错误。**Part Model** 忠实保留单个 Part 的声明，只校验结构、词法类型与局部声明约束，规范与真实 Office 分歧时按[校验宽严分级](./docs/design/architecture.md#part-model-校验宽严分级)裁决；跨 Part 解引用、引用有效性、样式继承、主题色推导等语义检查归 **Facade** 按需执行，避免因语义问题拒收可解析的 Part。
- **Part Model 省略规则**：默认区分省略与显式声明。将不同 XML 写法统一建模前，先读[等价性判定条件](./docs/design/architecture.md#part-model-的省略规则)，按 [verify-ooxml-rule](./.agents/skills/verify-ooxml-rule/SKILL.md) 核对证据。
- **命名贴近 OOXML**：内部类型、变量与属性命名直接遵循 OOXML 规范术语；公开 API（`@public`）优先贴近 OOXML，命名与契约变更按[推进与完成标准](#推进与完成标准)审阅。
- **Facade 语义与原始表达**：设计或调整 Facade 公开 API，或处理 `mc:AlternateContent` 前，先读[Facade 设计通用规范](./docs/design/architecture.md#facade-设计通用规范)与[MCE 建模约定](./docs/design/architecture.md#mcemcalternatecontent建模约定)。Facade 的默认值补全、引用解析和派生计算以 OOXML 规范及 `docs/research/` 的实测结论为依据；依据不足时先自主调研验证。暴露已有 OOXML 属性时，优先保留规范名称、值类型、编码和计量单位，确需转换表达方式（如将 `textRotation` 的 `120` 转为 `-30`）时须说明依据并经维护者确认。
- **最小公开导出面**：各包 `src/index.ts` 只导出约定公开 API 并显式标注 `@public`，内部实现保持包内私有，测试直接从内部模块路径导入。
- **1.0.0 前兼容性原则**：在发布 `1.0.0` 之前不承诺向后兼容；演进、重构与修复直接采用当前最合理的抽象与公开契约，并同步清理旧命名与旧接口，不为历史写法保留兼容垫片或弃用别名。
- **公开仓库卫生与语言规范**：
  - 内部设计文档、调研档案、源码注释与测试说明使用中文；每个公开包维护中英双语 `README.md`（英文）与 `README.zh-CN.md`（中文）。
  - 提交信息和 PR 标题使用英文；PR 正文可按作者语言偏好撰写。
  - 提交内容（源码、注释、测试与文档）仅引用仓库内已跟踪文件的相对路径、公开包名与公开标准 URL，不引用未提交的本地文件或本机路径；源码注释只客观描述当前行为，不写排期或阶段词；暂存改动时显式指定目标文件，避免误带入本地草稿。

## 推进与完成标准

- 按设计文档中的层级和模块依赖关系自底向上实现，优先推进重要且依赖已满足的模块。
- 改变架构边界、引入或调整公共抽象、改变核心语义，或涉及难以逆转的设计决策时，先提交方案，待维护者确认后再实现受影响部分。
- 新增或扩展 Facade 公开 API 前，先提交最小契约草案与错误边界经维护者确认；依赖启发式规则、存在多策略取舍或未完成边界实测的便捷接口不写入已确认契约，作为候选建议单列（说明场景、前提与替代路径）供维护者决定。
- 其余沿用既有设计或仅涉及局部、可逆取舍的变更可自主实现；常规公开命名随 PR 审阅，并在 PR 中说明关键取舍及依据。
- 每完成一个可独立审阅的模块，核对相对目标分支的完整差异，补齐自构造单元测试及适用的集成测试与文档：同步更新源码 JSDoc、`docs/design/` 及适用的 `packages/ooxml-inspector` 聚合导出；包双语 README 仅在新增顶层入口、整份 OOXML Part、重大能力域或易误用边界时更新（字段、扩展分支与细粒度规则留在 `.d.ts` 与 `docs/design/`），根 `README*` 与 `packages/ooxml-inspector/README*` 仅在新增格式/子包或调整顶层入口时更新。按 `pnpm check` → `pnpm build` → `pnpm typecheck` → `pnpm test` 顺序跑通全量验证（包间导出指向 `dist/`，须先 `build` 再 `typecheck` 与 `test`）后提 PR。
- 等待审阅期间可继续推进其他独立模块。每个 PR 均须经维护者单独确认后才能合入。
