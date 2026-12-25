---
name: verify-ooxml-rule
description: 收集 OOXML 规范、实测真实 Office（Excel / PowerPoint / Word）样张并落盘 docs/research/ 与样张清单时使用；设计、新增或修改解析规则、属性映射或边界行为前加载。拆分 PR、迁移基线或重构涉及已有解析规则时，加载以判断证据复用范围。
---

# OOXML 规则验证与取证流程

本技能负责**收集一手规范、实测真实 Excel、落盘客观研究档案（`docs/research/`）与脱敏样张**，产出可直接指导 `docs/design/` 设计、代码实现与回归测试的客观证据包。

## 入口：核对已有证据与验证层级

- **先核对已有证据**：对照 `docs/research/`、既有样张与相关测试，逐条判断规则、输入条件与目标行为是否变化。
  - **规则未变且证据充分**：拆分 PR、迁移基线或重构时，已有规范出处、被测 Excel 版本与构建号、样张及观察结果可追溯且覆盖当前场景 → 直接复用结论，列出可复用档案与对应回归样张即可收口，无需重新制样或启动 Excel。
  - **规则新增/变化、证据缺失或相互矛盾**：确定下方验证层级后进入步骤 1–4；若后续回归与历史记录不一致，先查明差异再采用结论。
- **确定验证层级与测试目的**（按本次开发任务聚焦对应层级）：
  - **单 Part 声明（Part Model）**：核实单 Part 的真实语法、原始表达与局部宽严边界——聚焦元素顺序与基数、必填/可选属性、词法与枚举、原始编码与计量单位、Strict / Transitional 差异、`<extLst>` 扩展，以及“规范严但 Excel 宽”的真实写法（为 fail-fast 与忠实保留划界）；跨 Part 解引用、继承计算与默认值补全留给上层语义层。
  - **上层语义（Facade / 跨 Part）**：核实跨 Part 语义与推导规律——聚焦跨 Part 关系与索引语义、省略默认值、继承/层叠优先级、派生计算与舍入边界、原始声明与 Excel 对象模型观测值的对照（为原始表达保留与自定义表达确认提供依据），以及缺失 Part 或悬空引用时的 Excel 表现；已验证的单 Part 词法与元素顺序直接沿用既有结论。
  - 同时涉及两层时，先完成单 Part 声明取证，再完成上层语义取证，在研究档案中分开记录。

## 执行步骤

### 1. 收集规范一手条款（正文 + XSD）
定位所选层级在公开标准中的对应章节与 Schema（ECMA-376 Part 1/2/3/4、`[MS-XLSX]`、`[MS-OI29500]`；工作区具备本地离线标准归档时可优先核对原文，落盘文档只写公开条款号与公开 URL），记录该层所需的全部约束、默认值、Strict / Transitional 差异与规范留白。若规范正文与 XSD 不一致，并列记录两方条款。涉及枚举、数值档位或产品界面选项时，同步查阅 Microsoft Support 官方文档（含界面选项与配图），识别规范正文可能已随新版 Office 过时的取值约束。

**完成标准**：每条待定规则均具备规范正文与 XSD 出处，列出规范冲突点、疑似过时的正文取值约束与待实测边界清单。

### 2. 实测真实 Office 原生基线
在 macOS / Windows 上操作真机 Excel 制样、读数、重存、处理弹窗/异步刷新或核查脱敏时，先读取 [`references/excel-probing.md`](references/excel-probing.md)。针对 `.pptx` 样张在 macOS PowerPoint 上进行只读探测或重存对比时，使用配套脚本 `scripts/powerpoint-roundtrip.sh`（支持 `--no-save`、`--timeout <seconds>` 或 `POWERPOINT_ROUNDTRIP_TIMEOUT`，拒绝含宏 `.pptm`/`.potm`/`.ppsm`，经 LaunchServices 与 AppleScript 串行操作独立副本并在重存前将 `saved` 置为 `false` 强制落盘）。针对 `.docx` 样张在 macOS Word 上进行只读探测、重存对比或核查脱敏时，读取 [`references/word-probing.md`](references/word-probing.md) 并使用配套脚本 `scripts/word-roundtrip.sh`（支持 `--no-save`、`--timeout <seconds>` 或 `WORD_ROUNDTRIP_TIMEOUT`，拒绝含宏 `.docm`/`.dotm`）。

- 用真实 Office 应用（Excel / PowerPoint / Word 的界面或对象模型）构造覆盖正常路径与常见组合的原生样张：单 Part 声明层核对**实际写出的 XML**（标签、属性、命名空间、URI 大小写、子元素顺序、自闭合/空容器与默认值省略）；上层语义层同步记录 **对象模型观测值与原始 XML 的对照**。
- **macOS 自动化安全红线**：所有临时样张只放在系统临时目录（如 `/tmp`）并用 `rm -rf` 清理；统一经 `scripts/*-roundtrip.sh` 或「复制最小底稿到 `/tmp` → `open -g -a "<App>" "<副本绝对路径>"` → 核对已打开文档路径 → 编辑 → 原位 `save` → `close saving no`」操作。严禁调用 AppleScript `save as` / 直接 `open`，严禁写入 `~/Library/Containers/com.microsoft.*`、`~/Documents`、`~/Desktop`，严禁调用 `Finder` / `trash` 或在无文档时 `activate` Office。三份重存脚本默认后台打开，仅探测预期弹窗样本时传入 `--probe-dialogs`（前台打开，检测到弹窗时以非零状态退出并尽力清理，须检查 stderr 与残留弹窗）。
- **遇错即停并反馈**：自动化出现未预期失败（权限异常、未知弹窗、清理失败等）时立即停止并如实上报错误现场，禁止自行绕开脚本；确认根因与安全修法后，同步改进本技能与脚本。
- PowerPoint 可能在主窗口内嵌修复提示，脚本会跳过这类带工具栏和分离组的窗口。遇到 `OFFICE_OPEN_TIMEOUT` 时检查残留窗口，不能仅凭超时判定修复。仅当确认是预期的修复提示且提示中的完整路径与本次临时副本一致时，记录原文并选择“取消”，确认提示及副本窗口关闭后再清理。
- 原生写出与原生行为权重最高，代码实现必须无损兼容。
- **无本机 Office 环境降级**：无法运行对应桌面 Office 应用时，保留最小输入或确定性生成脚本，在档案中显式标注 `未实测` 及受限原因，与实测结论分开记录。

**完成标准**：所选层级下的原生场景具备可复核的最小样张（或确定性脚本）、XML / 对象模型观察结果及被测 Office 应用平台、版本号与构建号；环境受限时已显式标注 `未实测`。

### 3. 探索并实测分歧与缺失规则（条件步骤）
- **何时进入**：仅当步骤 1–2 暴露出**规范缺失/未说明**、**规范与 Excel 不一致**、**正文约束疑似随新版 Office 过时**、**多属性/跨 Part 语义歧义**、**第三方常见非原生写法**、**导出灰色边界（fail-fast vs 忠实保留）**或 **Strict / Transitional 差异**时进入本步。明确必 fail-fast 的底层词法/结构畸形（畸形 XML、损坏 ZIP、路径穿越、非法数字/枚举）与脱离真实导出场景的极端组合跳过本步，直接引用步骤 1 规范留给下游单元测试内联构造（仅在专门核实 Excel 是否弹窗修复时才进入本步）。
- **先核查被参考软件许可再提假设**：需要推导未明示的规则或算法时，可参考公开开源实现（如 Apache POI、openpyxl、LibreOffice 等）提出假设。参考前先核查被参考软件的许可证（优先宽松许可 MIT / BSD / Apache-2.0；对 MPL / LGPL / GPL / AGPL 等 copyleft 项目严格守住洁净室边界），仅提取规则假设，不复制或转译外部源码与受限数据表。
- **真实 Office 为唯一验证金标准**：基于正常母本或第三方最小生成件做单变量改动，用真实 Microsoft Excel / PowerPoint / Word 验证打开是否弹窗修复、对象模型读数与独立副本重存前后的 XML 差异（显式区分「正常识别并生效」「静默丢弃或改写」与「弹窗修复/拒收」）；对正文枚举或取值范围比 XSD 更窄、且可能随新版 Office 过时的属性，单变量改动须覆盖边界内极端值与边界外候选值；其他软件仅用于提供假设线索，不作为验证依据。
- **结论分流**：校验宽严按 [`docs/design/architecture.md`](../../../docs/design/architecture.md#part-model-校验宽严分级) 四级分级判定。原生写出与「规范内部宽严不一」的清晰结论记清样本口径与边界后自主推进；**第三方违反规范但 Office 无弹窗打开**的输入放行并写入所属 Part 的 `PartDiagnostic`（按 XSD 约束复用诊断码，以 `element` 与 `attribute` 记录 XML 本地名；新增诊断码或非标枚举涉及放宽必填字段类型时交维护者确认）；若实测出现 **Office 特殊或不合理行为**，或规则依赖**运行环境 / 区域文化（locale / culture）与难以精确确定**，同样在档案中显式标记并交维护者确认。

**完成标准**：每项待定分歧均具备单变量输入（或确定性脚本）、真机 Office 验证结果与明确归类（自主推进或标记交维护者确认）；未覆盖维度（含 Strict 写出、其他平台等）均显式标为未实测。

### 4. 落盘产出与开发交接
- **客观研究档案入 `docs/research/`**：按[研究档案规范](../../../docs/research/README.md)落盘并完成其落盘检查标准；三源冲突并列记录，规范允许但目标 Office 未写的形态作为合法边界参考。
- **样张脱敏、归档与清单校验**：原生样张优先入库，分歧实测仅留存具独立证据价值或复用的输入与重存件；按对应格式包的样张规则归档并登记母本与改动（[XLSX 样张规则](../../../packages/xlsx/tests/fixtures/README.md)、[PPTX 样张规则](../../../packages/pptx/tests/fixtures/README.md)；经 Excel 宿主验证的 DrawingML / OPC 样张当前归档在 XLSX 目录，其他格式待对应格式包建立后沿用相同结构）；`.xlsx`/`.pptx` 按 [`references/excel-probing.md`](references/excel-probing.md)、`.docx` 按 [`references/word-probing.md`](references/word-probing.md) 脱敏清单清理后重新验证，运行样张清单一致性测试确认路径一一对应。
- **交接下游开发（本技能收口）**：输出可直接指导设计与编码的证据摘要（所选层级的规范与实测结论、冲突点、需维护者确认项、可复用与新增样张路径、未实测范围）。后续 `docs/design/` 编写、高风险与自定义表达确认、代码实现、单元测试/集成测试、全仓验证（`pnpm check` → `pnpm build` → `pnpm typecheck` → `pnpm test`）及 PR 证据声明，交回 [AGENTS.md](../../../AGENTS.md) 流程执行。

**完成标准**：`docs/research/` 通过研究档案落盘检查标准且覆盖所选层级的全部待证目标；所有入库样张已脱敏、登记准确并通过清单一致性测试；面向开发的证据摘要、需确认项与未实测范围明确交付。
