# OOXML Inspector 整体架构设计

`ooxml-inspector` 是用纯 TypeScript 实现的只读 OOXML 检查库，面向程序化读取、单元测试、评测系统与导出产物校验。核心架构由四条原则定义：

1. **既提供高层语义，又无损保留底层细节**：面向使用方提供 **Facade · Part Model · XML Tree** 三层渐进检查视图——常规查询走 Facade，核对原始 OOXML 属性走 1:1 Part Model，检查未建模区块或扩展时按需下钻到 XML Tree（配合底层 OPC `Package`）。
2. **流式解析直出纯只读 Part Model**：基于 `@ooxml-inspector/xml` 的零树流式 API 直接把每个 XML Part 翻译为 1:1 忠实于 OOXML 规范的强类型纯数据对象，避免大文件下中间 `XmlNode` 树常驻内存。
3. **仅 Part 级按需构建 XML Tree**：子元素对象保持纯数据不持有 `XmlNode`；仅在 Part 级顶层对象（如 `ContentTypes`、`FWorkbook`、`FWorksheet`、`FChartsheet`、`StylesPart`）按需懒解析并缓存完整 `XmlDocument`（`xmlDocument()`），平时零树开销，访问时命名空间上下文完备。
4. **Part Model 与 Facade 职责分离**：Part Model 按规范无损翻译单个 Part；跨 Part 解引用、继承与层叠计算、内建查表与主题色推导全部作为运行在内存模型之上的 Facade 能力，不重新解析 XML，也不改变原始事实。

全文使用 [CONTEXT.md](../../CONTEXT.md) 定义的规范术语。

## 1. 架构与标准分层

按 W3C XML 1.0 → ECMA-376 Part 2（OPC）→ 共享子规范 → 具体 Office 领域（Part 1/3/4）组织为严格单向依赖的 pnpm TypeScript workspace：

```mermaid
flowchart TB
    subgraph entry["总入口层"]
        entryPkg["ooxml-inspector (多格式聚合入口，后续按需附带 CLI)"]
    end

    subgraph formats["格式领域层 (面向用户的直接入口)"]
        xlsx["@ooxml-inspector/xlsx (Excel: Facade + Part Model + 按需 XML Tree)"]
        docx["@ooxml-inspector/docx (Word: Facade + Part Model + 按需 XML Tree)"]
        pptx["@ooxml-inspector/pptx (PowerPoint: Facade + Part Model + 按需 XML Tree)"]
    end

    subgraph shared["跨格式内部共享层 (按需独立成包，不面向终端用户)"]
        drawingml["@ooxml-inspector/drawingml (a: 主题/通用基元 + c: 图表 + cx: 扩展图表)"]
    end

    subgraph foundation["底层基础层 (按标准分层，内部依赖，高级场景可单独使用)"]
        formula["@ooxml-inspector/formula (零依赖 SpreadsheetML 公式: 词法 / AST / 偏移)"]
        opc["@ooxml-inspector/opc (纯 ECMA-376 Part 2 OPC 容器)"]
        xml["@ooxml-inspector/xml (纯 W3C XML 1.0: 流式解析 + 按需只读树)"]
        opc --> xml
    end

    entryPkg --> xlsx
    entryPkg --> docx
    entryPkg --> pptx
    entryPkg --> foundation
    pptx --> drawingml
    docx --> drawingml
    formats --> opc
    formats --> xml
    xlsx --> drawingml
    xlsx --> formula
    drawingml --> opc
    drawingml --> xml
```

各层职责与用户可见度：

- **底层基础层**：
  - `@ooxml-inspector/xml`：全仓库唯一的 XML 读取底座，基于 `saxes` 提供**零树同步流式游标（`readXml` / `readXmlBytes`、`XmlReader`）**作为主路径，同时提供按需构建的只读树 `XmlDocument` / `XmlNode` 给 Part 级 `xmlDocument()` 与独立 XML 检查使用，详见 [xml.md](./xml.md)。
  - `@ooxml-inspector/opc`：基于 ECMA-376 Part 2 的纯 OPC 容器包，使用 `@ooxml-inspector/xml` 流式解析 `[Content_Types].xml` 与 `.rels`，格式中立，详见 [opc.md](./opc.md)。
  - `@ooxml-inspector/formula`：零运行时依赖的纯 TypeScript SpreadsheetML 公式基础包，提供无损 A1 词法扫描、只读 AST 解析与无损引用偏移，详见 [formula.md](./formula.md)。
- **跨格式内部共享层**：
  - 跨文档共享的 Office 子规范（如 DrawingML 与 Part 3 MCE）按标准拆为内部共享包，避免混入基础层或单个格式包；终端用户只通过格式包或 `ooxml-inspector` 访问，不直接依赖共享层。
  - `@ooxml-inspector/drawingml` 按命名空间负责 ECMA-376 的 **DrawingML Main（`a:`，§20.1）**、**DrawingML Diagram（`dgm:`，§21.4）**、**DrawingML Chart（`c:`，§21.2）** 与 MS-ODRAWXML 的 **图示绘图（`dsp:`，§2.10）**、**图示布局扩展（§2.28、§2.32）**、**图表样式与配色（`cs:`，§5.15）** 和 **ChartEx（`cx:`，§5.22）**，向格式包提供两类流式 API：独立 Part 解析器（`parseThemePart`、`parseThemeOverridePart`、`parseTableStylesPart`、`parseDiagramDataPart`、`parseDiagramDrawingPart`、`parseDiagramLayoutPart`、`parseDiagramColorsPart`、`parseDiagramQuickStylePart`、`parseChartPart`、`parseChartExPart`、`parseChartStylePart`、`parseChartColorStylePart`）与不限定外层宿主容器标签的子树流式读取器（`readDrawingColor`、`readDrawingShapeProperties`、`readDrawingBlipFill`、`readDrawingTextBody` 等），详见 [drawingml/README.md](./drawingml/README.md)。各格式专属锚点与外壳（Excel `xdr:` SpreadsheetML Drawing、Word `wp:`、PPT `p:`）及格式专属映射（如 Excel `StyleColor.theme` 0–11 索引映射）留在对应格式包内，格式包按需重导出返回值涉及的纯数据类型、`DrawingMlError` 与 `drawingTextBodyToPlainText`。
- **格式领域层（`@ooxml-inspector/xlsx`、`@ooxml-inspector/pptx` 及 `@ooxml-inspector/docx`）**：
  - 面向用户的直接入口，内部组合基础包，按 **Facade（高层语义）→ Part Model（OOXML 忠实模型）→ XML Tree（Part 级按需 `XmlDocument`）** 组织检查视图，详见 [xlsx/README.md](./xlsx/README.md)、[pptx/README.md](./pptx/README.md) 与 [docx/README.md](./docx/README.md)。
- **总入口层（`ooxml-inspector`）**：
  - 聚合全部公开子包（格式领域层 `xlsx` / `pptx` / `docx` 与底层基础层 `opc` / `xml` / `formula`，不直接暴露内部共享层 `@ooxml-inspector/drawingml`），对外提供统一打开入口、对称子路径与全套公开错误类。

## 2. 职责与非目标

| 负责范围 | 明确不做 |
| --- | --- |
| 面向程序化读取、单元测试、评测与导出检查的只读 OOXML 检查 | 写入、修改或重新打包 Office 文件 |
| 符合 W3C XML 1.0 与 ECMA-376 Part 2 的流式与按需树 XML / OPC 读取 | 公式求值或重算 |
| 按规范 1:1 忠实翻译的 Part 内存模型、高层 Facade 视图与 Part 级按需 `xmlDocument()` | 排版、渲染或视觉栅格化 |
| 纯 TypeScript、无原生编译依赖与测试框架无关的纯数据模型 | 旧版二进制格式（`.xls`、`.xlsb`）、加密包解密或绑定特定测试框架 matcher |

## 3. 核心设计取舍

### 3.1 纯 TypeScript 优先，保留底层引擎替换边界
核心逻辑用纯 TypeScript 编写，无原生二进制编译依赖，单次 `npm publish` 即可覆盖 macOS、Linux、Windows、Node、Bun 与浏览器。结合流式 XML 解析后，纯 TS 在常规到数十 MB 级工作簿上即可保持低内存与高吞吐；若未来遇到超大规模工作簿或跨语言需求，可在保持对外 TS API 不变的前提下以 Rust（`napi-rs` 或 WASM）替换底层。

### 3.2 流式解析直出纯数据模型，仅 Part 级保留按需 `xmlDocument()`
- **常规子节点不持有 `XmlNode`，仅未知扩展按需回退**：大工作簿（如数十万单元格）中先构建整棵 `XmlDocument` 再转领域对象，会让百万级 `XmlNode`/`XmlAttr` 常驻堆内存。因此常规已建模子元素全部走 `@ooxml-inspector/xml` 流式 API 直接产出纯只读数据对象；仅 `<extLst>` 中的未知扩展条目通过 `XmlReader.readNode()` 按需截取独立、拷贝脱离且可 `JSON.stringify`（通过 `XmlNode.toJSON()` 省略 `_parent` 回指）的 `XmlNode` 子树，已建模扩展直接返回强类型分支。
- **整文档按需树限于 Part 级**：仅在对应 XML 文件的 Part 级对象（`ContentTypes`、`FWorkbook`、`FWorksheet`、`FChartsheet`、`SharedStringsPart`、`StylesPart` 等）提供 `xmlDocument(): XmlDocument`。每个 Part 本身即完整合法的 XML 文档，未建模的整块特性、`<mc:AlternateContent>`、未建模的子元素级扩展或上下文源码切片均可经所属 Part 的 `xmlDocument()` 无损读取。
- **以 `xmlDocument()` 方法替代属性 getter**：与 `Part.bytes()`、`Part.text()`、`FWorkbook.worksheets()` 风格一致，显式提示首次调用会触发 UTF-8 解码与完整树解析并缓存结果，避免在看似零成本的属性读取中隐藏重解析开销。

### 3.3 三层检查视图分离：Facade、Part Model 与 XML Tree
- **Facade（高层语义门面）**：面向业务读取与评测的高层语义能力（统一使用 `F*` 前缀，如 `FWorkbook` / `FWorksheet` / `FChartsheet` / `FPresentation` / `FSlide` / `FDocument` 门面编排、跨 `sharedStrings` 解引用单元格值、共享公式展开、坐标基础样式解析与命名样式反查、内建 `numFmtId` 映射、结合 DrawingML `theme` 计算最终颜色、对象位 MCE 折叠等）均作为只读内存编排运行在 Part Model 之上，与底层 XML 解析解耦。
- **Part Model（Part 忠实模型）**：每个 Part 按对应 OOXML 规范做 1:1 忠实翻译，不依赖其他 Part，不补全业务默认值，不做继承合并，满足导出器校验与协议级单元测试对原始事实的要求（具体省略与容器约定见 [xlsx/README.md](./xlsx/README.md)）。
- **XML Tree（Part 级按需 `XmlDocument`）**：仅在需要检查未建模区块、`<mc:AlternateContent>`、未建模的子元素级扩展或核对字面源码切片时，通过 `xmlDocument()` 懒解析并缓存命名空间感知的只读文档树，配合 `wb.rawPackage` 直达包内任意 OPC Part。

#### Part Model 的省略规则

Part Model 默认保留原始声明。可选标量属性和单个可选子元素省略时保留 `undefined`。如果差异仅在 XML 写法，规范明确两者的声明语义等价，且目标软件的实测结果与规范一致，可以统一建模。统一后的模型仍须保留所有具有独立检查价值的声明信息。

仅凭最终显示或计算结果相同，不能认定声明等价。若不同写法影响继承、覆盖、引用解析或默认值选择，或证据不足、存在冲突，应保留区别。统一建模时，在模块设计中记录映射和理由，链接[调研记录](../research/README.md)，并保留通过所属 Part 的 `xmlDocument()` 核对原始写法的能力。

#### Facade 设计通用规范

各格式包（XLSX / PPTX / DOCX）新增或扩展 Facade 契约时，遵循同一收敛边界（命名与三层入口约定见 [CONTEXT.md](../../CONTEXT.md)）：

- **只纳入语义确定且有依据的能力**：优先覆盖规范明确定义的默认值补全、跨 Part / OPC 关系解引用、规范明确定义的单对象纯文本或标量映射（不改变原始值类型、编码与计量单位），以及按下方 MCE 规则折叠后的视图。原始声明继续经 `.parts`、`.partModel` 与 `xmlDocument()` 无损提供。
- **保留原始结构并 fail-fast**：保留原始嵌套容器层级（如组合图形），过滤投影只做显式子集筛选，不隐式拍平层级；按需解引用遇到损坏关系或缺失目标时立即抛错，不静默忽略。

#### MCE（`mc:AlternateContent`）建模约定

各格式包（XLSX / PPTX / DOCX）按三层检查视图分工处理 ECMA-376 Part 3 §10.2.1–3 兼容性分支：

- **Part Model（核心多态对象位）**：在绘图锚点、幻灯片形状树与组合图形等多态对象位显式保留全部 `choices`（记录原始 `requires` 前缀列表与经 `@ooxml-inspector/xml` `resolveNamespace()` 解析出的 `requiresNamespaces` URI 列表，并校验前缀已绑定）及可选 `fallback`（区分缺失 `undefined` 与空回退），对已识别分支全部做结构校验，不按特定客户端能力丢弃分支。
- **Part Model（局部标量替代位与未建模块）**：不向常规标量字段机械扩散 `AlternateContent` 联合。未建模或非常规位置的 `mc:AlternateContent` 跳过，由所属 Part 的 `xmlDocument()` 无损兜底。
- **`.parts` 下钻入口**：文件级忠实下钻（如 `ws.parts.charts()`、`slide.parts.charts()`）按声明与分支顺序遍历全部分支收集目标 Part，保留重复引用，任一分支关系无效即 fail-fast。
- **Facade（`F*` 视图）**：按 ECMA-376 Part 3 §10.2.1–3 自动展开对象位 `<mc:AlternateContent>`，只返回当前包能解析的生效分支（按顺序选第一个所有 `Requires` 命名空间都在当前包支持清单内的 `Choice`，否则用 `Fallback`，无 `Fallback` 则为空；嵌套 MCE 递归展开）。XLSX 与 PPTX 均已提供对象位展开视图（详见 [xlsx/facade/drawing.md](./xlsx/facade/drawing.md) 与 [pptx/facade.md](./pptx/facade.md)），各格式包须在首个展开视图落地时于自身设计文档列出支持的 `Requires` 命名空间清单（宿主标准命名空间按 Transitional / Strict 分别匹配），并随扩展支持同步更新。后续版本新增支持后，同一文件在 `F*` 视图命中的 `Choice` 可能随之变化；需要核对原始分支时，经 `.parts` 或 `xmlDocument()` 读取。

### 3.4 统一 XML 底层，保持 OPC 与 XML 各自纯净
全仓库仅 `@ooxml-inspector/xml` 直接封装 `saxes`。`@ooxml-inspector/xml` 与 `@ooxml-inspector/opc` 均不混入任何 Office 业务概念；Strict/Transitional 命名空间映射与 MCE 处理留到格式层或共享子规范层。

### 3.5 分层校验与快速失败（fail-fast）

规范中的强制性要求按约束对象分层校验。各层在发现职责范围内的错误时立即抛出类型化错误（`XmlError` / `OpcError` / `FormulaError` / `DrawingMlError` / `XlsxError` / `PptxError` / `DocxError`），不静默修复。

- XML 与 OPC 在读取时拒绝畸形 XML、损坏容器、非法路径和重复条目。
- Part Model 校验声明本身，包括元素顺序与基数、属性类型与枚举、同一结构内的互斥和依赖关系。
- Facade 在执行相应查询时检查语义约束。例如，读取共享字符串时才检查索引能否指向实际条目。即使引用的目标位于同一 Part，引用语义也由 Facade 检查。

#### Part Model 校验宽严分级

当规范正文、XSD 与真实桌面 Office（Excel / PowerPoint / Word）行为存在分歧时，Part Model 按以下四级判定 fail-fast 与忠实保留边界：

| 级别 | 输入特征 | Part Model 处理策略 | 记录要求 |
| --- | --- | --- | --- |
| **1. 原生 Office 写出** | 真实桌面 Office 原生写出并无修复弹窗打开，即使违背规范正文或 XSD（如元素顺序、基础类型或枚举子集） | 必须无损兼容，忠实保留文件声明 | 在 `docs/research/` 记录原生样张与重存结果，在 `docs/design/` 标注刻意偏离 |
| **2. 规范内部宽严不一** | XSD、规范正文与 MS-OI29500 之间存在宽严分歧（如正文窄于 XSD 的长度/数值上限，或 XSD 窄于正文的枚举子集），输入符合其中较宽松的合法规范 | 默认按较宽松的合法规范忠实读取（不记诊断）；仅当桌面 Office 实测确认触发修复弹窗，或缺少该约束将导致解析歧义时，才收紧为 fail-fast | 在 `docs/research/` 与 `docs/design/` 并列记录各规范条款与实测结果；未实测时显式标注 `未实测` 及原因 |
| **3. 第三方违反规范，但桌面 Office 无弹窗打开** | 非原生写出，缺少必填属性或违反 XSD 元素顺序、互斥 choice、词法格式或枚举，但桌面 Office 实测无修复弹窗打开 | 放行解析并向所属 Part 的 `diagnostics: readonly PartDiagnostic[]` 写入非致命诊断（`code`、`path`、`message`、可选 `element` / `attribute` / `rawValue`）；缺少必填属性时保留 `undefined`，不写入 `rawValue`。顺序、互斥与可由原字段承载的词法偏差在 Part Model 保留原始声明（必要规范化留给 Facade）；其余非标值将字段置为 `undefined` 以保持公开类型纯净，原始值记录在 `PartDiagnostic.rawValue`（亦可通过 `xmlDocument()` 核对）。顶层 `wb.diagnostics()` / `pres.diagnostics()` / `doc.diagnostics()` 只读聚合截至当前已加载并缓存的 Part 诊断（不触发未访问 Part 的解析，按 `part.path` 去重） | 须附真实样本与桌面 Office 往返实测依据，在对应模块 `docs/design/` 登记放行项与对应诊断码 |
| **4. 底层畸形或 Office 弹窗修复** | 畸形 XML、损坏 ZIP、路径穿越、未绑定命名空间前缀等，或桌面 Office 实测拒收或弹出修复对话框 | 保持 fail-fast，不静默放宽 | 记录复现输入与 Office 拒收结果 |

调研阶段优先以桌面 Office 实测定界，受限时在 `docs/research/` 显式标注 `未实测` 及原因；缺少桌面 Office 弹窗实测证据时，按第 2 级取相关规范中较宽松的合法口径，待补齐实测后再按第 3/4 级调整。

`@ooxml-inspector/opc` 定义格式无关的 `PartDiagnostic` 与 `PartDiagnosticCode`，由 DrawingML 和各格式包重导出。解析上下文与业务 Part 缓存仍由 DrawingML 提供。

第 3 级的[关系声明例外](./opc.md)适用于所有 OPC 包。缺失或空的 `Id` / `Target` 无法形成可导航的关系，按属性记录诊断并在关系图中跳过该声明，原始 XML 保留。`Package.diagnostics()` 按归档顺序汇总全部 `.rels` 诊断。`wb.diagnostics()` 与 `pres.diagnostics()` 先返回这组诊断，再按首次加载顺序汇总业务 Part 诊断。

XLSX [工作簿页签](./xlsx/parts/workbook-and-worksheet.md#1-工作簿扩展文件共享与视图)的关系引用另有一项第 3 级例外。仅对显式 `<sheet r:id=""/>` 记录 `INVALID_VALUE`。虽然 XSD 字符串允许空值，但无需查询关系图即可确定该值不能标识任何有效关系。非空标识的解引用仍由 Facade 负责。

第 3 级的 `PartDiagnosticCode` 跨格式按 XSD 约束分为五类：`MISSING_REQUIRED_ATTRIBUTE`（缺少必填属性）、`OUT_OF_ORDER_ELEMENT`（元素乱序）、`UNEXPECTED_ELEMENT`（不允许出现的元素）、`CONFLICTING_ELEMENTS`（互斥元素并存）、`INVALID_VALUE`（属性值或元素文本违反词法、枚举等约束）。

`element` 与 `attribute` 分别使用不含前缀的 XML 本地名，与 `XmlNode.name`、`XmlAttr.name` 一致。互斥冲突的 `element` 指容器。元素级或元素文本违规省略 `attribute`。`rawValue` 保留原值（含空白）。未提供的可选字段不写入诊断对象。

以迷你图为例，目标单元格直接声明为坐标，Part Model 可据此校验单格限制。数据源通过公式指定，判断所指区域是否为单行或单列属于 Facade 的职责。无论公式直接引用区域还是使用名称，Part Model 都保留公式文本，便于调用方检查原始声明。这项分工不要求实现公式求值。

## 4. 仓库布局

```text
ooxml-inspector/
├── CONTEXT.md
├── AGENTS.md
├── README.md
├── README.zh-CN.md
├── docs/
│   ├── design/
│   │   ├── architecture.md   # 整体架构（本文档）
│   │   ├── xml.md            # @ooxml-inspector/xml 模块设计
│   │   ├── opc.md            # @ooxml-inspector/opc 模块设计
│   │   ├── formula.md        # @ooxml-inspector/formula 模块设计
│   │   ├── drawingml/
│   │   │   ├── README.md     # @ooxml-inspector/drawingml 包边界与通则
│   │   │   ├── main.md       # DrawingML Main (a:) 专题设计
│   │   │   └── charts.md     # Chart / ChartEx / Style / ColorStyle 专题设计
│   │   ├── xlsx/
│   │   │   ├── README.md     # @ooxml-inspector/xlsx 总体设计、Part 生命周期表与错误码
│   │   │   ├── parts/        # Part Model 专题（镜像 src/parts/）
│   │   │   └── facade/       # Facade 专题（镜像 src/facade/）
│   │   ├── docx/
│   │   │   └── README.md     # @ooxml-inspector/docx 总体设计、Part 生命周期与 Facade 契约
│   │   └── pptx/
│   │       ├── README.md     # @ooxml-inspector/pptx 总体与 Part Model 设计
│   │       └── facade.md     # @ooxml-inspector/pptx 画布对象 Facade 专题
│   ├── release.md            # Insider / 公网发版与打包校验流程
│   └── research/             # ECMA-376 规范考证与真 Excel / PowerPoint / Word 实测档案（与代码解耦）
├── package.json
├── pnpm-workspace.yaml
├── tsconfig.base.json
└── packages/
    ├── xml/                  # 底层纯 W3C XML（流式解析 + 按需只读树，唯一封装 saxes）
    ├── opc/                  # 底层纯 OPC 包（依赖 fflate + xml）
    ├── formula/              # 底层零依赖 SpreadsheetML 公式包（词法 / AST / 无损偏移）
    ├── drawingml/            # 内部共享 DrawingML 包（a: 主题/通用图形与文本 + c: 图表）
    ├── xlsx/                 # Excel 只读检查包（Facade + Part Model + 按需 XML Tree）
    ├── docx/                 # Word 只读检查包（Facade + Part Model + 按需 XML Tree）
    ├── pptx/                 # PowerPoint 只读检查包（Facade + Part Model + 按需 XML Tree）
    └── ooxml-inspector/      # 多格式聚合入口
```

## 5. 当前基线与演进边界

当前已落地的主干分层：

1. **`@ooxml-inspector/xml`**：零树同步流式游标（`readXml` / `readXmlBytes`、`XmlReader`、`XmlStartTag`）与按需只读树（`XmlDocument` / `XmlNode`），详见 [xml.md](./xml.md)。
2. **`@ooxml-inspector/opc`**：ZIP 安全解包、基于 `XmlReader` 的忠实 `ContentTypes`、`Relationships` 与 `CoreProperties`（`docProps/core.xml`）模型（含孤儿 `.rels` 校验与私有字节快照懒解析 `xmlDocument()`）以及关系图寻址，详见 [opc.md](./opc.md)。
3. **`@ooxml-inspector/formula`**：零运行时依赖的 SpreadsheetML 公式基础包，提供无损 A1 词法扫描（`tokenizeFormula`）、只读 AST 解析（`parseFormula`）与基于 Span Patching 的无损引用偏移（`shiftFormula`），详见 [formula.md](./formula.md)。
4. **`@ooxml-inspector/drawingml`**：内部共享 DrawingML 包，提供 `ThemePart`（`a:theme`）、`ThemeOverridePart`（`a:themeOverride`）、`TableStylesPart`（`a:tblStyleLst`）、`ChartPart`（`c:chartSpace`，覆盖全部 16 种图表类型与 4 类坐标轴）、`ChartExPart`（`cx:chartSpace`）、`ChartStylePart`（`cs:chartStyle`）、`ChartColorStylePart`（`cs:colorStyle`）及 `a:` 颜色/几何/视觉属性/图片填充/文本框流式读取器与 `drawingTextBodyToPlainText`，详见 [drawingml/README.md](./drawingml/README.md)。
5. **`@ooxml-inspector/xlsx`**：覆盖工作簿、工作表、图表表、样式、功能属性包、主题与图表主题覆盖、表格、查询表、连接、透视表与缓存、切片器、时间线、表单控件、批注/线程批注、VML、富值、命名工作表视图、XML 映射、单格 XML 表、易失依赖、绘图、SmartArt 图示、图表与图表内绘图等 48 类 Part Model，配套工作簿/工作表/单元格/公式/样式/验证与条件格式/绘图对象 Facade 与 Part 级按需 `xmlDocument()`，详见 [xlsx/README.md](./xlsx/README.md)（Part Model 专题见 `xlsx/parts/`，Facade 专题见 [xlsx/facade/README.md](./xlsx/facade/README.md)）。
6. **`@ooxml-inspector/pptx`**：`PresentationPart`（`ppt/presentation.xml`）忠实 Part Model、`SlidePart`（公共画布与颜色映射）、`openPresentation` 与 `FPresentation` / `FSlide` 门面（含页码、隐藏状态与按需展开的 `FSlideObject` 画布对象视图）、按需读取的 `PresentationPropertiesPart`、`ViewPropertiesPart`、`NotesSlidePart`、`NotesMasterPart`、`HandoutMasterPart`、`SlideLayoutPart`、`SlideMasterPart`、`ThemePart`、`ThemeOverridePart`、`TableStylesPart`、`ChartPart` 和 `ChartExPart` 与 Part 级按需 XML Tree（`xmlDocument()`），详见 [pptx/README.md](./pptx/README.md) 与 [pptx/facade.md](./pptx/facade.md)。
7. **`@ooxml-inspector/docx`**：`DocumentPart` 主文档声明、背景颜色、正文直属段落、文本片段及其属性，`openDocument` / `FDocument` 门面与按需核心属性、XML Tree，详见 [docx/README.md](./docx/README.md)。
8. **`ooxml-inspector`**：顶层聚合入口与 `./xlsx`、`./pptx`、`./docx` 子路径重导出。

后续按专题在既有分层上增量扩展：
- `@ooxml-inspector/xlsx` 按需扩展剩余 Facade 语义视图（如透视表/切片器与样式继承）与未建模按需 Part；
- `@ooxml-inspector/pptx` 增量扩展画布载荷与高层 Facade；
- `@ooxml-inspector/docx` 沿正文块与节属性扩展主文档模型。
