# `@ooxml-inspector/xlsx` 模块总体设计

`@ooxml-inspector/xlsx` 是面向程序化读取、单元测试、评测系统与导出检查的 Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口包。包内部组合 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml`，以流式解析直出纯数据模型、Part 级按需 `rawXml()` 以及忠实 Part 模型与 Facade 分离为组织架构。

> 本文档定义 `@ooxml-inspector/xlsx` 重建后的目标架构与模块契约，实现按第 6 节顺序在 `@ooxml-inspector/xml` 与 `@ooxml-inspector/opc` 完成后逐块落地。

- 整体架构：[../architecture.md](../architecture.md)
- XML 底座设计：[../xml.md](../xml.md)
- OPC 容器设计：[../opc.md](../opc.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范考证与真 Excel 实测档案：`docs/research/xlsx/`（客观事实与代码设计解耦）

## 1. 两层架构：忠实 Part 模型（Layer 1）与 Facade 门面层（Layer 2）

本包将“忠实还原 OOXML 文件事实”与“面向业务/评测的高层语义门面”分为两层单向依赖：

```mermaid
flowchart TB
    entry["src/index.ts (最小 @public 导出面)"]
    facade["src/facade/* (Layer 2: 跑在内存模型上的高层只读 Facade 与跨 Part 语义编排)"]
    parts["src/parts/* (Layer 1: 按 OOXML Part 1:1 流式解析的纯只读内存模型 + Part 级 rawXml())"]
    common["src/common/* & src/errors.ts (纯基础工具: namespace / cell-ref / xstring / xml-attr / XlsxError)"]

    entry --> facade
    entry --> parts
    facade --> parts
    parts --> common
```

### Layer 1：Part 忠实内存模型（`src/parts/*`）
每个 SpreadsheetML XML Part 对应一个自治子目录，使用 `@ooxml-inspector/xml` 的 `readXmlBytes` / `XmlReader` 以“顶层遍历 + 子模块函数委托”单遍流式解析为 **1:1 忠实于 ECMA-376 Part 1 的纯只读数据对象**：

1. **零跨 Part 耦合**：解析 `worksheet` 时不依赖 `sharedStrings`、`styles` 或 `theme`；每个 Part 解析器仅读取自身 XML 字节流，产出独立纯数据。
2. **零信息丢失的省略约定**：
   - 所有 ECMA-376 XSD `use="optional"` 的标量属性与单个可选子元素，在 XML 省略时一律保留为 `undefined`（无损区分“未声明”与“显式写入 `0`/`false`/`none`”，导出器检查与差量样式 `<dxfs>` 均零失真）；
   - 仅 XSD `use="required"` 的必填项为非可选类型；
   - 集合容器元素（如 `<cols>`、`<mergeCells>`、`<numFmts>`、`<fonts>`、`<cellXfs>` 等）在 XML 省略或为空时统一返回空数组 `[]`（不对空集合容器抛错）。
3. **无子节点 `rawXml`**：`Col`、`Row`、`Cell`、`CellFormula`、`Font`、`Fill`、`Border`、`CellXf` 等子元素对象全是纯只读数据，不挂任何 `XmlNode` 引用，可直接深度相等断言与序列化。
4. **统一 Part 级按需 `rawXml()`**：每个 Part 级顶层对象（`WorkbookPart`、`SharedStringsPart`、`StylesPart`、`WorksheetPart` 及后续 `TablePart`、`CommentsPart` 等）持有 `path`、`rawPart: Part`，并提供 `rawXml(): XmlDocument` 方法；首次调用时按需解析完整 `XmlDocument` 并缓存，平时零树开销。

### Layer 2：Facade 门面层（`src/facade/*`）
所有“跨 Part 关联、默认值补全、继承层叠与便捷读取”一律作为建立在 Layer 1 纯数据内存模型之上的**高层只读 Facade**，仅做内存编排与查询，不重复触碰 ZIP 或 XML：

- **`Workbook` / `Sheet` 门面**：负责按 `.rels` 懒加载并缓存各 Part 模型，同时向用户暴露最常用的高层语义访问入口。
- **单元格语义读取**：结合 `WorksheetPart` 的 `<c>`（`t` / `v` / `is` / `f`）与 `SharedStringsPart` 解引用计算语义 `value` 与 `valueType`，区分未缓存公式与缓存空串 `<v/>`。
- **工作表坐标与稀疏索引**：按 A1 坐标（`cell(ref)`）、1-based `(row, col)`（`cellAt`）、行号（`row(n)`）、列号（`col(c)`）与零分配遍历（`forEachCell`）查询。
- **后续演进的跨 Part 语义能力**：
  - 样式展开与继承层叠（`cellXfs` → `cellStyleXfs` 与 `apply*`、`cell → row → col`）；
  - 内建 `numFmtId`（`0`–`163`）标准格式码映射；
  - 结合 DrawingML 独立包解析 `xl/theme/theme1.xml` 的主题色、`tint` 与 `scheme` 字体；
  - 区域/合并格/Tables/条件格式命中查询。

## 2. 目标目录布局

```text
packages/xlsx/
├── src/
│   ├── index.ts                      # 最小 @public 导出面
│   ├── errors.ts                     # XlsxError 与错误码
│   ├── common/
│   │   ├── namespace.ts              # Strict/Transitional 命名空间与关系 URI 匹配
│   │   ├── cell-ref.ts               # A1 坐标与 ST_Ref 区域解析与格式化
│   │   ├── text.ts                   # ST_Xstring 单趟解码与流式富文本 <si>/<is> 收集器
│   │   ├── xml-attr.ts               # 严格 xsd:unsignedInt / xsd:int / xsd:double / xsd:boolean 解析
│   │   └── part-base.ts              # Part 级按需 rawXml() 懒解析基类/辅助
│   ├── parts/                        # Layer 1: 各 OOXML Part 的 1:1 流式忠实解析
│   │   ├── workbook/                 # workbook.xml (<workbookPr>, <sheets>, ...)
│   │   ├── shared-strings/           # sharedStrings.xml (<sst>, <si>, 跳过 <rPh>)
│   │   ├── worksheet/                # worksheets/sheet*.xml (1:1 子模块委托解析)
│   │   │   ├── index.ts              # <worksheet> 单遍流式派发
│   │   │   ├── dimension.ts          # <dimension>
│   │   │   ├── sheet-format-pr.ts    # <sheetFormatPr>
│   │   │   ├── cols.ts               # <cols> / <col>
│   │   │   ├── sheet-data.ts         # <sheetData> / <row> / <c> / <f> / <v> / <is>
│   │   │   └── merge-cells.ts        # <mergeCells> / <mergeCell>
│   │   └── styles/                   # 后续专题: styles.xml (1:1 子模块委托解析)
│   └── facade/                       # Layer 2: 基于 Layer 1 内存模型的高层只读门面
│       ├── workbook.ts               # Workbook 门面与 openWorkbook()
│       ├── sheet.ts                  # Sheet 门面（封装 WorksheetPart + 便捷查询）
│       └── cell-value.ts             # 基于 Cell + SharedStrings 计算语义 value / valueType
└── tests/
    ├── unit/                         # 自构造最小 XML / 合成 ZIP 单测（按层与子模块组织）
    ├── integration/                  # 基于真 Excel 样张的集成回归测试
    └── fixtures/                     # 脱敏真 Excel 黄金样张与来源清单 README.md
```

## 3. 核心模型形态草案（待维护者确认后按模块落地）

### 3.1 通用 Part 级契约

所有代表单个 XML Part 的对象统一实现：

```ts
/** @public */
export interface XmlPartModel {
    /** 对应 OPC Part 的规范化路径（如 `'/xl/worksheets/sheet1.xml'`）。 */
    readonly path: string;
    /** 底层 OPC `Part`。 */
    readonly rawPart: Part;
    /** 首次调用时按需解析并缓存该 Part 完整的 `XmlDocument`；后续调用返回同一实例，解析失败不缓存。 */
    rawXml(): XmlDocument;
}
```

### 3.2 工作簿与各 Part 的按需加载策略

| Part | 加载时机 | 缓存方式 |
| --- | --- | --- |
| `workbook.xml` | `openWorkbook()` 时流式解析 | `Workbook` 持有 `rawPart` 与解析出的纯数据；`rawXml()` 按需懒解析 |
| `sharedStrings.xml` | 首次访问 `wb.sharedStrings()` 或首次需要解引用 `t="s"` 单元格时流式解析 | `Workbook` 内缓存；缺失 `sharedStrings` 关系时返回 `undefined` |
| `worksheets/sheet*.xml` | 首次通过 `wb.sheet()` / `wb.sheetAt()` / `wb.sheets()` 访问该表时一次性流式解析 | `Workbook` 内按表缓存 `Sheet`；`sheet.rawXml()` 按需懒解析 |
| `styles.xml`（后续） | 首次访问 `wb.styles()` 时一次性流式解析 | `Workbook` 内缓存；缺失 `styles` 关系时返回 `undefined` |

### 3.3 `Cell` 在 Layer 1 与 Layer 2 之间的设计边界

- **Layer 1（`<c>` 忠实字段）**：保留 `<c>` 的标准属性与原始子元素事实，包括 `ref`、`row`、`col`、`t`（`'b' | 'd' | 'e' | 'inlineStr' | 'n' | 's' | 'str' | undefined`）、`s`、`cm`、`vm`、`ph`、原始 `<v>` 文本 `rawValue: string | undefined`、内联文本 `inlineString: string | undefined`，以及 `<f>` 的标准属性与公式文本（`t`、`ref`、`si`、`ca`、`aca`、`dt2D`、`dtr`、`del1`、`del2`、`r1`、`r2`、`text`）。
- **Layer 2（Facade 语义读取）**：基于 `Cell` 与 `SharedStrings` 提供零分配的语义值读取（例如 `resolveCellValue(cell, sharedStrings)` 或 `Sheet` 门面方法），返回 `{ value, valueType, hasCachedValue }`，严格区分空格、错误值、文本 `"#DIV/0!"` 与公式缓存空串 `<v/>`。
- **设计取舍**：若在 `<sheetData>` 解析过程中直接查 `sharedStrings` 并转换 `<v>`，会导致 `worksheet` 无法脱离 `sharedStrings` 独立解析，同时丢失 `cm`/`vm`/`ph`/`ca` 与原始 `<v>` 文本；拆分为 Layer 1（`parts/`）与 Layer 2（`facade/`）后，底层忠实保留 OOXML 事实，高层 Facade 负责跨 Part 组合读取。

> 注：以上公开字段命名（例如 `<c>` 属性是用 `s` 还是 `styleIndex`、门面查询方法怎么组织）在进入 Level 3 编码前逐模块交由维护者确认。

## 4. 错误边界（`XlsxError`）

底层 ZIP/OPC 错误（`OpcError`）与 XML 语法/UTF-8 错误（`XmlError`）原样透出；SpreadsheetML 领域结构错误抛出 `XlsxError`：

| `XlsxError.code` | 触发条件 |
| --- | --- |
| `MISSING_WORKBOOK` | 包根关系中找不到 `officeDocument` 目标 Part |
| `INVALID_WORKBOOK` | `workbook.xml` 根节点、`<sheet>` 必填属性或枚举值不合法 |
| `MISSING_SHEET_PART` | `<sheet r:id="...">` 指向的 worksheet Part 不存在 |
| `INVALID_SHARED_STRINGS` | `sharedStrings` 关系目标 Part 缺失或根节点不是 `<sst>` |
| `INVALID_SHARED_STRING_INDEX` | Facade 解引用 `t="s"` 时索引非合法非负整数、缺少 `sharedStrings.xml` 或索引越界 |
| `INVALID_WORKSHEET` | 工作表 XML 根节点不是 `<worksheet>`，或表级/行列/单元格标准属性缺失必填项或格式非法 |
| `INVALID_CELL_REF` | `<row r>`、`<c r>`、`<dimension ref>` 或 `<mergeCell ref>` 坐标/范围格式非法或起止倒置 |
| `INVALID_CELL_VALUE` | 单元格数值、布尔值、类型枚举或公式属性不合法 |
| `INVALID_STYLES` | `styles` 关系目标 Part 缺失、`styles.xml` 根节点不是 `<styleSheet>`，或样式记录节点缺失必填属性/单个必填子元素或格式非法 |

## 5. 解析规则实测依据索引

每条 OOXML / Excel 行为规则的规范条款与真实 Microsoft Excel 实测结论独立沉淀在 `docs/research/xlsx/`（与代码设计解耦）：

1. [workbook.md](../../research/xlsx/workbook.md)：工作簿定位、Strict/Transitional 命名空间与关系 URI、`<sheets>` 顺序与 `chartsheet` 过滤、`state` 枚举、`date1904`；
2. [shared-strings.md](../../research/xlsx/shared-strings.md)：`sharedStrings.xml` 可选性、`<t>`/`<r><t>` 拼接、`<rPh>` 排除与 `ST_Xstring`（`_xHHHH_`）解码；
3. [worksheet/cells.md](../../research/xlsx/worksheet/cells.md)：`<sheetData>` 稀疏结构、标准单元格 `t` 类型（`n`/`s`/`inlineStr`/`str`/`b`/`e`/`d`）与样式索引 `s`；
4. [worksheet/formulas.md](../../research/xlsx/worksheet/formulas.md)：公式 `<f>` 类型枚举、共享公式主/从格、多格数组公式及缓存 `<v>`；
5. [worksheet/dimension.md](../../research/xlsx/worksheet/dimension.md)：`<dimension ref>` 的可选性、单格与矩形范围写法、与 `<sheetData>` 失配时的保真语义；
6. [worksheet/merge-cells.md](../../research/xlsx/worksheet/merge-cells.md)：`<mergeCells>` / `<mergeCell ref>` 顺序、省略/失配 `count` 处理；
7. [worksheet/sheet-format-pr.md](../../research/xlsx/worksheet/sheet-format-pr.md)：`<sheetFormatPr>` 默认行高/列宽、`zeroHeight` 与大纲最大层级；
8. [worksheet/cols.md](../../research/xlsx/worksheet/cols.md)：多 `<cols>` 块、`<col min/max>` 区间、列宽与列级属性；
9. [worksheet/rows.md](../../research/xlsx/worksheet/rows.md)：`<row>` 行高与 `customHeight` 交互、隐藏、整行样式与无单元格空行。

## 6. 增量重建与扩展约定

1. **自底向上按包推进**：先定稿并实现 `@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/xlsx` Layer 1 Part 模型（`parts/workbook`、`parts/shared-strings`、`parts/worksheet`、`parts/styles` 等）→ `@ooxml-inspector/xlsx` Layer 2 Facade（`facade/`）。
2. **先双源调研**：新增任何未覆盖 OOXML 特性前，按 `verify-ooxml-rule` 核对 ECMA-376 条款并用真实 Excel 样张实测，客观事实独立落盘到 `docs/research/xlsx/`。
3. **公开命名先 review**：每个子模块落地前先确认 `@public` 类型与字段命名，全部通过 `check`、`typecheck`、`test` 与 `build` 后交付 review。
