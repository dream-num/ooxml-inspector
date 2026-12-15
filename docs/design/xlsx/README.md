# `@ooxml-inspector/xlsx` 模块设计

`@ooxml-inspector/xlsx` 是面向程序化读取、单元测试、评测系统与导出检查的 Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口包。包内部组合 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml`，调用方只需安装本包即可打开并检查工作簿。

- 整体架构位置：[architecture.md](../architecture.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范考证与真实 Excel 实测档案：`docs/research/xlsx/`（与代码实现解耦，随各专题验证逐步补充）

## 1. 职责与范围

### 当前已实现范围
- **单入口打开**：`openWorkbook(bytes, options?)`，接收内存字节流并返回 `Workbook`。
- **`Workbook`**：经 `.rels` 解析工作表清单、`workbookPr/@date1904`、可选 `sharedStrings.xml`，并暴露 `rawPackage` 与 `rawXml`。
- **`Sheet`**：访问工作表（`wb.sheet()` / `wb.sheetAt()` / `wb.sheets()`）时一次性完整解析该工作表 XML 并缓存 `Sheet` 实例，直接暴露 `rawXml`、`dimension`、`sheetFormatPr`、`cols`、`rows`、`mergeCells` 及单元格查找与遍历接口。
- **`Row` 与 `Cell`**：按两层 `Map`（`Sheet.rows` → `Row.cells`）存储稀疏行与单元格，解析行属性、A1 坐标、标量 `value` / `valueType`、公式 `<f>`、样式索引 `s`，并通过 `rawXml` 无损暴露底层 `XmlNode`。

### 未涵盖范围（后续按专题增量扩展）
- 动态数组元数据 `xl/metadata.xml`（当前可直接通过 `cell.rawXml.attr('cm')` 查看）；
- 样式表 `styles.xml` 与数字格式 `numFmt`；
- DrawingML 独立包（主题色、图片、形状、图表）；
- 数据验证、条件格式、迷你图、Tables、批注、透视表与切片器；
- 公式求值、共享公式坐标平移推算、写入或渲染。

## 2. 内部代码分层与测试布局

内部按单向三层组织（`workbook.ts` / `sheet.ts` → `features/*` → `common/*` + `errors.ts`），特性之间不产生循环依赖：

```mermaid
flowchart TB
    entry["src/index.ts (最小 @public 导出面)"]
    facade["src/workbook.ts & src/sheet.ts (门面装配与按表按需实例化)"]
    features["src/features/* (正交特性解析：shared-strings / worksheet / 后续扩展)"]
    common["src/common/* & src/errors.ts (纯基础工具：namespace / cell-ref / text / XlsxError)"]

    entry --> facade
    facade --> features
    features --> common
```

目录布局：

```text
packages/xlsx/
├── src/
│   ├── index.ts                # 最小公开导出面（全部标注 @public）
│   ├── errors.ts               # XlsxError 与错误码
│   ├── common/
│   │   ├── namespace.ts        # Strict/Transitional 命名空间与关系 URI 匹配
│   │   ├── cell-ref.ts         # A1 坐标与 ST_Ref 区域互转
│   │   ├── text.ts             # <si>/<is> 文本拼接（排除 <rPh>）
│   │   └── xml-attr.ts         # XML 数值、整数与布尔属性基础解析
│   ├── features/
│   │   ├── shared-strings/     # sharedStrings.xml 解析
│   │   └── worksheet/          # <worksheet> 单遍分发（index.ts）与各子元素 1:1 独立模块
│   │       ├── index.ts        # 单遍遍历 <worksheet> 子节点并分发至子解析器
│   │       ├── dimension.ts    # <dimension>
│   │       ├── sheet-format-pr.ts # <sheetFormatPr>
│   │       ├── cols.ts         # <cols> / <col>
│   │       ├── sheet-data.ts   # <sheetData> 行、单元格与公式
│   │       └── merge-cells.ts  # <mergeCells> / <mergeCell>
│   ├── sheet.ts                # Sheet 门面（构造时一次性解析单张工作表 XML）
│   └── workbook.ts             # Workbook 门面与 openWorkbook()
└── tests/
    ├── unit/                   # 自构造最小 XML / 合成 ZIP 单测
    ├── integration/            # 基于真 Excel 样张的集成回归测试
    └── fixtures/               # 真 Excel 实测的最小公开样张与来源清单 README.md
```

## 3. 核心设计决策与规则索引

每条 OOXML / Excel 行为规则的具体规范条款与真实 Excel 实测记录均独立沉淀在 `docs/research/xlsx/`（不与代码设计混写）；本节只记录代码层选定的模型形态：

- **单模型 + `rawXml`**：`Workbook`、`Sheet`、`SheetDimension`、`SheetFormatPr`、`Col`、`Row`、`Cell`、`CellFormula`、`MergeCell` 均直接暴露语义字段并统一附带 `rawXml`。
- **纯两层 `Map` 稀疏存储**：底层仅保留 `Sheet.rows: ReadonlyMap<number, Row>`（1-based 行号）与 `Row.cells: ReadonlyMap<number, Cell>`（1-based 列号），借 `Map` 插入顺序保留文档顺序，避免维护重复的扁平数组与独立索引；单元格访问通过 `cell(ref)`、`cellAt(row, col)` 与零分配 `forEachCell(fn)` 提供。
- **按表实例化、表内单次解析**：`Workbook.open()` 只解析 `workbook.xml` 与 `sharedStrings.xml`；首次通过 `wb.sheet()` / `wb.sheetAt()` / `wb.sheets()` 访问某张表时，一次性单遍分发解析该工作表全部子元素并缓存 `Sheet` 实例，`Sheet` 自身不维护懒解析状态。
- **`value` 与 `valueType` 分离**：单元格以 `value: number | string | boolean | null` 搭配 `valueType: 'empty' | 'number' | 'string' | 'boolean' | 'error'` 呈现，兼顾单测断言简洁性与错误值/文本的严格区分。
- **共享公式从属格忠实透传**：对不含公式文本的 `<f t="shared" si="..."/>`，保留 `text: undefined` 与 `sharedIndex`，不做公式坐标平移推算。
- **解析规则实测依据（独立专题，与代码解耦）**：
  1. [workbook.md](../../research/xlsx/workbook.md)：工作簿定位、Strict/Transitional 命名空间与关系 URI、`<sheets>` 顺序与 `chartsheet` 过滤、`state` 枚举、`date1904`；
  2. [shared-strings.md](../../research/xlsx/shared-strings.md)：`sharedStrings.xml` 可选性、`<t>`/`<r><t>` 拼接、`<rPh>` 排除与 `ST_Xstring`（`_xHHHH_`）解码；
  3. [worksheet/cells.md](../../research/xlsx/worksheet/cells.md)：`<sheetData>` 稀疏结构、标准单元格 `t` 类型（`n`/`s`/`inlineStr`/`str`/`b`/`e`/`d`）与样式索引 `s`；
  4. [worksheet/formulas.md](../../research/xlsx/worksheet/formulas.md)：公式 `<f>` 类型枚举、共享公式主/从格、多格数组公式及缓存 `<v>`（含 `t="str"` + `<v/>` 与未缓存区分）；
  5. [worksheet/dimension.md](../../research/xlsx/worksheet/dimension.md)：`<dimension ref>` 的可选性、单格与矩形范围写法、与 `<sheetData>` 失配时的保真语义；
  6. [worksheet/merge-cells.md](../../research/xlsx/worksheet/merge-cells.md)：`<mergeCells>` / `<mergeCell ref>` 顺序、省略/失配 `count` 的处理与合并区单元格形态；
  7. [worksheet/sheet-format-pr.md](../../research/xlsx/worksheet/sheet-format-pr.md)：`<sheetFormatPr>` 默认行高/列宽、`zeroHeight` 与大纲最大层级；
  8. [worksheet/cols.md](../../research/xlsx/worksheet/cols.md)：多 `<cols>` 块、`<col min/max>` 区间合并、列宽与 `customWidth`/`bestFit`/`hidden`/`style`/`outlineLevel`；
  9. [worksheet/rows.md](../../research/xlsx/worksheet/rows.md)：`<row>` 行高与 `customHeight` 交互、隐藏、整行样式与无单元格空行。

## 4. 公开 API 契约

```ts
/** @public */
export type OpenWorkbookOptions = OpenPackageOptions;

/** @public */
export function openWorkbook(bytes: Uint8Array, options?: OpenWorkbookOptions): Workbook;

/** @public */
export type SheetState = 'visible' | 'hidden' | 'veryHidden';

/** @public */
export type CellValueType = 'empty' | 'number' | 'string' | 'boolean' | 'error';

/** @public */
export type CellValue = number | string | boolean | null;

/** @public */
export type FormulaKind = 'normal' | 'shared' | 'array' | 'dataTable';

/** @public */
export interface CellFormula {
    readonly kind: FormulaKind;
    readonly text: string | undefined;
    readonly ref: string | undefined;
    readonly sharedIndex: number | undefined;
    readonly hasCachedValue: boolean;
    readonly rawXml: XmlNode;
}

/** @public */
export interface Cell {
    readonly ref: string;
    readonly row: number;
    readonly col: number;
    readonly value: CellValue;
    readonly valueType: CellValueType;
    readonly formula: CellFormula | undefined;
    readonly styleIndex: number | undefined;
    readonly rawXml: XmlNode;
}

/** @public */
export interface CellRange {
    readonly ref: string;
    readonly startRow: number;
    readonly startCol: number;
    readonly endRow: number;
    readonly endCol: number;
}

/** @public */
export interface SheetDimension extends CellRange {
    readonly rawXml: XmlNode;
}

/** @public */
export interface MergeCell extends CellRange {
    readonly rawXml: XmlNode;
}

/** @public */
export interface SheetFormatPr {
    readonly baseColWidth: number | undefined;
    readonly defaultColWidth: number | undefined;
    readonly defaultRowHeight: number;
    readonly customHeight: boolean;
    readonly zeroHeight: boolean;
    readonly outlineLevelRow: number;
    readonly outlineLevelCol: number;
    readonly thickTop: boolean;
    readonly thickBottom: boolean;
    readonly rawXml: XmlNode;
}

/** @public */
export interface Col {
    readonly min: number;
    readonly max: number;
    readonly width: number | undefined;
    readonly styleIndex: number | undefined;
    readonly hidden: boolean;
    readonly bestFit: boolean;
    readonly customWidth: boolean;
    readonly outlineLevel: number;
    readonly collapsed: boolean;
    readonly phonetic: boolean;
    readonly rawXml: XmlNode;
}

/** @public */
export interface Row {
    readonly row: number;
    readonly spans: string | undefined;
    readonly styleIndex: number | undefined;
    readonly customFormat: boolean;
    readonly height: number | undefined;
    readonly customHeight: boolean;
    readonly hidden: boolean;
    readonly outlineLevel: number;
    readonly collapsed: boolean;
    readonly thickTop: boolean;
    readonly thickBot: boolean;
    readonly cells: ReadonlyMap<number, Cell>;
    readonly rawXml: XmlNode;
}

/** @public */
export class Sheet {
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState;
    readonly path: string;
    readonly rawPart: Part;
    readonly rawXml: XmlDocument;
    readonly dimension: SheetDimension | undefined;
    readonly sheetFormatPr: SheetFormatPr | undefined;
    readonly cols: readonly Col[];
    readonly rows: ReadonlyMap<number, Row>;
    readonly mergeCells: readonly MergeCell[];

    col(colIndex: number): Col | undefined;
    row(rowNumber: number): Row | undefined;
    cell(ref: string): Cell | undefined;
    cellAt(row: number, col: number): Cell | undefined;
    forEachCell(fn: (cell: Cell) => void): void;
}

/** @public */
export class Workbook {
    readonly date1904: boolean;
    readonly rawPackage: Package;
    readonly rawXml: XmlDocument;

    static open(bytes: Uint8Array, options?: OpenWorkbookOptions): Workbook;

    sheets(): readonly Sheet[];
    sheet(name: string): Sheet | undefined;
    sheetAt(index: number): Sheet | undefined;
    sharedStrings(): readonly string[];
}
```

## 5. 错误边界（`XlsxError`）

底层 ZIP/OPC 错误（`OpcError`）与 XML 语法错误（`XmlError`）原样透出；SpreadsheetML 领域结构错误抛出 `XlsxError`：

| `XlsxError.code` | 触发条件 |
| --- | --- |
| `MISSING_WORKBOOK` | 包根关系中找不到 `officeDocument` 目标 Part |
| `INVALID_WORKBOOK` | `workbook.xml` 根节点、`<sheet>` 必填属性或 `state` 不合法 |
| `MISSING_SHEET_PART` | `<sheet r:id="...">` 指向的 worksheet Part 不存在 |
| `INVALID_SHARED_STRINGS` | `sharedStrings.xml` 根节点不是 `<sst>` |
| `INVALID_SHARED_STRING_INDEX` | `t="s"` 的索引非合法非负整数、缺少 `sharedStrings.xml` 或索引越界 |
| `INVALID_WORKSHEET` | 工作表 XML 根节点不是 `<worksheet>`，或 `<sheetFormatPr>` / `<col>` / `<row>` 表级属性缺失必填项或格式非法 |
| `INVALID_CELL_REF` | `<row r>`、`<c r>`、`<dimension ref>` 或 `<mergeCell ref>` 坐标/范围格式非法或起止倒置 |
| `INVALID_CELL_VALUE` | 单元格数值、布尔值、公式类型或样式索引 `s` 非法 |

## 6. 增量扩展约定

新增工作表或工作簿子特性时，保持以下单向扩展路径：

1. **先双源调研**：按 `verify-ooxml-rule` 核对 ECMA-376 条款并用真实 Excel 样张验证，将客观事实独立落盘到 `docs/research/xlsx/` 对应 Part 子目录。
2. **公开命名 review**：对照 OOXML 术语拟定 `@public` 类型与字段，经维护者确认后再编码。
3. **1:1 子模块落地**：在 `src/features/worksheet/` 下按 OOXML 元素名新增独立解析文件（直接接收对应 `XmlNode`），在 `src/features/worksheet/index.ts` 的单遍分发 `switch` 中挂接，并补齐单元测试、脱敏真机 Excel 集成测试与中英双语 README。
