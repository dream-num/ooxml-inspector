# `@ooxml-inspector/xlsx` 公式 Facade 专项设计

本文档定义 `@ooxml-inspector/xlsx` 中单元格公式的高层只读门面（`FFormula` 与 `FCell.formula()`）的契约、共享公式 `si` 展开规则、区域公式归属反查、动态数组 `xl/metadata.xml` 解引用与错误边界。

- 模块总览：[README.md](../README.md)
- Facade 总纲：[facade.md](./README.md)
- 公式词法、AST 与无损偏移基础包：[../formula.md](../../formula.md)
- 规范与真 Excel 实测档案：[worksheet/formulas.md](../../../research/xlsx/worksheet/formulas.md)、[metadata.md](../../../research/xlsx/metadata.md)、[formula-syntax.md](../../../research/xlsx/formula-syntax.md)

## 1. 职责边界与核心取舍

1. **统一方法入口与单一扁平接口**：
   - `FCell.formula(): FFormula | undefined` 与 `cell.style()`、`cell.comment()`、`cell.hyperlink()` 保持一致的按需方法风格，不引入独立的 `kind` 判别联合，也不在 `FRange` 额外扩展 `formulas()`。
   - `FFormula` 采用与 `FStyle` / `FFill` / `FBorder` 一致的单一扁平只读接口，沿用 OOXML `FormulaType`（`'normal' | 'shared' | 'array' | 'dataTable'`）与 `si` 命名，不挂 `ast()`（需要语法树时由调用方直接用 `@ooxml-inspector/formula` 的 `parseFormula()`）与 `hasCachedValue`（单元格缓存状态由 `FCell.valueType` 与 `FCell.partModel?.v` 负责）。
2. **Part Model 保持忠实，展开与反查留在 Facade**：
   - `WorksheetPart` 与 `CellFormula` 1:1 保留 `<f>` 声明（含 `ST_Xstring` 解码后的 `text` 与全部原始属性）；`FFormula` 按需通过 `.partModel` 与 `.masterPartModel` 分别下钻当前格和主格的原始 `<f>`。
   - 索引在 `FWorksheet` 内部按需懒构建；不调用 `cell.formula()` 时零扫描开销，且不污染 `usedRange()` 与 `iterCells()`。

## 2. 公开契约

```ts
export interface FFormula {
    /** 规范化公式类型（沿用 OOXML FormulaType；区域从属格沿用主格类型，其余省略 t 时为 'normal'）。 */
    readonly type: FormulaType;
    /** 当前格生效的公式正文（移除正文前的单个 '='）：shared 从属格按 si 展开；array 非首格返回主格公式；dataTable 为 undefined。 */
    readonly text: string | undefined;
    /** 覆盖范围（shared / array / dataTable 对应主格 ref；normal 或省略 ref 时为 undefined）。 */
    readonly range: FRange | undefined;
    /** 当前格是否为主格（normal 恒为 true；shared / array / dataTable 首格为 true，从属或区域内其余格为 false）。 */
    readonly isMaster: boolean;
    /** 主格规范化大写 A1 坐标（normal 为自身 ref；shared / array / dataTable 指向主格）。 */
    readonly masterRef: string;
    /** 共享公式组索引（沿用 OOXML 属性名 si；非 shared 为 undefined）。 */
    readonly si: number | undefined;
    /** 是否为动态数组公式（仅 array 时经主格 cm 与 xl/metadata.xml 解引用 XLDAPR 且 fDynamic === true；其余为 false）。 */
    readonly isDynamic: boolean;
    /** 当前格自身的原始 <f> 模型（保留从属格的 <f ca="1"/>，省略 <f> 时为 undefined）。 */
    readonly partModel: CellFormula | undefined;
    /** 主格的原始 <f> 模型（normal 与主格等价于 partModel；从属或区域内其余格指向主格 <f>）。 */
    readonly masterPartModel: CellFormula;
}
```

入口：`FCell.formula(): FFormula | undefined`。

## 3. 四类公式解析与反查规则

当单元格省略 `<f>`（含缺失格），或自身 `<f>` 的 `t`、`text`、`ref`、`si` 均为 `undefined` 时，先反查覆盖当前坐标的首个多格数组或模拟运算表。命中时按从属格处理，`partModel` 保留自身声明，例如 Excel 写出的 `<f ca="1"/>` 可经 `partModel?.ca` 读取。归属不依赖 `ca` 的值。未命中时，省略 `<f>` 返回 `undefined`，空 `<f>` 按普通公式处理。

依据[前导等号实测](../../../research/xlsx/worksheet/formulas.md#公式正文的前导等号)，普通公式、共享主格与数组主格的生效正文 `effectiveText` 去掉单个前导 `=` 及其前的 ASCII 空格。其余空格和表达式内的比较符不变。孤立的 `=` 和以 `==` 开头的正文原样保留，避免把异常输入改为空串或有效公式。此处理不修改 `partModel` 或 `masterPartModel`。

### 3.1 普通公式（`normal`）

- 触发条件：未按上述规则归入区域，当前格存在 `<f>`，且 `f.t === undefined` 或 `f.t === 'normal'`。
- 返回 `type: 'normal'`、`text: effectiveText(f.text)`、`range: undefined`、`isMaster: true`、`masterRef: cell.ref`、`si: undefined`、`isDynamic: false`、`partModel: f`、`masterPartModel: f`。
- 若 `<f/>` 为空（`f.text === undefined`），忠实保留 `text: undefined`；普通公式不触发 `parseFormula` / `shiftFormula`。

### 3.2 共享公式（`shared`）与 `si` 偏移展开

依据 ECMA-376 Part 1 §18.3.1.40 与 [worksheet/formulas.md](../../../research/xlsx/worksheet/formulas.md#边界输入读取与重存) 实测：

1. **按单元格 opt-in 归属**：仅当单元格自身 `<f>` 声明 `t === 'shared'` 时按共享公式解析；主格 `ref` 范围内的空白格、纯值格或普通公式格**不继承**主格公式，仍按自身内容返回（`undefined` 或普通公式）。
2. **主格与从属格判定**：
   - `t === 'shared'` 必须携带 `si`，缺失时抛 `XlsxError('INVALID_FORMULA')`。
   - 携带 `ref !== undefined` 的条目视为主格声明；不带 `ref` 的条目视为从属格（即便从属格误带非空 `<f>` 正文，按 §18.3.1.40 与实测忽略其正文，以主格展开结果覆盖）。
   - 主格必须包含非空公式正文 `text`，且同工作表内同一 `si` 只能有一个主格；否则在访问该 `si` 组任一格时抛出 `XlsxError('INVALID_FORMULA')`。
   - 主格自身与从属格坐标均须落在主格 `ref` 范围内，且从属格须在 XML 文档顺序中位于主格之后（允许主格不在 `ref` 左上角并产生负列偏移，与 Excel 实测一致）；主格越界、孤儿 `si`、从属格先于主格或落在 `ref` 之外均抛出 `XlsxError('INVALID_FORMULA')`。
3. **偏移展开与越界回绕**：
   - 主格返回 `masterText = effectiveText(master.text)`；
   - 从属格调用 `@ooxml-inspector/formula` 的 `shiftFormula(masterText, cell.row - master.row, cell.col - master.col, { overflow: 'wrap' })`，对齐 Excel 从 `.xlsx` XML 加载 `<f t="shared"/>` 时按 `1048576 × 16384` 取模回绕、且不重排静态区域端点的实测行为；
   - 若 `shiftFormula` 抛出 `FormulaError`，包装为 `XlsxError('INVALID_FORMULA', ..., { path, cellRef, cause })`。

### 3.3 数组公式（`array`）与动态数组解引用

1. **坐标归属**：
   - 若当前格自身携带 `<f t="array">`：作为主格返回 `isMaster: true`、`masterRef: cell.ref`、`text: effectiveText(f.text)`、`range` 为 `f.ref` 对应的 `FRange`（省略 `ref` 时 `undefined`）、`partModel: f`、`masterPartModel: f`。
   - 数组从属格返回 `isMaster: false`、`masterRef: master.ref`、`text: effectiveText(master.f.text)`、`range`、`partModel: cell?.f`、`masterPartModel: master.f`。
2. **动态数组判定（`isDynamic`）**：
   - 仅当 `type === 'array'` 且主格 `masterCell.cm !== undefined` 且 `masterCell.cm > 0`（XSD `cm` 默认 `"0"` 视为未声明元数据）时，按需读取 `wb.parts.metadata()`：
     - 缺失 `xl/metadata.xml` 或 `cm` 超出 `metadata.cellMetadata` 范围（1-based）：抛出 `XlsxError('INVALID_METADATA', ..., { path, cellRef })`；
     - 遍历 `cellMetadata[cm - 1].rc`：检查 1-based `rc.t` 在 `metadata.metadataTypes` 内（越界抛 `INVALID_METADATA`）；找到 `name === 'XLDAPR'` 时，查找同名 `futureMetadata` 区块中的 `bk[rc.v]`（越界抛 `INVALID_METADATA`），检查其 `extLst` 中是否存在 `type === 'dynamicArrayProperties'` 且 `fDynamic === true`（按 `[MS-XLSX]` 忽略 `fCollapsed`）。
     - 若 `cm` 指向其他非 `XLDAPR` 元数据，或 `XLDAPR` 对应项 `fDynamic !== true`，返回 `isDynamic: false`（与 Excel 降级为传统 CSE 数组实测一致）。

### 3.4 模拟运算表（`dataTable`）

- 首格（`<f t="dataTable" .../>`）返回 `type: 'dataTable'`、`text: undefined`、`range`（对应 `f.ref`）、`isMaster: true`、`masterRef: cell.ref`、`si: undefined`、`isDynamic: false`、`partModel: f`、`masterPartModel: f`。
- 按本节开头的规则命中的从属格返回同组 `FFormula`（`isMaster: false`、`partModel: cell?.f`、`masterPartModel: master.f`），调用方经 `masterPartModel` 可直接核对 `dt2D`、`dtr`、`r1`、`r2`、`del1`、`del2`。

## 4. 错误隔离与性能边界

1. **局部按需 fail-fast**：索引构建记录每个 `si` 组与区域公式的原始声明及冲突状态，不因同表某个损坏的 `si` 组导致查询其他合法单元格失败；仅在访问受损 `si` 组或受损数组公式所属单元格（含主格与非首格）的 `cell.formula()` 时抛出 `XlsxError('INVALID_FORMULA')` / `XlsxError('INVALID_METADATA')`。
2. **零额外开销与缓存**：
   - 未调用 `cell.formula()` 时，公式门面不扫描 `rows`、不加载 `xl/metadata.xml`、不调用 `@ooxml-inspector/formula`；
   - 同一 `FCell` 句柄的 `formula()` 按句柄缓存（同一句柄重复读取 O(1)）；`WorksheetFormulaIndex` 每张工作表懒构建一次；动态数组 `isDynamic` 判定按 `cm` 索引缓存。
