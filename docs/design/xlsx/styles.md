# `@ooxml-inspector/xlsx` 样式表 Part（`styles.xml`）设计

本文档定义 `xl/styles.xml`（ECMA-376 Part 1 §18.8.39 `<styleSheet>`）在 `@ooxml-inspector/xlsx` Part Model（`src/parts/styles/`）中的 1:1 忠实只读模型、流式解析约定与错误边界。

- 所属模块总览：[README.md](./README.md)
- 规范条款与真 Excel 实测档案：[docs/research/xlsx/styles/overview.md](../../research/xlsx/styles/overview.md)

## 1. 范围与边界

`src/parts/styles/` 严格属于 **Part Model（Part 忠实模型）**，仅负责把 `xl/styles.xml` 字节流按 ECMA-376 Part 1 忠实翻译为不可变只读内存对象：

- **只做 1:1 翻译**：不做 `cellXfs` / `cellStyleXfs` 层叠继承、不补全内建 `numFmtId`（0–163）格式串、不跨 Part 查 `theme1.xml` 计算最终 RGB 颜色、不执行 `tint` 亮度换算、不校验跨表索引（如 `fontId`、`fillId`、`borderId`、`xfId`、`dxfId` 是否越界）。上述跨表/跨 Part 语义查询留待后续 `facade/` 建立在 `StylesPart` 之上。
- **100% 对齐 OOXML 原始标签与属性名**：子元素与属性字段名严格沿用 ECMA-376 原名（如 `<font>` 使用 `b` / `i` / `sz` / `u` / `vertAlign` / `name`，而不是语义重命名为 `bold` / `italic` / `size` / `underline`）。
- **常规子对象不持有 `XmlNode`，仅顶层未知扩展回退**：顶层 `StylesPart` 实现 `XmlPartModel` 并提供私有字节快照懒解析 `xmlDocument(): XmlDocument`；`<numFmt>`、`<font>`、`<fill>`、`<border>`、`<xf>`、`<dxf>` 等已建模样式子对象均为纯只读数据；仅顶层 `<extLst>` 中的未建模扩展条目以 `UnknownExtension`（含独立且可 `JSON.stringify` 的 `XmlNode`）无损保留。
- **无损省略语义**：
  - XSD `use="optional"` 的标量属性与单个可选子元素在 XML 省略时均为 `undefined`；
  - 布尔子元素（如 `<b/>`）与下划线子元素（`<u/>`）的 `val` 在 ECMA-376 `CT_BooleanProperty` / `CT_UnderlineProperty` 中是“元素出现即声明属性”的包装写法（XSD `default="true"` / `default="single"`）：本层将其展平为 `boolean | undefined` / `UnderlineValue | undefined`（元素缺失为 `undefined`，`<b/>` 为 `true`，`<b val="0"/>` 为 `false`，`<u/>` 为 `'single'`）；若需核对 XML 字面写法是 `<b/>` 还是 `<b val="1"/>`，直接查 `stylesPart.xmlDocument()`；
  - `<border>` 中显式出现的空侧边元素（如 `<left/>`）忠实产出 `{ style: undefined, color: undefined }`，与完全省略 `<left>` 时的 `undefined` 区分开；
  - 纯列表容器（`<numFmts>`、`<fonts>`、`<fills>`、`<borders>`、`<cellStyleXfs>`、`<cellXfs>`、`<cellStyles>`、`<dxfs>`、`<extLst>`）直接平铺为 `StylesPart` 上的 `readonly T[]`（容器省略或为空时返回 `[]`，不额外包裹冗余 `count`）；带附加属性的 `<tableStyles>` 单独建模为 `TableStyles | undefined`；如需检查原始 `count` 属性，直接读取 `stylesPart.xmlDocument()`。

## 2. 目录结构与流式解析组织

```text
packages/xlsx/src/parts/styles/
├── index.ts          # <styleSheet> 单遍流式分发与 StylesPart 组装
├── color.ts          # CT_Color (StyleColor)
├── colors.ts         # <colors> (<indexedColors>, <mruColors>)
├── num-fmts.ts       # <numFmts> / <numFmt>（readNumFmt 供 <dxf> 复用）
├── fonts.ts          # <fonts> / <font>（readFont 供 <dxf> 复用）
├── fills.ts          # <fills> / <fill> / <patternFill> / <gradientFill>（readFill 供 <dxf> 复用）
├── borders.ts        # <borders> / <border> / 侧边 CT_BorderPr（readBorder 供 <dxf> 复用）
├── alignment.ts      # <alignment>（供 <xf> 与 <dxf> 复用）
├── protection.ts     # <protection>（供 <xf> 与 <dxf> 复用）
├── xfs.ts            # <cellStyleXfs> / <cellXfs> / <xf>
├── cell-styles.ts    # <cellStyles> / <cellStyle>
├── dxfs.ts           # <dxfs> / <dxf>（复用上述 6 个子读取器）
└── table-styles.ts   # <tableStyles> / <tableStyle> / <tableStyleElement>
```

解析遵循统一的 `XmlReader` Pull Cursor 约定：`parseStylesPart(part)` 调用 `readXmlBytes`，校验根节点为 SpreadsheetML 命名空间的 `<styleSheet>`，在顶层 `r.readChildren(...)` 按子元素本地名委托给对应子模块读取函数（其中 `<extLst>` 通过公共 `readExtLst` 保留为 `UnknownExtension[]`）；忽略非 SpreadsheetML 命名空间扩展元素；对 `<styleSheet>` 内重复出现的单例容器（如重复 `<fonts>`、`<cellXfs>`、`<extLst>` 等）立即抛出 `XlsxError('INVALID_STYLES')`。

## 3. 完整目标数据模型

### 3.1 `StylesPart` 与 `FWorkbook` 入口

`FWorkbook.parts` 提供按需懒加载方法：

```ts
/** 按需流式解析并缓存 `styles.xml`（不含 `styles` 关系时返回 `undefined`）。 */
wb.parts.styles(): StylesPart | undefined;
```

- 无 `styles` 关系时返回 `undefined` 并缓存。
- `styles` 关系存在但目标 Part 缺失时抛出 `XlsxError('INVALID_STYLES')`（解析失败不缓存）。

`StylesPart` 目标完整字段（按增量步骤依次交付，未实现区块不暴露占位字段）：

```ts
/** @public */
export interface StylesPart extends XmlPartModel {
    readonly numFmts: readonly NumFmt[];
    readonly fonts: readonly Font[];
    readonly fills: readonly Fill[];
    readonly borders: readonly Border[];
    readonly cellStyleXfs: readonly Xf[];
    readonly cellXfs: readonly Xf[];
    readonly cellStyles: readonly CellStyle[];
    readonly dxfs: readonly Dxf[];
    readonly tableStyles: TableStyles | undefined;
    readonly colors: StyleColors | undefined;
    readonly extLst: readonly UnknownExtension[];
}
```

### 3.2 `StyleColor`、`StyleColors` 与 `NumFmt`

```ts
/** 通用颜色节点（CT_Color，ECMA-376 §18.3.1.15）。 @public */
export interface StyleColor {
    readonly auto: boolean | undefined;
    readonly indexed: number | undefined;
    readonly rgb: string | undefined;
    readonly theme: number | undefined;
    readonly tint: number | undefined;
}

/** 调色板 RGB 项（CT_RgbColor，ECMA-376 §18.8.34）。 @public */
export interface RgbColor {
    readonly rgb: string | undefined;
}

/** 自定义调色板与最近颜色容器（CT_Colors，ECMA-376 §18.8.11）。 @public */
export interface StyleColors {
    readonly indexedColors: readonly RgbColor[];
    readonly mruColors: readonly StyleColor[];
}

/** 数字格式项（CT_NumFmt，ECMA-376 §18.8.30）。 @public */
export interface NumFmt {
    readonly numFmtId: number;
    /** 经 ST_Xstring 解码后的格式串。 */
    readonly formatCode: string;
}
```

### 3.3 `Font`（ECMA-376 §18.8.22）

```ts
/** @public */
export type UnderlineValue =
    | 'single'
    | 'double'
    | 'singleAccounting'
    | 'doubleAccounting'
    | 'none';

/** @public */
export type VerticalAlignFont = 'baseline' | 'superscript' | 'subscript';

/** @public */
export type FontScheme = 'none' | 'major' | 'minor';

/** @public */
export interface Font {
    readonly name: string | undefined;
    readonly charset: number | undefined;
    readonly family: number | undefined;
    readonly b: boolean | undefined;
    readonly i: boolean | undefined;
    readonly strike: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly shadow: boolean | undefined;
    readonly condense: boolean | undefined;
    readonly extend: boolean | undefined;
    readonly color: StyleColor | undefined;
    readonly sz: number | undefined;
    readonly u: UnderlineValue | undefined;
    readonly vertAlign: VerticalAlignFont | undefined;
    readonly scheme: FontScheme | undefined;
}
```

### 3.4 `Fill`（ECMA-376 §18.8.20 / §18.8.32 / §18.8.24）

```ts
/** @public */
export type PatternType =
    | 'none'
    | 'solid'
    | 'mediumGray'
    | 'darkGray'
    | 'lightGray'
    | 'darkHorizontal'
    | 'darkVertical'
    | 'darkDown'
    | 'darkUp'
    | 'darkGrid'
    | 'darkTrellis'
    | 'lightHorizontal'
    | 'lightVertical'
    | 'lightDown'
    | 'lightUp'
    | 'lightGrid'
    | 'lightTrellis'
    | 'gray125'
    | 'gray0625';

/** @public */
export interface PatternFill {
    readonly patternType: PatternType | undefined;
    readonly fgColor: StyleColor | undefined;
    readonly bgColor: StyleColor | undefined;
}

/** @public */
export type GradientType = 'linear' | 'path';

/** @public */
export interface GradientStop {
    readonly position: number;
    readonly color: StyleColor;
}

/** @public */
export interface GradientFill {
    readonly type: GradientType | undefined;
    readonly degree: number | undefined;
    readonly left: number | undefined;
    readonly right: number | undefined;
    readonly top: number | undefined;
    readonly bottom: number | undefined;
    readonly stops: readonly GradientStop[];
}

/** @public */
export interface Fill {
    readonly patternFill: PatternFill | undefined;
    readonly gradientFill: GradientFill | undefined;
}
```

### 3.5 `Border`（ECMA-376 §18.8.4 / §18.8.6）

```ts
/** @public */
export type BorderStyle =
    | 'none'
    | 'thin'
    | 'medium'
    | 'dashed'
    | 'dotted'
    | 'thick'
    | 'double'
    | 'hair'
    | 'mediumDashed'
    | 'dashDot'
    | 'mediumDashDot'
    | 'dashDotDot'
    | 'mediumDashDotDot'
    | 'slantDashDot';

/** @public */
export interface BorderPr {
    readonly style: BorderStyle | undefined;
    readonly color: StyleColor | undefined;
}

/** @public */
export interface Border {
    readonly diagonalUp: boolean | undefined;
    readonly diagonalDown: boolean | undefined;
    readonly outline: boolean | undefined;
    readonly left: BorderPr | undefined;
    readonly right: BorderPr | undefined;
    readonly start: BorderPr | undefined;
    readonly end: BorderPr | undefined;
    readonly top: BorderPr | undefined;
    readonly bottom: BorderPr | undefined;
    readonly diagonal: BorderPr | undefined;
    readonly vertical: BorderPr | undefined;
    readonly horizontal: BorderPr | undefined;
}
```

### 3.6 `CellAlignment`、`CellProtection`、`Xf` 与 `CellStyle`

```ts
/** @public */
export type HorizontalAlignment =
    | 'general'
    | 'left'
    | 'center'
    | 'right'
    | 'fill'
    | 'justify'
    | 'centerContinuous'
    | 'distributed';

/** @public */
export type VerticalAlignment = 'top' | 'center' | 'bottom' | 'justify' | 'distributed';

/** @public */
export interface CellAlignment {
    readonly horizontal: HorizontalAlignment | undefined;
    readonly vertical: VerticalAlignment | undefined;
    readonly textRotation: number | undefined;
    readonly wrapText: boolean | undefined;
    readonly indent: number | undefined;
    readonly relativeIndent: number | undefined;
    readonly justifyLastLine: boolean | undefined;
    readonly shrinkToFit: boolean | undefined;
    readonly readingOrder: number | undefined;
}

/** @public */
export interface CellProtection {
    readonly locked: boolean | undefined;
    readonly hidden: boolean | undefined;
}

/** 单元格/样式格式记录（CT_Xf，ECMA-376 §18.8.45）。 @public */
export interface Xf {
    readonly numFmtId: number | undefined;
    readonly fontId: number | undefined;
    readonly fillId: number | undefined;
    readonly borderId: number | undefined;
    readonly xfId: number | undefined;
    readonly quotePrefix: boolean | undefined;
    readonly pivotButton: boolean | undefined;
    readonly applyNumberFormat: boolean | undefined;
    readonly applyFont: boolean | undefined;
    readonly applyFill: boolean | undefined;
    readonly applyBorder: boolean | undefined;
    readonly applyAlignment: boolean | undefined;
    readonly applyProtection: boolean | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly protection: CellProtection | undefined;
}

/** 命名单元格样式（CT_CellStyle，ECMA-376 §18.8.7）。 @public */
export interface CellStyle {
    readonly name: string | undefined;
    readonly xfId: number;
    readonly builtinId: number | undefined;
    readonly iLevel: number | undefined;
    readonly hidden: boolean | undefined;
    readonly customBuiltin: boolean | undefined;
}
```

### 3.7 `Dxf` 与 `TableStyles`

```ts
/** 差量格式记录（CT_Dxf，ECMA-376 §18.8.14）。 @public */
export interface Dxf {
    readonly font: Font | undefined;
    readonly numFmt: NumFmt | undefined;
    readonly fill: Fill | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly border: Border | undefined;
    readonly protection: CellProtection | undefined;
}

/** @public */
export type TableStyleType =
    | 'wholeTable'
    | 'headerRow'
    | 'totalRow'
    | 'firstColumn'
    | 'lastColumn'
    | 'firstRowStripe'
    | 'secondRowStripe'
    | 'firstColumnStripe'
    | 'secondColumnStripe'
    | 'firstHeaderCell'
    | 'lastHeaderCell'
    | 'firstTotalCell'
    | 'lastTotalCell'
    | 'firstSubtotalColumn'
    | 'secondSubtotalColumn'
    | 'thirdSubtotalColumn'
    | 'firstSubtotalRow'
    | 'secondSubtotalRow'
    | 'thirdSubtotalRow'
    | 'blankRow'
    | 'firstColumnSubheading'
    | 'secondColumnSubheading'
    | 'thirdColumnSubheading'
    | 'firstRowSubheading'
    | 'secondRowSubheading'
    | 'thirdRowSubheading'
    | 'pageFieldLabels'
    | 'pageFieldValues';

/** @public */
export interface TableStyleElement {
    readonly type: TableStyleType;
    readonly size: number | undefined;
    readonly dxfId: number | undefined;
}

/** @public */
export interface TableStyle {
    readonly name: string;
    readonly pivot: boolean | undefined;
    readonly table: boolean | undefined;
    readonly tableStyleElements: readonly TableStyleElement[];
}

/** @public */
export interface TableStyles {
    readonly defaultTableStyle: string | undefined;
    readonly defaultPivotStyle: string | undefined;
    readonly tableStyles: readonly TableStyle[];
}
```

## 4. 校验与错误边界（`INVALID_STYLES`）

所有样式表结构性或词法性错误均抛出 `XlsxError('INVALID_STYLES', message, { path })`：

1. **Part 与根节点**：`styles` 关系目标 Part 缺失；根元素不是 SpreadsheetML 命名空间的 `<styleSheet>`。
2. **重复单例**：`<styleSheet>` 内重复出现同一容器元素；`<font>` 内重复出现同名属性子元素；`<fill>` 同时含多个 `<patternFill>` / `<gradientFill>` 或重复同类子元素；`<border>` 内重复出现同侧边元素；`<xf>` / `<dxf>` 内重复出现单例子元素；`<colors>` 内重复出现 `<indexedColors>` 或 `<mruColors>`。
3. **必填项与 XSD 词法范围**：
   - 必填属性缺失：`<numFmt>` 的 `numFmtId` / `formatCode`；`<stop>` 的 `position`；`<cellStyle>` 的 `xfId`；`<tableStyle>` 的 `name`；`<tableStyleElement>` 的 `type`；`<font>` 下带必填 `val` 的子元素（`name`、`charset`、`family`、`sz`、`vertAlign`、`scheme`）。
   - 必填子元素缺失：`<stop>` 缺失必填的 `<color>` 子元素（或包含多个 `<color>`）。
   - 数值/布尔/十六进制/枚举非法：所有 `xsd:unsignedInt`、`xsd:int`、`xsd:double`、`xsd:boolean` 走 `common/xml-attr.ts` 严格词法校验；`rgb` 校验 8 位十六进制（`ST_UnsignedIntHex`）；所有 XSD 枚举属性严格白名单匹配。超出 XSD 基础类型的细粒度取值范围约束（如 `tint`、`sz`、`textRotation`、`tableStyleElement.size` 等）随各子专题在 `docs/research/xlsx/styles/` 完成规范条款核对与实测后再逐项确定，不对未验证边界预先做超 XSD 硬拒绝。
4. **允许省略与宽松项**：
   - 空集合容器（如 `<numFmts/>`、`<dxfs count="0"/>`）正常返回空数组 `[]`；
   - `count` 属性仅作规范提示，不校验与实际子项数是否一致；
   - 非 SpreadsheetML 命名空间元素静默跳过；`<extLst>` 内未知扩展条目以 `UnknownExtension`（`type: 'unknown'`、`uri`、`node: XmlNode`）无损保留。
