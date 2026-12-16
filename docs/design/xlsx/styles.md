# `@ooxml-inspector/xlsx` 样式专项设计（`styles.xml`）

本文档定义 `xl/styles.xml`（ECMA-376 Part 1 §18.8.39 `<styleSheet>`）在 `@ooxml-inspector/xlsx` Part Model（`src/parts/styles/`）中的 1:1 忠实模型、解析复用与错误边界。第 5 节定义[直接声明](#5-直接声明的样式查询)，第 6 节讨论[单元格坐标样式](#6-单元格坐标样式草案)。

- 所属模块总览：[README.md](./README.md)
- Facade 专项设计：[facade.md](./facade.md)
- 规范条款与真 Excel 实测档案：[docs/research/xlsx/styles/overview.md](../../research/xlsx/styles/overview.md)

## 1. 范围与忠实翻译规则

`src/parts/styles/` 严格属于 **Part Model（Part 忠实模型）**，仅将 `xl/styles.xml` 字节流按 ECMA-376 Part 1 翻译为不可变只读内存对象：

- **只做 1:1 翻译**：不做 `cellXfs` / `cellStyleXfs` 层叠继承、不补全内建 `numFmtId`（0–163）格式串、不跨 Part 查 `theme1.xml` 计算最终 RGB 颜色、不执行 `tint` 亮度换算、不校验跨表索引（如 `fontId`、`fillId`、`borderId`、`xfId`、`dxfId` 是否越界）。直接引用由第 5 节的 Style Facade 按需解析。
- **100% 对齐 OOXML 原始标签与属性名**：子元素与属性字段名严格沿用 ECMA-376 原名（如 `<font>` 使用 `b` / `i` / `sz` / `u` / `vertAlign` / `name`，不重命名为 `bold` / `italic` / `size` / `underline`）。
- **常规子对象不持有 `XmlNode`，仅顶层未知扩展回退**：顶层 `StylesPart` 实现 `XmlPartModel` 并提供私有字节快照懒解析 `xmlDocument(): XmlDocument`；`<numFmt>`、`<font>`、`<fill>`、`<border>`、`<xf>`、`<dxf>` 等已建模样式子对象均为纯只读数据；仅顶层 `<extLst>` 中的未建模扩展条目以 `UnknownExtension`（含独立且可 `JSON.stringify` 的 `XmlNode`）无损保留。
- **无损省略语义**：
  - XSD `use="optional"` 的标量属性与单个可选子元素在 XML 省略时均为 `undefined`；
  - 布尔子元素（如 `<b/>`）与下划线子元素（`<u/>`）的 `val` 在 ECMA-376 `CT_BooleanProperty` / `CT_UnderlineProperty` 中属于“元素出现即声明属性”的包装写法（XSD `default="true"` / `default="single"`）：本层展平为 `boolean | undefined` / `UnderlineValue | undefined`（元素缺失为 `undefined`，`<b/>` 为 `true`，`<b val="0"/>` 为 `false`，`<u/>` 为 `'single'`）；需核对字面写法时读取 `stylesPart.xmlDocument()`；
  - `<border>` 中显式出现的空侧边元素（如 `<left/>`）忠实产出 `{ style: undefined, color: undefined }`，与完全省略 `<left>` 时的 `undefined` 区分开；
  - 纯列表容器（`<numFmts>`、`<fonts>`、`<fills>`、`<borders>`、`<cellStyleXfs>`、`<cellXfs>`、`<cellStyles>`、`<dxfs>`、`<extLst>`）直接平铺为 `StylesPart` 上的 `readonly T[]`（容器省略或为空时返回 `[]`，不额外包裹冗余 `count`）；带附加属性的 `<tableStyles>` 单独建模为 `TableStyles | undefined`。

## 2. 目录结构与子读取器复用

```text
packages/xlsx/src/parts/styles/
├── index.ts          # <styleSheet> 单遍流式分发与 StylesPart 组装
├── color.ts          # CT_Color (StyleColor)
├── colors.ts         # <colors> (<indexedColors>, <mruColors>)
├── num-fmts.ts       # <numFmts> / <numFmt>（readNumFmt 供 <dxf> 复用）
├── fonts.ts          # <fonts> / <font>（readFont 供 <dxf> 与富文本 <rPr> 复用）
├── fills.ts          # <fills> / <fill> / <patternFill> / <gradientFill>（readFill 供 <dxf> 复用）
├── borders.ts        # <borders> / <border> / 侧边 CT_BorderPr（readBorder 供 <dxf> 复用）
├── alignment.ts      # <alignment>（供 <xf> 与 <dxf> 复用）
├── protection.ts     # <protection>（供 <xf> 与 <dxf> 复用）
├── xfs.ts            # <cellStyleXfs> / <cellXfs> / <xf>
├── cell-styles.ts    # <cellStyles> / <cellStyle>
├── dxfs.ts           # <dxfs> / <dxf>（复用上述 6 个子读取器）
└── table-styles.ts   # <tableStyles> / <tableStyle> / <tableStyleElement>
```

`parseStylesPart(part)` 通过 `readXmlBytes` 校验根节点为 SpreadsheetML 命名空间的 `<styleSheet>`，在顶层 `r.readChildren(...)` 按子元素本地名委托给对应子模块读取函数（其中 `<extLst>` 通过公共 `readExtLst` 保留为 `UnknownExtension[]`）；非 SpreadsheetML 命名空间元素静默跳过；对 `<styleSheet>` 内重复出现的单例容器（如重复 `<fonts>`、`<cellXfs>`、`<extLst>`）立即抛出 `XlsxError('INVALID_STYLES')`。

## 3. 顶层契约与区块映射

逐字段接口与枚举值以构建产物 `dist/parts/styles/*.d.ts` 为单一事实源。

```ts
// FWorkbook.parts 懒加载入口（无 styles 关系时返回 undefined 并缓存；目标缺失或非法时抛错且不缓存）
wb.parts.styles(): StylesPart | undefined;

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

| `<styleSheet>` 子区块 | 类型与关键建模细节 |
| --- | --- |
| `<numFmts>` | `NumFmt[]`：`numFmtId`、`formatCode`（经 `ST_Xstring` 解码） |
| `<fonts>` | `Font[]`：覆盖 `b`/`i`/`strike`/`outline`/`shadow`/`condense`/`extend`、`sz`、`color`、`name`、`family`、`charset`、`u`、`vertAlign`、`scheme`；富文本 `<rPr>` 对应 `RunPr`（使用 `<rFont>`） |
| `<fills>` | `Fill[]`：`<patternFill>` 与 `<gradientFill>` 互斥（按 XSD 校验） |
| `<borders>` | `Border[]`：同时保留 Transitional `left`/`right` 与 Strict `start`/`end`，加 `top`/`bottom`/`diagonal`/`vertical`/`horizontal` 与对角线/外框标志 |
| `<cellStyleXfs>` / `<cellXfs>` | `Xf[]`：原样保留 13 个属性与 `<alignment>`、`<protection>`，不做继承展开 |
| `<cellStyles>` | `CellStyle[]`：`name`、`xfId`、`builtinId`、`iLevel`、`hidden`、`customBuiltin` |
| `<dxfs>` | `Dxf[]`：复用 `font`/`numFmt`/`fill`/`alignment`/`border`/`protection` 6 个子读取器 |
| `<tableStyles>` | `TableStyles \| undefined`：保留 `defaultTableStyle`/`defaultPivotStyle` 与 `tableStyles` |
| `<colors>` | `StyleColors \| undefined`：保留自定义 `<indexedColors>` 与 `<mruColors>` |
| `<extLst>` | `UnknownExtension[]`：无损保留未知扩展的 `uri` 与 `XmlNode` |

## 4. 校验与错误边界（`INVALID_STYLES`）

所有样式表结构性或词法性错误均抛出 `XlsxError('INVALID_STYLES', message, { path })`：

1. **Part 与根节点**：`styles` 关系目标 Part 缺失；根元素不是 SpreadsheetML 命名空间的 `<styleSheet>`。
2. **重复单例**：`<styleSheet>` 内重复出现同一容器元素（含重复 `<extLst>`）；`<font>` 内重复出现同名属性子元素；`<fill>` 同时含多个 `<patternFill>` / `<gradientFill>` 或重复同类子元素；`<border>` 内重复出现同侧边元素；`<xf>` / `<dxf>` 内重复出现单例子元素；`<colors>` 内重复出现 `<indexedColors>` 或 `<mruColors>`。
3. **必填项与 XSD 词法范围**：
   - 必填属性缺失：`<numFmt>` 的 `numFmtId` / `formatCode`；`<stop>` 的 `position`；`<cellStyle>` 的 `xfId`；`<tableStyle>` 的 `name`；`<tableStyleElement>` 的 `type`；`<font>` 下带必填 `val` 的子元素（`name`、`charset`、`family`、`sz`、`vertAlign`、`scheme`）。
   - 必填子元素缺失：`<stop>` 缺失必填的 `<color>` 子元素（或包含多个 `<color>`）。
   - 数值/布尔/十六进制/枚举非法：所有 `xsd:unsignedInt`、`xsd:int`、`xsd:double`、`xsd:boolean` 走 `common/xml-attr.ts` 严格词法校验；`rgb` 校验 8 位十六进制（`ST_UnsignedIntHex`）；所有 XSD 枚举属性严格白名单匹配。不对未实测的细粒度超 XSD 范围预先做硬拒绝。
4. **允许省略与宽松项**：
   - 空集合容器（如 `<numFmts/>`、`<dxfs count="0"/>`）正常返回空数组 `[]`；
   - `count` 属性仅作规范提示，不校验与实际子项数是否一致；
   - 非 SpreadsheetML 命名空间元素静默跳过；`<extLst>` 内未知扩展条目以 `UnknownExtension` 无损保留。

## 5. 直接声明的样式查询

[行列句柄与样式查询](./facade.md#4-行列句柄与样式查询)中的三个 `declaredStyle()` 入口都返回 `FDeclaredStyle | undefined`。检查导出结果时，调用方需要区分某个位置省略了样式和显式引用第 0 条记录。这三个入口各自只读取自身声明。相关样张和重存差异见[行、列与单元格的样式索引](../../research/xlsx/styles/direct.md)。

| 入口 | 索引来源 |
| --- | --- |
| `ws.cell('B2').declaredStyle()` | `Cell.s` |
| `ws.row(2).declaredStyle()` | `Row.s`，可另从 `row.partModel?.customFormat` 检查原始标记 |
| `ws.col('B').declaredStyle()` | `Col.style` |

若底层对象或索引缺失，直接返回 `undefined`，无需加载样式表。显式索引 0 与其他索引一样，按需通过 `wb.parts.styles()` 查找 `cellXfs[index]`。例如 B 列声明了样式 3，B2 省略了 `s`，则列查询可返回索引 3，单元格查询仍返回 `undefined`。

### 5.1 FDeclaredStyle 代表一条 cellXfs 记录

同一工作簿内，多个位置可以引用同一条 XF。门面只保存解析该记录所需的信息，不持有行、列或单元格句柄，也不提供 `source`。同一工作簿内按索引复用成功解析的对象。

```ts
export interface FDeclaredStyle {
    readonly index: number;
    readonly partModel: Xf;
    readonly font: Font | undefined;
    readonly fill: Fill | undefined;
    readonly border: Border | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly protection: CellProtection | undefined;
    readonly numFmt: NumFmt | undefined;
}
```

`index` 为零基索引，`partModel` 指向原始 XF。各属性直接返回已有的只读 Part Model 对象。

- `font`、`fill`、`border` 分别按 `fontId`、`fillId`、`borderId` 读取对应数组。省略 ID 时返回 `undefined`，显式 0 读取首项。
- `alignment`、`protection` 读取 XF 的同名子对象，保留省略状态。
- `numFmt` 按 `numFmtId` 匹配 `numFmts` 中的显式定义。ID 并非数组下标。省略 ID 或没有匹配记录时返回 `undefined`，仍可从 `partModel.numFmtId` 检查原始 ID。

```ts
const style = ws.cell('B2').declaredStyle();
const fontName = style?.font?.name;
const fillColor = style?.fill?.patternFill?.fgColor;
const bottomBorder = style?.border?.bottom?.style;
const formatCode = style?.numFmt?.formatCode;
```

### 5.2 查询边界与错误时机

即使 `applyFont="0"`，`font` 仍返回 `fontId` 直接引用的字体。调用方可用 `style.partModel.applyFont` 单独检查标记。坐标选择的证据见[规范条款](../../research/xlsx/styles/coordinate-spec.md)与[Excel 交叉实验](../../research/xlsx/styles/coordinate-excel.md)。行列优先级和默认回退见第 6 节。直接查询不展开 XF 继承，不解释 `apply*`，不推导内建格式串和颜色。直接查询也不叠加条件格式或表格样式。

样式表自身的解析错误沿用第 4 节。以下引用错误统一抛出 `XlsxError('INVALID_STYLES')`。

| 条件 | 触发点 | 错误路径 |
| --- | --- | --- |
| 显式引用缺少样式表或 XF 越界 | 调用 `declaredStyle()` | 引用所在的工作表 |
| 字体、填充或边框索引越界 | 读取相应属性 | 样式表 |
| 同一 `numFmtId` 有多条定义 | 读取引用该 ID 的 `numFmt` | 样式表 |

首次查询显式数字格式 ID 时，工作簿按 ID 建立索引。重复的 ID 无法唯一确定记录，查询时保留歧义并报告错误。其他 ID 仍可查询，原始定义均可通过 `wb.parts.styles()?.numFmts` 检查。

## 6. 单元格坐标样式（草案）

检查导出文件时，`cell.declaredStyle()` 回答单元格自己写了什么。检查某个坐标上的基础格式时，`cell.style()` 先选择一条 `cellXfs` 记录，再读取它的组件。即使 `cell.exists === false`，坐标仍然可以有样式。行和列只保留 `declaredStyle()`。

```ts
export interface FCell {
    style(): FStyle | undefined;
}

export interface FStyle {
    readonly index: number;
    readonly partModel: Xf;
    readonly font: Font | undefined;
    readonly fill: Fill | undefined;
    readonly border: Border | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly protection: CellProtection | undefined;
    readonly numFmtId: number;
    readonly numFmt: NumFmt | undefined;
}
```

### 6.1 如何选取 XF

按表中顺序匹配，命中即停止。所选属性省略时使用隐式索引 0，不再查下一行。

| 条件 | 取值 |
| --- | --- |
| 存在单元格记录，包括空记录和只有公式的记录 | `Cell.s` |
| 没有单元格记录且 `Row.customFormat === true` | `Row.s` |
| 前两项未命中，存在覆盖该列的列记录 | 按文档顺序取最后一条覆盖记录的 `Col.style` |
| 均未命中 | 隐式索引 0 |

合并区域逐坐标查询。交叠列的选择与 `ws.col()` 检查首条声明的语义不同。例如[交叠列样张](../../../../packages/xlsx/tests/fixtures/style-selection/omit.xlsx)的 C1，最后一条列记录没有 style，坐标查询选 XF 0，列句柄仍能查到第一条上的 1。读样式不补写单元格，不影响遍历与使用范围。

### 6.2 调用示例

打开 [paths.xlsx](../../../../packages/xlsx/tests/fixtures/style-components/paths.xlsx) 的 Mix 工作表。第 4 行为黄底，B:E 列为蓝色粗体、两位小数。

```ts
const b4 = ws.cell('B4');
b4.exists;                                      // false
b4.declaredStyle();                             // undefined
b4.style()?.fill?.patternFill?.fgColor?.rgb;    // 'FFFFE699'
b4.style()?.numFmtId;                           // 0

ws.cell('C4').declaredStyle();                   // undefined，有值但省略 s
ws.cell('C4').style()?.index;                    // 0
ws.cell('D4').declaredStyle()?.index;            // 0，显式引用
ws.cell('D4').style()?.index;                    // 0
ws.cell('B5').style()?.font?.b;                  // true，第 5 行未启用行样式
ws.cell('B5').style()?.numFmtId;                 // 2
```

### 6.3 组件与缺失记录

- `index` 和 `partModel` 指向选中的原始 XF。保留原始 ID 的省略状态。共享同一 XF 的坐标可按工作簿和索引复用查询结果。
- `font`、`fill`、`border` 省略 ID 时读取对应集合的第 0 项。若集合也为空，返回 `undefined`。例如 [partial.xlsx](../../../../packages/xlsx/tests/fixtures/style-components/partial.xlsx) 的 B4 只声明了边框，`declaredStyle()?.font` 为 `undefined`，`style()?.font` 读取字体 0。不会从列补入蓝色粗体。
- `numFmtId` 为 `partModel.numFmtId ?? 0`。即使文件没有写出内建格式定义，也可直接断言 ID。`numFmt` 只查询该 ID 的显式定义。自定义格式可读 `style()?.numFmt?.formatCode`。
- `alignment` 和 `protection` 保留 XF 的子对象。未声明时返回 `undefined`，例如不能将缺少 protection 解释为已解锁。
- 隐式索引 0 且文件没有样式表或 XF 0 时，`style()` 返回 `undefined`。Excel 重存时可能补写默认记录，检查原件时不构造这条记录。
- 选中显式索引（包括 0）却找不到 XF 时，调用 `style()` 抛出 `INVALID_STYLES`。显式组件越界和数字格式重复沿用第 5.2 节的按需错误。未选中的引用不参与解引用。样式表本身的解析错误仍按第 4 节处理。

范围限于基础格式。没有 `source` 字段，不展开 XF 继承、不解释 `apply*`，也不计算条件格式、表格样式、主题色或本地化的内建格式字符串。

依据见[坐标对照](../../research/xlsx/styles/coordinate-excel.md)、[交叠列与缺失记录](../../research/xlsx/styles/coordinate-boundaries.md)和[组件组合实验](../../research/xlsx/styles/component-combinations.md)。缺失记录的返回值和损坏引用的错误处理属于检查库的设计选择。
