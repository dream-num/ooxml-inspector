# `@ooxml-inspector/xlsx` 样式专项设计（`styles.xml`）

本文档定义 `xl/styles.xml`（ECMA-376 Part 1 §18.8.39 `<styleSheet>`）在 `@ooxml-inspector/xlsx` Part Model（`src/parts/styles/`）中的 1:1 忠实模型、解析复用与错误边界。第 5 节定义[直接声明](#5-直接声明的样式查询)，第 6 节定义[单元格坐标样式](#6-单元格坐标样式)。第 7–9 节说明[默认格式](#7-工作簿默认单元格格式)、[命名样式](#8-命名样式查询)及[反查](#9-从样式反查命名样式)。第 10、11 节分别说明[数字格式查询](#10-数字格式查询)和[字体与颜色](#11-字体与颜色)。

- 所属模块总览：[README.md](./README.md)
- Facade 专项设计：[facade.md](./facade.md)
- 规范条款与真 Excel 实测档案：[docs/research/xlsx/styles/overview.md](../../research/xlsx/styles/overview.md)

## 1. 范围与忠实翻译规则

`src/parts/styles/` 严格属于 **Part Model（Part 忠实模型）**，仅将 `xl/styles.xml` 字节流按 ECMA-376 Part 1 和 `[MS-XLSX]` 翻译为只读数据对象。

- **只做 1:1 翻译**：不做 `cellXfs` / `cellStyleXfs` 层叠继承、不补全内建 `numFmtId`（0–163）格式串、不跨 Part 查 `theme1.xml` 计算最终 RGB 颜色、不执行 `tint` 亮度换算、不校验跨表索引（如 `fontId`、`fillId`、`borderId`、`xfId`、`dxfId` 是否越界）。直接引用由第 5 节的 Style Facade 按需解析。
- **100% 对齐 OOXML 原始标签与属性名**：子元素与属性字段名严格沿用 ECMA-376 原名（如 `<font>` 使用 `b` / `i` / `sz` / `u` / `vertAlign` / `name`，不重命名为 `bold` / `italic` / `size` / `underline`）。
- **未知扩展**。`StylesPart` 保留私有字节快照，按需解析并缓存 `xmlDocument()`。样式表和命名样式各自的 `extLst` 按声明顺序保留未知扩展。只有 `UnknownExtension` 持有可单独序列化的 `XmlNode`。
- **无损省略语义**：
  - XSD `use="optional"` 的标量属性与单个可选子元素在 XML 省略时均为 `undefined`；
  - 布尔子元素（如 `<b/>`）与下划线子元素（`<u/>`）的 `val` 在 ECMA-376 `CT_BooleanProperty` / `CT_UnderlineProperty` 中属于“元素出现即声明属性”的[包装写法](../architecture.md#part-model-的省略规则)（XSD `default="true"` / `default="single"`）：本层展平为 `boolean | undefined` / `UnderlineValue | undefined`（元素缺失为 `undefined`，`<b/>` 为 `true`，`<b val="0"/>` 为 `false`，`<u/>` 为 `'single'`）；需核对字面写法时读取 `stylesPart.xmlDocument()`；
  - `<border>` 中显式出现的空侧边元素（如 `<left/>`）忠实产出 `{ style: undefined, color: undefined }`，与完全省略 `<left>` 时的 `undefined` 区分开；
  - 纯列表容器（`<numFmts>`、`<fonts>`、`<fills>`、`<borders>`、`<cellStyleXfs>`、`<cellXfs>`、`<cellStyles>`、`<dxfs>`、`<extLst>`）直接平铺为 `StylesPart` 上的 `readonly T[]`（容器省略或为空时返回 `[]`，不额外包裹冗余 `count`）；带附加属性的 `<tableStyles>` 单独建模为 `TableStyles | undefined`。

## 2. 目录结构与子读取器复用

```text
packages/xlsx/src/parts/styles/
├── index.ts          # <styleSheet> 单遍流式分发与 StylesPart 组装
├── count.ts          # 读取样式集合声明的条数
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
├── dxfs.ts           # 读取样式表 <dxf> 和工作表 <x14:dxf>，复用上述 6 个子读取器
├── extensions.ts     # <extLst> 中的切片器与时间线样式
└── table-styles.ts   # <tableStyles> / <tableStyle> / <tableStyleElement>
```

`parseStylesPart(part)` 通过 `readXmlBytes` 校验根节点为 SpreadsheetML 命名空间的 `<styleSheet>`，在顶层 `r.readChildren(...)` 按子元素本地名委托给对应子模块读取函数。`<extLst>` 由 `readStylesExtensions` 调用公共 `readExtLst` 分派。根节点下其他命名空间的元素会被跳过。对 `<styleSheet>` 内重复出现的单例容器（如重复 `<fonts>`、`<cellXfs>`、`<extLst>`）立即抛出 `XlsxError('INVALID_STYLES')`。

`readDxf` 同时供样式表和[工作表条件格式](README.md#31-通用基元与-extlst-扩展模式)使用。两处的格式分量都采用 SpreadsheetML 主命名空间。样式表中的 `dxf` 跳过未知子元素。工作表的 `x14:dxf` 拒绝未知或命名空间错误的直接子元素，嵌套的 `extLst` 原文从工作表的 `xmlDocument()` 读取。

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
    readonly extLst: readonly StylesExtension[];
}
```

| `<styleSheet>` 子区块 | 类型与关键建模细节 |
| --- | --- |
| `<numFmts>` | `NumFmt[]`：`numFmtId`、`formatCode`（经 `ST_Xstring` 解码） |
| `<fonts>` | `Font[]`：覆盖 `b`/`i`/`strike`/`outline`/`shadow`/`condense`/`extend`、`sz`、`color`、`name`、`family`、`charset`、`u`、`vertAlign`、`scheme`；富文本 `<rPr>` 对应 `RunPr`（使用 `<rFont>`） |
| `<fills>` | `Fill[]`：`<patternFill>` 与 `<gradientFill>` 互斥（按 XSD 校验） |
| `<borders>` | `Border[]`：同时保留 Transitional `left`/`right` 与 Strict `start`/`end`，加 `top`/`bottom`/`diagonal`/`vertical`/`horizontal` 与对角线/外框标志 |
| `<cellStyleXfs>` / `<cellXfs>` | `Xf[]`：原样保留 13 个属性与 `<alignment>`、`<protection>`，不做继承展开 |
| `<cellStyles>` | `CellStyle[]`：`name`、`uid`、`xfId`、`builtinId`、`iLevel`、`hidden`、`customBuiltin`、`extLst` |
| `<dxfs>` | `Dxf[]`：复用 `font`/`numFmt`/`fill`/`alignment`/`border`/`protection` 6 个子读取器 |
| `<tableStyles>` | `TableStyles \| undefined`：保留 `defaultTableStyle`、`defaultPivotStyle`、`count` 与 `tableStyles` |
| `<colors>` | `StyleColors \| undefined`：保留自定义 `<indexedColors>` 与 `<mruColors>` |
| `<extLst>` | `StylesExtension[]` 按声明顺序保存切片器样式、时间线样式和未知扩展 |

`type` 为 `slicerStyles` 或 `timelineStyles` 时，分别读取 `SlicerStylesExtension` 和 `TimelineStylesExtension`。两者都保留默认样式名和自定义样式列表。列表可以为空。自定义样式省略元素容器时，`slicerStyleElements` 或 `timelineStyleElements` 为 `undefined`。

[切片器与时间线样式](../../research/xlsx/styles/slicer-timeline-styles.md)的 `dxfId` 分别引用 x14 和 x15 扩展的差量格式。这两个 `dxfs` 扩展由 `UnknownExtension` 保留，与顶层 `StylesPart.dxfs` 分开。Part Model 不解析表样式和差量格式引用，也不将默认样式名写入视图。

`TableStyles.count` 和 `TableStyle.count` 分别保留文件声明的样式数和区域规则数。两者省略时均为 `undefined`，实际条数分别取 `tableStyles.length` 和 `tableStyleElements.length`。

`TableStyle.uid` 读取样式定义上的 `xr9:uid`。Excel [重存时可能补写标识并重排差量格式](../../research/xlsx/styles/dxfs-table-styles.md#边界输入读取与重存)。读取原件时保留标识的省略状态，区域规则的 `dxfId` 只记录该文件中的索引。

## 4. 校验与错误边界（`INVALID_STYLES`）

所有样式表结构性或词法性错误均抛出 `XlsxError('INVALID_STYLES', message, { path })`：

1. **Part 与根节点**：`styles` 关系目标 Part 缺失；根元素不是 SpreadsheetML 命名空间的 `<styleSheet>`。
2. **重复单例**：`<styleSheet>` 内重复出现同一容器元素（含重复 `<extLst>`）；`<font>` 内重复出现同名属性子元素；`<fill>` 同时含多个 `<patternFill>` / `<gradientFill>` 或重复同类子元素；`<border>` 内重复出现同侧边元素；`<xf>` / `<dxf>` 内重复出现单例子元素；`<colors>` 内重复出现 `<indexedColors>` 或 `<mruColors>`。
3. **必填项与 XSD 词法范围**：
   - 必填属性缺失：`<numFmt>` 的 `numFmtId` / `formatCode`；`<stop>` 的 `position`；`<cellStyle>` 的 `xfId`；`<tableStyle>` 的 `name`；`<tableStyleElement>` 的 `type`；`<font>` 下带必填 `val` 的子元素（`name`、`charset`、`family`、`sz`、`vertAlign`、`scheme`）。
   - `<tableStyle>` 声明了 `xr9:uid` 时，按 [`ST_Guid`](../../research/xlsx/revision-uids.md#规范) 校验。
   - 必填子元素缺失：`<stop>` 缺失必填的 `<color>` 子元素（或包含多个 `<color>`）。
   - 数值/布尔/十六进制/枚举非法：所有 `xsd:unsignedInt`、`xsd:int`、`xsd:double`、`xsd:boolean` 走 `common/xml-attr.ts` 严格词法校验；`rgb` 校验 8 位十六进制（`ST_UnsignedIntHex`）；所有 XSD 枚举属性严格白名单匹配。不对未实测的细粒度超 XSD 范围预先做硬拒绝。
   - 命名样式的 `xr:uid` 须符合 `ST_Guid`。`cellStyle` 内仅允许一个可选的 SpreadsheetML `extLst`，其中只接受 SpreadsheetML 的 `ext` 作为扩展条目。未知扩展的载荷不做额外校验。
4. **已识别的样式扩展**：按 URI 忽略大小写匹配，保留原有大小写。每个扩展要求一个命名空间和名称匹配的载荷。检查默认名称与自定义名称属性是否存在，同一类的自定义名称按原文判重。样式元素容器至多出现一次，出现时至少包含一个元素，类型须属于对应枚举且不可重复。`dxfId` 可省略，显式值须为无符号整数。名称按 `xsd:string` 保留，沿用样式表的取值范围规则，不额外限制未实测的字符数边界。
5. **允许省略与宽松项**：
   - 空集合容器（如 `<numFmts/>`、`<dxfs count="0"/>`）正常返回空数组 `[]`；
   - `count` 属性仅作规范提示，不校验与实际子项数是否一致；
   - 样式表根节点下非 SpreadsheetML 命名空间的元素静默跳过。`<extLst>` 内未知扩展条目以 `UnknownExtension` 无损保留。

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
    readonly namedStyle: FNamedStyle | undefined;
    readonly font: FFont | undefined;
    readonly fill: FFill | undefined;
    readonly border: FBorder | undefined;
    readonly alignment: FAlignment | undefined;
    readonly protection: FProtection | undefined;
    readonly numFmt: FNumberFormat | undefined;
}
```

`index` 为零基索引，`partModel` 指向原始 XF。`font` 返回第 11 节的 `FFont`。填充与边框返回第 12 节的 `FFill` 和 `FBorder`。对齐和保护返回第 13 节的 `FAlignment` 和 `FProtection`。`namedStyle` 返回关联的命名样式门面，见第 9 节。

- `font`、`fill`、`border` 分别按 `fontId`、`fillId`、`borderId` 读取对应数组。省略 ID 时返回 `undefined`，显式 0 读取首项。
- `alignment`、`protection` 封装 XF 的同名子对象，保留省略状态。
- `numFmt` 在 XF 显式声明 `numFmtId` 时返回第 10 节的 `FNumberFormat`，省略编号时返回 `undefined`。

```ts
const style = ws.cell('B2').declaredStyle();
const fontName = style?.font?.name;
const fillColor = style?.fill?.fgColor;
const bottomBorder = style?.border?.bottom?.style;
const formatCode = style?.numFmt?.formatCode;
```

### 5.2 查询边界与错误时机

即使 `applyFont="0"`，`font` 仍返回 `fontId` 直接引用的字体。调用方可用 `style.partModel.applyFont` 单独检查标记。行列优先级和默认回退见第 6 节。直接查询不展开 XF 继承，不解释 `apply*`。直接查询也不叠加条件格式或表格样式。

样式表自身的解析错误沿用第 4 节。以下引用错误统一抛出 `XlsxError('INVALID_STYLES')`。

| 条件 | 触发点 | 错误路径 |
| --- | --- | --- |
| 显式引用缺少样式表或 XF 越界 | 调用 `declaredStyle()` | 引用所在的工作表 |
| 字体、填充或边框索引越界 | 读取相应属性 | 样式表 |
| 样式颜色的主题槽位或调色板索引越界 | 读取 `FStyleColor.rgb` | 样式表 |
| 同一 `numFmtId` 有多条定义 | 读取该 ID 的 `numFmt.partModel` 或 `numFmt.formatCode` | 样式表 |

重复定义只影响该编号的查询。原始记录均可通过 `wb.parts.styles()?.numFmts` 检查。

## 6. 单元格坐标样式

检查导出文件时，`cell.declaredStyle()` 回答单元格自己写了什么。检查某个坐标上的基础格式时，`cell.style()` 先选择一条 `cellXfs` 记录，再读取它的组件。即使 `cell.exists === false`，坐标仍然可以有样式。行和列只保留 `declaredStyle()`。

```ts
export interface FStyle {
    readonly index: number;
    readonly partModel: Xf;
    readonly namedStyle: FNamedStyle | undefined;
    readonly font: FFont | undefined;
    readonly fill: FFill | undefined;
    readonly border: FBorder | undefined;
    readonly alignment: FAlignment | undefined;
    readonly protection: FProtection | undefined;
    readonly numFmt: FNumberFormat;
}
```

### 6.1 如何选取 XF

依据[坐标样式规则](../../research/xlsx/styles/coordinate-spec.md)，按表中顺序匹配，命中即停止。所选属性省略时使用隐式索引 0，不再查下一行。

| 条件 | 取值 |
| --- | --- |
| 存在单元格记录，包括空记录和只有公式的记录 | `Cell.s` |
| 没有单元格记录且 `Row.customFormat === true` | `Row.s` |
| 前两项未命中，存在覆盖该列的列记录 | 按文档顺序取最后一条覆盖记录的 `Col.style` |
| 均未命中 | 隐式索引 0 |

合并区域逐坐标查询。交叠列的选择与 `ws.col()` 检查首条声明的语义不同。例如[交叠列样张](../../../packages/xlsx/tests/fixtures/synthetic/styles/column-overlap-omitted-style.xlsx)的 C1，最后一条列记录没有 style，坐标查询选 XF 0，列句柄仍能查到第一条上的 1。读样式不补写单元格，不影响遍历与使用范围。

### 6.2 调用示例

打开 [单元格记录样张](../../../packages/xlsx/tests/fixtures/synthetic/styles/cell-record-variants.xlsx) 的 Mix 工作表。第 4 行为黄底，B:E 列为蓝色粗体、两位小数。

```ts
const b4 = ws.cell('B4');
b4.exists;                                      // false
b4.declaredStyle();                             // undefined
b4.style()?.fill?.fgColor?.rgb;    // 'FFE699'
b4.style()?.numFmt.id;                           // 0

ws.cell('C4').declaredStyle();                   // undefined，有值但省略 s
ws.cell('C4').style()?.index;                    // 0
ws.cell('D4').declaredStyle()?.index;            // 0，显式引用
ws.cell('D4').style()?.index;                    // 0
ws.cell('B5').style()?.font?.bold;                  // true，第 5 行未启用行样式
ws.cell('B5').style()?.numFmt.id;                 // 2
```

### 6.3 组件与缺失记录

- `index` 和 `partModel` 指向选中的原始 XF。保留原始 ID 的省略状态。共享同一 XF 的坐标可按工作簿和索引复用查询结果。
- `font`、`fill`、`border` 省略 ID 时读取对应集合的第 0 项。若集合也为空，返回 `undefined`。例如 [仅声明边框的样张](../../../packages/xlsx/tests/fixtures/synthetic/styles/border-only-omitted-ids.xlsx) 的 B4 只声明了边框，`declaredStyle()?.font` 为 `undefined`，`style()?.font` 读取字体 0。不会从列补入蓝色粗体。
- `numFmt` 始终返回第 10 节的 `FNumberFormat`，其 `id` 为 `partModel.numFmtId ?? 0`。
- `alignment` 和 `protection` 分别返回第 13 节的 `FAlignment` 和 `FProtection`。对应节点省略时返回 `undefined`，缺少 `protection` 不能解释为已解锁。
- 隐式索引 0 且文件没有样式表或 XF 0 时，`style()` 返回 `undefined`。Excel 重存时可能补写默认记录，检查原件时不构造这条记录。
- 选中显式索引（包括 0）却找不到 XF 时，调用 `style()` 抛出 `INVALID_STYLES`。显式组件越界和数字格式重复沿用第 5.2 节的按需错误。未选中的引用不参与解引用。样式表本身的解析错误仍按第 4 节处理。

范围限于基础格式。没有 `source` 字段，不展开 XF 继承、不解释 `apply*`，也不计算条件格式、表格样式或本地化的内建格式字符串。

## 7. 工作簿默认单元格格式

检查工作簿的默认字体或数字格式时，调用方无需选择工作表，也无需寻找没有设置样式的空白格。空白坐标仍可能命中行或列格式。

```ts
// FWorkbook
defaultStyle(): FStyle | undefined;
```

`defaultStyle()` 读取 `cellXfs[0]`。这个入口与 `cell.style()` 选中索引 0 时读取同一条记录，复用第 6.3 节的组件查询和按需报错规则。工作簿缺少样式表或第 0 条记录时返回 `undefined`。显式引用不存在的单元格 XF 时，`cell.style()` 和 `declaredStyle()` 仍会报错。

Normal（常规）是内建命名样式，通过 `cellStyles` 中 `builtinId=0` 的声明引用 `cellStyleXfs`。两个集合的第 0 条记录可以不同，查询默认单元格格式时不从 Normal 补值。详见[默认单元格格式与 Normal](../../research/xlsx/styles/coordinate-spec.md#默认单元格格式与-normal)。

以[默认格式样张](../../../packages/xlsx/tests/fixtures/synthetic/styles/default-cell-number-format.xlsx)为例，Normal 使用通用格式。A1 和 G1 的数字格式都为两位小数，但引用不同的单元格格式记录。

```ts
const base = wb.defaultStyle();
base?.index;                           // 0
base?.numFmt.id;                        // 2，对应 0.00
const ws = wb.worksheet('Axes');
ws?.cell('A1').style()?.index;         // 0
ws?.cell('G1').style()?.index;         // 1
```

要判断某坐标是否选中了默认记录，检查 `cell.style()?.index === 0`。仅比较数字格式无法区分这两个坐标。若要区分显式引用 0 和未声明样式，另查 `cell.declaredStyle()`。

## 8. 命名样式查询

一个命名样式包含名称声明和格式定义。名称声明是 `cellStyles` 中的 `CellStyle`，它的 `xfId` 指向 `cellStyleXfs` 中的格式记录。单元格可以关联这条记录，同时在自己的 `cellXfs` 记录中保存局部修改。详见[命名样式与单元格 XF](../../research/xlsx/styles/xf-application.md)。

`CellStyle.uid` 读取 `xr:uid`，省略时为 `undefined`。[删除后同名重建](../../research/xlsx/styles/named-style-identifiers.md#原生写出)可以保留 `xfId` 而改变标识，因此不按名称或索引推导标识。`CellStyle.extLst` 只包含该声明上的扩展，列表为空或省略时返回 `[]`。

### 8.1 从工作簿查询

```ts
// FWorkbook
namedStyles(): readonly FNamedStyle[];
namedStyle(name: string): FNamedStyle | undefined;
normalStyle(): FNamedStyle | undefined;
```

以 [Excel 原生样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/named-style-local-overrides.xlsx) 为例，工作表 Style 的 A1、B1、C1 都关联 Probe。B1 增加斜体，C1 改用百分比。

```ts
wb.namedStyles().map(s => s.name);           // ['Probe', '常规']
wb.normalStyle()?.name;                      // '常规'
wb.namedStyle('Normal');                     // undefined

const probe = wb.namedStyle('probe');
probe?.name;                                 // 'Probe'
probe?.font?.bold;                              // true
probe?.numFmt?.id;                             // 2，两位小数

const c1 = wb.worksheet('Style')?.cell('C1').style();
c1?.partModel.xfId;                          // 1，与 probe?.xfId 相同
c1?.numFmt.id;                                // 9，百分比
```

- `namedStyles()` 按文件顺序返回每条声明，包括隐藏、无名称和未被单元格使用的声明。缺少样式表或声明集合时返回空数组。
- `namedStyle(name)` 按文件中的名称匹配，沿用工作簿的大小写归一化规则。保留原名，不翻译、不去除首尾空格，缺少名称的声明不参与匹配。
- `normalStyle()` 按 `builtinId === 0` 查找，适用于不同显示语言。它与第 7 节的 `defaultStyle()` 相互独立。
- 单项查找无匹配时返回 `undefined`，多条匹配时抛出 `INVALID_STYLES`。名称冲突只影响该名称的查询，内建 ID 0 冲突只影响 Normal 查询，枚举仍保留每条声明。

### 8.2 返回值

```ts
export interface FNamedStyle {
    readonly name: string | undefined;
    readonly builtinId: number | undefined;
    readonly xfId: number;
    readonly partModel: CellStyle;
    readonly xf: Xf;
    readonly font: FFont | undefined;
    readonly fill: FFill | undefined;
    readonly border: FBorder | undefined;
    readonly numFmt: FNumberFormat | undefined;
    readonly alignment: FAlignment | undefined;
    readonly protection: FProtection | undefined;
}
```

`partModel` 保留声明，可读取 `hidden`、`customBuiltin` 和 `iLevel`。`xf` 指向 `cellStyleXfs[xfId]`，可检查六组 `apply*` 标记。`FStyle.index` 属于另一个集合，不能用来关联命名样式。

组件按该 XF 的直接声明读取。省略索引或子节点时，对应属性返回 `undefined`，例如省略 `numFmtId` 时 `numFmt` 为 `undefined`。显式编号的格式串按第 10 节查询。即使应用某组的开关已关闭，仍可检查该组保存的值。例如[部分组件启用样张](../../../packages/xlsx/tests/fixtures/excel-resaved/styles/named-style-selected-components.xlsx)中的 Probe 保存了黄色填充，应用时跳过填充。

```ts
const probe = wb.namedStyle('Probe');
probe?.fill?.fgColor?.rgb;      // 'FFE699'
probe?.xf.applyFill;                        // false
```

### 8.3 引用与错误边界

- 按声明保留独立对象。[共享引用样张](../../../packages/xlsx/tests/fixtures/synthetic/styles/shared-style-xf.xlsx)中 Twin 和 Probe 均引用 XF 1，两个名称均可查询。两个名称共享同一 XF 时，单数反查的处理见第 9 节。
- 加载样式表时已解析全部 XF。枚举、按名查找和 `normalStyle()` 均无需按 `xfId` 查找目标记录。索引越界时，访问 `xf` 或依赖它的属性才抛出 `INVALID_STYLES`。组件越界和数字格式编号重复的报错时机见第 5.2 节。必填 `xfId` 缺失或语法非法仍按第 4 节在解析时报告。
- 复用已有 Part Model。首次查询命名样式时按声明建立工作簿内的名称和 XF 索引。枚举、单项查找和反查复用同一声明的对象。查询命名样式不修改 `cell.style()`、`declaredStyle()` 和 `defaultStyle()` 的选择规则。

## 9. 从样式反查命名样式

`FStyle` 和 `FDeclaredStyle` 均增加同一个只读属性。工作簿、单元格、行和列沿用已有的样式入口。

```ts
readonly namedStyle: FNamedStyle | undefined;
```

输入是当前单元格 XF 的 `partModel.xfId`。它指向 `cellStyleXfs`，与第 8 节的命名样式声明通过同一索引关联。反查不使用 `FStyle.index`、名称或格式组件相似度。

| 单元格 XF 上的 xfId | FDeclaredStyle.namedStyle | FStyle.namedStyle |
| --- | --- | --- |
| 显式索引，含 0 | 按该索引查询 | 按该索引查询 |
| 省略 | `undefined` | 按隐式索引 0 查询 |

坐标本身没有显式引用时，`cell.declaredStyle()` 已经返回 `undefined`。`cell.style()` 先按第 6 节选择单元格、行、列或默认 XF，再按表中规则处理。省略 `s` 与选中的 XF 省略 `xfId` 是两件事。

### 9.1 调用示例

[非零 Normal 样张](../../../packages/xlsx/tests/fixtures/synthetic/styles/normal-nonzero-xf.xlsx) 中，Probe 引用 0，常规引用 1。A1 有显式单元格样式，其 XF 省略了 `xfId`。

```ts
const ws = wb.worksheet('Style')!;
ws.cell('A1').declaredStyle()?.namedStyle;         // undefined
ws.cell('A1').style()?.namedStyle?.name;           // 'Probe'
ws.cell('B1').declaredStyle()?.namedStyle?.name;   // 'Probe'，显式 0
ws.cell('C1').style()?.namedStyle?.builtinId;      // 0，常规
wb.defaultStyle()?.namedStyle?.builtinId;          // 0，默认 XF 显式引用 1
```

在[先设置列再设置行的样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/column-before-row.xlsx)中，第 4 行和 B 列分别声明了样式，都关联常规。

```ts
const axes = wb.worksheet('Axes')!;
axes.row(4).declaredStyle()?.namedStyle?.name;     // '常规'
axes.col('B').declaredStyle()?.namedStyle?.name;   // '常规'
```

[实测对照](../../research/xlsx/styles/xf-application.md#normal-的-xfid-不为-0-时)表明，隐式索引 0 可能关联自定义样式。反查只解释原文件的关联，不调用 `wb.normalStyle()` 补值，不模拟 Excel 打开或重存时合并格式。命名样式的组件也不覆盖单元格自己的组件。

### 9.2 缺失和歧义

- 隐式 0 缺少目标 XF，或目标 XF 存在但没有对应声明，返回 `undefined`。隐藏和无名称声明仍按索引参与匹配。
- 显式索引越界或同一索引命中多个声明，访问 `namedStyle` 时抛出 `INVALID_STYLES`。其他属性仍可查询，`wb.namedStyles()` 仍可枚举全部声明。
- 唯一匹配时返回第 8 节的 `FNamedStyle`。反查无需读取组件。名称相同但索引不同的声明可以分别反查，名称查找的歧义按第 8.1 节处理。

## 10. 数字格式查询

检查单元格使用的格式时，读取 `style.numFmt.formatCode`。检查工作簿是否实际写出了这条格式定义时，读取 `style.numFmt.partModel`。例如[原生样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/number-formats.xlsx)中的 A1 使用内建千分位格式，A4 使用带单位的自定义格式。

```ts
const ws = wb.worksheetAt(0)!;
const amount = ws.cell('A1').style()!.numFmt;
amount.id;                           // 4
amount.formatCode;                   // '#,##0.00'
amount.partModel;                    // undefined

const yuan = ws.cell('A4').style()!.numFmt;
yuan.id;                             // 178
yuan.partModel?.formatCode;          // '0.00"元"'
yuan.formatCode;                     // '0.00"元"'
```

```ts
export interface FNumberFormat {
    readonly id: number;
    readonly formatCode: string | undefined;
    readonly partModel: NumFmt | undefined;
}
```

`FStyle` 对省略的编号取 0。`FDeclaredStyle` 与 `FNamedStyle` 保留省略状态，此时 `numFmt` 为 `undefined`。显式编号 0 在三种样式中都返回对象。同一工作簿内按编号复用对象，读取 `id` 无需查找定义。

### 10.1 定义与格式串

首次读取 `partModel` 或 `formatCode` 时，按 `numFmtId` 为 `numFmts` 建立索引。编号不是数组下标。

| 匹配的显式定义 | partModel | formatCode |
| --- | --- | --- |
| 唯一 | 对应的 `NumFmt` | 该记录的格式串，包括空串 |
| 无，编号在通用内建表中 | `undefined` | 标准格式串 |
| 无，编号在表外 | `undefined` | `undefined` |
| 多条 | 抛出 `INVALID_STYLES` | 抛出 `INVALID_STYLES` |

通用内建表取自 ECMA-376 第四版 Part 1 §18.8.30 的 All Languages 表，覆盖 0–4、9–22、37–40、45–49。查询只返回格式定义，不生成显示文本，结果不随运行环境变化。编号 14 在没有声明时得到 `mm-dd-yy`，在[显式覆盖样张](../../../packages/xlsx/tests/fixtures/synthetic/styles/explicit-date-id-override.xlsx)中得到 `0.00000`。编号 27 和未定义的高编号均可读取 `id`，无需猜测格式串。标准写法与 Excel 对象模型读数的区别见[数字格式研究记录](../../research/xlsx/styles/num-fmts.md)。

### 10.2 TODO：地区相关能力

- 验证地区专属编号的映射与回退，以及短日期、时间、货币和会计格式受地区偏好的影响。
- 核对不同语言下的格式代码本地化规则，包括颜色关键字与分隔符。

## 11. 字体与颜色

`FStyle`、`FDeclaredStyle` 和 `FNamedStyle` 都通过 `font` 返回 `FFont | undefined`。字体选择沿用各自的 XF 规则。同一工作簿内引用同一条字体记录时复用一个对象。[原生字体样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/fonts.xlsx)中的 A1 使用红色 Arial 字体。

```ts
const font = wb.worksheetAt(0)?.cell('A1').style()?.font;
font?.name;                   // 'Arial'
font?.size;                   // 14，单位为磅
font?.bold;                   // true
font?.color?.rgb;             // 'FF0000'
font?.color?.partModel.rgb;   // 'FFFF0000'
```

`FFont.partModel` 指向原始 `Font`。`size`、`bold`、`italic`、`underline` 分别读取 `sz`、`b`、`i`、`u`。`name`、`strike`、`vertAlign` 和 `scheme` 保留声明值。省略属性返回 `undefined`，显式关闭的布尔属性保留 `false`。查询名称不根据主题替换字体。

### 11.1 基色与亮度

`FFont.color` 返回 `FStyleColor | undefined`。没有颜色节点时返回 `undefined`。有节点时，`FStyleColor.partModel` 保留原始 `StyleColor`，`FStyleColor.rgb` 按需解析为六位大写 `RRGGBB`。图案前景与背景、渐变色标和边框各侧复用同一套颜色规则。富文本保留原始颜色声明。

| 唯一颜色来源 | 基色规则 |
| --- | --- |
| `rgb` | 取八位 ARGB 的后三个字节，不做透明度合成 |
| `indexed` | 0–63 按零基查询非空的 `indexedColors`，没有条目集合时用标准调色板。64、65 是系统颜色，返回 `undefined` |
| `theme` | 按 0–11 依次读取包内主题的 lt1、dk1、lt2、dk2、accent1–6、hlink、folHlink |
| `auto="1"` | 依赖系统环境，返回 `undefined` |

`auto="0"` 不指定来源。没有来源或多个来源并存时，`rgb` 返回 `undefined`。单一来源的主题编号大于 11、索引编号大于 65，或普通索引超出非空自定义调色板时，读取 `rgb` 抛出 `INVALID_STYLES`。自定义条目存在但没有 `rgb` 时返回 `undefined`。

只有解析主题基色才调用 `wb.parts.theme()`。使用不带变换的 `srgbClr.val` 或 `sysClr.lastClr`。无主题关系、缺少系统色回退值、其他 DrawingML 颜色类型或带变换时返回 `undefined`。主题关系损坏或主题解析失败时沿用原查询的错误。

基色确定后，按 ECMA-376 第四版 Part 1 §18.3.1.15 在 HLS 空间保留色相和饱和度。亮度 L 的范围为 0–255。负系数 t 使用 `L × (1 + t)`，正系数使用 `L + (255 − L) × t`。只在输出 RGB 时对各通道四舍五入。未声明或为零时保留基色。默认调色板取自同一规范 §18.8.27，原始属性见[颜色声明](../../research/xlsx/styles/colors.md)。

[主题对照样张](../../../packages/xlsx/tests/fixtures/synthetic/styles/theme-version.xlsx)中，A5 的 `theme="4"` 取包内 accent1，得到 `8030A0`。A17 对该基色施加 `tint="0.4"`，得到 `B974D5`。即使工作簿声明了 `defaultThemeVersion="202300"`，查询也不替换包内主题。Excel 打开和重存时的区别见[主题与颜色实测](../../research/xlsx/styles/theme-resolution.md)。

### 11.2 TODO：Excel 特有行为

- 按 Excel 版本选择或补入默认主题，处理多来源声明的优先级和不同组件的自动颜色。
- 验证 Excel 的 tint 系数量化和整数 HLS 取整在不同平台和组件上的适用范围。

## 12. 填充与边框

`FDeclaredStyle`、`FStyle` 和 `FNamedStyle` 沿用各自的 XF 选择与缺省规则。同一工作簿内，相同的填充或边框记录复用同一个门面。各级 `partModel` 指向原始记录。读取 `FStyleColor.rgb` 时才按第 11 节解析颜色。

### 12.1 填充

`FFill` 直接提供 `patternType`、`fgColor` 和 `bgColor`。纯色读前景色，双色图案分别读前景色和背景色。[原生填充样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/fills.xlsx)中的 A1 为纯色，A2 为双色图案。

```ts
const solid = ws.cell('A1').style()?.fill;
solid?.fgColor?.rgb;              // 'FFFF00'
solid?.bgColor?.partModel.indexed; // 64
solid?.bgColor?.rgb;              // undefined

const pattern = ws.cell('A2').style()?.fill;
pattern?.patternType;             // 'gray125'
pattern?.fgColor?.rgb;            // '0000FF'
pattern?.bgColor?.rgb;            // 'FFFFC8'
```

渐变填充只设置 `gradient`（`FGradientFill`），图案属性均为 `undefined`。空 `<fill/>` 的两组属性均为 `undefined`。

- `type`、`degree` 和 `left`、`right`、`top`、`bottom` 保留文件中的声明。即使存在角度，省略的 `type` 仍返回 `undefined`，见[渐变重存记录](../../research/xlsx/styles/fills.md#渐变重存)。
- `stops` 按文件顺序返回只读的 `FGradientStop` 数组。每个色标提供 `position` 和 `color`（`FStyleColor`）。查询保留各色标，不对中间位置插值。

### 12.2 边框

`FBorder` 分别提供物理边 `left`、`right`、`top`、`bottom`，逻辑边 `start`、`end`，内部线 `vertical`、`horizontal` 和对角线 `diagonal`。逻辑边与物理边独立查询。两条对角线共享线型和颜色，方向由 `diagonalUp`、`diagonalDown` 表示。方向和 `outline` 均区分显式关闭与省略。

以 [原生边框样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/borders.xlsx) 的 B2 为例，`border.bottom?.style` 为 `'double'`，`hasLine` 为 `true`，但系统索引色 64 的 `color?.rgb` 为 `undefined`。

| 侧边声明 | `border.left` | `border.left?.style` | `border.left?.hasLine` |
| --- | --- | --- | --- |
| 省略 | `undefined` | `undefined` | `undefined` |
| 空节点或只声明颜色 | `FBorderSide` | `undefined` | `false` |
| `style="none"` | `FBorderSide` | `'none'` | `false` |
| `style="thin"` | `FBorderSide` | `'thin'` | `true` |

`hasLine` 只判断该侧是否声明了 `none` 以外的线型。它不检查对角线方向，也不处理相邻单元格的边框冲突。

## 13. 对齐与保护

`FDeclaredStyle` 和 `FStyle` 读取所选 `cellXfs` 记录内的 `alignment` 和 `protection`。`FNamedStyle` 读取 `cellStyleXfs[xfId]` 中的对应节点。三个入口都只查询当前 XF 的声明，不根据 `applyAlignment` 或 `applyProtection` 丢弃属性，也不从其他 XF 补值。

| XF 中的声明 | `style.alignment` | `style.protection` |
| --- | --- | --- |
| 两个节点均省略 | `undefined` | `undefined` |
| `<alignment/><protection/>` | `FAlignment`，属性均省略 | `FProtection`，属性均省略 |
| `<alignment readingOrder="0"/><protection locked="0"/>` | `readingOrder === 0` | `locked === false` |

`FAlignment` 保留 `CellAlignment` 的九个属性，`textRotation` 和 `readingOrder` 直接返回数字编码。`FProtection` 保留 `CellProtection` 的 `locked` 和 `hidden`。查询保护声明不判断工作表保护是否生效或单元格能否编辑。两种门面都通过 `partModel` 指向原始子对象，省略的属性返回 `undefined`。

[Excel 原生对齐与保护样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/alignment-protection.xlsx)的第一张工作表可用于核对编码和对象引用。

```ts
ws.cell('A5').style()?.alignment?.textRotation; // 120
ws.cell('A6').style()?.alignment?.textRotation; // 255
const style = ws.cell('A7').declaredStyle();
style?.protection?.locked;                     // false
style?.protection?.hidden;                     // true
style?.protection?.partModel === style?.partModel.protection; // true
```

## 14. 差量格式

`FDifferentialStyle` 按工作簿缓存，标准规则按 `styles.dxfs[dxfId]` 的索引复用，独立 x14 规则按[内联差量格式](../../research/xlsx/worksheet/x14-differential-formats.md)的对象身份复用。六个组件按需读取，省略时返回 `undefined`，不回退到基础样式。`numFmt` 直接封装内联的编号和格式串，按 `NumFmt` 对象缓存，不查询 `styles.numFmts`。

没有样式表时，内联颜色仍可读取 RGB、解析主题色和使用默认调色板。有自定义调色板时按第 11 节处理。读取 `rgb` 时遇到越界索引，错误路径指向该颜色声明所在的 Part（`xl/styles.xml` 或内联所在的工作表路径）。
