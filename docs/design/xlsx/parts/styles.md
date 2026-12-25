# 样式表 Part Model 专题设计（`xl/styles.xml`）

本文档定义 `xl/styles.xml`（ECMA-376 Part 1 §18.8.39 `<styleSheet>`）在 `@ooxml-inspector/xlsx` Part Model（`src/parts/styles/`）中的 1:1 忠实模型、子读取器复用与错误边界。高层样式门面（`FStyle`、`FDeclaredStyle`、`FNamedStyle`、`FDifferentialStyle` 等）见 [../facade/styles.md](../facade/styles.md)。

- 所属模块总览：[../README.md](../README.md)
- 规范条款与真 Excel 实测档案：[docs/research/xlsx/styles/overview.md](../../../research/xlsx/styles/overview.md)

## 1. 范围与忠实翻译规则

`src/parts/styles/` 严格属于 **Part Model**，仅将 `xl/styles.xml` 字节流按 ECMA-376 Part 1 和 `[MS-XLSX]` 翻译为只读数据对象：

- **只做 1:1 翻译**：不做 `cellXfs`/`cellStyleXfs` 层叠继承、不补全内建 `numFmtId`（0–163）格式串、不跨 Part 查 `theme1.xml` 计算 RGB 或 `tint` 换算、不校验跨表索引（`fontId`/`fillId`/`borderId`/`xfId`/`dxfId` 是否越界归 Facade 按需检查）。
- **100% 对齐 OOXML 原名**：子元素与属性沿用规范原名（如 `<font>` 的 `b`/`i`/`sz`/`u`/`vertAlign`/`name`）。
- **无损省略与包装等价**：
  - XSD `use="optional"` 的标量与单个可选子元素省略时为 `undefined`；
  - 布尔子元素（`<b/>`）与下划线子元素（`<u/>`）在 ECMA-376 `CT_BooleanProperty`/`CT_UnderlineProperty` 中属于“元素出现即声明属性”的[包装写法](../../architecture.md#part-model-的省略规则)，展平为 `boolean | undefined` / `UnderlineValue | undefined`（缺失 `undefined`、`<b/>` 为 `true`、`<b val="0"/>` 为 `false`、`<u/>` 为 `'single'`），字面写法可经 `xmlDocument()` 核对；
  - `<border>` 中显式空侧边（如 `<left/>`）产出 `{ style: undefined, color: undefined }`，与省略 `<left>` 时的 `undefined` 区分；
  - 纯列表容器（`<numFmts>`、`<fonts>`、`<fills>`、`<borders>`、`<cellStyleXfs>`、`<cellXfs>`、`<cellStyles>`、`<dxfs>`、`<extLst>`）平铺为 `readonly T[]`（省略或为空返回 `[]`）；带附加属性的 `<tableStyles>` 建模为 `TableStyles | undefined`。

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
├── complements.ts    # 单元格 XF 和样式表 DXF 上的功能属性映射索引
├── cell-styles.ts    # <cellStyles> / <cellStyle>
├── dxfs.ts           # 读取样式表 <dxf> 和工作表 <x14:dxf>，复用上述 6 个子读取器
├── extensions.ts     # <extLst> 中的切片器与时间线样式
└── table-styles.ts   # <tableStyles> / <tableStyle> / <tableStyleElement>
```

`parseStylesPart(part)` 校验根节点为 SpreadsheetML 命名空间的 `<styleSheet>`，跳过根节点下非 SpreadsheetML 命名空间元素，拒绝重复单例容器。`readDxf` 同时供样式表与[工作表 x14 条件格式](./workbook-and-worksheet.md#4-x14-工作表扩展迷你图数据验证与条件格式)复用。两处均通过 `Dxf.extLst` 读取差量格式自身的扩展。遇到未知或不属于当前 SpreadsheetML 主命名空间的直接子元素时，样式表 `<dxf>` 跳过该元素，工作表 `<x14:dxf>` 报错。

`cellXfs/xf` 和 `dxfs/dxf` 的 `extLst` 分别识别 `xfComplement` 和 `DXFComplement`。读取索引时无需加载[功能属性包](./feature-property-bags.md)。`cellStyleXfs/xf`、工作表的 `x14:dxf` 与命名工作表视图的内联 `dxf` 上遇到相同 URI 仍保留为未知扩展。

## 3. 顶层契约与关键细节

逐字段定义以 `dist/parts/styles/*.d.ts` 为准；`wb.parts.styles(): StylesPart | undefined` 按需加载并缓存（无 `styles` 关系缓存 `undefined`，失败不缓存）：

| `<styleSheet>` 子区块 | 类型与关键建模细节 |
| --- | --- |
| `<numFmts>` | `NumFmt[]`：`numFmtId`、`formatCode`（经 `ST_Xstring` 解码） |
| `<fonts>` | `Font[]`：覆盖 14 项属性；富文本 `<rPr>` 对应 `RunPr`（使用 `<rFont>`） |
| `<fills>` | `Fill[]`：`<patternFill>` 与 `<gradientFill>` 按 XSD 互斥 |
| `<borders>` | `Border[]`：同时保留 Transitional `left`/`right` 与 Strict `start`/`end`，加 `top`/`bottom`/`diagonal`/`vertical`/`horizontal` |
| `<cellStyleXfs>` / `<cellXfs>` | `Xf[]`：原样保留 13 个属性、`<alignment>`、`<protection>` 和条目级 `extLst`，不做继承展开 |
| `<cellStyles>` | `CellStyle[]`：含 `xr:uid` 与条目级 `extLst`（[命名样式标识实测](../../../research/xlsx/styles/named-style-identifiers.md#原生写出)） |
| `<dxfs>` | `Dxf[]`：复用 6 个组件子读取器，保留[条目级扩展](../../../research/xlsx/element-extensions.md)。内联 `x14:dxf` 的扩展与条件格式规则的扩展分别存放 |
| `<tableStyles>` | `TableStyles \| undefined`：保留 `count`、`TableStyle.count`（省略为 `undefined`）与 `xr9:uid`（[自定义表样式实测](../../../research/xlsx/styles/dxfs-table-styles.md#边界输入读取与重存)） |
| `<colors>` | `StyleColors \| undefined`：自定义 `<indexedColors>` 与 `<mruColors>` |
| `<extLst>` | `StylesExtension[]`：按序保存 `slicerStyles`、`timelineStyles` 与 `UnknownExtension` |

- **切片器与时间线样式扩展**：[slicer-timeline-styles.md](../../../research/xlsx/styles/slicer-timeline-styles.md) 的 `dxfId` 引用 x14/x15 扩展 `dxfs`（由 `UnknownExtension` 保留，与顶层 `StylesPart.dxfs` 分开）。两类扩展保留默认样式名和自定义样式列表（可空；省略元素容器时 `slicerStyleElements`/`timelineStyleElements` 为 `undefined`），同一类内自定义名称按原文判重，元素类型不可重复。

## 4. 校验与错误边界（`INVALID_STYLES`）

所有样式表结构性或词法性错误均抛出 `XlsxError('INVALID_STYLES', message, { path })`：

1. **Part 与根节点**：`styles` 关系目标 Part 缺失；根元素非 SpreadsheetML `<styleSheet>`。
2. **重复单例**：`<styleSheet>` 内重复容器、`<font>` 重复属性子元素、`<fill>` 同时含多个填充或重复填充、`<border>` 重复侧边、`<xf>`/`<dxf>` 重复单例子元素、`<colors>` 重复子容器。
3. **必填项与词法范围**：必填属性/子元素缺失（含 `<stop>` 缺 `<color>` 或多 `<color>`）；`xr:uid`/`xr9:uid` 按 `ST_Guid` 校验；`rgb` 标准校验 8 位十六进制（`AARRGGBB`），同时按第 3 级策略放行样式表内第三方写出的 6 位十六进制（`RRGGBB`，[颜色实测](../../../research/xlsx/styles/colors.md#边界输入读取与重存)），另放行[空串和纯空白](../../../research/xlsx/styles/colors.md#空白-rgb-的读取与重存)。Part Model 对 6 位值去除首尾空白，对纯空白保留原文（含空串，与省略属性区分），两类均记录 `INVALID_VALUE` 诊断（`element` 为实际颜色元素本地名，`attribute` 为 `rgb`，`rawValue` 为原始属性值；Facade 基色规范化见 [styles.md §7.1](../facade/styles.md#71-基色与亮度)）；枚举严格白名单。不对未实测的细粒度超 XSD 范围做硬拒绝。
4. **允许省略与宽松项**：空集合容器返回 `[]`；`count` 仅作声明保留，不校验与实际子项数一致；未知命名空间元素跳过，未知 `<ext>` 保留为 `UnknownExtension`。

## 5. 实测档案索引

- [overview.md](../../../research/xlsx/styles/overview.md) · [num-fmts.md](../../../research/xlsx/styles/num-fmts.md) · [colors.md](../../../research/xlsx/styles/colors.md) · [fonts.md](../../../research/xlsx/styles/fonts.md) · [fills.md](../../../research/xlsx/styles/fills.md) · [borders.md](../../../research/xlsx/styles/borders.md) · [xfs.md](../../../research/xlsx/styles/xfs.md) · [dxfs-table-styles.md](../../../research/xlsx/styles/dxfs-table-styles.md) · [slicer-timeline-styles.md](../../../research/xlsx/styles/slicer-timeline-styles.md) · [named-style-identifiers.md](../../../research/xlsx/styles/named-style-identifiers.md)
