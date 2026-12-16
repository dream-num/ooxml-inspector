# `@ooxml-inspector/xlsx` 样式专项设计（`styles.xml`）

本文档定义 `xl/styles.xml`（ECMA-376 Part 1 §18.8.39 `<styleSheet>`）在 `@ooxml-inspector/xlsx` Part Model（`src/parts/styles/`）中的 1:1 忠实模型、解析复用与错误边界；后续 Style Facade（层叠继承、内建 `numFmtId` 映射、主题色与 `tint` 推导）亦在本篇演进。

- 所属模块总览：[README.md](./README.md)
- Facade 专项设计：[facade.md](./facade.md)
- 规范条款与真 Excel 实测档案：[docs/research/xlsx/styles/overview.md](../../research/xlsx/styles/overview.md)

## 1. 范围与忠实翻译规则

`src/parts/styles/` 严格属于 **Part Model（Part 忠实模型）**，仅将 `xl/styles.xml` 字节流按 ECMA-376 Part 1 翻译为不可变只读内存对象：

- **只做 1:1 翻译**：不做 `cellXfs` / `cellStyleXfs` 层叠继承、不补全内建 `numFmtId`（0–163）格式串、不跨 Part 查 `theme1.xml` 计算最终 RGB 颜色、不执行 `tint` 亮度换算、不校验跨表索引（如 `fontId`、`fillId`、`borderId`、`xfId`、`dxfId` 是否越界）。上述跨表/跨 Part 语义查询归属后续 Style Facade。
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
