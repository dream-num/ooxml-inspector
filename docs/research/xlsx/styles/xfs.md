# SpreadsheetML `<cellStyleXfs>` / `<cellXfs>` / `<cellStyles>` 规范与 Excel 实测记录

两类 XF 的引用关系、组件选择与更新规则见[命名样式与 apply 标记](./xf-application.md)。

本文档记录 `xl/styles.xml` 中 `<alignment>`（`CT_CellAlignment`）、`<protection>`（`CT_CellProtection`）、`<xf>`（`CT_Xf`）、`<cellStyleXfs>`、`<cellXfs>` 与 `<cellStyles>`（`CT_CellStyle`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/styles/alignment-protection.xlsx`（脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、`quotePrefix`、`pivotButton`、`relativeIndent`、`justifyLastLine`、`readingOrder`、`cellStyle.iLevel`/`hidden`、以及 `textRotation` 在 `181`–`254` 或 `> 255` 区间时 Excel 的读取容错行为。

---

## 1. 元素结构与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §18.8.1（`alignment`，`CT_CellAlignment`）**：
  - 同时用于 `<xf>` 与 `<dxf>`，全部 9 个属性均为可选：
    - `horizontal`（`ST_HorizontalAlignment`：`general` \| `left` \| `center` \| `right` \| `fill` \| `justify` \| `centerContinuous` \| `distributed`）
    - `vertical`（`ST_VerticalAlignment`：`top` \| `center` \| `bottom` \| `justify` \| `distributed`）
    - `textRotation`（`xsd:unsignedInt`；规范正文约定 `0`–`90` 为逆时针角度，`91`–`180` 为顺时针 `val - 90` 度，`255` 为竖排文字）
    - `wrapText`、`justifyLastLine`、`shrinkToFit`（`xsd:boolean`）
    - `indent`、`readingOrder`（`xsd:unsignedInt`）
    - `relativeIndent`（`xsd:int`）
- **ECMA-376 Part 1 §18.8.33（`protection`，`CT_CellProtection`）**：
  - 同时用于 `<xf>` 与 `<dxf>`，含可选布尔属性 `locked` 与 `hidden`。
- **ECMA-376 Part 1 §18.8.45（`xf`，`CT_Xf`）、§18.8.9（`cellStyleXfs`）、§18.8.10（`cellXfs`）**：
  - `<cellStyleXfs>` 与 `<cellXfs>` 均含可选 `count`（`xsd:unsignedInt`）与 `<xf>` 子序列。
  - `<xf>` 的 `<sequence>` 依次为可选 `<alignment>`（`maxOccurs="1"`）、可选 `<protection>`（`maxOccurs="1"`）与可选 `<extLst>`；全部 13 个属性（`numFmtId`、`fontId`、`fillId`、`borderId`、`xfId`、`quotePrefix`、`pivotButton` 及 6 个 `apply*`）在 XSD 中均为可选。
- **ECMA-376 Part 1 §18.8.8（`cellStyles`）与 §18.8.7（`cellStyle`，`CT_CellStyle`）**：
  - `<cellStyle>` 含必填属性 `xfId`（`xsd:unsignedInt`）与可选属性 `name`（`ST_Xstring`）、`builtinId`（`xsd:unsignedInt`）、`iLevel`（`xsd:unsignedInt`）、`hidden`（`xsd:boolean`）、`customBuiltin`（`xsd:boolean`）。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/styles/alignment-protection.xlsx` 中对 `A1`–`A7` 分别设置居中顶对齐+自动换行、左对齐+缩进 2、缩小字体填充、逆时针 45°、顺时针 -30°、竖排文字、解锁+隐藏公式后，Excel 写出的 `<cellXfs>` 与 `<cellStyles>` 关键内容：

```xml
<cellXfs count="8">
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment vertical="center"/></xf>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="2"/></xf>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" shrinkToFit="1"/></xf>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" textRotation="45"/></xf>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" textRotation="120"/></xf>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" textRotation="255"/></xf>
  <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><alignment vertical="center"/><protection locked="0" hidden="1"/></xf>
</cellXfs>
```

观察到的关键事实：
1. 顺时针 `-30°` 写为 `textRotation="120"`（`90 + 30`），竖排文字写为 `textRotation="255"`，逆时针 `45°` 写为 `textRotation="45"`。
2. `<cellStyleXfs>` 的 `<xf>` 不写 `xfId`，且常显式写出多个 `apply*="0"`；`<cellXfs>` 的 `<xf>` 写 `xfId="0"` 并仅在覆盖对应维度时写出 `applyAlignment="1"` / `applyProtection="1"`。
3. 中文 locale 下 `<cellStyles>` 中的内建样式名已本地化（如 `<cellStyle name="常规" xfId="0" builtinId="0"/>`、`<cellStyle name="标题" xfId="1" builtinId="15" customBuiltin="1"/>`）。
