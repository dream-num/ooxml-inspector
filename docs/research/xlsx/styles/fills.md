# SpreadsheetML `<fills>` / `<fill>` 规范与 Excel 实测记录

本文档记录 `xl/styles.xml` 中填充集合 `<fills>`、图案填充 `<patternFill>` 与渐变填充 `<gradientFill>` 相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/styles/fills.xlsx`（脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、在 Excel 中从零创建渐变与 `position`/`left`/`right`/`top`/`bottom` 越界行为、以及除 `none`/`solid`/`gray125`/`lightTrellis` 外的其余 15 种 `ST_PatternType` 枚举写出。

---

## 1. 元素结构与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §18.8.21（`fills`，`CT_Fills`）**：
  - `<styleSheet>` 的可选直接子元素，含可选属性 `count`（`xsd:unsignedInt`）与 0 或多个 `<fill>` 子元素。
- **ECMA-376 Part 1 §18.8.20（`fill`，`CT_Fill`）**：
  - 同时用于 `<fills>` 子项与 `<dxf>` 差量格式中的 `<fill>`。
  - XSD 通过 `<choice minOccurs="1" maxOccurs="1">` 包含至多一个 `<patternFill>`（`minOccurs="0" maxOccurs="1"`）或一个 `<gradientFill>`（`minOccurs="0" maxOccurs="1"`），两者互斥且不可重复。
- **ECMA-376 Part 1 §18.8.32（`patternFill`，`CT_PatternFill`）**：
  - 可选属性 `patternType`（`ST_PatternType`，共 19 个枚举值：`none`、`solid`、`mediumGray`、`darkGray`、`lightGray`、`darkHorizontal`、`darkVertical`、`darkDown`、`darkUp`、`darkGrid`、`darkTrellis`、`lightHorizontal`、`lightVertical`、`lightDown`、`lightUp`、`lightGrid`、`lightTrellis`、`gray125`、`gray0625`）。
  - 可选子元素 `<fgColor>`（`CT_Color`，`maxOccurs="1"`）与 `<bgColor>`（`CT_Color`，`maxOccurs="1"`）。
- **ECMA-376 Part 1 §18.8.24（`gradientFill`，`CT_GradientFill`）与 §18.8.38（`stop`，`CT_GradientStop`）**：
  - `<gradientFill>` 含可选属性 `type`（`ST_GradientType`: `linear` | `path`，XSD `default="linear"`）及 `degree`、`left`、`right`、`top`、`bottom`（均为可选 `xsd:double`，XSD `default="0"`），以及 0 或多个 `<stop>` 子元素。
  - 每个 `<stop>` 含必填属性 `position`（`xsd:double`）与必填子元素 `<color>`（`CT_Color`，`minOccurs="1" maxOccurs="1"`）。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/styles/fills.xlsx` 的 `<fills>` 中观察到：

```xml
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor theme="4" tint="0.79998168889431442"/><bgColor indexed="65"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="gray125"><fgColor rgb="FF0000FF"/><bgColor rgb="FFFFFFC8"/></patternFill></fill>
<fill><patternFill patternType="lightTrellis"><fgColor rgb="FFFF0000"/></patternFill></fill>
```

观察到的关键事实：
1. `<fills>` 的前两项固定保留为 `fills[0] = none` 与 `fills[1] = gray125`。
2. 常规实心填充在 `<fills>` 中写为 `patternType="solid"`，将填充色放在 `<fgColor>`，有时同时附带 `<bgColor indexed="64"/>` 或 `<bgColor indexed="65"/>`。
3. 主题色填充常同时写出 `theme` 与 `tint`（如 `theme="4" tint="0.79998168889431442"`）。
4. 图案填充（如 `gray125`、`lightTrellis`）中 `<fgColor>` 表示前景图案色、`<bgColor>` 表示背景底色，未设底色时省略 `<bgColor>`。

### 渐变重存

使用上述原生样张的临时副本，人工替换 A1、A2 所引用的填充。两个渐变均包含两个色标，起点为 `rgb="FFFF0000"`，终点为 `theme="4" tint="0.4"`。Excel for Mac 16.115.3 打开后分别读到线性渐变和矩形渐变。

| 单元格 | 人工输入的 `gradientFill` 属性 | Excel 重存结果 |
| --- | --- | --- |
| A1 | `type="linear" degree="45"` | 仅保留 `degree="45"` |
| A2 | `type="path" left="0.2" right="0.4" top="0.1" bottom="0.3"` | 五个属性均保留 |

重存后两组色标的位置仍为 0 和 1，终点色的 `tint` 均改写为 `0.39997558519241921`。
