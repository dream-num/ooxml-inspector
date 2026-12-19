# 样式表颜色（`CT_Color` 与 `<colors>`）

SpreadsheetML 在字体、填充、渐变色标、边框与最近使用颜色中复用同一套 `CT_Color` 结构；Excel 原生写出纯 RGB 时统一采用 8 位大写 `AARRGGBB`，主题色配合 `tint` 亮度微调并常与 `<bgColor indexed="65"/>` 成对出现，默认不写出 `<colors>` 容器。默认主题版本、字体方案与颜色取值的交叉实测见[工作簿默认主题、字体与颜色](./theme-resolution.md)。

## 规范

- **ECMA-376 Part 1 §18.3.1.15（`color`，`CT_Color`）**：被 `<font>/<color>`、`<patternFill>/<fgColor>`、`<patternFill>/<bgColor>`、`<stop>/<color>`、`<border>` 各边 `<color>` 与 `<mruColors>/<color>` 共同复用。XSD 属性定义（全部可选）：

| 属性 | 类型 | 是否必填 | 说明 |
| --- | --- | --- | --- |
| `auto` | `xsd:boolean` | 可选 | 系统自动颜色标志 |
| `indexed` | `xsd:unsignedInt` | 可选 | 调色板索引（`0`–`63` 调色板颜色，`64` 系统前景，`65` 系统背景） |
| `rgb` | `ST_UnsignedIntHex`（4 字节 / 8 位十六进制） | 可选 | `AARRGGBB` 格式颜色值（如 `FFFF0000`） |
| `theme` | `xsd:unsignedInt` | 可选 | 指向工作簿主题 `clrScheme` 的 0-based 颜色槽位索引 |
| `tint` | `xsd:double`（`[-1.0, 1.0]`，规范默认 `0.0`） | 可选 | 施加在基色上的亮度调整系数（负值变暗，正值变亮） |

- **ECMA-376 Part 1 §18.8.11（`colors`，`CT_Colors`）**：`<styleSheet>` 的可选直接子元素，包含两个可选子容器：
  - `<indexedColors>`（§18.8.27，`CT_IndexedColors`）：包含若干 `<rgbColor>`（§18.8.34，`CT_RgbColor`），用于覆写传统 0–63 索引调色板；`<rgbColor>` 含单个可选属性 `rgb`（`ST_UnsignedIntHex`）。
  - `<mruColors>`（§18.8.28，`CT_MRUColors`）：包含若干 `<color>`（`CT_Color`），记录工作簿最近使用颜色列表。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[单元格值样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx)与[数字格式样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/number-formats.xlsx)的 `xl/styles.xml` 中观察到：

- 纯 RGB 颜色统一写出 8 位大写 `AARRGGBB`，例如字体红色 `<color rgb="FFFF0000"/>`、实心浅蓝填充 `<fgColor rgb="FF00B0F0"/>`。
- 主题色与亮度微调同时写出 `theme` 与 `tint`，并常与 `<bgColor indexed="65"/>` 成对出现：

```xml
<patternFill patternType="solid">
  <fgColor theme="4" tint="0.79998168889431442"/>
  <bgColor indexed="65"/>
</patternFill>
```

- 默认情况下 Excel 不写出 `<colors>` 节点。

自定义 `<indexedColors>` 调色板、自动色与多颜色来源优先级的实测见[工作簿默认主题、字体与颜色](./theme-resolution.md)。

### 边界输入读取与重存

- **第三方非标 6 位 `rgb`**：在未入库第三方导出（如 Tencent Docs）的 `xl/styles.xml` 中，`<color rgb="000000"/>`、`FFFFFF`、`C4C4C4` 等 6 位十六进制 `rgb` 在同版本 Excel for Mac 中**无修复弹窗打开**，重存后规范化为 8 位 ARGB（`FF000000`、`FFFFFFFF`、`FFC4C4C4`）。

### 空白 rgb 的读取与重存

**规范与 Excel 不一致**。[ECMA-376 Part 1](https://ecma-international.org/publications-and-standards/standards/ecma-376/) §18.3.1.15 的 `rgb` 可省略，显式空串和纯空格均不满足 `ST_UnsignedIntHex` 的 4 字节长度约束。数据条的两处声明见[标准与 x14 数据条](../worksheet/x14-data-bars.md)。

分别从[数据条](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-data-bars.xlsx)、[字体](../../../../packages/xlsx/tests/fixtures/excel-native/styles/fonts.xlsx)和[填充](../../../../packages/xlsx/tests/fixtures/excel-native/styles/fills.xlsx)原生样张制作独立合成输入。每次只替换目标元素的 `rgb`，按表中顺序串行运行 [excel-roundtrip.sh](../../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)，对比工作表 `xl/worksheets/sheet1.xml` 或样式表 `xl/styles.xml` 中的对应节点。

| 位置 | 原值 | 合成输入 | 打开 | 重存 XML |
| --- | --- | --- | --- | --- |
| 工作表 A1:A4 标准数据条 | `FF638EC6` | `rgb=""` | 无修复提示 | `<color rgb="FF000000"/>` |
| 工作表 B1:B4 x14 数据条 | `FF000000` | `rgb=""` | 无修复提示 | `<x14:borderColor rgb="FF000000"/>` |
| 字体样张首个带 rgb 的 font/color | `FF006100` | `rgb=""` | 无修复提示 | `<color rgb="FF000000"/>` |
| 填充样张首个带 rgb 的 patternFill/fgColor | `FFC6EFCE` | `rgb=""` | 无修复提示 | `<fgColor rgb="FF000000"/>` |
| 工作表 A1:A4 标准数据条 | `FF638EC6` | `rgb="   "`（三个空格） | 无修复提示 | `<color rgb="FF000000"/>` |

五例均改写为不透明黑色。未测其他空白字符、空值与 tint 组合、其他颜色位置及对象模型颜色读数。

## 未实测范围

Windows Excel、Excel for the Web、`<mruColors>` 最近颜色写出，以及 `<indexedColors>/<rgbColor>` 和样式表外位置（如工作表 `tabColor`、富文本 `<rPr>`、条件格式）的 6 位 `rgb` 容错行为均未实测。
