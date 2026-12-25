# 工作表默认布局属性（`<sheetFormatPr>`）

`<sheetFormatPr>` 在 `<worksheet>` 中可选，但出现时 XSD 要求必填 `defaultRowHeight`。Excel for Mac 原生写出 `baseColWidth="10" defaultRowHeight="16"` 并省略默认值属性；读取省略 `<sheetFormatPr>` 的文件时自动回退到该默认值并在重存时补写，而 `zeroHeight="1"` 会将未显式设高的行默认隐藏。

## 规范

- **ECMA-376 Part 1 §18.3.1.99（`worksheet`）与 §18.3.1.81（`sheetFormatPr`，`CT_SheetFormatPr`）**：`<sheetFormatPr>` 是 `<worksheet>` 的可选子元素（`minOccurs="0"`，`maxOccurs="1"`），位于 `<sheetViews>` 之后、`<cols>` 与 `<sheetData>` 之前。

| 属性 | 类型 | 是否必填 | 规范默认值 | 说明 |
| --- | --- | --- | --- | --- |
| `baseColWidth` | `xsd:unsignedInt` | 可选 | `8` | 基准列宽（以常规样式字体的最大数字字符数计，不含边距） |
| `defaultColWidth` | `xsd:double` | 可选 | 无（省略） | 显式声明的默认列宽 |
| `defaultRowHeight` | `xsd:double` | 必填（XSD `use="required"`） | 无 | 默认行高（单位：pt） |
| `customHeight` | `xsd:boolean` | 可选 | `false` | `defaultRowHeight` 是否为显式自定义值 |
| `zeroHeight` | `xsd:boolean` | 可选 | `false` | 未单独设置行高的行是否默认隐藏（行高为 0） |
| `thickTop` | `xsd:boolean` | 可选 | `false` | 默认是否带有粗上边框 |
| `thickBottom` | `xsd:boolean` | 可选 | `false` | 默认是否带有粗下边框 |
| `outlineLevelRow` | `xsd:unsignedByte` | 可选 | `0` | 工作表内行分级大纲最大层级（`0`–`7`） |
| `outlineLevelCol` | `xsd:unsignedByte` | 可选 | `0` | 工作表内列分级大纲最大层级（`0`–`7`） |

### `x14ac:dyDescent` 扩展属性

[MS-XLSX §2.2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627) 在 `<sheetFormatPr>` 和 [`<row>`](./rows.md) 上分别增加可选属性 `dyDescent`，要求将其命名空间前缀列入 `mc:Ignorable`。[§5.5 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7148c81d-4d6e-4204-be07-a7c09f4277c7) 在 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac` 中声明 `<xsd:attribute name="dyDescent" type="xsd:double"/>`，未限定为正数或非负数。

[§2.5.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f11dfda4-46de-4035-8418-d76b0d3898f1) 将该值定义为在 100% 缩放、底端对齐条件下，单元格底边到内容排版基线的垂直距离（像素）。正文说明该属性会使 `customHeight` 为真，即使显式指定为假。上述条款未说明行上省略该属性时如何使用工作表上的值。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[行列样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/rows-and-columns.xlsx)包含空白默认工作表与含 1 级行/列分组的工作表：

1. 空白默认工作表写出：
   ```xml
   <sheetFormatPr baseColWidth="10" defaultRowHeight="16"/>
   ```
   省略 `defaultColWidth` 以及所有等于默认 `false` / `0` 的布尔与层级属性；macOS Excel 默认写出 `baseColWidth="10"` 与 `defaultRowHeight="16"`（与默认字体字号相关）。
2. 含 1 级行分组与 1 级列分组的工作表写出：
   ```xml
   <sheetFormatPr baseColWidth="10" defaultRowHeight="16" outlineLevelRow="1" outlineLevelCol="1"/>
   ```

### 边界输入读取与重存

直接构造 3 组边界输入，用 Excel 打开读取对象模型数值并原位重存：

| 输入 XML | 打开结果 | Excel 对象模型读数 | 原位重存写出 |
| --- | --- | --- | --- |
| 省略 `<sheetFormatPr>` | 无弹窗打开 | `standard width = 10.0`、`standard height = 16.0` | `<sheetFormatPr baseColWidth="10" defaultRowHeight="16"/>` |
| `<sheetFormatPr defaultColWidth="15" defaultRowHeight="24" customHeight="1"/>`（无 `styles.xml`） | 无弹窗打开 | `standard width = 14.17`、`standard height = 32.0`、第 2 行行高 `32.0` | `<sheetFormatPr baseColWidth="10" defaultColWidth="15" defaultRowHeight="32" customHeight="1"/>` |
| `<sheetFormatPr defaultRowHeight="16" zeroHeight="1"/>`（仅第 1 行显式设置 `ht="20" customHeight="1"`） | 无弹窗打开 | 第 1 行 `hidden = false`（高 `26.75`）；未出现的第 2 行 `hidden = true`（高 `0.0`） | `<sheetFormatPr baseColWidth="10" defaultColWidth="8.83203125" defaultRowHeight="16" zeroHeight="1"/>` |

- 在无 `styles.xml` 的极简工作簿中，macOS Excel 对读入的 `defaultRowHeight` 与 `<row ht>` 出现约 `4/3` 倍 DPI / 字号换算（如 `24 → 32`、`20 → 26.75`）；而在包含 Excel 原生 `styles.xml` 的工作簿中，原生设置的行高（如 `32`、`40`）与写出 XML 数值完全一致（规则状态：该换算与默认 `baseColWidth="10"` / `defaultRowHeight="16"` **依赖运行平台字体与 DPI 环境**，涉及默认值补全或换算时需维护者确认）。
- `defaultColWidth="15"` 在 Excel 界面 `standard width` 中显示为 `14.17`（XML 值包含约 `0.83` 字符宽度的边距补偿）。

## Excel for Mac 16.118.1（16.118.26121929）实测

### 边界输入读取与重存

在 [单元格值样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx) 的两份副本中，分别为 `<sheetFormatPr>` 和第 1 行添加 `x14ac:dyDescent`。母本已声明 `x14ac` 并将其列入 `mc:Ignorable`，`defaultRowHeight="16"`，第 1 行未声明 `ht`。

| `<sheetFormatPr>` 上的值 | `<row r="1">` 上的值 | 打开结果 | 重存结果 |
| --- | --- | --- | --- |
| `0.25` | `0.3` | 无修复弹窗 | 两处均省略该属性 |
| `0` | `-0.5` | 无修复弹窗 | 两处均省略该属性 |

两组观察仅覆盖打开和重存，不能据此判断排版是否生效。

## 未实测范围

Windows Excel、Excel for the Web、Strict 工作簿写出、`thickTop` / `thickBottom` 的写出与重存行为均未实测。`x14ac:dyDescent` 仅实测上述两组组合，Excel 对非有限字面量（`INF`、`-INF`、`NaN`）的处理、单独声明时的行为、对 `customHeight`、视觉布局和行高渲染的影响均未实测。
