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

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、`thickTop` / `thickBottom` 的写出与重存行为，以及 `x14ac:dyDescent` 扩展属性均未实测。
