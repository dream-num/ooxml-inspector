# 工作表使用范围（`<dimension>`）

`<dimension>` 是 `<worksheet>` 的可选子元素，Excel 原生写出时填报紧贴实际内容与纯样式单元格的最小外接矩形（空表写 `A1`，单格不带冒号）。读取省略、偏小、偏大、单格冒号形式或小写列字母的 `<dimension>` 时，Excel 均按实际单元格重算 `used range`，原位重存规范化为大写且单格无冒号的最小外接矩形。16.118.1 实测的网格内行列简写、倒序和带 `$` 的声明也无提示打开并按内容重算，越界简写和畸形端点则触发修复提示。

## 规范

- **ECMA-376 Part 1 §18.3.1.99（`worksheet`）与 §18.3.1.35（`dimension`，`CT_SheetDimension`）**：`<dimension>` 是 `<worksheet>` 的可选子元素（`minOccurs="0"`），声明工作表已使用区域的边界矩形（包含数据、公式或样式单元格），含必填属性 `ref`（`ST_Ref`）。
- **[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.18.62（`ST_Ref`）** 的 XSD 基于 `xsd:string`。§18.3.1.35 对 `dimension/@ref` 另有明确限制，不能用 `1:1`、`A:A` 等整行或整列写法。
- **[MS-OI29500 §2.1.1090](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/fe7f7a7d-5ec7-41f8-8631-3ac7884f0883)（针对 Part 1 §18.18.62 `ST_Ref`）**：区域两端须满足左上角行列号不大于右下角行列号（`startRow <= endRow` 且 `startCol <= endCol`）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[使用范围样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/used-range.xlsx)包含 4 张不同内容的工作表，保存后的对象模型 `used range` 与 `<dimension>` 如下：

| 工作表场景 | Excel 对象模型 `used range` | Excel 实际写出的 `<dimension>` | 说明 |
| --- | --- | --- | --- |
| 空工作表（无任何单元格与样式） | `$A$1` | `<dimension ref="A1"/>` | 同时写出自闭合 `<sheetData/>` |
| 仅单个非 `A1` 单元格（`C4 = 42`） | `$C$4` | `<dimension ref="C4"/>` | 单格时不写冒号后缀（不写 `C4:C4`） |
| 稀疏多格（`B2 = 10`、`E7 = 20`） | `$B$2:$E$7` | `<dimension ref="B2:E7"/>` | 紧贴实际有内容单元格的最小外接矩形，不强制从 `A1` 起算 |
| 含合并单元格与纯样式空单元格（`B2 = "Title"`、合并 `B2:D3`、加粗空单元格 `F5`） | `$B$2:$F$5` | `<dimension ref="B2:F5"/>` | `<sheetData>` 写出 `B2:D3` 的带样式单元格与 `<c r="F5" s="2"/>`，`<dimension>` 覆盖到 `F5` |

### 边界输入读取与重存

构造 5 组边界输入，用 Excel 打开读取对象模型 `used range`，并对独立副本原位重存：

| 输入 XML | 打开结果 | Excel 读出 `used range` | 原位重存写出的 `<dimension>` |
| --- | --- | --- | --- |
| 省略 `<dimension>`（实际单元格 `B2`、`D5`） | 无弹窗打开 | `$B$2:$D$5` | `<dimension ref="B2:D5"/>` |
| 声明偏小：`<dimension ref="A1"/>`（实际单元格 `B2`、`D5`） | 无弹窗打开 | `$B$2:$D$5` | `<dimension ref="B2:D5"/>` |
| 声明偏大：`<dimension ref="A1:Z100"/>`（实际仅 `B2`） | 无弹窗打开 | `$B$2` | `<dimension ref="B2"/>` |
| 单格冒号写法：`<dimension ref="C4:C4"/>`（实际 `C4`） | 无弹窗打开 | `$C$4` | `<dimension ref="C4"/>` |
| 小写列字母：`<dimension ref="a1:c2"/>`（实际 `A1`、`C2`） | 无弹窗打开 | `$A$1:$C$2` | `<dimension ref="A1:C2"/>` |

`<dimension>` 在规范中可选，实际文件可能缺失或与 `<sheetData>` 真实边界不一致（例如流式导出库常固定写 `A1` 或省略 `<dimension>`）。Excel 读取时按实际单元格重算 `used range`，接受单格冒号形式（`C4:C4`）与小写列字母（`a1:c2`），重存时将其规范化为大写、单格无冒号的最小外接矩形。

[合并区域的小写引用对照](./merge-cells.md)也观察到相同的大小写改写。两处都能从重存后的文件读出坐标，但无法据此还原输入的列字母大小写。

## Excel for Mac 16.118.1（16.118.26121929）实测

[公开问题 #355](https://github.com/dream-num/ooxml-inspector/issues/355) 涉及的工作簿在两张表中分别声明 `1:5` 和 `1:102`。以下实验使用独立的[工作表母本](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/views-and-page-setup.xlsx)，仅替换 `xl/worksheets/sheet1.xml` 的 `dimension/@ref`。打开后读已用区域，保存并关闭副本，再解包核对同一属性。出现修复提示时取消打开。

| 输入 | 打开结果 | 已用区域 | 重存 ref |
| --- | --- | --- | --- |
| 对照 `A1:B2`，简写 `1:5`、`3:3`、`B:D`、`1048576:1048576`、`XFD:XFD` | 无提示 | `$A$1:$B$2` | `A1:B2` |
| `5:1`、`D:B`、`B2:A1`、`$1:$5`、`$B:$D`、`$A$1:$B$2`、`$A1:B$2` | 无提示 | `$A$1:$B$2` | `A1:B2` |
| `???`、`hello`、`1_1`、`A1:B`、`1:A5`、`0:5`、`1:1048577`、`A:XFE` | 提示修复 | 未读取 | 未保存 |

对照、`1:5` 和 `B:D` 的 A1 均读出 Header，B2 均读出 100。重存后的边界与内容一致，即使声明仅含第 3 行也是如此。重存结果无法说明 Excel 如何解释这些声明的端点。

## 未实测范围

Windows Excel、Excel for the Web、Strict、显式单格 `XFD1048576` 及公开附件自身的打开与重存行为未实测。
