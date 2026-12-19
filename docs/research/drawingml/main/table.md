# DrawingML 表格网格、合并与单元格格式

表格必须声明网格，网格中的列和表格中的行均可为空。合并区域可以同时保留起点与延续单元格。PowerPoint 重存时可能丢弃单元格标识和零跨度。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §21.1.3、附录 A 和 Part 4 的 Strict 与 Transitional `dml-main.xsd` 在以下表格结构上一致。主命名空间分别为 `http://purl.oclc.org/ooxml/drawingml/main` 与 `http://schemas.openxmlformats.org/drawingml/2006/main`。

- §21.1.3.13–18 的 `tbl` 依次含可选 `tblPr`、必填 `tblGrid`、零到多行 `tr`。每列 `gridCol/@w` 和每行 `tr/@h` 必填，均用 `ST_Coordinate`（整数 EMU 或带单位量值）。行允许零到多个 `tc`。列和行末尾可带 `extLst`。
- `tblPr` 按序可含填充、效果、样式和扩展列表。内联 `tableStyle` 与 GUID 文本 `tableStyleId` 互斥。右到左、首末行列和行列条带开关均为布尔值，默认假。
- `tc` 依次可含 `txBody`、`tcPr`、`extLst`。行列跨度 `rowSpan` 和 `gridSpan` 为 `xsd:int`，默认 1。延续标志 `hMerge` 和 `vMerge` 默认假。正文要求 `id` 在表内唯一，XSD 只声明可选字符串。
- `tcPr` 依次可含左、右、上、下、左上至右下、左下至右上边线，随后为 `cell3D`、填充、`headers` 和扩展列表。每项至多一次。表头列表可含零到多个字符串 `header`。边距用 `ST_Coordinate32`，左右默认 91440 EMU，上下默认 45720 EMU。文字方向、锚定、居中和水平溢出默认分别为 `horz`、`t`、假、`clip`。

[MS-ODRAWXML §2.2.10](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/058ad9e1-0ef0-4ca6-a96d-83e3068a652b) 规定 `gridCol` 的扩展 URI `{9D8B030D-6E8A-4147-A177-3AD203B41FA5}` 对应 `a16:colId`，`tr` 的 `{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}` 对应 `a16:rowId`。两者采用 [§2.25.3.1 CT_Identifier](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e3f3b4ed-ab09-4eb8-817e-d89c44535e45)，命名空间为 `http://schemas.microsoft.com/office/drawing/2014/main`，必填 `val` 为 `xsd:unsignedInt`，用于唯一标识行或列。

## PowerPoint for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[原生画布样张](../../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx) 的[制样步骤](../../pptx/common-slide.md)使用 PowerPoint 对象模型创建 2×2 表格。第二页两列宽度均为 2540000，两行高度均为 762000。表格声明首行和隔行标志，单元格含空的 `tcPr`，列和行的扩展分别记录 `a16:colId` 和 `a16:rowId`。

### 边界输入读取与重存

分别复制上述样张，只修改第二页的表格，使用 PowerPoint 打开、保存独立副本并解包对比。三份均无需人工确认修复即可完成重存，对象模型均报告可写、共两页。未单独录制弹窗或读取单元格对象。

| 合成输入 | 重存后的 XML |
| --- | --- |
| 首行首格加 `gridSpan="2"`，次格加 `hMerge="1"`。首格写入 Revenue，文字颜色 0055AA 并加 `alpha=75000`，左边距 20000、锚定 ctr、左边线宽 12700 颜色 333333、填充 FFCCAA | 两个单元格及上述声明全部保留 |
| 首行两个单元格均加 `id="same"` | 两处 id 均消失 |
| 仅首格加 `gridSpan="0"` | 该属性消失 |

### 行列标识重存

复制[原生画布样张](../../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)，每份仅在 `ppt/slides/slide2.xml` 改一处。用中文版 PowerPoint 打开前三份并保存副本，均无需确认修复。解包后对照同一位置的 `val`。第四份出现修复提示时取消。

| 修改 | 结果 |
| --- | --- |
| 第一列标识从 3550810908 改成 4294967295 | 保留 4294967295 |
| 第一行标识从 34646962 改成 0 | 本次改写为 10000 |
| 第二行标识从 800594839 改成与第一行相同的 34646962 | 第一行不变，第二行本次改写为 2049397044 |
| 删除第一行 `a16:rowId` 的 `val` 属性 | 提示修复，未重存 |

## 未实测范围

本次仅对比 Mac 桌面版重存前后的 XML。未实测界面显示、单元格对象读数、Strict 原生写出、其他平台及其他非法输入。重存结果不能说明应用内部采用了何种默认值。
