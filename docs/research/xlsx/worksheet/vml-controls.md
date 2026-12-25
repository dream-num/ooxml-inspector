# VML 工作表对象与表单控件

同一份工作表可以同时写出 VML、工作表控件和表单属性。原生样张中，下拉框使用 `v:rect`，列表框使用 `v:shape`。只查后者会漏掉下拉框的选中项和列表内容。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 4 §8.1 和 §19.1.2 规定了 Transitional VML 绘图。Strict 没有相应的 VML 模式。形状和工作表对象使用[不同命名空间](../comments.md#vml-drawing)。

- §19.1.2.1、3、10、12、13、15–17、19 和 `vml-main.xsd` 中的 `EG_ShapeElements` 允许 `arc`、`curve`、`image`、`line`、`oval`、`polyline`、`rect`、`roundrect` 和 `shape` 带 `x:ClientData`。§19.1.2.7 的分组和 §19.1.2.20 的形状模板也可含此声明。
- §19.4.2.12、§19.4.3.2 与 `vml-spreadsheetDrawing.xsd` 的 `CT_ClientData` 要求 `ObjectType` 取 `ST_ObjectType` 的 19 个值之一，子元素为零到多次选择。正文按对象区分用途，XSD 没有按对象类型细分允许的子元素。[MS-OI29500 §2.1.1863](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/4ed4ba3a-d284-4c2f-954a-beeb4c0b45cf) 说明 Excel 不支持其中的 `Movie`、`LineA`、`RectA`。

§19.4.2.1–68 中有 67 种直接子元素。各项的类型见同一 XSD。

| 类型 | 项数 | 词法与正文差异 |
| --- | --- | --- |
| `ST_TrueFalseBlank` | 33 | §20.1.2.6 和 `shared-commonSimpleTypes.xsd` 允许空串、`t`、`f`、`true`、`false`、`True`、`False`。空元素与省略可有不同含义 |
| `integer` | 15 | 无界整数。§19.4.2.11 的 `Checked` 列出 0、1、2，§19.4.2.67 的 `VTEdit` 列出 0–4，省略时按文本处理。该节示例中的 `True` 不符合整数词法。[§2.1.1879](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/d3fababa-8494-46e5-9d8c-22b7b113dc40) 将 `Max` 限定在 0–30000 |
| `nonNegativeInteger` | 2 | §19.4.2.53–54 的 `ScriptLanguage` 和 `ScriptLocation` 的正文分别列出 1–4 和 1–2。XSD 允许有符号的零 |
| `string` | 16 | §19.4.2.22 列出 `Combo`、`ComboEdit`、`Simple`，[§2.1.1869](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/d0723881-6fbc-49ac-99b0-668c3f56ae05) 说明 Office 接受任意字符串。§19.4.2.58 的 `SelType` 列出 `Single`、`Multi`、`Extend`，省略时取 `Single` |
| `ST_CF` | 1 | §19.4.3.1 指定保留的剪贴板格式名，也允许其他字符串 |

正文还列出以下字符串取值。XSD 未定义这些枚举或省略时的默认值。

- §19.4.2.35 的 `LCT` 只列 `Normal`。
- §19.4.2.60 的 `TextHAlign` 取 `Left`、`Justify`、`Center`、`Right`、`Distributed`，默认 `Left`。
- §19.4.2.61 的 `TextVAlign` 取 `Top`、`Justify`、`Center`、`Bottom`、`Distributed`，默认 `Top`。[§2.1.1887](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/7669e68d-eb75-49b1-9058-dfcaf5707fd5) 指出该项控制垂直对齐。

[微软表单控件说明](https://support.microsoft.com/en-us/excel/how-to-use-the-forms-controls-on-a-worksheet-in-excel)给出列表来源、链接单元格和滚动条上限的设置示例，未限定 VML 的词法。[§2.1.1878](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/41fab666-731c-4a82-985a-f55d31ea2df4) 说明存在 `FmlaRange` 时 Excel 忽略 `ListItem`。XSD 允许两者并存。

## 文件核对

解压以下 Excel for Mac 16.115.3（16.115.26112915）样张，逐项核对 VML 和[控件属性](../form-control-properties.md)。

- [原生表单属性](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/form-control-properties.xlsx)有七个 `v:shape` 和一个 `v:rect`。列表框的 `Sel` 为 2，`SelType` 为 `Extend`，`MultiSel` 在数字 3 前有换行和四个空格。表单属性的 `seltype` 为 `extended`，`multiSel` 直接写 3。下拉框 `Menu` 的三个 `ListItem` 依次为 `Tea & Coffee`、`L_x0041_`、`Tea & Coffee`。
- [原生工作表控件](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/form-controls.xlsx)的三个复选框依次声明 `Checked` 为 1、2、省略。首项写出 `FmlaLink` 为 `$A$2`。下拉框 `Choose` 使用矩形，后面还有一个微调按钮。
- [滚动条重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/scroll-maximum.xlsx)的 VML `Max` 与表单属性 `max` 都为 30001，超过条注中的 30000。该样张最初修改的是表单属性，不能据此断定单独修改 VML 的重存结果。

## 未实测范围

本次未重新启动 Excel 或重存文件，桌面锁屏。未实测 Windows、仅改 VML 的边界输入、脚本声明及控件最终行为。
