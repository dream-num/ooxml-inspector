# 表单控件属性与多选列表

Excel for Mac 的扩展多选列表框会同时写出 `sel="2"` 和 `multiSel="3"`，重存时两个值都保留。只看 `sel` 会漏掉最后一次选择。

## 规范

[MS-XLSX §2.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d054a6d-4f94-4082-837a-f939fd8d4a45) 和 §2.4.34 规定，[工作表控件](./worksheet/controls.md)通过显式关系 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp` 指向属性文件。根元素为 `x14:formControlPr`，命名空间为 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main`。该条款只列出这一种关系 URI。根据 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §15.2.9、§18.3.1.19，控件也可以指向嵌入控件持久化文件。两种目标互斥。

[MS-XLSX §2.6.65](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/8577637a-66c3-485b-ab6e-f8c85689a7c4)、§2.6.63–64、§2.7.14–18、§2.7.22–23 与 §5.4 的 XSD 明确了以下约束。

- 根元素的 31 个属性均可省略。控件类型、勾选状态、下拉样式、选择方式和输入校验方式使用 `xsd:token` 枚举，水平与垂直对齐使用 `xsd:string` 枚举。
- 数值均为无符号 32 位整数。正文另将 `dropLines`、`inc`、`min`、`max`、`page` 限制在 0 到 30000。`dx` 和 `widthMin` 以像素为单位。`sel` 从 1 开始，0 表示未选择。
- XSD 将布尔属性默认值设为 `false`，`dropLines`、`dx`、`inc`、`min` 分别默认为 8、80、1、0，`seltype`、`textHAlign`、`textVAlign` 分别默认为 `single`、`left`、`top`。正文另规定省略 `val` 时按 0 处理。
- 四个 `fmla*` 属性使用 `ST_Formula`，按 ECMA-376 Part 1 §18.18.35、§22.9.2.19 的 `ST_Xstring` 编码。列表框和下拉框可包含一个 `itemLst`。同时指定来源区域 `fmlaRange` 时，区域优先。列表容纳零到多个 `item`，每项必填的 `val` 是普通 `xsd:string`。根和列表末尾各允许一个 `x14:extLst`，其类型为 SpreadsheetML 的 `CT_ExtensionList`。

**规范与 Excel 不一致**。正文将 `multiSel` 限于 `multi` 模式，值为逗号分隔、从 1 开始的索引。XSD 仅指定 `xsd:string`，选择方式的属性名为 `seltype`。下表中的 `extended` 组合超出正文限制。正文也未说明空列表怎样编码。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

从[使用范围样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/used-range.xlsx)的副本出发，用 AppleScript 在 Empty 表创建列表框 Areas，来源为 `$G$1:$G$3` 的 North、East、West。先选第 2 项，再切换到普通多选。用该文件的独立副本分别设置三种选择模式，再把列表索引设为 3。

| 操作 | 重开时读到的选择方式 | `seltype` | `sel` | `multiSel` |
| --- | --- | --- | --- | --- |
| 初次切换多选 | select simple | multi | 2 | 空串 |
| 单选后设索引 | select none | 省略 | 3 | 省略 |
| 普通多选后设索引 | select simple | multi | 2 | 3 |
| 扩展多选后设索引 | select extended | extended | 2 | 3 |

[八个控件的样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/form-control-properties.xlsx)保留最后一组。水平滚动条 Offset 的范围为 5 到 30000，单步 3、翻页 31、当前值 14，链接的 A4 读回 14。两个单选按钮中，第一个写出 `firstButton="1"` 和 `fmlaLink="$A$6"`，第二个写出 `checked="Checked"`，A6 读回 2。另有标签、分组框、按钮和下拉框。

向下拉框 Menu 逐项添加 `Tea & Coffee`、`L_x0041_`、`Tea & Coffee`，选择第 2 项。重开读到三项、索引 2、来源区域为空。XML 的 `itemLst` 保留重复项与字面量 `L_x0041_`。[另一份控件样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/form-controls.xlsx)的下拉框则写出 `fmlaRange="$F$1:$F$3"`。该样张还覆盖复选框的勾选、混合和省略状态，以及数值调节按钮。

### 边界输入读取与重存

**数值上限与正文不一致**。从八个控件的样张出发，每份副本只改一个属性。滚动条（`ctrlProp2.xml`）分别改 `inc`、`max`、`min` 和 `page`，下拉框（`ctrlProp8.xml`）改 `dropLines`。五项输入 30000 和 30001 时，Mac Excel 重存后均保留原值，输入 `030001` 均写为 `30001`，符合 XSD 的 `unsignedInt`。

[滚动条重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/scroll-maximum.xlsx)保留上限 30001。将上限为 30001 的输出再次保存，数值不变。另测上限 32767 也保留。单改 `min` 时 `max` 仍为 30000，未验证控件实际可操作的范围。

分别重开并保存上表四种输入，列表框属性文件均逐字节不变。重存八个控件的脱敏样张后，工作表中的 `controls` 片段、工作表关系文件和八份控件属性文件也逐字节不变。

在八控件样张的独立副本中，每次只改一份属性文件。四份输入均能直接打开。

- 在 `ctrlProp1.xml` 中保留列表框的 `multiSel="3"`，删除 `seltype="extended"` 或改为 `single`。重存后两份文件都保留 `multiSel="3"`，省略 `seltype`。
- 在 `ctrlProp2.xml` 的滚动条中分别增加 `multiSel="3"` 或 `<itemLst><item val="x"/></itemLst>`，重存后均省略新增声明。

## openpyxl 3.1.3（macOS）实测

用 `load_workbook` 加载八个控件的样张后直接另存，输出工作表没有 `control` 声明，包中也没有 `xl/ctrlProps/` 下的文件。

## 未实测范围

Windows、Web、原生 Strict、嵌入控件持久化文件、编辑框和对话框未实测。未在 Excel 中同时选中多项，也未实测 `fmlaRange` 与内联列表并存或未知扩展。
