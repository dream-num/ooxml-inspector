# 工作表 OLE 对象的引用与显示属性

公开样张中，外层 `oleObject` 与内层 `objectPr` 分别引用嵌入对象和图像。后者与规范正文指定的关系类型不同。同一对象的回退分支只保留外层关系。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.56、§18.3.1.59–60 及 Part 1、Part 4 的 `sml.xsd` 给出以下声明。Strict 和 Transitional 使用各自的主命名空间和关系命名空间。

- 工作表最多有一个 `oleObjects`，其内至少一个 `oleObject`。按 `CT_Worksheet` 顺序，列表位于 `picture` 之后、`controls` 之前。对象的 `shapeId` 为必填无符号整数，`progId` 为可选的普通字符串。`link` 使用 `ST_Xstring`。外层 `r:id` 和内层 `r:id` 均可省略。§18.3.1.59 指出外层关系指向对象的持久化部件。§18.3.1.56 也要求内层关系指向嵌入对象部件，关系类型为 `…/oleObject`。
- `dvAspect` 为 `DVASPECT_CONTENT`（默认）或 `DVASPECT_ICON`。`autoLoad` 默认假。正文把 `oleUpdate` 用于链接对象，XSD 允许省略或写入 `OLEUPDATE_ALWAYS`、`OLEUPDATE_ONCALL`。[Microsoft Support 的对象插入说明](https://support.microsoft.com/en-au/excel/insert-an-object-in-your-excel-spreadsheet)分别介绍嵌入、链接与以图标显示。
- `objectPr` 至多一个，存在时必须带一个 `anchor`。锚点定义、端点命名空间差异及 Part 3 §10.2.1–3 分支结构见[工作表控件](controls.md#规范)。`macro` 使用 `ST_Formula`，`altText` 使用 `ST_Xstring`。`disabled`、`uiObject` 和 `dde` 默认假，其余布尔属性默认真。

[MS-OI29500 §2.1.635](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/19190ae3-5734-48eb-a919-b89d0b3ce114) 另列 `ObjectID`、`DrawAspect`、`Type`。后两者引用 Part 4 §19.2.3.18、§19.2.3.20，分别取 `Content` 或 `Icon`、`Embed` 或 `Link`。两版 `CT_OleObject` 均未声明这三个属性。该节还限制程序标识的字符和长度、链接公式长度及形状编号范围。[§2.1.636](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/c2c6f13e-a41a-49cd-88ab-3beb4da0b875) 将对象数量限制为 65535，XSD 未设上限。

## 公开文件核对

解压 Apache POI 公开测试文件，核对 `xl/worksheets/sheet1.xml` 和相应的 `.rels`。以下记录限于包内声明，文件生成环境未知。

| 文件 | 对象和关系 |
| --- | --- |
| [WithEmbeded.xlsx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/spreadsheet/WithEmbeded.xlsx) | 两个直接声明的对象，形状编号 1025、1026，关系分别是 `rId3`、`rId4`，均未声明 `objectPr` |
| [bug64512_embed.xlsx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/spreadsheet/bug64512_embed.xlsx) | 两个条目分别包在 `mc:AlternateContent` 内。对象关系为 `rId4`、`rId6`，两处 `Choice Requires="x14"` 内的 `objectPr` 共用图像关系 `rId5`。回退分支各自保留对象关系，省略 `objectPr` |

第二份文件的两个锚点都写出 `moveWithCells="1"`。`from` 和 `to` 属于工作表主命名空间，其行列与偏移属于 SpreadsheetDrawing。首个锚点从列 1、行 1 到列 4、行 3，终点偏移为 384810 和 156210 EMU。

## 合成输入与未实测范围

可在[原生控件样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/form-controls.xlsx)的副本中，于首个 `controls` 前插入以下片段，使控件与 OLE 列表共用一个 `Choice`。无需添加任何嵌入文件。

```xml
<oleObjects>
  <mc:AlternateContent>
    <mc:Choice Requires="x14"><oleObject shapeId="2048" r:id="object"/></mc:Choice>
    <mc:Fallback/>
  </mc:AlternateContent>
</oleObjects>
```

本机 Excel 有其他工作簿的模态窗口，未实测 OLE 原生写出、合成输入重存、Office 特有属性与边界值、Strict 原生文件及跨平台差异。未激活对象、运行宏或访问链接。
