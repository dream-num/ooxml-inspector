# 工作表属性、视图与页面设置（`<sheetPr>` / `<sheetViews>` / `<pageMargins>` / `<pageSetup>`）

`<sheetView>` 的 `workbookViewId` 与 `<pageMargins>` 的全部 6 个英寸边距属性在 XSD 中均为必填。Excel 启用 `fitToPage` 打印缩放时在 `<sheetPr>` 写出 `<pageSetUpPr fitToPage="1"/>` 并在 `<pageSetup>` 省略等于默认值 `1` 的 `fitToWidth`；冻结首行首列时写出 `state="frozenSplit"` 及 3 个 `<selection>` 节点。

## 规范

- **ECMA-376 Part 1 §18.3.1.82（`sheetPr`，`CT_SheetPr`）**：含 9 个可选属性（`syncHorizontal`、`syncVertical`、`syncRef`、`transitionEvaluation`、`transitionEntry`、`published`、`codeName`、`filterMode`、`enableFormatConditionsCalculation`）；`<sequence>` 子元素依次为可选 `<tabColor>`（`CT_Color`）、`<outlinePr>`（`CT_OutlinePr`）、`<pageSetUpPr>`（`CT_PageSetUpPr`）。
- **ECMA-376 Part 1 §18.3.1.88（`sheetViews`）与 §18.3.1.87（`sheetView`，`CT_SheetView`）**：`workbookViewId`（`xsd:unsignedInt`）为必填属性，其余 18 个视图属性均为可选。
  - `<pane>`（§18.3.1.66，`maxOccurs="1"`）：可选 `xSplit` / `ySplit`（`xsd:double`）、`topLeftCell`、`activePane`（`ST_Pane`）、`state`（`split` \| `frozen` \| `frozenSplit`）。
  - `<selection>`（§18.3.1.78，`maxOccurs="4"`）：可选 `pane`、`activeCell`、`activeCellId`（`xsd:unsignedInt`）、`sqref`（`ST_Sqref`）。
  - `<pivotSelection>`（§18.3.1.69）位于普通选区之后、`extLst` 之前，最多另写 4 个。每项包含一个 `pivotArea`（§18.3.1.68）。
- **ECMA-376 Part 1 §18.3.1.62（`pageMargins`，`CT_PageMargins`）**：`left`、`right`、`top`、`bottom`、`header`、`footer` 全部 6 个 `xsd:double` 属性均为必填（单位英寸）。
- **ECMA-376 Part 1 §18.3.1.63（`pageSetup`，`CT_PageSetup`）**：全部 19 个属性均为可选，包含 `paperSize`、`scale`、`fitToWidth`、`fitToHeight`、`pageOrder`、`orientation`、`cellComments`、`errors`、`horizontalDpi`、`verticalDpi`、`copies`、`r:id` 等。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[视图与页面设置样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/views-and-page-setup.xlsx)中设置红色标签页颜色、冻结第 1 行与第 1 列、隐藏网格线、125% 缩放、横向打印、按 1 页宽 × 2 页高缩放与自定义页边距后，Excel 写出：

```xml
<sheetPr><tabColor rgb="FFFF0000"/><pageSetUpPr fitToPage="1"/></sheetPr>
<sheetViews>
  <sheetView showGridLines="0" tabSelected="1" zoomScale="125" zoomScaleNormal="125" workbookViewId="0">
    <pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozenSplit"/>
    <selection pane="bottomLeft" activeCell="A2" sqref="A2"/>
    <selection pane="topRight" activeCell="B1" sqref="B1"/>
    <selection pane="bottomRight"/>
  </sheetView>
</sheetViews>
<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.25" footer="0.25"/>
<pageSetup paperSize="9" fitToHeight="2" orientation="landscape" horizontalDpi="0" verticalDpi="0"/>
```

- 启用 `fitToPage` 打印缩放时，`<sheetPr>` 中写出 `<pageSetUpPr fitToPage="1"/>`，`<pageSetup>` 中省略等于默认值的 `fitToWidth="1"` 并仅写出非默认的 `fitToHeight="2"`。
- 冻结首行首列时，Excel 写出 `state="frozenSplit"` 与 3 个 `<selection>` 节点（最后一个 `<selection pane="bottomRight"/>` 省略 `activeCell` 与 `sqref`）。
- `<pageMargins>` 将 36pt / 54pt / 18pt 换算为英寸 `0.5` / `0.75` / `0.25`。

## 透视选区

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.69 描述了结构选区。Part 1 与 Part 4 的 `sml.xsd` 中，Strict 和 Transitional 的 `CT_PivotSelection` 对 17 个属性都允许省略。与按地址记录的普通选区不同，透视选区通过区域和字段引用描述所选结构。

- `pane` 取四个窗格方位，默认 `topLeft`。`axis` 可以是 `axisRow`、`axisCol`、`axisPage` 或 `axisValues`。`r:id` 指向透视表部件，关系命名空间随对应版本的 Schema 区分。
- `showHeader`、`label`、`data`、`extendable` 为布尔值，默认假。`label` 与 `data` 分别表示仅标签和仅数据。[Microsoft Support 的选区说明](https://support.microsoft.com/en-us/excel/select-data-in-a-pivottable)还列出同时选择两者的操作，未给出其 XML 编码。
- `count`、`dimension`、`start`、`min`、`max`、`activeRow`、`activeCol`、`previousRow`、`previousCol` 和 `click` 均为无符号整数，默认零。正文将活动行列定义为从零开始的索引，将前一行列定义为从一开始的索引。

[MS-OI29500 §2.1.642](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/fc90ed35-4580-4a84-aba8-8bdde70ebbf8) 另有以下限制，与两版 XSD 的取值范围不同。

- `label` 为真时 `data` 必须为假。要求提供关系 ID，并对调解释 `topLeft` 与 `bottomRight`。该节还报告了 `axisPage` 的文件打开限制，并使用了与 XSD 复数拼写不同的 `axisValue`。
- 前一行列的上限分别是 1048575 和 16383。部分轴和位置限制取决于目标透视表的行列字段与项。该节要求 `min < start < max + 1`，但三者均省略时 XSD 默认值同为零，无法满足严格下界。

### 公开文件核对

ClosedXML 版本 `057f5976c788d97e8eac86d1a528bd5411d9386e` 的 `TwoPivotTablesWithSingleSource` 示例中，`input.xlsx` 与 `output.xlsx` 的 `Pivot1` 工作表分别声明普通选区 `B6:B7` 和 `B6 B6:B7`。两份文件都在其后写出一个透视选区，均省略 `axis`、`min`、`start` 和 `max`。下列节选省略命名空间声明。

```xml
<pivotSelection pane="bottomRight" showHeader="1" activeRow="4" activeCol="1" click="1" r:id="rId1">
  <pivotArea dataOnly="0" labelOnly="1" outline="0" fieldPosition="0">
    <references count="1"><reference field="0" count="0"/></references>
  </pivotArea>
</pivotSelection>
```

以 `CT_SheetView` 为校验根类型，用 lxml 核对两段 `sheetView`，原件通过 Transitional XSD。仅替换工作表和关系命名空间后，两段均通过 Strict XSD。在各自副本中删除透视选区的 `r:id`，同时写入 `axis="axisPage"` 和 `previousRow="1048576"`，两版 XSD 仍接受。

## 负首页码

[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.3.1.63 与两版 XSD 的 `CT_PageSetup` 将 `firstPageNumber` 定义为 `unsignedInt`。[MS-OI29500 §2.1.638(e)](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/7d79dcce-d8fb-43da-a189-f0e46658da62) 用无符号数表示负首页码，例如 `4294967295` 表示 −1，未列出带负号的 XML 写法。

[Issue #355](https://github.com/dream-num/ooxml-inspector/issues/355) 的 ClosedXML 测试文件标记为 ONLYOFFICE/5.6.0.21，工作表直接子元素 `pageSetup` 同时声明 `firstPageNumber="-1"` 和 `useFirstPageNumber="0"`。附件只核对 XML，未在桌面打开。

在 [Excel 原生页面设置样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/views-and-page-setup.xlsx) 的副本上，给首表的 `pageSetup` 添加 `firstPageNumber="-1"`，再由该副本分别构造 `useFirstPageNumber="0"` 和 `"1"` 两份对照。Excel for Mac 16.118.1（16.118.26121929）打开三份副本均无恢复提示。AppleScript 读取首页码均返回 `missing value`，重存后均省略 `firstPageNumber`。开关省略或为 0 时重存省略，为 1 时保留。没有自定义视图下的同类样本，该宿主未实测。

## 未实测范围

这对文件的生成平台和版本未知。核对透视选区时桌面锁屏，未实测 Excel 原生写出、重存、缺失关系和上述边界输入的打开行为。

Windows Excel、Excel for the Web、Strict 写出、除上述首页码外的边界输入读取与重存、`rightToLeft="1"`、`pageBreakPreview` / `pageLayout` 视图、`<outlinePr>` 显式覆写、`<pageSetup r:id>` 打印机二进制设置与 `paperHeight` / `paperWidth` 均未实测。
