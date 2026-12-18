# 绘图中的锚点分支与对象分支

Excel 在复选框样张中用分支包裹完整锚点，在瀑布图样张中把分支写在同一锚点内部。前者的坐标属于具体分支，后者的图形框架和回退形状共用锚点。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.5 定义电子表格绘图的锚点和图形框架。Part 3 §10.2.1–3 规定 `mc:AlternateContent` 有一个或多个 `mc:Choice`，末尾可有一个 `mc:Fallback`。每个选择的 `Requires` 是以空白分隔的命名空间前缀列表。应用按顺序选择首个能够理解全部所需命名空间的分支。无匹配时使用回退分支，若无回退则视为空。

Strict 与 Transitional 的 `dml-spreadsheetDrawing.xsd` 都允许 `CT_Drawing` 包含零到多个 `EG_Anchor`，每项可以是 `twoCellAnchor`、`oneCellAnchor` 或 `absoluteAnchor`。按 Part 3 §10.2.1，选中分支的内容替换整个 `AlternateContent`。因此在 `wsDr` 下，一个分支可以包含多个锚点，空回退也可以没有锚点。

[MS-ODRAWXML §2.1.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/5d0d453e-adac-43be-a797-59b9916593dd) 规定 ChartEx 的关系类型为 `http://schemas.microsoft.com/office/2014/relationships/chartEx`，内容类型为 `application/vnd.ms-office.chartex+xml`。[全局 chart 元素](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/820c131d-ab7c-42c1-8286-3373e44b6a76) 的 `r:id` 必填。[§5.22 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e) 引入的是 2006 年的 OfficeDocument 关系命名空间。

## Excel for Mac 16.115.3（16.115.26112915，中文）实测

### 原生写出

#### 分支包裹完整锚点

在工作表 Empty 上用 AppleScript 创建[三个复选框](../../../packages/xlsx/tests/fixtures/excel-native/drawing/checkbox-anchors.xlsx)，保存后解包检查 `xl/drawings/drawing1.xml`。`xdr:wsDr` 下依次是三个 `mc:AlternateContent`，每个 `mc:Choice` 在本地声明 `a14`，绑定到 `http://schemas.microsoft.com/office/drawing/2010/main`，并写出 `Requires="a14"`。每个选择分支包含一个 `xdr:twoCellAnchor`，后面都有空的 `mc:Fallback`。

三个锚点内的形状依次名为 Flag、Second 和 Third。起点列均为 1，行分别为 2、4、6，列偏移均为 88900 EMU，行偏移均为 0。脱敏后重开再保存，分支结构、名称和起点坐标保持一致。

#### 分支包裹锚点内的对象

[瀑布图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)的初始数据由 openpyxl 3.1.3 生成。在 Excel 中选择 `Sales Data!A1:B8`，从插入菜单创建瀑布图，保存后关闭并重新打开。首行是 Period 和 Amount，其后为 Jan 至 Jul，数值依次为 100、−12.5、25、0、空、−6、9。AppleScript 创建普通柱状图后切换到折线图成功，切换到瀑布图时报 −10006，因此瀑布图使用 Excel 界面创建。

重开后，AppleScript 读到一个图表对象，图表类型为 waterfall。可以在[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)的 `save targetBook` 前加入以下读数。

```applescript
set sh to worksheet 1 of targetBook
repeat with i from 1 to (count of chart objects of sh)
    set co to chart object i of sh
    log {get name of co, get chart type of chart of co}
end repeat
```

工作表通过绘图关系指向 `drawing1.xml`。其 `twoCellAnchor` 的 `to` 和 `clientData` 之间是 `mc:AlternateContent`。

- `Choice` 的 `Requires="cx1"` 对应 `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex`。
- 选择分支的 `xdr:graphicFrame` 内，`a:graphicData` 的 URI 和 `cx:chart` 的命名空间均为 `http://schemas.microsoft.com/office/drawing/2014/chartex`。绘图部件的关系 `rId1` 指向 `../charts/chartEx1.xml`。
- 回退分支是矩形形状 `xdr:sp`，文本提示当前 Excel 版本无法使用此图表。

### 边界输入读取与重存

瀑布图样张脱敏时只修改了核心属性和工作簿的绝对路径。脱敏副本在 Excel 中重开、保存后，绘图、绘图关系与 ChartEx 三个部件的字节分别保持一致。使用 openpyxl 3.1.3 加载并保存另一副本后，绘图和图表部件均消失，Excel 读到零个图表。

## 未实测范围

未实测 Windows、网页版、Excel 原生 Strict、旧版应用实际选择的分支及视觉效果。单个分支包含多个完整锚点、顶层分支嵌套及普通图表同时出现在选择和回退分支时的重存行为未实测。
