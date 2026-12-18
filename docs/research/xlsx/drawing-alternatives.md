# 绘图锚点的兼容性分支与 ChartEx 引用

Excel 原生瀑布图在同一锚点内保存 ChartEx 图形框架与回退形状。选择条件引用的命名空间和图表元素所在的命名空间不同。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.5 定义电子表格绘图的锚点和图形框架。Part 3 §10.2.1–3 规定 `mc:AlternateContent` 有一个或多个 `mc:Choice`，末尾可有一个 `mc:Fallback`。每个选择的 `Requires` 是以空白分隔的命名空间前缀列表。应用按顺序选择首个能够理解全部所需命名空间的分支。无匹配时使用回退分支，若无回退则视为空。

[MS-ODRAWXML §2.1.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/5d0d453e-adac-43be-a797-59b9916593dd) 规定 ChartEx 的关系类型为 `http://schemas.microsoft.com/office/2014/relationships/chartEx`，内容类型为 `application/vnd.ms-office.chartex+xml`。[全局 chart 元素](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/820c131d-ab7c-42c1-8286-3373e44b6a76) 的 `r:id` 必填。[§5.22 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e) 引入的是 2006 年的 OfficeDocument 关系命名空间。

## Excel for Mac 16.115.3（16.115.26112915，中文）实测

### 原生写出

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

脱敏只修改了核心属性和工作簿的绝对路径。脱敏副本在 Excel 中重开、保存后，绘图、绘图关系与 ChartEx 三个部件的字节分别保持一致。使用 openpyxl 3.1.3 加载并保存另一副本后，绘图和图表部件均消失，Excel 读到零个图表。

## 未实测范围

未实测 Windows、网页版、Excel 原生 Strict、旧版应用实际选择的分支及视觉效果。没有实测普通图表同时出现在选择和回退分支时的重存行为。
