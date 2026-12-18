# 工作簿与页签的自定义视图

工作簿记录自定义视图的名称和窗口设置，普通工作表与图表工作表分别保存自己的视图设置。它们通过 `guid` 对应。在双视图样张中，Excel for Mac 每次重存都改变两个视图的先后顺序，按 GUID 核对的设置保持不变。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.2.3–4、§18.2.27、§18.3.1.12、§18.3.1.24–27 和 §18.3.1.99 定义三种视图。Part 1 和 Part 4 的 `sml.xsd` 对三种结构的约束一致，两套命名空间见[工作簿](workbook.md)。

| 所在 Part | 可选容器及位置 | 容器内的视图 |
| --- | --- | --- |
| 工作簿 | `customWorkbookViews` 在 `oleSize` 之后、`pivotCaches` 之前 | 至少一个 `customWorkbookView` |
| 普通工作表 | `customSheetViews` 在 `dataConsolidate` 之后、`mergeCells` 之前 | 至少一个 `customSheetView` |
| 图表工作表 | `customSheetViews` 在 `sheetProtection` 之后、`pageMargins` 之前 | 零个或多个 `customSheetView` |

三种容器各至多一次。每个视图都要求 `guid` 作为唯一标识。§22.9.2.4 的 `ST_Guid` 使用带花括号的 8-4-4-4-12 大写十六进制格式。工作表视图以此标识对应工作簿里的自定义视图。

### 工作簿

`CT_CustomWorkbookView` 还要求 `name`（`ST_Xstring`）、`activeSheetId`、`windowWidth` 和 `windowHeight`（后三项为无符号 32 位整数）。`activeSheetId` 引用 `sheetId`。窗口宽高和有符号的 `xWindow`、`yWindow` 按正文以 twip 表示，位置默认 0。`tabRatio` 默认 600，表示千分比，`mergeInterval` 表示分钟。可选子元素只有一个 `extLst`。

- `includePrintSettings`、`includeHiddenRowCol`、滚动条、工作表标签、公式栏和状态栏显示开关默认真。其余布尔属性默认假。
- `showComments` 允许 `commNone`、`commIndicator`（默认）、`commIndAndComment`。`showObjects` 允许 `all`（默认）、`placeholders`、`none`。
- [MS-OI29500 §2.1.566](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/4a1279ef-49db-44da-b7a7-f88b371cdc89) 说明 Excel 允许省略窗口宽高，另列出窗口尺寸、名称长度、非零 GUID、合并间隔、标签比例和活动页签 ID 等限制。本次原生文件均声明宽高。

### 页签

`CT_CustomSheetView` 的可选子元素依次为 `pane`、`selection`、`rowBreaks`、`colBreaks`、`pageMargins`、`printOptions`、`pageSetup`、`headerFooter`、`autoFilter` 和 `extLst`，每项至多一次。`topLeftCell` 为单格坐标，`view` 默认为 `normal`，还可取 `pageBreakPreview` 或 `pageLayout`。`colorId` 默认为 64。网格线、行列标题、大纲符号、零值与标尺的显示开关默认真，其余布尔属性默认假。

`CT_CustomChartsheetView` 只允许依次出现 `pageMargins`、`pageSetup`（`CT_CsPageSetup`）和 `headerFooter`，各至多一次。`zoomToFit` 默认假。两类页签的 `state` 默认 `visible`，另可取 `hidden` 或 `veryHidden`。

两类视图的 `scale` 均为无符号 32 位整数，默认 100。正文规定范围为 10 至 400，并描述为打印缩放。[MS-OI29500 §2.1.607](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/13ee0207-79e1-48b5-b0ed-333a3a7dbb81) 与 [§2.1.608](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2d575d49-56e2-4adf-8f47-13c09a3a8628) 说明 Office 在两类页签中用它表示视图缩放，且普通工作表允许 0 表示自动。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

以[图表工作表样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-sheet.xlsx)的副本为母本，用 AppleScript 的 `make new custom view` 创建视图。单独将活动窗口的缩放设为 135 时，在 ChartTab 和 Summary 上分别创建的视图都只在相应页签写出 `scale="135"`。保持图表页签自动适应窗口时，这台机器上写出 `scale="121" zoomToFit="1"`。

[双视图样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/custom-views.xlsx)先在 ChartTab 创建 Summary，再切到工作表 Summary，设置缩放 135、隐藏网格线、冻结首行、选择 B3:D5、隐藏工作表标签与第 3 行，创建不含打印设置的 Detail。对象模型依次返回 Summary、Detail，文件按 Detail、Summary 排列。

| 核对位置 | Detail | Summary |
| --- | --- | --- |
| 工作簿 | `activeSheetId="1"`，`includePrintSettings`、`showSheetTabs` 为 0 | `activeSheetId="4"`，两个开关省略。ChartTab 位于页签列表第三位，`sheetId` 为 4 |
| 工作表 Summary | `hiddenRows="1"`、`showGridLines="0"`、`scale="135"`，窗格为 `frozenSplit`，选区为 B3:D5 | 仅含页边距子元素 |
| 图表工作表 ChartTab | 省略打印子元素 | 含页边距、横向页面设置和页眉 `&CChart Header` |

另在[合并单元格样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/merged-cells.xlsx)的四份副本中分别设置是否包含打印设置和隐藏行列。对象模型的两个开关为真时，相应的 `includePrintSettings` 或 `includeHiddenRowCol` 省略，为假时写 0。两项均关闭时，两个工作表仍各保留一个只含 GUID 的视图。

[筛选与打印样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/custom-view-report.xlsx)在 Summary 的 G1:H4 写入地区与销售额，按首列筛选 N，设置打印区域 A1:M18、打印网格线、居中页眉 Sales，并在第 11 行和第 6 列前插入分页符。保存 Report 后，视图的 `printArea`、`filter`、`showAutoFilter` 均为 1，行列分页符 ID 分别为 10 和 5，`autoFilter` 的 `ref` 为 G1:H4。

### 边界输入读取与重存

双视图样张连续两次重开保存，工作簿和四个页签中的顺序先变为 Summary、Detail，再变回 Detail、Summary。按 GUID 逐一比较，视图属性、子元素和文本均未变。上述四份单视图副本各重存一次，视图保持不变。Report 重存后，自定义视图内的 `autoFilter` 改写了 `xr:uid`，筛选区域与条件不变。

**缩放范围与正文不一致**。[Excel 规格与限制](https://support.microsoft.com/en-us/excel/excel-specifications-and-limits)列出的缩放范围也是 10% 至 400%。在双视图样张的独立副本中，每次只改 Detail 视图在一个页签上的 `scale`。按 GUID 核对重存结果，工作表和图表工作表都保留了 0、9、10、400 和 401。工作表另测的 32767 和 32768 也原样保留。

[工作表缩放样张](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/custom-view-scale.xlsx)中，输入 `0401` 重存后写为 `401`，符合 XSD 的 `unsignedInt`。另将输入 401 的输出再次保存，数值仍为 401。未应用这些视图核对实际显示比例。

## openpyxl 3.1.3 实测

对双视图与 Report 样张分别调用 `load_workbook` 和 `save`。两份输出的工作簿与普通工作表均不再包含自定义视图。图表工作表分别保留两个和一个视图，并补写 `state="visible"`。

## 未实测范围

未实测 Windows、Web、原生 Strict、共享工作簿更新、视图应用后的显示与打印效果。Excel 对省略窗口宽高、重复或缺失 GUID、跨 Part 对应缺失、乱序子元素及空容器的处理未实测。
