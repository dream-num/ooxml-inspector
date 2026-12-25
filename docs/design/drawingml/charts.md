# DrawingML 图表族（`cdr:`、`c:`、`cx:`、`cs:`）专题设计

本文档记录 `@ooxml-inspector/drawingml` 中标准图表（`src/chart/`）、扩展图表（`src/chart-ex/`）与图表样式/配色（`src/chart-style.ts`、`src/chart-color-style.ts`）的刻意偏离、局部硬不变量与研究依据。通用省略、百分比词法与错误通则见 [README.md](./README.md)，完整接口签名以 `dist/*.d.ts` 为准。

## 1. 标准图表 `ChartPart`（`c:chartSpace`）

`parseChartPart(part)` 覆盖 ECMA-376 全部 16 种图表类型（保留组合图顺序）与 4 类坐标轴（`catAx`/`valAx`/`dateAx`/`serAx`）。严格区分 ChartML 整百分比词法（Strict 须带 `%`，Transitional 接受裸整数或 `%`）与 Strict 禁止 `<c:legacyDrawingHF>` 的约束；按 `dml-chart.xsd` 允许未知 `<c:ext>` 省略 `uri` 或写出零子元素自闭合节点。

### 样式声明与 MCE 分支
- [图表样式](../../research/drawingml/chart-styles.md)占据单一位置：直接声明读入 `style`（1–48），含已建模样式的 `mc:AlternateContent` 读入 `styleAlternatives`（此时 `style` 为 `undefined`），以保留两者在 Excel 重存后的差异。
- `choices` 保序保留 `requires` 原文、按 `Choice` 作用域解析的 `requiresNamespaces`（保留重复项）及直接声明的 `style` 或 `c14Style`（101–148）；缺失 `Fallback` 为 `undefined`，空回退保留对象。
- **刻意允许配对不一致**：尽管规范正文要求扩展编号比回退编号大 100，Excel 会补写或改写回退编号；读取器独立校验两分支编号范围，允许缺回退或差值非 100，不选择生效分支也不展开嵌套 MCE。

### 图表扩展（主体、标识与标签引导线）
- **[透视图扩展来源](../../research/drawingml/chart-pivot-source.md)**：`ChartPart.extLst` 中的 `pivot` 分支按顺序保留 `pivotSource` 与其他子节点。来源的 `name`、`fmtId` 可以同用 `c` 或同用 `c15`，`childNamespace` 记录实际命名空间，`extensionLists` 按组保留嵌套扩展。全用 `c15` 的子元素仅按 #265 合成输入识别，Office 兼容性未实测。与直接的 `ChartPart.pivotSource` 独立，不从选项推断来源，不定位透视表。完整原文由 `xmlDocument()` 查看。
- **主体扩展 `Chart.extLst`**（与根 `ChartPart.extLst` 分开）：按[实测 URI](../../research/drawingml/chart-data-display.md) 忽略大小写识别 `dataDisplayOptions16`。`dispNaAsBlank` 缺失为 `undefined`，元素存在但省略 `val` 按 `CT_BooleanFalse` 与 Excel 重存结果读为 `false`，与 `dispBlanksAs` 独立保留。因原生 Excel 16 写出含该扩展的图表时会将 `<c:extLst>` 置于 `<c:showDLblsOverMax>` 之前，`<c:chart>` 尾部允许两者互换顺序（仍拒绝重复与早于前置元素出现，零诊断）。
- **[筛选系列](../../research/drawingml/chart-filtering.md#整条筛选系列的构造对照)**：`barChart`、`bar3DChart` 的 `extLst` 按顺序保留扩展，缺省为空数组。筛选 URI 下的 `filteredBarSeries.ser` 单独保留系列声明，不并入普通 `ser`。两类系列共用结构校验与诊断，筛选系列的标题、分类和数值还允许扩展引用。其他载荷保留为 XML 节点。
- **[筛选标题](../../research/drawingml/chart-filtering.md)**：系列 `extLst` 中的 `filtering` 按子元素区分 `filteredSeriesTitle` 和 `filteredCategoryTitle`，保留扩展顺序、原 URI 和未知载荷。筛选引用独立保留 `f`、缓存和扩展中的 `formulaRef.sqref`，至少需要普通公式或一个扩展引用。仅当省略普通公式且有扩展引用时兼容缓存位于扩展之后的写法，不修复损坏引用，不改变普通系列的 `tx`、`cat` 或公式校验。
- **[系列负值填充](../../research/drawingml/chart-inverted-fill.md)**：仅在 `barChart`、`bar3DChart` 和 `bubbleChart` 系列中按 URI 忽略大小写识别 `invertSolidFillFmt`，保留原 URI 和独立的 `spPr`。要求单个扩展载荷、单个 `c14:spPr` 及其 `a:solidFill`，不根据开关或常规填充拒绝、补全或覆盖声明。其他系列和数据点、单个标签上同一 URI 保留为未知扩展。
- **对象唯一标识**：`ChartSeriesBase`、`ChartDataPoint` 与 `ChartDataLabel` 的 `extLst` 按[实测 URI](../../research/drawingml/chart-identifiers.md) 忽略大小写识别 `uniqueId`（恰一个 `c16:uniqueId` 且必填 `val`）。`val` 保留普通字符串，不附加 GUID 校验，不要求跨对象唯一。
- **数据标签集合扩展（`ChartDataLabels.extLst`）**：与单标签扩展分开，按[标签引导线实测](../../research/drawingml/chart-label-leaders.md) 保留 `children` 全部子元素顺序（允许空数组），仅展开 `c15:showLeaderLines`（`val` 省略为 `undefined`）与 `c15:leaderLines`（复用 `ChartLines`），其余子元素保留为独立 `XmlNode`。原有标准字段 `showLeaderLines` 仍按 ChartML 布尔规则将空元素读为 `true`。

### 系列第 3 级第三方兼容（`<c:ser>`）

依据[柱形图与折线图重存结果](../../research/drawingml/chart.md#系列子元素顺序)，八种系列读取器对已知的单次子元素分别检查顺序与基数。首次出现的元素若早于已读取的最高规范序位，仍按原字段解析，并逐项记录 `OUT_OF_ORDER_ELEMENT`。`element` 为当前子元素的本地名，省略 `attribute` 和 `rawValue`。例如 `val` 后出现 `invertIfNegative` 时报告 `invertIfNegative`，`smooth` 后依次出现 `cat`、`val` 时分别报告 `cat`、`val`。

单次元素重复、缺少 `idx` 或 `order`、可重复元素越序仍抛出 `INVALID_CHART`。系列以外的顺序检查不变。

### 数据标签第 3 级第三方兼容（`<c:dLbls>`）
- 按[图表边界实测](../../research/drawingml/chart.md#边界输入读取与重存)，放行 `<c:delete>` 与 `EG_DLblShared` 子元素并存：保留双方原始声明，每个 `<c:dLbls>` 记录一次 `CONFLICTING_ELEMENTS` 诊断（`element: 'dLbls'`）；仍拒绝重复 `<c:delete>`、位于 `<c:extLst>` 之后、非 `EG_DLblShared` 同命名空间元素与 `<c:delete>` 混用，以及单标签 `<c:dLbl>` 混用。
- 放行乱序出现在其标准位置之后（如 `<c:showBubbleSize>` 等后续兄弟之后，仍可后接 `<c:showLeaderLines>`）且位于 `<c:extLst>` 之前的 `<c:dLblPos>`：保留声明值并记录 `OUT_OF_ORDER_ELEMENT` 诊断（`element: 'dLblPos'`）；仍拒绝重复 `<c:dLblPos>` 或非法枚举值。

### 坐标轴、透视格式、曲面、3D 表面与辅助线
- **坐标轴标识（`<c:axId>` / `<c:crossAx>`）**：尽管 `dml-chart.xsd` 声明为 `xsd:unsignedInt`，原生 PowerPoint 16 写出且桌面 PowerPoint/Excel 16 重存均原样保留有符号 32 位负整数（如 `-2131847080`，[图表实测](../../research/drawingml/chart.md)），故按 `-2147483648..4294967295` 忠实读取并保留原值（零诊断），不静默做无符号位转换。
- **显示单位标签**：`dispUnits.dispUnitsLbl` 空元素保留四字段均为 `undefined` 的 `ChartDisplayUnitsLabel`，按序读 `layout`/`tx`/`spPr`/`txPr`（[显示单位实测](../../research/drawingml/chart-display-units.md)）。
- **透视图格式（`Chart.pivotFmts`）**：省略为 `undefined`，空容器为 `[]`。针对[ECMA 与 Office 分歧](../../research/drawingml/pivot-chart-formats.md)，按 ECMA 无符号整数读取 `idx`，不限制 31 位或拒绝重复值，保留 `pivotFmt/txPr`。
- **曲面图色带（`bandFmts`）**：按 `unsignedInt` 读取 `idx`，保留重复索引与超 Office 上限的合法值（[曲面色带实测](../../research/drawingml/chart-surface-bands.md)）。
- **3D 底面/墙面与图片选项**：
  - `floor`/`sideWall`/`backWall` 显式空元素保留 `ChartSurface`。因两种写法在[Mac Excel 打开实验](../../research/drawingml/chart-surfaces.md)中表现不同，`thickness` 刻意保留区分——裸整数读为 `number`，带 `%` 读为 `string`（Strict 仅接受后者），且不按 Office 100 上限拒收。
  - `ChartPictureOptions`（表面、柱/面积系列与数据点共用）的三个应用面开关遵循 ChartML 布尔空元素为 `true` 规则；堆叠单位须为有限正数，且按 MS-OI29500 §2.1.1517 要求同容器 `pictureFormat === 'stackScale'`（反之 `stackScale` 可省略单位）。
- **系列线**：二维柱形图或条形图（`barChart`）和复合饼图（`ofPieChart`）用 `serLines` 数组按顺序保留[各条声明](../../research/drawingml/chart-series-lines.md)。省略对应空数组，空元素对应一个没有 `spPr` 的条目。
- **辅助线与涨跌柱**：折线/面积（含 3D）/股价图支持 `dropLines`，二维折线与股价图支持 `hiLowLines` 与 `upDownBars`（空线条或空单侧柱保留对象）。`upDownBars.gapWidth` 范围 0–500，元素存在但省略 `val` 时按 `CT_GapAmount` 读为 `150`（[涨跌柱实测](../../research/drawingml/chart-up-down-bars.md)）。

## 2. 扩展图表 `ChartExPart`（`cx:chartSpace`）

`parseChartExPart(part)` 与普通图表共用数值、富文本与未知扩展读取器，按[ChartEx 规范与实测](../../research/drawingml/chart-ex.md)独立建模：

- **数据源**：`chartData.data` 拒绝重复声明 ID 与无维度条目；维度可仅含公式、仅含层级或兼有，层级按实际点数分配空间，数值限有限 double。
- **主体与表面**：`chart` 与 `dashboard`（HTML 资源读为文本）互斥；绘图区 `spPr` 与 `plotAreaRegion.plotSurface.spPr` [分别读取](../../research/drawingml/chart-ex.md#原生图表与数据点线宽)，空 `plotSurface` 保留对象；`ChartExSeries.dataPts` 保留重复 `idx`。
- **坐标轴与轴引用**：`ChartExAxis` 中仅标题可声明英寸偏移；`ChartExSeries.axisIds` 用 `source` 区分[排列图中的 `val` 属性](../../research/drawingml/chart-ex.md#排列图的坐标轴引用)与 XSD 元素文本（`text`），两处同时给值即拒绝（即使数值相等）。
- **数据标签与分箱布局**：`ChartExSeries.dataLabels` 的 `labels` 与 `hiddenIndices` 均保留重复项，分隔符保留空串与首尾空白；`layoutPr` 的分箱数与分箱宽度互斥，均用 `ChartExBinValue` 保留[属性或文本来源](../../research/drawingml/chart-ex.md#分箱写法对照)（两处同时给值拒绝）。未建模的地理配置、系列颜色渐变与打印设置经 `xmlDocument()` 查看。

## 3. 图表配色与样式 Part（`cs:colorStyle`、`cs:chartStyle`）

- **`parseChartColorStylePart`（`ChartColorStylePart`）**：按[配色实测](../../research/drawingml/chart-color-style.md)保留 `meth` 原文与可选 `id`，`variations` 中空变体必须保留为 `transforms: []` 不可跳过；颜色、变换与 `cs:extLst` 内的 `a:ext` 按 DrawingML Main 命名空间读取。
- **`parseChartStylePart`（`ChartStylePart`）**：按[样式实测](../../research/drawingml/chart-style.md)顺序读取各样式条目，单条 `ChartStyleEntry` 同时允许 `color` 与 `styleClr`；`styleClr.val` 保留字符串（避免把 `"001"` 归一成 `1`）；`mods` 按 XML 空白分词保留顺序与重复项；`lineWidthScale` 区分省略（`undefined`）、显式空元素（`''`）与有限 double 数值。

### 样式条目内部与根级顺序

依据[瀑布图样式子元素位置实测](../../research/drawingml/chart-style.md#瀑布图样式子元素位置)，仅在 `ChartStyleEntry` 的直接子元素中按第 3 级放行以下两类偏差。诊断写入样式 Part，`element` 使用子元素本地名，省略 `attribute` 和 `rawValue`。

- 仅对首次出现但落后于已读位置的可选字段（`lineWidthScale`、`spPr`、`defRPr`、`bodyPr`、`extLst`）记录 `OUT_OF_ORDER_ELEMENT`，逐项保留声明。Excel 重存时会丢弃乱序的可选字段，实测例为 `defRPr` 后的 `spPr`。
- 仅对误嵌的同级样式条目（`styleOrder` 中除 `extLst` 外的名称，如 `dataLabelCallout`、`dataPointMarkerLayout`）记录 `UNEXPECTED_ELEMENT`。跳过整棵子树，不提升为根级字段，原文可经 `xmlDocument()` 核对。

必填引用须按 `lnRef`、`fillRef`、`effectRef`、`fontRef` 的顺序出现，`lnRef` 与 `fillRef` 之间可插入 `lineWidthScale`。必填引用缺失或晚于规范中排在其后的字段、字段重复、未知的 `cs:` 子元素均抛出 `INVALID_CHART`。

`cs:chartStyle` 直属子元素仍按第 4 级严格校验顺序。同级 `dataLabelCallout` 早于 `dataLabel` 时立即抛出 `INVALID_CHART`。

## 图表绘图

`ChartPart.userShapesRId` 保留关系 ID。`parseChartDrawingPart` 读取[目标部件](../../research/drawingml/chart-drawing.md)，`anchors` 按文档顺序区分相对终点和绝对尺寸。普通形状复用非视觉属性、样式、形状属性和文本模型，不执行宏或解析文字链接。图片、组合、连接符及图形框只保留对象种类，细节从 `xmlDocument()` 查看。锚点和对象位置均保留全部兼容分支、Requires 绑定和可选回退。最多嵌套 32 层，不选择生效内容或合并宿主对象。根元素错误、非法坐标、缺失必填字段或同一锚点含多个对象均报 `INVALID_CHART`。
