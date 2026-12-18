# ChartEx 的数据、系列和坐标轴

[工作表中的图表引用](../xlsx/drawing-alternatives.md)说明如何从绘图定位 ChartEx 部件。解包时需读取关系目标。文件名可能随重存变化。Mac Excel 的排列图轴引用与直方图分箱数值都观察到 `val` 属性写法，XSD 对应位置使用元素文本。

## 规范

[MS-ODRAWXML §5.22](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e) 给出 `http://schemas.microsoft.com/office/drawing/2014/chartex` 的完整 XSD。

- `CT_ChartSpace` 先声明 `chartData`，随后从 `chart` 和 `dashboard` 二选一。省略的 version 默认为 0.0，featureList 和 fallbackImg 默认为空串。仪表板必须声明 entrypoint、bindings 和至少一个 HTML artifact。
- [CT_ChartData](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/8a963284-245d-4c2a-935d-cc6aef448b09) 允许先声明 externalData，再列出一个或多个 data。每个 [data](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/b895f5cf-d6a5-4fc1-b566-7b594b2a4e60) 有无符号整数 id 和至少一个数值或字符串维度。[ST_DataId](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/0be78a69-1ff8-419a-bc93-320e94867198) 要求数据标识在一份图表 XML 中唯一。字符串维度可表示 cat、colorStr、entityId，数值维度可表示 val、x、y、size、colorVal。
- 维度可以只有一个或多个 lvl。若提供 f，后面可以跟 nf 和任意数量的 lvl。公式方向 dir 为 row 或 col，省略时默认为 col。层级声明 ptCount，各点声明 idx。字符串数据直接放在 pt 文本中，数值使用 double。数值层级还可带 formatCode。
- `CT_Chart` 必须包含 plotArea，后者必须包含 plotAreaRegion。[series](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/86df19ea-8e94-49fc-9160-377c1b40b985) 的 layoutId 必填，取值为 boxWhisker、clusteredColumn、funnel、paretoLine、regionMap、sunburst、treemap、waterfall。dataId 的编号写在 val 上。系列可声明多个 `axisId`。[ST_AxisId](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/80d24e4a-c3a3-42c0-8a20-60cf964b4341) 是无符号整数，XSD 以元素文本承载数值，没有声明 `val` 属性。[轴](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f2235d6d-370d-49b9-8a74-2232ffc8ab76)的 id 必填，并且须有 catScaling 或 valScaling 之一。轴和系列的 hidden 省略时默认为假。
- 系列与标题的 tx 可以是富文本或 txData。txData 允许 f、v 或依次出现的 f 和 v。标题和图例默认分别靠上和靠右，两者默认居中且不覆盖绘图区。
- 分类轴的 gapWidth 允许 auto 或非负数。数值轴的 majorUnit 和 minorUnit 允许 auto 或正数。标题与图例的 offset 一旦出现，须同时提供 top 和 left。扩展列表中的 cx:ext 可省略 uri。

### 图表与数据点格式

按 [MS-ODRAWXML §5.22](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e)，`spPr` 使用 DrawingML 的 `CT_ShapeProperties`，`txPr` 使用 `CT_TextBody`。下表各处的这两个元素均为可选，分别至多出现一次。

| 所在位置 | 声明顺序与作用范围 |
| --- | --- |
| [`chartSpace`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/416e664f-c6f6-4ed9-914b-4eaaa20724dd)（§2.24.3.15） | 在 `chart` 或 `dashboard` 之后依次声明整张图的 `spPr` 和 `txPr` |
| [标题](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/deda6fce-bc6b-4873-bf8a-2a469fd143aa)和[图例](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/9575d5ad-4801-4b29-818a-f611a304654d)（§2.24.3.16、65） | `spPr`、`txPr` 位于可选的 `offset` 之前。标题还可在它们之前给出 `tx`。正文规定应用标题或图例的 `txPr` 时忽略首段内的文本片段和后续段落 |
| `plotArea` 和 [`plotSurface`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/dd3e2946-5650-4cbb-b917-9e2f598f388e)（§2.24.3.76–78） | 绘图区的 `spPr` 排在轴之后。[`plotAreaRegion`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/953cac64-c127-438a-bfc4-3e1b17b3f9a4) 可在系列之前声明一个 `plotSurface`，其中依次可含 `spPr` 和 `extLst` |
| [系列](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/86df19ea-8e94-49fc-9160-377c1b40b985)和[数据点](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/d0552245-43df-497b-8dc9-a107b260b20e)（§2.24.3.82、26） | 系列的 `spPr` 排在 `tx` 之后。颜色设置之后、`dataLabels` 之前可以有任意多个 `dataPt`。每个点必须声明无符号整数 `idx`，依次可含 `spPr` 和 `extLst` |

### 坐标轴的标题、单位与刻度

[MS-ODRAWXML §2.24.3.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f2235d6d-370d-49b9-8a74-2232ffc8ab76) 与 [§5.22 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e) 规定，`axis` 的缩放声明之后可依次出现下表中的元素。每个元素最多一次，最后可有一个 `extLst`。

| 元素 | 内容与约束 |
| --- | --- |
| [`title`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/c062d934-bee7-4372-b002-2dd9d6eb54ca) | 依次可含 `tx`、`spPr`、`txPr`、[`offset`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/4890cc23-2985-4d5a-a285-f0c106d358b0)、`extLst`。`offset` 必须同时声明双精度数 `top` 与 `left`，单位为英寸，正方向分别向下和向右 |
| `units` | §2.24.3.7 允许省略 `unit`，依次可含 [`unitsLabel`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f7d4edc2-4251-4150-a197-6b87b548e1fd) 与 `extLst`。单位标签可含 `tx`、`spPr`、`txPr` 与 `extLst`，没有标题的 `offset` |
| `majorGridlines`、`minorGridlines` | §2.24.3.63 允许每组网格线依次声明 `spPr` 与 `extLst` |
| `majorTickMarks`、`minorTickMarks` | §2.24.3.94 和 §2.24.4.24 允许省略 `type` 或取 `in`、`out`、`cross`、`none`。可含 `extLst` |
| [`tickLabels`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/7eb496b2-19d1-4d1b-9fb0-2b822e01888a) | 只允许一个可选的 `extLst` |
| `numFmt`、`spPr`、`txPr` | 数字格式与[数据标签](#数据标签)共用 §2.24.3.67 的声明。形状属性和文本主体分别使用 DrawingML 的 `CT_ShapeProperties` 和 `CT_TextBody` |

§2.24.4.3 列出十种 `unit` 值，分别为 `hundreds`、`thousands`、`tenThousands`、`hundredThousands`、`millions`、`tenMillions`、`hundredMillions`、`billions`、`trillions`、`percentage`。XSD 未给显示单位或刻度线类型指定默认值。

### 系列布局

[MS-ODRAWXML 的 CT_SeriesLayoutProperties](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1ff5c9ad-828a-4d0c-be72-07754eba3588) 和 [§5.22 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e) 规定 `layoutPr` 的子元素均可省略，依次为父标签布局、区域标签布局、显示选项、聚合或分箱、地理信息、统计方法、小计及扩展。同一项至多出现一次。

- `parentLabelLayout` 与 `regionLabelLayout` 的 `val` 必填。前者可取 `none`、`banner`、`overlapping`，后者可取 `none`、`bestFitOnly`、`showAll`。
- `visibility` 的连接线、平均线、均值标记、非离群点与离群点分别由五个可选布尔属性声明。`statistics` 的 `quartileMethod` 允许 `inclusive` 和 `exclusive`。XSD 未为这些属性指定默认值。
- 空元素 `aggregation` 与 [`binning`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/2e5dfc5a-d3b7-4390-bc00-188a2fefcb3a) 互斥。`intervalClosed` 可为 `l` 或 `r`，`underflow` 与 `overflow` 可为 double 或 `auto`。这些属性均可省略。分箱子元素可省略，出现时为 `binSize`（double）和 `binCount`（unsignedInt）之一。正文与 XSD 均使用简单类型，数值写在元素文本中。
- [`subtotals`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/4fc38c3f-c55e-4453-8a06-21f92056554e) 允许零个或多个 `idx`。每项的 `val` 是必填无符号整数。

### 数据标签

[MS-ODRAWXML §2.24.3.24](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/ab25525c-374c-46c9-997e-cee7cc73436e) 和 [§5.22 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e2723b0a-9120-42a5-bd11-c252ccb13c1e) 允许每个系列在 `dataPt` 之后、`dataId` 之前声明至多一个 `dataLabels`。它与[单点标签 `dataLabel`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/b35bbd84-1663-401d-addf-b1cabe61a54f) 均可声明[位置 `pos`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/a8ac0b74-aed1-4bcf-912a-2065d316d90b)，取值为 `bestFit`、`b`、`ctr`、`inBase`、`inEnd`、`l`、`outEnd`、`r` 或 `t`。

两层的子元素均以以下五项开头，各可省略且至多一次。两层均允许在末尾附一个 `extLst`。

| 顺序 | 元素 | 内容 |
| --- | --- | --- |
| 1 | [`numFmt`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/3d314305-d54a-4475-990c-7c6e81322f85) | `formatCode` 为必填字符串，`sourceLinked` 为可选布尔值 |
| 2 | `spPr` | DrawingML 形状属性 |
| 3 | `txPr` | DrawingML 文本主体 |
| 4 | [`visibility`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/09f308ed-c45c-4da0-8295-2200e68604db) | `seriesName`、`categoryName`、`value` 分别为可选布尔值 |
| 5 | `separator` | 分隔符为 `xsd:string` 元素文本 |

只有系列级 `dataLabels` 可在这五项之后、扩展之前依次列出零个或多个 `dataLabel` 和零个或多个 `dataLabelHidden`。两者均须用无符号 32 位整数 `idx` 指定数据点。`dataLabelHidden` 只声明索引。§2.24.3.22–25 未规定两组索引的唯一性或互斥关系。XSD 未给 `pos`、`sourceLinked` 和三个显示开关指定默认值。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 瀑布图与直方图

[瀑布图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)的 data 和系列 dataId 都是 0。分类、系列名和数值分别引用 `_xlchart.v1.0`、`_xlchart.v1.1`、`_xlchart.v1.2`。这些是工作簿中的隐藏名称，分别指向 Sales Data 的 A2:A8、B1、B2:B8。系列名还缓存了 Amount。数值维度没有 lvl，源区域包含空单元格。把 B3 改为 −17.25 后保存，维度仍只引用名称。另取一份副本，改写 XML 显式设置 dir 为 col、系列 hidden 为 0、formatIdx 为 2，Excel 重存时省略了前两项，保留了 formatIdx。

[混合图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-mixed.xlsx)的第一幅图是 A1:B8 的普通折线图，通过 AppleScript 设置源区域和图表类型。第二幅图在 Excel 插入菜单中选择统计图中的直方图，区域为 C1:C8，首行为 Scores，其后为 5、5、8、9、13、27、35。重开后 Excel 分别返回 line chart 和 histogram。直方图的 layoutId 为 clusteredColumn，layoutPr 包含 binning。系列名和数值分别引用 `_xlchart.v1.0`、`_xlchart.v1.1`，只有一个数值维度。两幅图分别使用绘图关系 rId1 和 rId2。脱敏副本重开重存时仍返回相同的两种图表类型。

用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)分别重存两份脱敏样张的独立副本。两份文件的绘图和 ChartEx XML 均逐字节相同，混合样张的折线图 XML 也未变。两份 ChartEx 部件都声明分类轴 0 和数值轴 1。

### 排列图的坐标轴引用

[五种原生图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-series.xlsx)共用工作表 Series。A1:D8 的标题依次为 Area、Product、Orders、Scores。通过 Excel 的“插入 → 图表”菜单依次创建下表中的图表。脱敏后重开，用[绘图分支档案中的脚本](../xlsx/drawing-alternatives.md#原生写出)读取类型，再重存副本。

| 选区 | 菜单项 | AppleScript 图表类型 | 系列 `layoutId` |
| --- | --- | --- | --- |
| D1:D8 | 箱形图 | boxwhisker | boxWhisker |
| A1:C8 | 树状图 | treemap | treemap |
| A1:C8 | 旭日图 | sunburst | sunburst |
| D1:D8 | 排列图 | pareto | clusteredColumn、paretoLine |
| B1:C8 | 漏斗图 | funnel | funnel |

排列图声明轴 0、1、2。柱形系列中写出 `<cx:axisId val="1"/>`，折线系列中写出 `<cx:axisId val="2"/>`。两项均没有元素文本，与 §5.22 的 XSD 不同。重存副本时部分公式引用的隐藏名称重新编号，两个轴引用的属性写法和值均未变。

### 原生图表与数据点线宽

用 AppleScript 在[瀑布图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)的六份副本中，分别将下表一个对象的 `line format` 的 `weight` 设为 2.25 磅。每份副本仅在对应位置写出 `spPr/a:ln`，其 `w` 均为 `28575`。另在一份副本中为六个对象设置不同线宽，得到[组合样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-line-settings.xlsx)。

| 对象 | 组合样张的设置（磅） | `spPr` 的父元素 | `a:ln/@w` |
| --- | ---: | --- | ---: |
| 图表区 | 3 | `chartSpace` | 38100 |
| 标题 | 2 | `chart/title` | 25400 |
| 图例 | 2.5 | `chart/legend` | 31750 |
| 绘图区 | 1 | `plotAreaRegion/plotSurface` | 12700 |
| 第一个系列 | 1.5 | `plotAreaRegion/series` | 19050 |
| 该系列的第二个点 | 2.25 | `series/dataPt`，`idx="1"` | 28575 |

组合样张中 `plotArea` 没有直接的 `spPr`。脱敏后用 Excel 重开副本再保存，`chartEx1.xml` 与脱敏前逐字节相同。用 openpyxl 3.1.3 另存后未保留 ChartEx 部件。

**待维护者确认的异常**与[坐标轴线宽](#原生坐标轴设置)相同。设置后及重开组合样张时，AppleScript 对六处线宽均返回 `-2.147483648E+9`。另用 AppleScript 将图表区或标题字体设为粗体时返回 `-10006`，对图例设置粗体后读回 `missing value`，未写出 `txPr`。

### 原生坐标轴设置

[混合图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-mixed.xlsx)、[五图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-series.xlsx)和[瀑布图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)中的十根 ChartEx 坐标轴都写出了空的 `tickLabels`，其中四根有 `majorGridlines`。排列图的轴 2 声明 `<cx:units unit="percentage"/>`，没有单位标签。五图样张重存后，漏斗图分类轴的 `id` 从 1 变为 0，`gapWidth` 仍为 `0.0599999987`。

用 AppleScript 在瀑布图的独立副本上分别设置数值轴的以下属性，再将同样的操作应用到一个副本，得到[坐标轴样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-axis-settings.xlsx)。各项单独写出与组合写出时的目标声明一致。

| 设置 | AppleScript 读数 | 数值轴 XML |
| --- | --- | --- |
| 标题为 Sales | `Sales` | `title/tx/txData/v` 文本为 `Sales` |
| 显示单位为千 | `thousands` | `units` 的 `unit="thousands"`，含一个空的 `unitsLabel` |
| 主刻度线朝外，次刻度线交叉 | `tick mark outside`、`tick mark cross` | `majorTickMarks` 的 `type="out"`，`minorTickMarks` 的 `type="cross"` |
| 打开次网格线 | 主次网格线均为真 | `majorGridlines` 与 `minorGridlines` 均为空元素 |
| 轴线宽度设为 2.25 磅 | `-2.147483648E+9` | `spPr/a:ln` 的 `w="28575"` |

脱敏后用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)重开组合样张的副本，以上读数保持不变，保存后的 `chartEx1.xml` 与脱敏前逐字节相同。

**待维护者确认的异常**涉及线宽读数和写出位置。设置轴线宽度后，对象模型返回的负值与设定值不一致。另一次通过主网格线的线条格式设置 1.5 磅时，对象模型同样返回该负值，文件在轴的 `spPr/a:ln` 写入 `w="19050"`，`majorGridlines` 仍为空元素。两次均未核对视觉效果。

用 AppleScript 设置刻度标签数字格式和字体粗体、标题粗体或自定义单位标签文字时均返回 `-10006`。用 openpyxl 3.1.3 另存坐标轴样张后未找到 `xl/charts/chartEx*.xml`。

### 原生系列布局

[五图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-series.xlsx)重存前后，以下布局声明均未改变。

| 系列 | `layoutPr` 中的声明 |
| --- | --- |
| 箱形图 | `visibility` 写出 `meanLine="0"`、`meanMarker="1"`、`nonoutliers="0"`、`outliers="1"`，省略 `connectorLines`。`statistics` 写出 `quartileMethod="exclusive"` |
| 树状图 | `parentLabelLayout val="overlapping"` |
| 排列图柱形系列 | `binning intervalClosed="r"`，省略分箱数和宽度 |
| 旭日图、排列图折线系列、漏斗图 | 省略 `layoutPr` |

[瀑布图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)的 `layoutPr` 中有空的 `subtotals`。该文件和上表的五图样张均未写出小计索引。

### 原生数据标签

[五图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-series.xlsx)、[混合图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-mixed.xlsx)与[瀑布图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)的八个扩展图表系列中，四个写出 `dataLabels`。重存副本后，四组声明及其余系列的省略状态均未变化。

| 系列 | `pos` | `seriesName` | `categoryName` | `value` |
| --- | --- | --- | --- | --- |
| 树状图 | `inEnd` | 0 | 1 | 0 |
| 旭日图 | `ctr` | 0 | 1 | 0 |
| 漏斗图 | 省略 | 0 | 0 | 1 |
| 瀑布图 | `outEnd` | 0 | 0 | 1 |

对瀑布图的三个独立副本分别执行以下 AppleScript 操作。对象模型返回系列包含 7 个点且启用数据标签。

1. 将第 2 个点的 `has data label` 设为假，读回假。保存后增加 `<cx:dataLabelHidden idx="1"/>`。
2. 向整个系列应用数据标签，显示分类名与数值，分隔符设为两端各带一个空格的竖线。保存后 `categoryName` 改为 `1`，`value` 仍为 `1`，并写出 `<cx:separator> | </cx:separator>`。
3. 先执行第 2 项，再执行第 1 项，得到[带隐藏标签的瀑布图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-data-labels.xlsx)。`dataLabelHidden` 排在 `separator` 之后。脱敏后用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)重开副本，第 2 个点的 `has data label` 仍为假。重存后的 `chartEx1.xml` 与脱敏前逐字节一致。

对第 1 个点调用 `apply data labels` 返回参数错误 `-50`，设置单点标签的数字格式或位置返回 `-10006`，未取得单点格式样张。用 openpyxl 3.1.3 另存五图样张和带隐藏标签的瀑布图，均未保留 `xl/charts/chartEx*.xml`。

### 分箱写法对照

[混合样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-mixed.xlsx)的直方图写出 `<cx:binning intervalClosed="r"/>`。脚本仅使用 Python 3 标准库。从仓库根目录运行 `python3 docs/research/drawingml/probe-chartex-binning.py` 可[生成六份合成输入](./probe-chartex-binning.py)。脚本只改动 `xl/charts/chartEx1.xml` 中的分箱声明，输出副本路径，不调用 Excel。

| 相对原生直方图的改动 | Excel 打开时的观察 | 重存结果 |
| --- | --- | --- |
| 改为 `intervalClosed="l"` | 读到折线图和直方图 | 保留 `l` |
| 添加 `underflow="3"` 与 `overflow="30"` | 读到两幅图 | 保留两个边界 |
| 添加 `<cx:binCount>5</cx:binCount>` | 提示尝试恢复，选择“否” | 未保存 |
| 添加 `<cx:binSize>5</cx:binSize>` | 提示尝试恢复，选择“否” | 未保存 |
| 添加 `<cx:binCount val="5"/>` | 读到两幅图 | 保留 `val` 属性 |
| 添加 `<cx:binSize val="5"/>` | 读到两幅图 | 保留 `val` 属性 |

[分箱数重存件](../../../packages/xlsx/tests/fixtures/excel-resaved/drawing/chartex-bin-count.xlsx)来自脚本的 `binCount-attribute.xlsx`。脱敏后再次打开，AppleScript 读到 line chart 和 histogram，重存后仍有 `<cx:binCount val="5"/>`。以上观察仅描述文件声明，未核实画面中的实际箱数。

### 更改关系目标文件名

把混合图表样张中的 chartEx1.xml 重命名为 sales.xml，同时调整内容类型、绘图关系和关联的关系文件名。Excel 仍能读到两幅图，重存后目标又变为 chartEx1.xml。

### 只提供数据点与同时提供公式的对照

在瀑布图的合成输入中，将两条维度公式分别替换为以下层级，并在 subtotals 中加入索引 3。

```xml
<cx:lvl ptCount="4" name="Period"><cx:pt idx="0"> Q1 </cx:pt><cx:pt idx="2">Q3</cx:pt><cx:pt idx="3">Q4</cx:pt></cx:lvl>
<cx:lvl ptCount="4" name="Amount" formatCode="0.00"><cx:pt idx="0">3E2</cx:pt><cx:pt idx="2">-2.5</cx:pt><cx:pt idx="3">0</cx:pt></cx:lvl>
```

- 只有层级时，Excel 初次打开能读到 waterfall。保存后只剩空的 `<cx:data id="0"/>`，不满足 XSD 对维度数量的要求。重开该输出时 Excel 提示尝试恢复，选择“否”。未验证具体触发恢复的原因。
- 另取原生文件，在各自的公式后追加相同层级并设置同一小计索引。重存后保留公式与小计，删除层级。

## 未实测范围

未实测 Windows、网页版、原生 Strict、仪表板、外部数据源、工作表以外的宿主、地图系列、文本形式的轴引用重存、分箱错误恢复后的内容、其他统计方法、单点标签格式的 Excel 写出、重复标签索引的重存、轴标题偏移、轴数字和文本格式、自定义单位标签文字、网格线格式、图表区与标题及图例的文本格式、直接位于 `plotArea` 下的形状属性、重复数据点索引的 Excel 写出或视觉效果。
