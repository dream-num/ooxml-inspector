# 绘图与工作表控件 Part Model 专题设计

本文档记录 `DrawingPart`、图表和 SmartArt 图示按需加载边界、`WorksheetPart.oleObjects`、`WorksheetPart.controls` 与 `FormControlPropertiesPart` 中**超出通用约定**的 MCE 保留规则、刻意偏离与加载隔离边界。绘图对象高层门面（`FDrawingObject` 与 MCE 自动折叠）见 [../facade/drawing.md](../facade/drawing.md)，内部 DrawingML 基元与图表解析见 [../../drawingml/README.md](../../drawingml/README.md)。

## 1. 绘图（`DrawingPart`）与图表按需加载

- **锚点与双层 MCE 保留**：`DrawingPart.anchors` 按文件顺序保留 `DrawingAnchorEntry`（直接三类锚点与顶层 `DrawingAnchorAlternateContent`）；锚点与组合图形内部对象位同样保留 `DrawingAlternateContentObject`。两处遵循[跨格式 MCE 约定](../../architecture.md#mcemcalternatecontent建模约定)：每个 `Choice` 保留 `requires` 原文与按作用域解析的 `requiresNamespaces`（拒绝未绑定前缀），区分缺失与空回退，校验全部已识别分支。
- **结构与嵌套约束**：宿主 `xdr:*` 元素不可直接放在 `mc:AlternateContent` 下；组合图形内经分支包裹的 `contentPart` 仍非法；顶层分支、对象分支与组合图形共用 32 层嵌套上限。根元素 `CT_Drawing` 无 `<extLst>`。
- **图表、切片器与时间线引用**：`<a:graphicData>` 中的 `c:chart` 与 `cx:chart` 分别记录在 `DrawingGraphic.chartRId` 与 `chartExRId` 上（均拒绝重复声明）。`DrawingGraphic.slicers` 和 [`DrawingGraphic.timeSlicers`](./timelines.md) 分别按声明顺序保留切片器和时间线的视图名称与未知扩展（缺名称、重复 `extLst` 或扩展缺 URI 抛 `INVALID_DRAWING`），跨 Part 名称匹配留给 Facade。
- **按需加载图表及其绘图、样式、配色与主题覆盖**：
  - `parts.charts()` 与 `parts.chartExs()` 按锚点及分支（先全部分支 `Choice`，再 `Fallback`）顺序收集目标并保留重复引用，任一分支关系无效即抛 `DrawingMlError('INVALID_CHART')`。
  - `wb.parts.chartDrawing(chart)` 接收本工作簿的普通图表，沿 `userShapesRId` 查该图表自己的 `chartUserShapes` 关系。无直接引用返回 `undefined`，不按路径或孤立关系推测。跨工作簿、关系缺失、类型不符、外部或悬空目标均在调用时抛 `INVALID_CHART`。[图表绘图](../../../research/drawingml/chart-drawing.md)沿用共享解析器，按目标路径复用，保留全部锚点和对象替代分支，不合并到页签顶层对象。
  - `wb.parts.chartStyle(chart)` 与 `wb.parts.chartColorStyle(chart)` 接收本工作簿图表实例，独立匹配规范 2012 与原生样张 2011 关系 URI（无匹配返回 `undefined`，多条/外部/目标缺失或跨工作簿图表抛 `INVALID_CHART`）。
  - `wb.parts.chartThemeOverride(chart)` 只接受本工作簿已缓存的普通图表或 ChartEx 实例，否则抛 `INVALID_CHART`。沿图表自己的 `themeOverride` 关系读取独立的 `ThemeOverridePart`。匹配 Transitional 和 Strict 两种 URI，无匹配时缓存并返回 `undefined`。
  - 多条主题覆盖关系、外部目标、目标缺失或覆盖声明非法时，调用处抛 `INVALID_THEME`，XML 语法错误保留为 `cause`。失败不缓存。成功后由 `PartStore` 按规范化目标路径复用实例并汇总诊断。读取覆盖不加载或合并工作簿主题、图表样式与配色，也不应用 `clrMapOvr`。Excel 重存证据仅覆盖[使用 Transitional 关系的普通图表](../../../research/drawingml/theme.md#普通图表主题覆盖的边界输入读取与重存)。

### SmartArt 图示

`DrawingGraphic.diagramRelIds` 按声明顺序保留 `a:graphicData` 的直接子元素 `dgm:relIds`。图示和关系命名空间跟随 `xdr:wsDr` 的 Strict / Transitional 变体。重复声明和显式空串均保留，无声明时返回空数组。读取绘图时不查关系表。

根据 [Excel for Mac 单属性缺失实测](../../../research/xlsx/diagram.md)，缺少 `r:dm` 按第 4 级抛出 `XlsxError('INVALID_DRAWING')`。同一图示命名空间下的非法子元素也抛出该错误。缺少 `r:lo`、`r:qs` 或 `r:cs` 时按第 3 级逐项保留 `undefined`，在 `DrawingPart.diagnostics` 中分别记录 `MISSING_REQUIRED_ATTRIBUTE`，元素名为 `relIds`，属性名不带前缀。多项同时缺失沿用逐项处理规则，Excel 实测仅覆盖单项缺失。

工作表和图表工作表的 `.parts` 共用五个[图示 Part Model](../../drawingml/diagrams.md) 加载入口。只遍历主绘图 `drawing()`，按锚点与组合图形的文档顺序递归读取，所有 `Choice` 在前，`Fallback` 在后。保留重复引用，不扫描孤立关系或 `drawingHF()`。工作表无主绘图或没有相应声明时返回 `[]`。

- `diagramData()`、`diagramLayouts()`、`diagramQuickStyles()`、`diagramColors()` 分别沿 `dm`、`lo`、`qs`、`cs` 读取，跳过省略属性。四种关系类型均匹配 Strict 与 Transitional。
- `diagramDrawings()` 依次遍历 `diagramData()` 的根扩展列表，仅取 `type === 'dataModelExt'` 的 `relId`。与前四种关系一样，在 `drawing.rawPart` 的关系表（如 `xl/drawings/_rels/drawing1.xml.rels`）解引用。只接受 `http://schemas.microsoft.com/office/2007/relationships/diagramDrawing`，不查页签或图示数据的关系表。
- 关系缺失、类型不符或指向外部时抛出带主绘图路径的 `DrawingMlError('INVALID_DRAWING')`。悬空目标或非法图示声明报告目标路径，畸形 XML 原样透出 `XmlError`。每个入口在全部成功后按页签缓存结果数组，失败可重试。工作簿按规范化路径复用同类部件，`wb.diagnostics()` 汇总已加载的绘图与图示诊断。

### 页眉页脚绘图

工作表和图表工作表的 `drawingHF` 都保留 `rId` 和 18 个可选的形状 ID。[规范与样张](../../../research/xlsx/worksheet/header-footer-drawings.md)分别覆盖 DrawingML 和 VML。直接声明的 `drawingHF` 缺少关系 ID、混用两版命名空间、顺序错误、重复、有子元素或文本、包含非法编号时，在读取页签时抛 `INVALID_WORKSHEET` 或 `INVALID_CHARTSHEET`。按 XSD 保留显式空的关系字符串，形状编号省略时为 `undefined`。不根据奇偶页或首页设置决定启用哪个形状。只在替代分支中出现的引用留在页签 XML Tree。

- `parts.drawingHF()` 按 `drawingHF` 读取 `DrawingPart`，沿用绘图锚点和对象的分支保留规则。
- `parts.legacyDrawingHF()` 按 Transitional 的 `legacyDrawingHF` 读取 `VmlDrawingPart`。所有 VML 顶层形状的 `imagedata` 数组按直接子元素的顺序记录图片来源和链接。`relid` 与 `rId`、`href` 与 `rHref` 分别保留。直接的 `v:imagedata` 含文本或子元素时抛 `INVALID_VML_DRAWING`，其他图片属性可查部件 XML Tree，不加载图片。

两个入口独立于普通绘图和传统批注。没有直接引用时返回 `undefined`。关系缺失、类型错误、外部或悬空目标分别在调用时抛 `INVALID_DRAWING` 或 `INVALID_VML_DRAWING`。成功时按目标路径复用。页眉页脚绘图不会追加到 `drawingObjects()`。

## 2. 工作表控件与表单控件属性

- **工作表控件列表（`WorksheetPart.controls`）**：按文档顺序保留 `WorksheetControlEntry`（缺失返回 `[]`）。`type === 'control'` 保留 `shapeId`（必填无符号整数）、`rId`、名称和可选 `controlPr`（`controlPr.rId` 单独保留），锚点沿用 `DrawingMarker` 并额外保留端点 `namespace` 以区分 Excel 与 Schema 写法。工作表解析不加载属性文件。
- **名称与数量刻意从宽**：[控件名称重存实测](../../../research/xlsx/worksheet/controls.md#边界输入读取与重存)与 Office 名称长度/唯一性限制不符，因此按 XSD 保留长名称、重名与超 Office 上限的控件数。
- **两层控件 MCE**：`type === 'alternateContent'` 以 `scope` 区分包裹列表的 `controls` 与包裹条目的 `control`，各分支保留 `requires`/`requiresNamespaces`（含顺序与重复项），前缀未绑定或将控件/列表直接放在 `AlternateContent` 下抛 `INVALID_WORKSHEET`，与工作表根部共用 32 层嵌套上限。
- **表单控件属性（`ws.parts.formControlProperties(rId?)` → `FormControlPropertiesPart`）**：
  - 传 `rId` 时仅沿当前工作表声明的 `control.rId` 加载指定 `ctrlProp`（未声明或指向嵌入控件持久化文件返回 `undefined`），单控件损坏不影响单独读取其他控件；
  - 无参调用按声明顺序遍历全部 `Choice`/`Fallback` 分支，跳过嵌入控件持久化关系，保留重复引用位置，全部成功后才缓存数组（无表单属性返回 `[]`）。
  - **数值与属性刻意从宽**：`dropLines`/`inc`/`max`/`min`/`page` 按 XSD 无符号整数读取（Excel 重存可保留大于正文上限 `30000` 的值）；公式与内联 `itemLst`、`sel` 与 `multiSel` 可并存并独立保留。按[表单控件实测](../../../research/xlsx/form-control-properties.md)，列表框省略 `seltype` 仍可保留 `multiSel`，滚动条上的 `multiSel`/`itemLst` 重存时会消失；为忠实检查原件，读取器分别校验索引词法与列表结构，不按控件类型或选择模式丢弃声明，并区分空串与省略。

### VML 工作表对象

[原生下拉框](../../../research/xlsx/worksheet/vml-controls.md)使用 `v:rect`。因此 `ws.parts.legacyDrawing()?.shapes` 同时列出根下的 `v:shape`、八种基本形状和分组，`elementName` 保留元素本地名。组内对象、模板和非常规替代分支经 `xmlDocument()` 检查。

- `VmlClientData.items` 保存批注框、表单控件等对象的直接声明，按原序保留重复项、开关空串和列表文本。按 XML 文本读取公式、锚点、宏和脚本，不解析位置，不执行内容。控件属性与 VML 独立加载，不按对象类型或另一份声明增删条目。
- 行列、选择、滚动上限等整数按无界词法校验后保留文本。开关严格按 XSD 枚举。对正文窄于 XSD 的 `Checked`、`Max`、`DropStyle` 等按基础类型读取，重存样张中 `Max` 为 30001。已建模子元素嵌套内容或词法非法时，仅在读取对应 VML 时报告 `INVALID_VML_DRAWING`。

## 3. 工作表 OLE 对象

`WorksheetPart.oleObjects` 按声明顺序保留对象和兼容性分支，省略列表时返回空数组。`oleObject.rId` 与 `objectPr.rId` 分开保留。规范将内层关系指向嵌入对象，公开样张中它指向图像，回退分支仅声明外层关系。工作表解析只读取这些 ID 与显示声明，不加载目标、不执行宏或链接。锚点与控件复用同一读取器。

对象列表与表单控件可同处工作表根级的一个分支。一次流式遍历分别保存两类列表的分支结构，保留空回退和各自的顺序，共用 32 层上限。OLE 分支的 `scope` 取 `oleObjects` 或 `oleObject`，所有已识别分支均做结构校验。每个对象列表至少在一个分支或直接条目中含有对象。列表须排在控件之前，同一位置的互斥分支独立检查。

按[规范与文件核对](../../../research/xlsx/worksheet/ole-objects.md)分别保留 `dvAspect` 和 Office 的 `DrawAspect`。Office 的 `Type` 存入 `objectType`，避免与条目判别字段 `type` 冲突。`DrawAspect` 与 `Type` 属非 XSD 的 MS-OI29500 补充属性且缺桌面实测，按第 2 级保留原文不收紧枚举；程序标识、链接、形状编号和对象数量沿用 XSD 的类型和范围，不按 Office 更窄的上限拒收。

## 4. 实测档案索引

- 绘图与图表：[drawing.md](../../../research/xlsx/drawing.md) · [drawing-alternatives.md](../../../research/xlsx/drawing-alternatives.md) · [slicer-references.md](../../../research/xlsx/slicer-references.md) · [chart.md](../../../research/drawingml/chart.md) · [chart-drawing.md](../../../research/drawingml/chart-drawing.md) · [chart-ex.md](../../../research/drawingml/chart-ex.md) · [chart-style.md](../../../research/drawingml/chart-style.md) · [chart-color-style.md](../../../research/drawingml/chart-color-style.md)
- 页眉页脚：[header-footer-drawings.md](../../../research/xlsx/worksheet/header-footer-drawings.md)
- 工作表控件与 OLE 对象：[vml-controls.md](../../../research/xlsx/worksheet/vml-controls.md) · [controls.md](../../../research/xlsx/worksheet/controls.md) · [form-control-properties.md](../../../research/xlsx/form-control-properties.md) · [ole-objects.md](../../../research/xlsx/worksheet/ole-objects.md)
