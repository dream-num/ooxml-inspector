# 绘图与工作表控件 Part Model 专题设计

本文档记录 `DrawingPart`、图表按需加载边界、`WorksheetPart.oleObjects`、`WorksheetPart.controls` 与 `FormControlPropertiesPart` 中**超出通用约定**的 MCE 保留规则、刻意偏离与加载隔离边界。绘图对象高层门面（`FDrawingObject` 与 MCE 自动折叠）见 [../facade/drawing.md](../facade/drawing.md)，内部 DrawingML 基元与图表解析见 [../../drawingml/README.md](../../drawingml/README.md)。

## 1. 绘图（`DrawingPart`）与图表按需加载

- **锚点与双层 MCE 保留**：`DrawingPart.anchors` 按文件顺序保留 `DrawingAnchorEntry`（直接三类锚点与顶层 `DrawingAnchorAlternateContent`）；锚点与组合图形内部对象位同样保留 `DrawingAlternateContentObject`。两处遵循[跨格式 MCE 约定](../../architecture.md#mcemcalternatecontent建模约定)：每个 `Choice` 保留 `requires` 原文与按作用域解析的 `requiresNamespaces`（拒绝未绑定前缀），区分缺失与空回退，校验全部已识别分支。
- **结构与嵌套约束**：宿主 `xdr:*` 元素不可直接放在 `mc:AlternateContent` 下；组合图形内经分支包裹的 `contentPart` 仍非法；顶层分支、对象分支与组合图形共用 32 层嵌套上限。根元素 `CT_Drawing` 无 `<extLst>`。
- **图表与切片器引用**：`<a:graphicData>` 中的 `c:chart` 与 `cx:chart` 分别记录在 `DrawingGraphic.chartRId` 与 `chartExRId` 上（均拒绝重复声明）。`DrawingGraphic.slicers` 按声明顺序保留切片器视图名称与未知扩展（缺名称、重复 `extLst` 或扩展缺 URI 抛 `INVALID_DRAWING`），跨 Part 名称匹配留给 Facade。
- **按需加载图表与样式/配色**：
  - `parts.charts()` 与 `parts.chartExs()` 按锚点及分支（先全部分支 `Choice`，再 `Fallback`）顺序收集目标并保留重复引用，任一分支关系无效即抛 `DrawingMlError('INVALID_CHART')`。
  - `wb.parts.chartStyle(chart)` 与 `wb.parts.chartColorStyle(chart)` 接收本工作簿图表实例，独立匹配规范 2012 与原生样张 2011 关系 URI（无匹配返回 `undefined`，多条/外部/目标缺失或跨工作簿图表抛 `INVALID_CHART`）。

## 2. 工作表控件与表单控件属性

- **工作表控件列表（`WorksheetPart.controls`）**：按文档顺序保留 `WorksheetControlEntry`（缺失返回 `[]`）。`type === 'control'` 保留 `shapeId`（必填无符号整数）、`rId`、名称和可选 `controlPr`（`controlPr.rId` 单独保留），锚点沿用 `DrawingMarker` 并额外保留端点 `namespace` 以区分 Excel 与 Schema 写法。工作表解析不加载属性文件。
- **名称与数量刻意从宽**：[控件名称重存实测](../../../research/xlsx/worksheet/controls.md#边界输入读取与重存)与 Office 名称长度/唯一性限制不符，因此按 XSD 保留长名称、重名与超 Office 上限的控件数。
- **两层控件 MCE**：`type === 'alternateContent'` 以 `scope` 区分包裹列表的 `controls` 与包裹条目的 `control`，各分支保留 `requires`/`requiresNamespaces`（含顺序与重复项），前缀未绑定或将控件/列表直接放在 `AlternateContent` 下抛 `INVALID_WORKSHEET`，与工作表根部共用 32 层嵌套上限。
- **表单控件属性（`ws.parts.formControlProperties(rId?)` → `FormControlPropertiesPart`）**：
  - 传 `rId` 时仅沿当前工作表声明的 `control.rId` 加载指定 `ctrlProp`（未声明或指向嵌入控件持久化文件返回 `undefined`），单控件损坏不影响单独读取其他控件；
  - 无参调用按声明顺序遍历全部 `Choice`/`Fallback` 分支，跳过嵌入控件持久化关系，保留重复引用位置，全部成功后才缓存数组（无表单属性返回 `[]`）。
  - **数值与属性刻意从宽**：`dropLines`/`inc`/`max`/`min`/`page` 按 XSD 无符号整数读取（Excel 重存可保留大于正文上限 `30000` 的值）；公式与内联 `itemLst`、`sel` 与 `multiSel` 可并存并独立保留。按[表单控件实测](../../../research/xlsx/form-control-properties.md)，列表框省略 `seltype` 仍可保留 `multiSel`，滚动条上的 `multiSel`/`itemLst` 重存时会消失；为忠实检查原件，读取器分别校验索引词法与列表结构，不按控件类型或选择模式丢弃声明，并区分空串与省略。

## 3. 工作表 OLE 对象

`WorksheetPart.oleObjects` 按声明顺序保留对象和兼容性分支，省略列表时返回空数组。`oleObject.rId` 与 `objectPr.rId` 分开保留。规范将内层关系指向嵌入对象，公开样张中它指向图像，回退分支仅声明外层关系。工作表解析只读取这些 ID 与显示声明，不加载目标、不执行宏或链接。锚点与控件复用同一读取器。

对象列表与表单控件可同处工作表根级的一个分支。一次流式遍历分别保存两类列表的分支结构，保留空回退和各自的顺序，共用 32 层上限。OLE 分支的 `scope` 取 `oleObjects` 或 `oleObject`，所有已识别分支均做结构校验。每个对象列表至少在一个分支或直接条目中含有对象。列表须排在控件之前，同一位置的互斥分支独立检查。

按[规范与文件核对](../../../research/xlsx/worksheet/ole-objects.md)分别保留 `dvAspect` 和 Office 的 `DrawAspect`。Office 的 `Type` 存入 `objectType`，避免与条目判别字段 `type` 冲突。程序标识、链接、形状编号和对象数量沿用 XSD 的类型和范围，不按 Office 更窄的上限拒收。

## 4. 实测档案索引

- 绘图与图表：[drawing.md](../../../research/xlsx/drawing.md) · [drawing-alternatives.md](../../../research/xlsx/drawing-alternatives.md) · [slicer-references.md](../../../research/xlsx/slicer-references.md) · [chart.md](../../../research/drawingml/chart.md) · [chart-ex.md](../../../research/drawingml/chart-ex.md) · [chart-style.md](../../../research/drawingml/chart-style.md) · [chart-color-style.md](../../../research/drawingml/chart-color-style.md)
- 工作表控件与 OLE 对象：[controls.md](../../../research/xlsx/worksheet/controls.md) · [form-control-properties.md](../../../research/xlsx/form-control-properties.md) · [ole-objects.md](../../../research/xlsx/worksheet/ole-objects.md)
