# SmartArt 图示

标准图示读取器按根元素区分 Strict 与 Transitional，复用同一变体的 DrawingML Main 子树读取器。各 Part 只保留本地声明，关系定位和按需缓存由宿主入口（[PPTX](../pptx/facade.md)、[XLSX](../xlsx/parts/drawing-and-controls.md#smartart-图示)）负责。

## 图示数据

`parseDiagramDataPart` 返回 `DiagramDataPart`。根的声明与内嵌数据使用相同的 `DiagramDataModel` 结构。校验依据见[数据模型实测](../../research/drawingml/diagram-data.md)。

- `ptLst` 必填但可空。`cxnLst` 省略为 `undefined`，显式空列表为 `[]`。两个列表均按原顺序保留，不按连接重排，不检查端点是否存在。
- `modelId` 按有符号 32 位整数或 GUID 读取。按第 4 级在点、连接列表内分别拒绝重复标识符，两个列表之间允许复用。连接的 `presId` 按字符串读取。
- `pt.prSet` 保留布局变量、样式、占位信息和自定义属性。变量元素省略为 `undefined`，显式空元素为 `{ val: undefined }`。不填充默认点类型、连接类型或变量值。自定义百分比沿用共享千分之一百分比单位。
- 点的 `spPr`、`t` 与 `prSet.style` 复用 Main 读取器。`bg` 读取填充，`whole` 读取线条，两者均保留 `effectLst`。`effectDag` 仅校验位置与互斥，细节可从 `xmlDocument()` 检查。
- 数据、点和连接的 `extLst` 对未知条目保留独立扩展节点。对 `prSet` 末尾的非标准 `extLst` 按第 3 级保留并记录 `UNEXPECTED_ELEMENT`。省略与显式空列表分别为 `undefined` 和 `[]`。

## 配色与快速样式

`DiagramColorsPart` 和 `DiagramQuickStylePart` 共享标题、说明、类别和扩展的读取逻辑。按[样张与实测](../../research/drawingml/diagram-styles.md)保留同名标签与多语言声明的原始顺序，不按名称去重。类别列表省略为 `undefined`，空列表为 `[]`。标题和说明的 `lang` 省略与空串分别保留。

- `parseDiagramColorsPart` 读取零到多个颜色标签。六组颜色列表各自可省略，空列表仍保留分配方法、色相方向与空数组。颜色和变换沿用 Main 模型，不应用主题。
- `parseDiagramQuickStylePart` 要求至少一个样式标签。根与标签的场景各自保留。标签的形状三维属性与 `txPr` 内的文字三维属性独立，文字的 `sp3d` 和 `flatTx` 互斥。显式空 `txPr` 保留为空属性对象，不匹配布局节点或合并样式矩阵。

## 布局定义

`parseDiagramLayoutPart` 读取 [`dgm:layoutDef`](../../research/drawingml/diagram-layout.md)。三个示例数据容器分别保留 `useDef` 和内嵌的 `DiagramDataModel`，允许空容器，不与图示数据 Part 合并。

- `layoutNode.children` 通过 `kind` 区分布局指令，保留重复、交错顺序及各位置的扩展列表。仅布局节点允许直接放置 `varLst`。条件按顺序保留所有 `if` 和可选的 `else`。不执行算法、迭代或约束求解。
- 根布局节点计为第 1 层，子布局节点、循环与条件选择每次增加一层。沿用形状树的递归保护方式，超过 32 层抛出 `INVALID_DRAWING`。这是实现限制。
- 迭代属性分别读取为列表，省略为 `undefined`，空串为 `[]`。不补齐列表长度。`param.val` 保留原文。`if.val` 校验联合类型后保留 token，避免把 `1` 强制解释为布尔值或整数。
- `DiagramDouble` 将有限数值读为数字，显式 `NaN`、`INF`、`-INF` 保留字符串，避免 JSON 序列化丢失。拒绝转换后溢出的数字词法。形状的 `r:blip` 保留空串，不在此处解析图片关系。

### 布局扩展

按[布局扩展实测](../../research/drawingml/diagram-layout.md#布局扩展重存)在 Transitional 的指定宿主上匹配 GUID，忽略大小写并保留原拼写。已识别的 `a:ext` 必须含一个匹配命名空间与名称的载荷。其他宿主、未知 GUID 和 Strict 中的这些扩展保留为 `unknown`。按 `type` 区分条目，仅 `unknown` 提供原始 `node`。

- `DiagramLayoutPart.extLst` 中的 `lstStyle` 读取列表样式，`autoBuNodeInfoLst` 按输入顺序保留各层过渡节点的编号与项目符号。允许空列表和重复层级，不分配编号。
- `DiagramLayoutShape.extLst` 中的 `spPr` 读取局部形状属性，不与快速样式合并。

## 绘图缓存

[绘图缓存](../../research/drawingml/diagram-drawing.md)由 `parseDiagramDrawingPart` 独立读取。它记录已保存的形状树，与布局定义和图示数据分开，不重新排版或匹配模型标识符。

- 仅在独立数据 Part 的根扩展列表中按 URI `http://schemas.microsoft.com/office/drawing/2008/diagram` 识别 `DiagramDataModelExtension`。保留扩展顺序和重复项。每个已识别条目要求单个 `dsp:dataModelExt`。扩展可整个省略，出现时按第 4 级实测要求 `relId` 和 `minVer`，二者均允许显式空串。布局内嵌示例的扩展保留为未知条目。
- `DiagramDrawingPart.spTree` 保留嵌套组合和形状的原始顺序，组合内的 `mc:AlternateContent` 保留所有 Choice、Requires 绑定和可选 Fallback。根以下组合与兼容包装共用 32 层限制。非视觉属性、组合与形状属性、样式、文本和变换复用 Transitional Main。保留重复的 `cNvPr.id` 和形状的 `modelId`。文字变换 `txXfrm` 独立于 `spPr.xfrm`。组合和形状的未知扩展保留独立节点。
