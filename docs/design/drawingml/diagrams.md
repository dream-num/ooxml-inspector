# SmartArt 图示

图示读取器按根元素区分 Strict 与 Transitional，复用同一变体的 DrawingML Main 子树读取器。各 Part 只保留本地声明，关系定位和按需缓存由[宿主入口](../pptx/facade.md)负责。

## 图示数据

`parseDiagramDataPart` 返回 `DiagramDataPart`。根的声明与内嵌数据使用相同的 `DiagramDataModel` 结构。校验依据见[数据模型实测](../../research/drawingml/diagram-data.md)。

- `ptLst` 必填但可空。`cxnLst` 省略为 `undefined`，显式空列表为 `[]`。两个列表均按原顺序保留，不按连接重排，不检查端点是否存在。
- `modelId` 按有符号 32 位整数或 GUID 读取。按第 4 级在点、连接列表内分别拒绝重复标识符，两个列表之间允许复用。连接的 `presId` 按字符串读取。
- `pt.prSet` 保留布局变量、样式、占位信息和自定义属性。变量元素省略为 `undefined`，显式空元素为 `{ val: undefined }`。不填充默认点类型、连接类型或变量值。自定义百分比沿用共享千分之一百分比单位。
- 点的 `spPr`、`t` 与 `prSet.style` 复用 Main 读取器。`bg` 读取填充，`whole` 读取线条，两者均保留 `effectLst`。`effectDag` 仅校验位置与互斥，细节可从 `xmlDocument()` 检查。
- 数据、点和连接的 `extLst` 保留独立扩展节点。对 `prSet` 末尾的非标准 `extLst` 按第 3 级保留并记录 `UNEXPECTED_ELEMENT`。省略与显式空列表分别为 `undefined` 和 `[]`。
