# 功能属性包和样式引用

检查单元格复选框的文件声明时，分别读取[样式表](./styles.md)的映射索引和工作簿的功能属性包。样式扩展中的 `i` 指向映射数组的位置。多个位置可以保存同一个属性包编号，不能按编号去重。

## 两个独立的读取入口

- `wb.parts.featurePropertyBags()` 沿工作簿的 `FeaturePropertyBag` 关系按需加载。无关系返回 `undefined`，空部件根元素返回含空列表的模型。成功结果缓存，重复关系、外部目标、悬空目标和部件声明错误在访问时报告 `INVALID_FEATURE_PROPERTY_BAGS`。
- `wb.parts.styles()` 只读本部件。已知扩展 URI 对应的载荷或索引错误在加载样式表时报告 `INVALID_STYLES`。只有替代分支而没有直接载荷时，原文留给样式表的 `xmlDocument()`。读取未知扩展的 `node` 前需按 `type` 缩小类型范围。

```ts
const xf = wb.parts.styles()?.cellXfs[0]
for (const ext of xf?.extLst ?? []) {
    if (ext.type === 'xfComplement') console.log(ext.i)
    else console.log(ext.node.rawStr())
}
```

## 声明与校验

`FeaturePropertyBagsPart` 分别保存 `bagExts`、`bags` 和根扩展。每个 `bagExt` 的扩展单独归属。省略的 `count` 保留为 `undefined`，声明计数与实际长度分别可查。

`bag.properties` 保留键名、类型、顺序和重复项。`a` 的每个数组项有自己的类型，不能另带属性键 `k`。`i` 为无界整数，使用去掉正号和冗余前导零的十进制字符串，负零归一为 `"0"`。`s` 与 `rel` 保留 XML 文本。`d` 接受 XML Schema 的双精度特殊值。

按[规范与样张](../../../research/xlsx/feature-property-bags.md)校验已定义类型的必需键和取值形态。复选框的 `default` 只校验整数，按 XSD 保留超出正文 0、1、2 的整数，省略时不补值。未识别的包类型按通用键值结构读取。非常规位置的替代分支由 `xmlDocument()` 保留，有替代分支时不据此判定所在层缺少键或数组项。

保留 `i`、`bagId`、`bagExtId` 与关系 ID，不检查目标是否存在、类型是否匹配或被引用包是否位于当前包之前。不推导单元格控件或勾选状态。
