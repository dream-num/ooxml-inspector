# 命名工作表视图

`ws.parts.namedSheetViews()` 按工作表的隐式关系加载一个 `NamedSheetViewsPart`。无关系返回 `undefined`，有关系但根下没有视图时返回空的 `namedSheetViews` 数组。同路径的部件复用同一实例。工作表中的 `customSheetViews` 和 `autoFilter` 保持独立。

## 核对视图声明

```ts
const ws = openWorkbook(bytes).worksheetAt(0)
const view = ws?.parts.namedSheetViews()?.namedSheetViews[0]
const filter = view?.nsvFilters[0]
const condition = filter?.sortRules?.rules[0]?.condition
if (condition?.type === 'richSortCondition') {
    console.log(condition.richSortKey)
}
```

- 每个视图按文件顺序保留筛选。分别记录 `filterId`、`ref` 原文、`tableId`，不匹配表格或工作表的筛选对象。列筛选可为空，外层列号与各个 `FilterColumn.colId` 分开读取。
- 允许省略整组排序、组内的条件以及有默认值的属性。普通排序与富值排序以 `condition.type` 区分。按第 2 级分别保留内联格式、颜色筛选、排序方式及格式和图标属性。[XSD 比正文宽](../../../research/xlsx/named-sheet-views.md#筛选与排序)，不强制配对，不记诊断。缺少原生脱敏母本，[上述组合未实测](../../../research/xlsx/named-sheet-views.md#未实测范围)。
- 列筛选沿用工作表筛选的 MCE 分支模型。其他未建模替代位置经 `xmlDocument()` 检查。各级未知扩展保存在所属对象的 `extLst`。

## 校验与错误

嵌入的筛选、格式和扩展以首次读取的 SpreadsheetML 命名空间为准，同一部件不能混用 Strict 和 Transitional。按[校验宽严分级](../../architecture.md#part-model-校验宽严分级)读取名称、图标序号和富值键的基础类型，不强加正文更窄的长度、字符或数值限制。名称按原文判重，标识按 GUID 判重。排序范围沿用工作表排序的 A1 词法校验，不推断范围包含关系。

首次下钻时，重复或外部关系、目标缺失、结构和局部声明错误抛出 `INVALID_NAMED_SHEET_VIEWS`。内联格式错误保留 `INVALID_STYLES` 原因链，排序引用错误沿用 `INVALID_CELL_REF`。失败不缓存。参见[单元测试](../../../../packages/xlsx/tests/unit/parts/named-sheet-views.test.ts)和[组合样例](../../../../packages/xlsx/tests/integration/named-sheet-views.test.ts)。
