# 时间线的视图、缓存与绘图引用

时间线包含三条独立声明。工作表列出视图部件，工作簿列出缓存部件，绘图的图框给出视图名称。两份[公开样张](../../../research/xlsx/timelines.md)中的关系类型与规范有差异。加载器仅匹配规范和文件中出现的两组完整 URI。

## 按声明顺序读取

- `ws.parts.timelines()` 从工作表扩展 `timelineRefs` 加载，每个部件的 `timelines` 至少有一个视图。显示级别和选择级别分别保留。
- `wb.parts.timelineCaches()` 从工作簿扩展 `timelineCacheRefs` 加载。缓存保留关联透视表、选区、边界及可选筛选。内嵌筛选复用工作表的 `AutoFilter` 读取器，诊断归入时间线缓存。
- 两个入口都按引用顺序返回，没有引用返回 `[]`，保留重复位置并复用同路径部件。引用扩展结构损坏在读取宿主时抛错。关系缺失、类型错误、外部目标和目标部件损坏在访问对应入口时抛错。不按数组下标配对视图与缓存。
- 工作簿扩展 `timelineCachePivotCaches` 单独保留透视缓存引用，不合并进工作簿的 `pivotCaches`。透视缓存定义上的 `timelinePivotCacheDefinition` 只保留开关，不核对其他部件的 ID 和筛选状态。

## 校验与分支

按校验第 2 级保留 XSD 允许的多个工作表引用及无符号整数级别，不按正文收窄字符串长度。名称和显式标题即使为空也原样保留，省略标题返回 `undefined`。时间戳保留时区和精度，不换算为日期序号。单个视图部件内的 UID 必须全有或全无，有值时不得重复。缓存中的透视表不能重复声明相同的 `tabId` 和解码后名称。筛选类型为 `dateBetween`、`dateEqual` 或 `unknown` 时，按第 2 级保留 XSD 允许的 `timelinePivotFilter`，不记诊断。缺少含该缓存的原生脱敏母本，[三种组合未实测](../../../research/xlsx/timelines.md#未实测范围)。

`DrawingGraphic.timeSlicers` 保留每个图框中的时间线名称与扩展。绘图部件校验并保留所有选择和回退分支。现有 [MCE 选择清单](../facade/drawing.md)包含时间线命名空间，因此只要求该命名空间的分支可命中。图框名称不用于自动查找视图。
