# `@ooxml-inspector/xlsx` 功能地图

状态图例：`✅ 已支持` · `🟡 部分支持` · `⬜ 未支持` · `— 无独立门面`

本表仅反映当前主干的实现现状，按独立规范模块拆行，同时对照 **Part Model** 与 **Facade** 两层。

> 概览（共 27 个模块）：
> - **Part Model**：`✅ 15` ｜ `🟡 9` ｜ `⬜ 3`
> - **Facade**：`✅ 11` ｜ `🟡 1` ｜ `⬜ 8` ｜ `— 7`

- 总览：[./README.md](./README.md)
- 模块设计：[../design/xlsx/README.md](../design/xlsx/README.md) · Facade 设计：[../design/xlsx/facade/README.md](../design/xlsx/facade/README.md)

## 基础文档与网格

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 工作簿与页签（`workbook` / `chartsheet`） | 🟡 | ✅ | 未支持 `x14`/`x15` 透视缓存与透视图引用 |
| 文档与工作表属性（`docProps` / `customProperties`） | 🟡 | — | `core`/`app`/`custom` 已支持；未支持工作表 `customProperties` |
| 工作表网格、行列与视图（`worksheet` / `sheetViews` / `namedSheetViews`） | ✅ | ✅ | — |
| 单元格值与共享字符串（`sheetData` / `sharedStrings`） | ✅ | ✅ | — |
| 富值与现代单元格类型（`metadata` / Rich Values / Feature Property Bags） | 🟡 | ⬜ | `metadata` 与 Feature Property Bags 已支持；未支持 Rich Value 部件族与单元格图片 |

## 公式与计算

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 公式与计算链（`formulas` / `definedNames` / `calcChain`） | ✅ | ✅ | — |
| 易失依赖（`volatileDependencies`） | ⬜ | — | 未建模，可通过 `rawPackage` 检查 |

## 格式与视觉规则

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 样式与主题（`styles` / `theme`） | ✅ | 🟡 | 未提供工作簿默认样式与完整 XF 继承 |
| 条件格式（标准 + `x14`） | ✅ | ✅ | — |
| 迷你图（`x14:sparklineGroups`） | ✅ | ⬜ | 仅 Part Model |

## 结构化数据与分析

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 表格（`table`） | ✅ | ✅ | — |
| 自动筛选与排序（`autoFilter` / `sortState`） | 🟡 | ⬜ | 标准筛选/排序与长文本 MCE 已支持；未支持图标等扩展筛选/排序替代分支 |
| 数据验证（标准 + `x14`） | ✅ | ✅ | — |
| 数据透视表与缓存（`pivotTable` / `pivotCache` / OLAP） | 🟡 | ⬜ | 主体与 OLAP 已支持；未支持工作表视图 `pivotSelection` |
| 切片器与时间线（`slicers` / `timelines`） | 🟡 | ⬜ | 表格与 OLAP 切片器已支持；未支持时间线缓存与视图部件 |
| 模拟分析与合并计算（`scenarios` / `dataConsolidate` / `watchWindow`） | ✅ | ⬜ | 仅 Part Model |

## 图形、图表与嵌入对象

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 绘图、形状与图片（`drawing` / `xdr:`） | ✅ | ✅ | — |
| 图表与扩展图表（`chart` / `chartEx` / 样式配色） | 🟡 | ✅ | 未支持图表内绘图 `chartUserShapes`、图表主题覆盖与 2016 ChartEx 命名空间 |
| SmartArt 图示（`diagram`） | ⬜ | ⬜ | 共享解析层已支持，XLSX 侧未接入 |
| 表单控件、VML 与 OLE（`controls` / `ctrlProps` / `vmlDrawing` / `oleObjects`） | 🟡 | ⬜ | 控件声明、属性与批注 VML 已支持；未支持控件 VML `ClientData` 与 `oleObjects` |

## 协作、保护与打印

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 批注（传统批注 + 批注框 VML / 线程批注 + 人员） | ✅ | ✅ | 传统批注 `commentPr` 仅校验位置与重复，未公开内容 |
| 超链接（`hyperlinks`） | ✅ | ✅ | — |
| 保护与共享工作簿修订（`protection` / `ignoredErrors` / `revisions`） | 🟡 | — | 保护与忽略错误已支持；未支持共享修订头、日志与用户部件 |
| 页面设置与打印（`pageSetup` / `headerFooter` / `drawingHF` / 分页符） | ✅ | — | — |

## 外部数据与集成

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 外部链接与数据连接（`externalLinks` / `connections` / `queryTables`） | ✅ | — | 外部链接替代绝对路径未建模 |
| XML 映射与单格绑定（`xmlMaps` / `singleXmlCells`） | ✅ | — | — |
| 其余扩展部件（宏表 / 对话框表 / 数据模型 / 智能标记 / Web 发布 / 调查表 / Python） | ⬜ | — | 未建模，可通过 `rawPackage` / `xmlDocument()` 检查 |
