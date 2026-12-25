# `@ooxml-inspector/drawingml` 功能地图

状态图例：`✅ 已支持` · `🟡 部分支持` · `⬜ 未支持`

> 概览：`✅ 16`

- 总览：[./README.md](./README.md)
- 模块设计：[../design/drawingml/README.md](../design/drawingml/README.md)（[main.md](../design/drawingml/main.md) · [charts.md](../design/drawingml/charts.md) · [diagrams.md](../design/drawingml/diagrams.md)）

## 1. DrawingML Main（`a:`，ECMA-376 §20.1）

| 功能项 | 状态 | 说明 |
| --- | :---: | --- |
| 主题（`a:theme`） | ✅ | — |
| 独立主题覆盖（`a:themeOverride`） | ✅ | — |
| 表格（`a:tbl`）与表格样式（`a:tblStyleLst`） | ✅ | — |
| 颜色基元与颜色变换 | ✅ | — |
| 几何与变换（`xfrm` / `prstGeom` / `custGeom`） | ✅ | — |
| 填充、线条、图片效果、3D 与隐藏格式 | ✅ | — |
| 文本框、列表样式、段落与字符格式 | ✅ | 含纯文本提取 `drawingTextBodyToPlainText` |
| 非视觉属性、锁定、样式引用、媒体与 SVG 扩展 | ✅ | — |
| 共享诊断与缓存基础设施（`PartDiagnostic` / `PartStore`） | ✅ | — |

## 2. Charts（`c:` / `cx:` / `cs:` / `cdr:`，ECMA-376 §21.2 & MS-ODRAWXML）

| 功能项 | 状态 | 说明 |
| --- | :---: | --- |
| 标准图表（`c:chartSpace`） | ✅ | 覆盖 16 类图表、4 类轴与常见扩展；`c:f` 保留公式原文 |
| 扩展图表 ChartEx（`cx:chartSpace`） | ✅ | — |
| 图表样式（`cs:chartStyle`）与配色（`cs:colorStyle`） | ✅ | — |
| 图表内绘图（`c:userShapes` / `cdr:`） | ✅ | — |

## 3. Diagrams / SmartArt（`dgm:` / `dsp:`，ECMA-376 §21.4 & MS-ODRAWXML）

| 功能项 | 状态 | 说明 |
| --- | :---: | --- |
| 数据模型（`dgm:dataModel`） | ✅ | — |
| 布局定义（`dgm:layoutDef`）与 2016 扩展 | ✅ | — |
| 配色（`dgm:colorsDef`）、快速样式（`dgm:styleDef`）与绘图缓存（`dsp:drawing`） | ✅ | — |
