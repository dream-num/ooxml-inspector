# `@ooxml-inspector/docx` 功能地图

状态图例：`✅ 已支持` · `🟡 部分支持` · `⬜ 未支持` · `— 无独立门面`

本表仅反映当前主干的实现现状，按独立规范模块拆行，同时对照 **Part Model** 与 **Facade** 两层。

> 概览（共 9 个模块）
> - **Part Model**：`✅ 3` ｜ `🟡 6` ｜ `⬜ 0`
> - **Facade**：`✅ 2` ｜ `🟡 3` ｜ `⬜ 2` ｜ `— 2`

- 总览：[./README.md](./README.md)
- 模块设计：[../design/docx/README.md](../design/docx/README.md) · [Facade 专项设计](../design/docx/facade.md)

## 主文档与元数据

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 主文档入口与根声明（`document` / `conformance` / 背景颜色） | ✅ | ✅ | `FDocument` 按关系打开 Strict 与 Transitional，提供诊断与按需 XML Tree。背景绘图仅跳过 |
| 核心属性（`core`） | ✅ | — | `parts.coreProperties()` 按需访问 OPC 模型 |
| 正文结构（`body`） | 🟡 | ✅ | `body` 区分缺失与空正文。`blocks()`、`paragraphs()`、`tables()` 保留直属块顺序，`text()` 仅连接顶层段落 |

## 内容、格式与关联资源

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 段落与文本片段（`p` / `r`） | 🟡 | 🟡 | 保留核心属性和行内声明。`FParagraph.styleId` 读取直接样式，`text()` 展开片段兼容分支、链接与已有域结果，跳过绘图和修订，不求值域 |
| 表格（`tbl`） | 🟡 | 🟡 | `rows()`、`cells()` 与 `blocks()` 保留嵌套层级。单元格 `text()` 只连接直属段落，`gridSpan` 省略时补 1，不推导纵向合并区域或布局 |
| 节、设置与页眉页脚（`sectPr` / `settings` / `hdr` / `ftr`） | 🟡 | 🟡 | `sections()` 按序收集显式节属性。`header()` 与 `footer()` 按指定页别加载首条匹配引用，不推导页别或跨节继承 |
| 样式与编号（`styles` / `numbering`） | 🟡 | ⬜ | 按需读取默认属性、潜在样式、四类样式、条件区域、抽象编号、级别与实例覆盖。跳过图片载荷，不计算样式继承或编号文本 |
| 主题（`theme`） | ✅ | — | `parts.theme()` 按需读取 DrawingML 主题，不推导文档中的最终颜色 |
| 行内绘图、浮动锚点、图片与图表（`drawing` / `inline` / `anchor`） | 🟡 | ⬜ | 保留定位、五类环绕与两处对象位 MCE。按正文全部分支经 `.parts.*` 读取嵌入图片、普通与扩展图表及图表样式和配色，不选择绘图生效分支或计算布局 |
