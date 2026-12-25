# `@ooxml-inspector/docx` 功能地图

状态图例：`✅ 已支持` · `🟡 部分支持` · `⬜ 未支持` · `— 无独立门面`

本表仅反映当前主干的实现现状，按独立规范模块拆行，同时对照 **Part Model** 与 **Facade** 两层。

> 概览（共 9 个模块）
> - **Part Model**：`✅ 3` ｜ `🟡 5` ｜ `⬜ 1`
> - **Facade**：`✅ 1` ｜ `⬜ 6` ｜ `— 2`

- 总览：[./README.md](./README.md)
- 模块设计：[../design/docx/README.md](../design/docx/README.md)

## 主文档与元数据

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 主文档入口与根声明（`document` / `conformance` / 背景颜色） | ✅ | ✅ | `FDocument` 按关系打开 Strict 与 Transitional，提供诊断与按需 XML Tree。背景绘图仅跳过 |
| 核心属性（`core`） | ✅ | — | `parts.coreProperties()` 按需访问 OPC 模型 |
| 正文结构（`body`） | 🟡 | ⬜ | `body` 区分缺失与空正文，`blocks` 按序收录直属段落与表格，末节单独保留 |

## 内容、格式与关联资源

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 段落与文本片段（`p` / `r`） | 🟡 | ⬜ | 读取核心 `pPr` / `rPr`、文本、特殊字符、超链接、书签与域声明，跳过修订和绘图等子树 |
| 表格（`tbl`） | 🟡 | ⬜ | 读取网格、行、单元格、常用属性与嵌套块，保留跨列与纵向合并声明，不推导布局 |
| 节、设置与页眉页脚（`sectPr` / `settings` / `hdr` / `ftr`） | 🟡 | ⬜ | 读取节属性和引用，按需读取设置与指定关系的页眉页脚块。不推导页别或跨节继承 |
| 样式与编号（`styles` / `numbering`） | 🟡 | ⬜ | 按需读取默认属性、潜在样式、四类样式、条件区域、抽象编号、级别与实例覆盖。跳过图片载荷，不计算样式继承或编号文本 |
| 主题（`theme`） | ✅ | — | `parts.theme()` 按需读取 DrawingML 主题，不推导文档中的最终颜色 |
| 行内绘图、浮动锚点与图片（`drawing` / `inline` / `anchor`） | ⬜ | ⬜ | 可经 XML Tree 和 OPC 关系图检查 |
