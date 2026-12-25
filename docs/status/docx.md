# `@ooxml-inspector/docx` 功能地图

状态图例：`✅ 已支持` · `🟡 部分支持` · `⬜ 未支持` · `— 无独立门面`

本表仅反映当前主干的实现现状，按独立规范模块拆行，同时对照 **Part Model** 与 **Facade** 两层。

> 概览（共 8 个模块）
> - **Part Model**：`✅ 2` ｜ `🟡 1` ｜ `⬜ 5`
> - **Facade**：`✅ 1` ｜ `⬜ 6` ｜ `— 1`

- 总览：[./README.md](./README.md)
- 模块设计：[../design/docx/README.md](../design/docx/README.md)

## 主文档与元数据

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 主文档入口与根声明（`document` / `conformance` / 背景颜色） | ✅ | ✅ | `FDocument` 按关系打开 Strict 与 Transitional，提供诊断与按需 XML Tree。背景绘图仅跳过 |
| 核心属性（`core`） | ✅ | — | `parts.coreProperties()` 按需访问 OPC 模型 |
| 正文结构（`body`） | 🟡 | ⬜ | `hasBody` 区分缺失与空正文，检查直属块和末节位置，未暴露块列表 |

## 内容、格式与关联资源

| 模块 | Part Model | Facade | 说明与边界 |
| --- | :---: | :---: | --- |
| 段落与文本片段（`p` / `r`） | ⬜ | ⬜ | 未提取文本、域和超链接 |
| 表格（`tbl`） | ⬜ | ⬜ | 未读取网格、行和单元格 |
| 节、设置与页眉页脚（`sectPr` / `settings` / `hdr` / `ftr`） | ⬜ | ⬜ | 未解析节属性和引用 |
| 样式与编号（`styles` / `numbering`） | ⬜ | ⬜ | 未加载关联 Part |
| 行内绘图、浮动锚点与图片（`drawing` / `inline` / `anchor`） | ⬜ | ⬜ | 可经 XML Tree 和 OPC 关系图检查 |
